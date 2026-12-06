import {
  ICommandService,
  IUniverInstanceService,
  Quantity,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BaseUnitModel,
  IBaseIoService,
  IBaseSelectionService,
} from '@yudaocode/univer-bases';
import { of } from 'rxjs';
import { IBaseUIStateService } from '../../services/base-ui-state.service';

export function useActiveBaseWorkspace() {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBaseSelectionService);
  const ioService = useDependency(IBaseIoService);
  const uiStateService = useDependency(IBaseUIStateService, Quantity.OPTIONAL);

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BaseUnitModel>(UniverInstanceType.UNIVER_BASE),
    instanceService.getCurrentUnitOfType<BaseUnitModel>(UniverInstanceType.UNIVER_BASE),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const selectionState = useObservable(
    selectionService.state$,
    selectionService.getState()
  );

  const uiState = useObservable(
    () => (uiStateService ? uiStateService.state$ : of(null)),
    uiStateService ? uiStateService.getState() : null,
    false,
    [uiStateService]
  );

  return {
    unit: unit ?? null,
    snapshot: snapshot ?? (unit ? unit.getSnapshot() : null),
    selectionState,
    uiState,
    uiStateService: uiStateService ?? null,
    commandService,
    selectionService,
    ioService,
    instanceService,
  };
}
