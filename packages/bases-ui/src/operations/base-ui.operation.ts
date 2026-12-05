import {
  CommandType,
  type IAccessor,
  ICommandService,
  type IOperation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { ISidebarService } from '@univerjs/ui';
import {
  AddBaseViewCommand,
  type BaseModalType,
  type BaseUnitModel,
  type BaseViewType,
  createSampleCrmBaseData,
  createSampleProjectBaseData,
  IBaseSelectionService,
  ReplaceBaseSnapshotCommand,
  SetActiveBaseViewCommand,
  SetBaseWorkspaceModeCommand,
} from '@yudaocode/univer-bases';

export const BASE_INSPECTOR_SIDEBAR_ID = 'univer.bases.inspector.sidebar';
export const BASE_INSPECTOR_COMPONENT_KEY = 'univer.bases.inspector.component';

export function openBaseInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: BASE_INSPECTOR_SIDEBAR_ID,
    header: { title: 'bases.sidebar.inspectorTitle' },
    children: { label: BASE_INSPECTOR_COMPONENT_KEY },
    width: 340,
  });
}

export const ToggleBaseInspectorOperation: IOperation = {
  id: 'bases-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === BASE_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(BASE_INSPECTOR_SIDEBAR_ID);
    } else {
      openBaseInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export interface IOpenBaseModalOperationParams {
  modal: BaseModalType;
}

export const OpenBaseModalOperation: IOperation<IOpenBaseModalOperationParams> = {
  id: 'bases-ui.operation.open-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selectionService = accessor.get(IBaseSelectionService);
    selectionService.openModal(params?.modal ?? null);
    return true;
  },
};

export interface ISwitchBaseViewTypeOperationParams {
  viewType: BaseViewType | 'dashboard';
}

export const SwitchBaseViewTypeOperation: IOperation<ISwitchBaseViewTypeOperationParams> = {
  id: 'bases-ui.operation.switch-view-type',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.viewType) return false;
    const commandService = accessor.get(ICommandService);
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getCurrentUnitOfType<BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE
    );
    if (!unit) return false;

    if (params.viewType === 'dashboard') {
      return commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
        unitId: unit.getUnitId(),
        mode: 'dashboard',
      });
    }

    const activeTable = unit.getActiveTable();
    if (!activeTable) return false;

    const existingView = activeTable.viewOrder
      .map((vid) => activeTable.views[vid])
      .find((v) => v && v.type === params.viewType);

    if (existingView) {
      return commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: unit.getUnitId(),
        tableId: activeTable.id,
        viewId: existingView.id,
      });
    }

    return commandService.syncExecuteCommand(AddBaseViewCommand.id, {
      unitId: unit.getUnitId(),
      tableId: activeTable.id,
      type: params.viewType,
      makeActive: true,
    });
  },
};

export interface ILoadBasePresetOperationParams {
  preset: 'project' | 'crm';
}

export const LoadBasePresetOperation: IOperation<ILoadBasePresetOperationParams> = {
  id: 'bases-ui.operation.load-preset',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const commandService = accessor.get(ICommandService);
    const instanceService = accessor.get(IUniverInstanceService);
    const selectionService = accessor.get(IBaseSelectionService);
    const unit = instanceService.getCurrentUnitOfType<BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE
    );
    if (!unit) return false;

    const nextSnap =
      params?.preset === 'crm'
        ? createSampleCrmBaseData({ id: unit.getUnitId() })
        : createSampleProjectBaseData({ id: unit.getUnitId() });

    selectionService.clearSelection();
    selectionService.openRecordDrawer(null);
    return commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
      unitId: unit.getUnitId(),
      snapshot: nextSnap,
    });
  },
};
