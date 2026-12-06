import {
  CommandType,
  type IMutation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import type { BaseUnitModel } from '../../models/base-unit-model';
import type {
  IBaseAutomationRule,
  IBaseAutomationRunLog,
  IBaseDashboard,
  IBaseFormulaExternalReference,
  IBasePermissionsState,
  IBaseQueuedWebhook,
  IBaseRowAccessRule,
  IBaseTable,
  IBaseUnitData,
} from '../../types/base-data';

function resolveBaseUnit(
  instanceService: IUniverInstanceService,
  unitId?: string
): BaseUnitModel | null {
  if (unitId) {
    return instanceService.getUnit<BaseUnitModel>(unitId, UniverInstanceType.UNIVER_BASE) ?? null;
  }
  return instanceService.getCurrentUnitOfType<BaseUnitModel>(UniverInstanceType.UNIVER_BASE) ?? null;
}

export interface IApplyBaseTablesStateMutationParams {
  unitId: string;
  name?: string;
  tableOrder: string[];
  tables: Record<string, IBaseTable>;
  activeTableId?: string;
  activeViewId?: string;
  workspaceMode?: 'table' | 'dashboard';
  automations?: IBaseAutomationRule[];
  automationLogs?: IBaseAutomationRunLog[];
  queuedWebhooks?: IBaseQueuedWebhook[];
  accessRules?: IBaseRowAccessRule[];
  externalReferences?: Record<string, IBaseFormulaExternalReference[]>;
  permissionsState?: IBasePermissionsState;
}

export const ApplyBaseTablesStateMutation: IMutation<IApplyBaseTablesStateMutationParams> = {
  id: 'bases.mutation.apply-tables-state',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params) return false;
    const unit = resolveBaseUnit(accessor.get(IUniverInstanceService), params.unitId);
    if (!unit) return false;
    unit.__applyTablesState(params);
    return true;
  },
};

export interface ISetBaseActiveNavigationMutationParams {
  unitId: string;
  activeTableId?: string;
  activeViewId?: string;
  activeDashboardId?: string;
  workspaceMode?: 'table' | 'dashboard';
}

export const SetBaseActiveNavigationMutation: IMutation<ISetBaseActiveNavigationMutationParams> = {
  id: 'bases.mutation.set-active-navigation',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params) return false;
    const unit = resolveBaseUnit(accessor.get(IUniverInstanceService), params.unitId);
    if (!unit) return false;
    unit.__setActiveNavigation(params);
    return true;
  },
};

export interface IApplyBaseDashboardsStateMutationParams {
  unitId: string;
  dashboards: IBaseDashboard[];
  activeDashboardId?: string;
  workspaceMode?: 'table' | 'dashboard';
}

export const ApplyBaseDashboardsStateMutation: IMutation<IApplyBaseDashboardsStateMutationParams> = {
  id: 'bases.mutation.apply-dashboards-state',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params) return false;
    const unit = resolveBaseUnit(accessor.get(IUniverInstanceService), params.unitId);
    if (!unit) return false;
    unit.__applyDashboardsState(params);
    return true;
  },
};

export interface IReplaceBaseSnapshotMutationParams {
  unitId: string;
  snapshot: IBaseUnitData;
}

export const ReplaceBaseSnapshotMutation: IMutation<IReplaceBaseSnapshotMutationParams> = {
  id: 'bases.mutation.replace-snapshot',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.snapshot) return false;
    const unit = resolveBaseUnit(accessor.get(IUniverInstanceService), params.unitId);
    if (!unit) return false;
    unit.__replaceSnapshot(params.snapshot);
    return true;
  },
};
