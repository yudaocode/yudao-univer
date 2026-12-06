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
import {
  type BaseWebhookExecutor,
  IBaseAutomationService,
  runBaseAutomationsInPlaceSync,
} from '../../engine/base-automation-engine';
import { isCellValueEmpty, normalizeLinkIds } from '../../engine/base-formula-engine';
import {
  buildDefaultPivotConfig,
  isFormFieldRequired,
  isFormFieldVisible,
} from '../../engine/base-query-engine';
import type { BaseUnitModel } from '../../models/base-unit-model';
import {
  BASE_SELECT_PALETTE,
  type BaseAutomationTriggerType,
  type BaseCellValue,
  type BaseFieldType,
  type BaseViewType,
  type IBaseAutomationRule,
  type IBaseAutomationRunLog,
  type IBaseDashboard,
  type IBaseDashboardWidget,
  type IBaseDetailLayout,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseRecord,
  type IBaseRecordComment,
  type IBaseRecordCommentReply,
  type IBaseRowAccessRule,
  type IBaseTable,
  type IBaseUnitData,
  type IBaseView,
  isComputedBaseField,
} from '../../types/base-data';
import {
  ApplyBaseDashboardsStateMutation,
  ApplyBaseTablesStateMutation,
  type IApplyBaseTablesStateMutationParams,
  ReplaceBaseSnapshotMutation,
  SetBaseActiveNavigationMutation,
} from '../mutations/base.mutation';

function nowTimestamp(): string {
  return new Date().toISOString().replace('T', ' ').slice(0, 19);
}

function resolveUnitContext(accessor: IAccessor, explicitUnitId?: string) {
  const instanceService = accessor.get(IUniverInstanceService);
  const unit = explicitUnitId
    ? instanceService.getUnit<BaseUnitModel>(explicitUnitId, UniverInstanceType.UNIVER_BASE)
    : instanceService.getCurrentUnitOfType<BaseUnitModel>(UniverInstanceType.UNIVER_BASE);
  if (!unit) return null;
  return {
    unit,
    unitId: unit.getUnitId(),
    commandService: accessor.get(ICommandService),
    undoRedoService: accessor.get(IUndoRedoService),
  };
}

let activeCommandAutomationDepth = 0;

function resolveWebhookExecutor(accessor: IAccessor, explicit?: BaseWebhookExecutor): BaseWebhookExecutor | undefined {
  if (explicit) return explicit;
  try {
    if (accessor.has(IBaseAutomationService)) {
      return accessor.get(IBaseAutomationService).getWebhookExecutor();
    }
  } catch {
    // Optional service not bound
  }
  return undefined;
}

function captureTablesState(unitId: string, snap: IBaseUnitData): IApplyBaseTablesStateMutationParams {
  return {
    unitId,
    tableOrder: [...snap.tableOrder],
    tables: Tools.deepClone(snap.tables),
    activeTableId: snap.activeTableId,
    activeViewId: snap.activeViewId,
    workspaceMode: snap.workspaceMode ?? 'table',
    automations: Tools.deepClone(snap.automations ?? []),
    automationLogs: Tools.deepClone(snap.automationLogs ?? []),
    queuedWebhooks: Tools.deepClone(snap.queuedWebhooks ?? []),
    accessRules: Tools.deepClone(snap.accessRules ?? []),
  };
}

function applyAutomationsToTransitionState(
  snap: IBaseUnitData,
  after: IApplyBaseTablesStateMutationParams,
  event: Parameters<typeof runBaseAutomationsInPlaceSync>[1],
  webhookExecutor?: BaseWebhookExecutor
): IBaseAutomationRunLog[] {
  const workingUnit: IBaseUnitData = {
    ...snap,
    tableOrder: after.tableOrder,
    tables: after.tables,
    automations: after.automations ?? [],
    automationLogs: after.automationLogs ?? [],
    queuedWebhooks: after.queuedWebhooks ?? [],
  };

  activeCommandAutomationDepth += 1;
  try {
    const res = runBaseAutomationsInPlaceSync(
      workingUnit,
      {
        ...event,
        depth: event.depth ?? activeCommandAutomationDepth,
      },
      { webhookExecutor }
    );
    after.tables = workingUnit.tables;
    after.tableOrder = workingUnit.tableOrder;
    after.automations = workingUnit.automations;
    after.automationLogs = workingUnit.automationLogs;
    after.queuedWebhooks = workingUnit.queuedWebhooks;
    return res.logs;
  } finally {
    activeCommandAutomationDepth -= 1;
  }
}

function commitTablesTransition(
  ctx: NonNullable<ReturnType<typeof resolveUnitContext>>,
  beforeState: IApplyBaseTablesStateMutationParams,
  afterState: IApplyBaseTablesStateMutationParams
): boolean {
  const ok = ctx.commandService.syncExecuteCommand(ApplyBaseTablesStateMutation.id, afterState);
  if (ok) {
    ctx.undoRedoService.pushUndoRedo({
      unitID: ctx.unitId,
      undoMutations: [{ id: ApplyBaseTablesStateMutation.id, params: beforeState }],
      redoMutations: [{ id: ApplyBaseTablesStateMutation.id, params: afterState }],
    });
  }
  return Boolean(ok);
}

function syncBidirectionalLinkField(
  tables: Record<string, IBaseTable>,
  sourceTableId: string,
  sourceRecordId: string,
  linkField: IBaseField,
  prevLinkedIds: string[],
  nextLinkedIds: string[],
  timestamp: string
): void {
  const targetTableId = linkField.config?.linkedTableId;
  const symFieldId = linkField.config?.symmetricFieldId;
  if (!targetTableId || !symFieldId) return;

  const targetTable = tables[targetTableId];
  const sourceTable = tables[sourceTableId];
  if (!targetTable || !sourceTable) return;
  const symField = targetTable.fields[symFieldId];
  if (!symField || symField.type !== 'link') return;

  const nextSet = new Set(nextLinkedIds);

  // 1. Remove back-reference from unlinked target records
  for (const oldTargetId of prevLinkedIds) {
    if (nextSet.has(oldTargetId)) continue;
    const targetRec = targetTable.records[oldTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    const filtered = curBackIds.filter((id) => id !== sourceRecordId);
    if (filtered.length !== curBackIds.length) {
      targetRec.cells[symFieldId] = filtered;
      targetRec.lastModifiedTime = timestamp;
    }
  }

  // 2. Add back-reference onto newly linked target records
  for (const newTargetId of nextLinkedIds) {
    const targetRec = targetTable.records[newTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    if (symField.config?.allowMultiple === false) {
      for (const otherSourceId of curBackIds) {
        if (otherSourceId === sourceRecordId) continue;
        const otherSourceRec = sourceTable.records[otherSourceId];
        if (otherSourceRec) {
          otherSourceRec.cells[linkField.id] = normalizeLinkIds(
            otherSourceRec.cells[linkField.id]
          ).filter((id) => id !== newTargetId);
          otherSourceRec.lastModifiedTime = timestamp;
        }
      }
      targetRec.cells[symFieldId] = [sourceRecordId];
      targetRec.lastModifiedTime = timestamp;
    } else if (!curBackIds.includes(sourceRecordId)) {
      targetRec.cells[symFieldId] = [...curBackIds, sourceRecordId];
      targetRec.lastModifiedTime = timestamp;
    }
  }
}

function buildDefaultFieldConfig(
  type: BaseFieldType,
  config?: IBaseFieldConfig,
  unitSnap?: IBaseUnitData,
  currentTableId?: string
): IBaseFieldConfig | undefined {
  if (config) return Tools.deepClone(config);
  switch (type) {
    case 'singleSelect':
    case 'multiSelect':
      return {
        options: [
          { id: `opt_${generateRandomId(4)}`, name: '选项一', color: BASE_SELECT_PALETTE[0] },
          { id: `opt_${generateRandomId(4)}`, name: '选项二', color: BASE_SELECT_PALETTE[1] },
          { id: `opt_${generateRandomId(4)}`, name: '选项三', color: BASE_SELECT_PALETTE[2] },
        ],
      };
    case 'currency':
      return { currencySymbol: '¥', precision: 2 };
    case 'percent':
      return { precision: 0 };
    case 'number':
      return { precision: 0 };
    case 'rating':
      return { maxRating: 5 };
    case 'date':
      return { dateFormat: 'YYYY-MM-DD' };
    case 'duration':
      return { durationFormat: 'h:mm' };
    case 'barcode':
      return { barcodeFormat: 'CODE128' };
    case 'button':
      return { buttonLabel: '执行操作', buttonStyle: 'primary', buttonActionType: 'toast' };
    case 'link': {
      const fallbackTarget =
        unitSnap?.tableOrder.find((tid) => tid !== currentTableId) ?? currentTableId;
      return { linkedTableId: fallbackTarget, allowMultiple: true };
    }
    case 'formula':
      return { formula: '""' };
    default:
      return undefined;
  }
}

// ============================================================================
// 1. Table Commands
// ============================================================================

export interface IAddBaseTableCommandParams {
  unitId?: string;
  tableId?: string;
  name?: string;
  description?: string;
  fields?: IBaseField[];
  makeActive?: boolean;
  onCreated?: (tableId: string) => void;
}

export const AddBaseTableCommand: ICommand<IAddBaseTableCommandParams> = {
  id: 'bases.command.add-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveUnitContext(accessor, params?.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);

    const tableId = params?.tableId || `tbl_${generateRandomId(6)}`;
    if (after.tables[tableId]) return false;

    const defaultFields: IBaseField[] =
      params?.fields && params.fields.length > 0
        ? Tools.deepClone(params.fields)
        : [
            { id: `fld_${generateRandomId(5)}`, name: '标题名称', type: 'text', isPrimary: true, width: 220 },
            {
              id: `fld_${generateRandomId(5)}`,
              name: '状态标签',
              type: 'singleSelect',
              width: 130,
              config: {
                options: [
                  { id: 'opt_1', name: '待处理', color: '#64748b' },
                  { id: 'opt_2', name: '进行中', color: '#2563eb' },
                  { id: 'opt_3', name: '已完成', color: '#059669' },
                ],
              },
            },
            { id: `fld_${generateRandomId(5)}`, name: '负责人', type: 'person', width: 130 },
            { id: `fld_${generateRandomId(5)}`, name: '截止日期', type: 'date', width: 130 },
          ];

    if (!defaultFields.some((f) => f.isPrimary) && defaultFields[0]) {
      defaultFields[0].isPrimary = true;
    }

    const fieldsMap: Record<string, IBaseField> = {};
    for (const f of defaultFields) fieldsMap[f.id] = f;
    const primaryFieldId = defaultFields.find((f) => f.isPrimary)?.id ?? defaultFields[0].id;
    const gridViewId = `vw_${generateRandomId(6)}`;
    const now = nowTimestamp();
    const initRecId = `rec_${generateRandomId(6)}`;

    const newTable: IBaseTable = {
      id: tableId,
      name: params?.name?.trim() || `数据表 ${after.tableOrder.length + 1}`,
      description: params?.description,
      primaryFieldId,
      fieldOrder: defaultFields.map((f) => f.id),
      fields: fieldsMap,
      recordOrder: [initRecId],
      records: {
        [initRecId]: {
          id: initRecId,
          autoNumber: 1,
          createdTime: now,
          lastModifiedTime: now,
          cells: {
            [primaryFieldId]: '新建示例记录',
          },
        },
      },
      viewOrder: [gridViewId],
      views: {
        [gridViewId]: { id: gridViewId, name: '表格视图', type: 'grid' },
      },
      activeViewId: gridViewId,
      nextAutoNumber: 2,
    };

    after.tables[tableId] = newTable;
    after.tableOrder.push(tableId);
    if (params?.makeActive !== false) {
      after.activeTableId = tableId;
      after.activeViewId = gridViewId;
      after.workspaceMode = 'table';
    }

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params?.onCreated) params.onCreated(tableId);
    return ok;
  },
};

export interface IUpdateBaseTableCommandParams {
  unitId?: string;
  tableId: string;
  patch: { name?: string; description?: string; icon?: string };
}

export const UpdateBaseTableCommand: ICommand<IUpdateBaseTableCommandParams> = {
  id: 'bases.command.update-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId || !params.patch) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    if (!snap.tables[params.tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const target = after.tables[params.tableId];
    if (params.patch.name !== undefined && params.patch.name.trim()) {
      target.name = params.patch.name.trim();
    }
    if (params.patch.description !== undefined) {
      target.description = params.patch.description;
    }
    if (params.patch.icon !== undefined) {
      target.icon = params.patch.icon;
    }
    return commitTablesTransition(ctx, before, after);
  },
};

export interface IDeleteBaseTableCommandParams {
  unitId?: string;
  tableId: string;
}

export const DeleteBaseTableCommand: ICommand<IDeleteBaseTableCommandParams> = {
  id: 'bases.command.delete-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    if (!snap.tables[params.tableId] || snap.tableOrder.length <= 1) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    delete after.tables[params.tableId];
    after.tableOrder = after.tableOrder.filter((id) => id !== params.tableId);

    if (after.activeTableId === params.tableId) {
      after.activeTableId = after.tableOrder[0];
      const nextTbl = after.tables[after.activeTableId];
      after.activeViewId = nextTbl?.activeViewId ?? nextTbl?.viewOrder[0] ?? '';
    }
    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetActiveBaseTableCommandParams {
  unitId?: string;
  tableId: string;
  viewId?: string;
}

export const SetActiveBaseTableCommand: ICommand<ISetActiveBaseTableCommandParams> = {
  id: 'bases.command.set-active-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const targetTbl = snap.tables[params.tableId];
    if (!targetTbl) return false;

    const prevParams = {
      unitId: ctx.unitId,
      activeTableId: snap.activeTableId,
      activeViewId: snap.activeViewId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const nextViewId =
      params.viewId && targetTbl.views[params.viewId]
        ? params.viewId
        : targetTbl.activeViewId || targetTbl.viewOrder[0] || '';
    const nextParams = {
      unitId: ctx.unitId,
      activeTableId: params.tableId,
      activeViewId: nextViewId,
      workspaceMode: 'table' as const,
    };

    const ok = ctx.commandService.syncExecuteCommand(
      SetBaseActiveNavigationMutation.id,
      nextParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: prevParams }],
        redoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: nextParams }],
      });
    }
    return Boolean(ok);
  },
};

export interface ISetBaseWorkspaceModeCommandParams {
  unitId?: string;
  mode: 'table' | 'dashboard';
  dashboardId?: string;
}

export const SetBaseWorkspaceModeCommand: ICommand<ISetBaseWorkspaceModeCommandParams> = {
  id: 'bases.command.set-workspace-mode',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.mode) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const prevParams = {
      unitId: ctx.unitId,
      activeTableId: snap.activeTableId,
      activeViewId: snap.activeViewId,
      activeDashboardId: snap.activeDashboardId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const nextParams = {
      unitId: ctx.unitId,
      activeDashboardId: params.dashboardId ?? snap.activeDashboardId ?? snap.dashboards?.[0]?.id,
      workspaceMode: params.mode,
    };
    const ok = ctx.commandService.syncExecuteCommand(
      SetBaseActiveNavigationMutation.id,
      nextParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: prevParams }],
        redoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: nextParams }],
      });
    }
    return Boolean(ok);
  },
};

// ============================================================================
// 2. Field Commands
// ============================================================================

export interface IAddBaseFieldCommandParams {
  unitId?: string;
  tableId?: string;
  fieldId?: string;
  name: string;
  type: BaseFieldType;
  width?: number;
  required?: boolean;
  description?: string;
  config?: IBaseFieldConfig;
  createSymmetric?: boolean;
  symmetricFieldName?: string;
  index?: number;
  onCreated?: (fieldId: string) => void;
}

export const AddBaseFieldCommand: ICommand<IAddBaseFieldCommandParams> = {
  id: 'bases.command.add-field',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.name?.trim() || !params.type) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const fieldId = params.fieldId || `fld_${generateRandomId(6)}`;
    if (table.fields[fieldId]) return false;

    const resolvedConfig = buildDefaultFieldConfig(params.type, params.config, snap, tableId);

    const newField: IBaseField = {
      id: fieldId,
      name: params.name.trim(),
      type: params.type,
      width: params.width ?? 150,
      required: params.required,
      description: params.description,
      ...(resolvedConfig ? { config: resolvedConfig } : {}),
    };

    // Auto-create bidirectional symmetric link field on target table when linking across tables
    if (
      params.type === 'link' &&
      newField.config?.linkedTableId &&
      after.tables[newField.config.linkedTableId] &&
      params.createSymmetric !== false &&
      (newField.config.linkedTableId !== tableId || params.createSymmetric === true)
    ) {
      const targetTable = after.tables[newField.config.linkedTableId];
      const existingSymId = newField.config.symmetricFieldId;
      if (existingSymId && targetTable.fields[existingSymId]) {
        targetTable.fields[existingSymId].config = {
          ...targetTable.fields[existingSymId].config,
          linkedTableId: tableId,
          symmetricFieldId: fieldId,
        };
      } else {
        const symId = existingSymId || `fld_sym_${generateRandomId(5)}`;
        const symName = params.symmetricFieldName?.trim() || `关联${table.name}`;
        targetTable.fields[symId] = {
          id: symId,
          name: symName,
          type: 'link',
          width: 180,
          config: {
            linkedTableId: tableId,
            symmetricFieldId: fieldId,
            allowMultiple: true,
          },
        };
        targetTable.fieldOrder.push(symId);
        newField.config.symmetricFieldId = symId;
      }
    }

    table.fields[fieldId] = newField;
    if (typeof params.index === 'number' && params.index >= 0 && params.index <= table.fieldOrder.length) {
      table.fieldOrder.splice(params.index, 0, fieldId);
    } else {
      table.fieldOrder.push(fieldId);
    }

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onCreated) params.onCreated(fieldId);
    return ok;
  },
};

export interface IUpdateBaseFieldCommandParams {
  unitId?: string;
  tableId?: string;
  fieldId: string;
  patch: Partial<Omit<IBaseField, 'id'>>;
}

export const UpdateBaseFieldCommand: ICommand<IUpdateBaseFieldCommandParams> = {
  id: 'bases.command.update-field',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.fieldId || !params.patch) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl?.fields[params.fieldId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const targetField = after.tables[tableId].fields[params.fieldId];

    if (params.patch.name !== undefined && params.patch.name.trim()) {
      targetField.name = params.patch.name.trim();
    }
    if (params.patch.type !== undefined) {
      targetField.type = params.patch.type;
      if (!params.patch.config && !targetField.config) {
        targetField.config = buildDefaultFieldConfig(params.patch.type, undefined, snap, tableId);
      }
    }
    if (params.patch.width !== undefined) targetField.width = params.patch.width;
    if (params.patch.hidden !== undefined) targetField.hidden = params.patch.hidden;
    if (params.patch.required !== undefined) targetField.required = params.patch.required;
    if (params.patch.description !== undefined) targetField.description = params.patch.description;
    if (params.patch.config !== undefined) {
      targetField.config = {
        ...(targetField.config ?? {}),
        ...Tools.deepClone(params.patch.config),
      };
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IDeleteBaseFieldCommandParams {
  unitId?: string;
  tableId?: string;
  fieldId: string;
}

export const DeleteBaseFieldCommand: ICommand<IDeleteBaseFieldCommandParams> = {
  id: 'bases.command.delete-field',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.fieldId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    const targetField = curTbl?.fields[params.fieldId];
    if (!curTbl || !targetField || targetField.isPrimary || curTbl.fieldOrder.length <= 1) {
      return false;
    }

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const tbl = after.tables[tableId];

    // Unbind symmetric link reference on target table if present
    if (
      targetField.type === 'link' &&
      targetField.config?.linkedTableId &&
      targetField.config?.symmetricFieldId
    ) {
      const linkedTbl = after.tables[targetField.config.linkedTableId];
      const symField = linkedTbl?.fields[targetField.config.symmetricFieldId];
      if (symField?.config) {
        delete symField.config.symmetricFieldId;
      }
    }

    delete tbl.fields[params.fieldId];
    tbl.fieldOrder = tbl.fieldOrder.filter((fid) => fid !== params.fieldId);
    for (const rec of Object.values(tbl.records)) {
      delete rec.cells[params.fieldId];
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IReorderBaseFieldsCommandParams {
  unitId?: string;
  tableId?: string;
  fieldOrder: string[];
}

export const ReorderBaseFieldsCommand: ICommand<IReorderBaseFieldsCommandParams> = {
  id: 'bases.command.reorder-fields',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.fieldOrder?.length) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const valid = params.fieldOrder.filter((fid) => Boolean(after.tables[tableId].fields[fid]));
    for (const fid of after.tables[tableId].fieldOrder) {
      if (!valid.includes(fid)) valid.push(fid);
    }
    after.tables[tableId].fieldOrder = valid;
    return commitTablesTransition(ctx, before, after);
  },
};

// ============================================================================
// 3. Record & Form Commands (with Bidirectional Link Sync & Timestamps)
// ============================================================================

export interface IAddBaseRecordCommandParams {
  unitId?: string;
  tableId?: string;
  recordId?: string;
  cells?: Record<string, BaseCellValue>;
  createdBy?: string;
  index?: number;
  onCreated?: (recordId: string) => void;
}

export const AddBaseRecordCommand: ICommand<IAddBaseRecordCommandParams> = {
  id: 'bases.command.add-record',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveUnitContext(accessor, params?.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params?.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];

    const recordId = params?.recordId || `rec_${generateRandomId(6)}`;
    if (table.records[recordId]) return false;

    const now = nowTimestamp();
    const autoNumber = table.nextAutoNumber ?? table.recordOrder.length + 1;
    table.nextAutoNumber = autoNumber + 1;

    const cleanCells: Record<string, BaseCellValue> = {};
    for (const [fid, val] of Object.entries(params?.cells ?? {})) {
      const f = table.fields[fid];
      if (f && isComputedBaseField(f.type)) continue;
      if (f?.type === 'link') {
        const ids = normalizeLinkIds(val);
        cleanCells[fid] = f.config?.allowMultiple === false ? ids.slice(0, 1) : ids;
      } else {
        cleanCells[fid] = Tools.deepClone(val);
      }
    }

    const newRecord: IBaseRecord = {
      id: recordId,
      autoNumber,
      createdTime: now,
      lastModifiedTime: now,
      createdBy: params?.createdBy ?? '当前成员',
      lastModifiedBy: params?.createdBy ?? '当前成员',
      cells: cleanCells,
    };

    table.records[recordId] = newRecord;
    if (
      typeof params?.index === 'number' &&
      params.index >= 0 &&
      params.index <= table.recordOrder.length
    ) {
      table.recordOrder.splice(params.index, 0, recordId);
    } else {
      table.recordOrder.push(recordId);
    }

    // Sync any initial bidirectional links
    for (const field of Object.values(table.fields)) {
      if (field.type === 'link') {
        const nextIds = normalizeLinkIds(newRecord.cells[field.id]);
        if (nextIds.length > 0) {
          syncBidirectionalLinkField(
            after.tables,
            tableId,
            recordId,
            field,
            [],
            nextIds,
            now
          );
        }
      }
    }

    if ((after.automations?.length ?? 0) > 0) {
      applyAutomationsToTransitionState(
        snap,
        after,
        {
          trigger: 'recordCreated',
          tableId,
          recordId,
          changedFieldIds: Object.keys(cleanCells),
        },
        resolveWebhookExecutor(accessor)
      );
    }

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params?.onCreated) params.onCreated(recordId);
    return ok;
  },
};

export interface IUpdateBaseRecordCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  cells: Record<string, BaseCellValue>;
  modifiedBy?: string;
}

export const UpdateBaseRecordCommand: ICommand<IUpdateBaseRecordCommandParams> = {
  id: 'bases.command.update-record',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || !params.cells) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl?.records[params.recordId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const record = table.records[params.recordId];
    const previousCells = Tools.deepClone(record.cells);
    const changedFieldIds: string[] = [];
    const now = nowTimestamp();

    for (const [fid, val] of Object.entries(params.cells)) {
      const field = table.fields[fid];
      if (!field || isComputedBaseField(field.type)) continue;

      if (field.type === 'link') {
        const prevIds = normalizeLinkIds(record.cells[fid]);
        const rawNextIds = normalizeLinkIds(val);
        const nextIds =
          field.config?.allowMultiple === false ? rawNextIds.slice(0, 1) : rawNextIds;
        record.cells[fid] = nextIds;
        changedFieldIds.push(fid);
        syncBidirectionalLinkField(
          after.tables,
          tableId,
          params.recordId,
          field,
          prevIds,
          nextIds,
          now
        );
      } else {
        record.cells[fid] = Tools.deepClone(val);
        changedFieldIds.push(fid);
      }
    }

    record.lastModifiedTime = now;
    if (params.modifiedBy) {
      record.lastModifiedBy = params.modifiedBy;
    }

    if ((after.automations?.length ?? 0) > 0 && changedFieldIds.length > 0) {
      applyAutomationsToTransitionState(
        snap,
        after,
        {
          trigger: 'recordUpdated',
          tableId,
          recordId: params.recordId,
          changedFieldIds,
          previousCells,
        },
        resolveWebhookExecutor(accessor)
      );
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IDeleteBaseRecordsCommandParams {
  unitId?: string;
  tableId?: string;
  recordIds: string[];
}

export const DeleteBaseRecordsCommand: ICommand<IDeleteBaseRecordsCommandParams> = {
  id: 'bases.command.delete-records',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordIds?.length) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl) return false;

    const delSet = new Set(params.recordIds.filter((id) => Boolean(curTbl.records[id])));
    if (delSet.size === 0) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const now = nowTimestamp();

    for (const rid of delSet) {
      delete table.records[rid];
      if (table.recordComments) {
        delete table.recordComments[rid];
      }
    }
    table.recordOrder = table.recordOrder.filter((rid) => !delSet.has(rid));

    // Clean any cross-table or self-table link cells pointing to deleted records
    for (const otherTbl of Object.values(after.tables)) {
      const linkFieldsToDeleted = Object.values(otherTbl.fields).filter(
        (f) => f.type === 'link' && f.config?.linkedTableId === tableId
      );
      if (linkFieldsToDeleted.length === 0) continue;
      for (const rec of Object.values(otherTbl.records)) {
        for (const lf of linkFieldsToDeleted) {
          const curIds = normalizeLinkIds(rec.cells[lf.id]);
          const nextIds = curIds.filter((id) => !delSet.has(id));
          if (nextIds.length !== curIds.length) {
            rec.cells[lf.id] = nextIds;
            rec.lastModifiedTime = now;
          }
        }
      }
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IBatchInsertBaseRecordsCommandParams {
  unitId?: string;
  tableId?: string;
  records: Array<{ id?: string; cells: Record<string, BaseCellValue> }>;
  onCreated?: (recordIds: string[]) => void;
}

export const BatchInsertBaseRecordsCommand: ICommand<IBatchInsertBaseRecordsCommandParams> = {
  id: 'bases.command.batch-insert-records',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.records?.length) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const now = nowTimestamp();
    let nextAuto = table.nextAutoNumber ?? table.recordOrder.length + 1;
    const createdIds: string[] = [];

    for (const item of params.records) {
      const rid = item.id || `rec_${generateRandomId(6)}`;
      if (table.records[rid]) continue;
      const cells: Record<string, BaseCellValue> = {};
      for (const [fid, val] of Object.entries(item.cells ?? {})) {
        const f = table.fields[fid];
        if (f && isComputedBaseField(f.type)) continue;
        cells[fid] = f?.type === 'link' ? normalizeLinkIds(val) : Tools.deepClone(val);
      }
      table.records[rid] = {
        id: rid,
        autoNumber: nextAuto++,
        createdTime: now,
        lastModifiedTime: now,
        createdBy: '批量导入',
        lastModifiedBy: '批量导入',
        cells,
      };
      table.recordOrder.push(rid);
      createdIds.push(rid);

      for (const f of Object.values(table.fields)) {
        if (f.type === 'link') {
          const nextIds = normalizeLinkIds(cells[f.id]);
          if (nextIds.length > 0) {
            syncBidirectionalLinkField(after.tables, tableId, rid, f, [], nextIds, now);
          }
        }
      }
    }

    table.nextAutoNumber = nextAuto;
    if (createdIds.length === 0) return false;
    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onCreated) params.onCreated(createdIds);
    return ok;
  },
};

export interface ISubmitBaseFormResponseCommandParams {
  unitId?: string;
  tableId?: string;
  viewId?: string;
  values: Record<string, BaseCellValue>;
  submittedBy?: string;
  onSubmitted?: (recordId: string) => void;
}

export const SubmitBaseFormResponseCommand: ICommand<ISubmitBaseFormResponseCommandParams> = {
  id: 'bases.command.submit-form-response',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.values) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const table = snap.tables[tableId];
    if (!table) return false;

    const view =
      (params.viewId ? table.views[params.viewId] : undefined) ??
      Object.values(table.views).find((v) => v.type === 'form');

    // Validate visible required & conditionalRequired fields configured in formConfig
    const cleanedValues: Record<string, BaseCellValue> = { ...params.values };
    if (view?.formConfig?.fields?.length) {
      for (const item of view.formConfig.fields) {
        const visible = isFormFieldVisible(item, params.values, table, snap, view.formConfig);
        if (!visible) {
          delete cleanedValues[item.fieldId];
          continue;
        }
        if (!isFormFieldRequired(item, params.values, table, snap, view.formConfig)) continue;
        const field = table.fields[item.fieldId];
        if (!field || isComputedBaseField(field.type)) continue;
        const v = params.values[item.fieldId];
        const empty = field.type === 'checkbox' ? !v : isCellValueEmpty(v);
        if (empty) {
          return false;
        }
      }
    }

    return ctx.commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: ctx.unitId,
      tableId,
      cells: cleanedValues,
      createdBy: params.submittedBy ?? '表单提报人',
      onCreated: params.onSubmitted,
    });
  },
};

// ============================================================================
// 4. View Commands
// ============================================================================

export interface IAddBaseViewCommandParams {
  unitId?: string;
  tableId?: string;
  viewId?: string;
  name?: string;
  type: BaseViewType;
  view?: Partial<IBaseView>;
  makeActive?: boolean;
  onCreated?: (viewId: string) => void;
}

export const AddBaseViewCommand: ICommand<IAddBaseViewCommandParams> = {
  id: 'bases.command.add-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.type) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const viewId = params.viewId || `vw_${generateRandomId(6)}`;
    if (table.views[viewId]) return false;

    const typeLabels: Record<BaseViewType, string> = {
      grid: '表格视图',
      list: '列表视图',
      kanban: '看板视图',
      calendar: '日历视图',
      gallery: '画廊视图',
      gantt: '甘特图',
      timeline: '时间轴',
      form: '表单收集',
      pivot: '透视视图',
    };

    const allFields = table.fieldOrder.map((fid) => table.fields[fid]).filter(Boolean);
    const selectField = allFields.find((f) => f.type === 'singleSelect' || f.type === 'person');
    const dateFields = allFields.filter((f) => f.type === 'date');
    const selfLinkField = allFields.find(
      (f) => f.type === 'link' && f.config?.linkedTableId === tableId
    );

    const newView: IBaseView = {
      ...(params.view ? Tools.deepClone(params.view) : {}),
      id: viewId,
      name: params.name?.trim() || params.view?.name || typeLabels[params.type],
      type: params.type,
      ...(params.type === 'list' && !params.view?.listParentFieldId && selfLinkField
        ? { listParentFieldId: selfLinkField.id }
        : {}),
      ...(params.type === 'kanban' && !params.view?.kanbanGroupFieldId && selectField
        ? { kanbanGroupFieldId: selectField.id }
        : {}),
      ...(params.type === 'calendar' && !params.view?.calendarDateFieldId && dateFields[0]
        ? { calendarDateFieldId: dateFields[0].id }
        : {}),
      ...((params.type === 'gantt' || params.type === 'timeline') && !params.view?.ganttStartDateFieldId
        ? {
            ganttStartDateFieldId: dateFields[0]?.id,
            ganttEndDateFieldId: dateFields[1]?.id ?? dateFields[0]?.id,
            ganttZoom: params.type === 'timeline' ? 'week' : 'day',
          }
        : {}),
      ...(params.type === 'form' && !params.view?.formConfig
        ? {
            formConfig: {
              title: `${table.name} 信息收集表`,
              description: '请填写以下信息并提交记录。',
              submitButtonText: '提交记录',
              fields: allFields
                .filter((f) => !isComputedBaseField(f.type))
                .map((f) => ({
                  fieldId: f.id,
                  visible: true,
                  required: Boolean(f.isPrimary || f.required),
                })),
            },
          }
        : {}),
      ...(params.type === 'pivot' && !params.view?.pivotConfig
        ? {
            pivotConfig: buildDefaultPivotConfig(table),
          }
        : {}),
    };

    table.views[viewId] = newView;
    table.viewOrder.push(viewId);
    if (params.makeActive !== false) {
      table.activeViewId = viewId;
      if (after.activeTableId === tableId) {
        after.activeViewId = viewId;
        after.workspaceMode = 'table';
      }
    }

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onCreated) params.onCreated(viewId);
    return ok;
  },
};

export interface IUpdateBaseViewCommandParams {
  unitId?: string;
  tableId?: string;
  viewId?: string;
  patch: Partial<Omit<IBaseView, 'id'>>;
}

export const UpdateBaseViewCommand: ICommand<IUpdateBaseViewCommandParams> = {
  id: 'bases.command.update-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl) return false;
    const viewId = params.viewId || curTbl.activeViewId || curTbl.viewOrder[0];
    if (!curTbl.views[viewId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.tables[tableId].views[viewId] = {
      ...after.tables[tableId].views[viewId],
      ...Tools.deepClone(params.patch),
      id: viewId,
    };
    return commitTablesTransition(ctx, before, after);
  },
};

export interface IDeleteBaseViewCommandParams {
  unitId?: string;
  tableId?: string;
  viewId: string;
}

export const DeleteBaseViewCommand: ICommand<IDeleteBaseViewCommandParams> = {
  id: 'bases.command.delete-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.viewId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl || !curTbl.views[params.viewId] || curTbl.viewOrder.length <= 1) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    delete table.views[params.viewId];
    table.viewOrder = table.viewOrder.filter((vid) => vid !== params.viewId);
    if (table.activeViewId === params.viewId) {
      table.activeViewId = table.viewOrder[0];
      if (after.activeTableId === tableId) {
        after.activeViewId = table.activeViewId;
      }
    }
    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetActiveBaseViewCommandParams {
  unitId?: string;
  tableId?: string;
  viewId: string;
}

export const SetActiveBaseViewCommand: ICommand<ISetActiveBaseViewCommandParams> = {
  id: 'bases.command.set-active-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.viewId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const tbl = snap.tables[tableId];
    if (!tbl?.views[params.viewId]) return false;

    const prevParams = {
      unitId: ctx.unitId,
      activeTableId: snap.activeTableId,
      activeViewId: snap.activeViewId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const nextParams = {
      unitId: ctx.unitId,
      activeTableId: tableId,
      activeViewId: params.viewId,
      workspaceMode: 'table' as const,
    };

    const ok = ctx.commandService.syncExecuteCommand(
      SetBaseActiveNavigationMutation.id,
      nextParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: prevParams }],
        redoMutations: [{ id: SetBaseActiveNavigationMutation.id, params: nextParams }],
      });
    }
    return Boolean(ok);
  },
};

// ============================================================================
// 5. Dashboard Widget Commands
// ============================================================================

function ensureDashboardsClone(snap: IBaseUnitData): IBaseDashboard[] {
  const cloned = Tools.deepClone(snap.dashboards ?? []);
  if (cloned.length === 0) {
    cloned.push({
      id: `dash_${generateRandomId(5)}`,
      name: '数据全景仪表盘',
      widgets: [],
    });
  }
  return cloned;
}

export interface IAddBaseDashboardWidgetCommandParams {
  unitId?: string;
  dashboardId?: string;
  widget: Omit<IBaseDashboardWidget, 'id'> & { id?: string };
  onCreated?: (widgetId: string) => void;
}

export const AddBaseDashboardWidgetCommand: ICommand<IAddBaseDashboardWidgetCommandParams> = {
  id: 'bases.command.add-dashboard-widget',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.widget) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = ensureDashboardsClone(snap);
    const targetDash =
      (params.dashboardId
        ? afterDashboards.find((d) => d.id === params.dashboardId)
        : undefined) ?? afterDashboards[0];

    const widgetId = params.widget.id || `wdg_${generateRandomId(6)}`;
    targetDash.widgets.push({
      ...Tools.deepClone(params.widget),
      id: widgetId,
    });

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: targetDash.id,
      workspaceMode: 'dashboard' as const,
    };

    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
      if (params.onCreated) params.onCreated(widgetId);
    }
    return Boolean(ok);
  },
};

export interface IUpdateBaseDashboardWidgetCommandParams {
  unitId?: string;
  dashboardId?: string;
  widgetId: string;
  patch: Partial<Omit<IBaseDashboardWidget, 'id'>>;
}

export const UpdateBaseDashboardWidgetCommand: ICommand<IUpdateBaseDashboardWidgetCommandParams> = {
  id: 'bases.command.update-dashboard-widget',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.widgetId || !params.patch) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = Tools.deepClone(snap.dashboards ?? []);

    let updated = false;
    for (const dash of afterDashboards) {
      if (params.dashboardId && dash.id !== params.dashboardId) continue;
      const idx = dash.widgets.findIndex((w) => w.id === params.widgetId);
      if (idx >= 0) {
        dash.widgets[idx] = {
          ...dash.widgets[idx],
          ...Tools.deepClone(params.patch),
          id: params.widgetId,
        };
        updated = true;
        break;
      }
    }
    if (!updated) return false;

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: snap.activeDashboardId,
    };
    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
    }
    return Boolean(ok);
  },
};

export interface IDeleteBaseDashboardWidgetCommandParams {
  unitId?: string;
  dashboardId?: string;
  widgetId: string;
}

export const DeleteBaseDashboardWidgetCommand: ICommand<IDeleteBaseDashboardWidgetCommandParams> = {
  id: 'bases.command.delete-dashboard-widget',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.widgetId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = Tools.deepClone(snap.dashboards ?? []);

    let removed = false;
    for (const dash of afterDashboards) {
      if (params.dashboardId && dash.id !== params.dashboardId) continue;
      const prevLen = dash.widgets.length;
      dash.widgets = dash.widgets.filter((w) => w.id !== params.widgetId);
      if (dash.widgets.length !== prevLen) {
        removed = true;
        break;
      }
    }
    if (!removed) return false;

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: snap.activeDashboardId,
    };
    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
    }
    return Boolean(ok);
  },
};

// ============================================================================
// 6. Snapshot Replacement Command
// ============================================================================

export interface IReplaceBaseSnapshotCommandParams {
  unitId?: string;
  snapshot: IBaseUnitData;
}

export const ReplaceBaseSnapshotCommand: ICommand<IReplaceBaseSnapshotCommandParams> = {
  id: 'bases.command.replace-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.snapshot) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;

    const beforeSnapshot = ctx.unit.save();
    const afterSnapshot = Tools.deepClone(params.snapshot);
    afterSnapshot.id = ctx.unitId;

    const redoParams = { unitId: ctx.unitId, snapshot: afterSnapshot };
    const undoParams = { unitId: ctx.unitId, snapshot: beforeSnapshot };

    const ok = ctx.commandService.syncExecuteCommand(ReplaceBaseSnapshotMutation.id, redoParams);
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ReplaceBaseSnapshotMutation.id, params: undoParams }],
        redoMutations: [{ id: ReplaceBaseSnapshotMutation.id, params: redoParams }],
      });
    }
    return Boolean(ok);
  },
};

// ============================================================================
// 7. Record Detail Layout & Live Multi-Step Automation Commands
// ============================================================================

export interface IUpdateBaseDetailLayoutCommandParams {
  unitId?: string;
  tableId?: string;
  viewId?: string;
  detailLayout: IBaseDetailLayout;
}

export const UpdateBaseDetailLayoutCommand: ICommand<IUpdateBaseDetailLayoutCommandParams> = {
  id: 'bases.command.update-detail-layout',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.detailLayout) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];

    if (params.viewId && table.views[params.viewId]) {
      table.views[params.viewId].detailLayout = Tools.deepClone(params.detailLayout);
    } else {
      table.detailLayout = Tools.deepClone(params.detailLayout);
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISaveBaseAutomationRuleCommandParams {
  unitId?: string;
  rule: Omit<IBaseAutomationRule, 'id'> & { id?: string };
  onSaved?: (ruleId: string) => void;
}

export const SaveBaseAutomationRuleCommand: ICommand<ISaveBaseAutomationRuleCommandParams> = {
  id: 'bases.command.save-automation-rule',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rule?.name?.trim() || !params.rule.tableId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    if (!snap.tables[params.rule.tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const list = after.automations ?? [];
    const ruleId = params.rule.id || `auto_${generateRandomId(6)}`;
    const normalizedRule: IBaseAutomationRule = {
      ...Tools.deepClone(params.rule),
      id: ruleId,
      name: params.rule.name.trim(),
    };

    const existingIdx = list.findIndex((r) => r.id === ruleId);
    if (existingIdx >= 0) {
      list[existingIdx] = normalizedRule;
    } else {
      list.push(normalizedRule);
    }
    after.automations = list;

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onSaved) params.onSaved(ruleId);
    return ok;
  },
};

export interface IDeleteBaseAutomationRuleCommandParams {
  unitId?: string;
  ruleId: string;
}

export const DeleteBaseAutomationRuleCommand: ICommand<IDeleteBaseAutomationRuleCommandParams> = {
  id: 'bases.command.delete-automation-rule',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.ruleId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curList = snap.automations ?? [];
    if (!curList.some((r) => r.id === params.ruleId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.automations = (after.automations ?? []).filter((r) => r.id !== params.ruleId);
    return commitTablesTransition(ctx, before, after);
  },
};

export interface IToggleBaseAutomationRuleCommandParams {
  unitId?: string;
  ruleId: string;
  enabled?: boolean;
}

export const ToggleBaseAutomationRuleCommand: ICommand<IToggleBaseAutomationRuleCommandParams> = {
  id: 'bases.command.toggle-automation-rule',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.ruleId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curList = snap.automations ?? [];
    if (!curList.some((r) => r.id === params.ruleId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.automations = (after.automations ?? []).map((r) =>
      r.id === params.ruleId
        ? { ...r, enabled: params.enabled !== undefined ? params.enabled : !r.enabled }
        : r
    );
    return commitTablesTransition(ctx, before, after);
  },
};

export interface ITriggerBaseAutomationCommandParams {
  unitId?: string;
  ruleId?: string;
  tableId?: string;
  recordId?: string;
  trigger?: BaseAutomationTriggerType | 'manual';
  webhookPayload?: unknown;
  webhookExecutor?: BaseWebhookExecutor;
  onExecuted?: (logs: IBaseAutomationRunLog[]) => void;
}

export const TriggerBaseAutomationCommand: ICommand<ITriggerBaseAutomationCommandParams> = {
  id: 'bases.command.trigger-automation',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveUnitContext(accessor, params?.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const targetRule = params?.ruleId
      ? (snap.automations ?? []).find((r) => r.id === params.ruleId)
      : undefined;
    if (params?.ruleId && !targetRule) return false;

    const tableId = params?.tableId || targetRule?.tableId || snap.activeTableId;
    const table = snap.tables[tableId];
    if (!table) return false;

    const recordId = params?.recordId ?? table.recordOrder[0];

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);

    const logs = applyAutomationsToTransitionState(
      snap,
      after,
      {
        trigger: params?.trigger ?? 'manual',
        ruleId: params?.ruleId,
        tableId,
        recordId,
        webhookPayload: params?.webhookPayload,
      },
      resolveWebhookExecutor(accessor, params?.webhookExecutor)
    );

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params?.onExecuted) params.onExecuted(logs);
    return ok;
  },
};

// ============================================================================
// 8. Record-Anchored Thread Comment Commands
// ============================================================================

function extractMentionsFromText(text: string, explicitMentions?: string[]): string[] {
  const set = new Set<string>((explicitMentions ?? []).map((m) => m.trim()).filter(Boolean));
  const regex = /@([^\s@,;，；!！?？]+)/g;
  let m: RegExpExecArray | null = regex.exec(text);
  while (m) {
    if (m[1]) set.add(m[1].trim());
    m = regex.exec(text);
  }
  return Array.from(set);
}

export interface IAddBaseRecordCommentCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  commentId?: string;
  author?: string;
  authorId?: string;
  text: string;
  mentions?: string[];
  createdAt?: string;
  onCreated?: (comment: IBaseRecordComment) => void;
}

export const AddBaseRecordCommentCommand: ICommand<IAddBaseRecordCommentCommandParams> = {
  id: 'bases.command.add-record-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || !params.text?.trim()) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    if (!curTbl || !curTbl.records[params.recordId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    if (!table.recordComments) {
      table.recordComments = {};
    }
    const list = table.recordComments[params.recordId] ?? [];
    const commentId = params.commentId || `cmt_${generateRandomId(6)}`;
    if (list.some((c) => c.id === commentId)) return false;

    const mentions = extractMentionsFromText(params.text, params.mentions);
    const newComment: IBaseRecordComment = {
      id: commentId,
      recordId: params.recordId,
      tableId,
      author: params.author?.trim() || '当前成员',
      ...(params.authorId ? { authorId: params.authorId } : {}),
      text: params.text.trim(),
      ...(mentions.length > 0 ? { mentions } : {}),
      resolved: false,
      createdAt: params.createdAt || nowTimestamp(),
      replies: [],
    };

    list.push(newComment);
    table.recordComments[params.recordId] = list;

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onCreated) params.onCreated(Tools.deepClone(newComment));
    return ok;
  },
};

export interface IReplyBaseRecordCommentCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  commentId: string;
  replyId?: string;
  author?: string;
  authorId?: string;
  text: string;
  createdAt?: string;
  onReplied?: (reply: IBaseRecordCommentReply) => void;
}

export const ReplyBaseRecordCommentCommand: ICommand<IReplyBaseRecordCommentCommandParams> = {
  id: 'bases.command.reply-record-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || !params.commentId || !params.text?.trim()) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    const existingList = curTbl?.recordComments?.[params.recordId];
    if (!existingList?.some((c) => c.id === params.commentId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const targetComment = after.tables[tableId].recordComments?.[params.recordId]?.find(
      (c) => c.id === params.commentId
    );
    if (!targetComment) return false;

    const reply: IBaseRecordCommentReply = {
      id: params.replyId || `rpl_${generateRandomId(6)}`,
      author: params.author?.trim() || '当前成员',
      ...(params.authorId ? { authorId: params.authorId } : {}),
      text: params.text.trim(),
      createdAt: params.createdAt || nowTimestamp(),
    };
    targetComment.replies.push(reply);

    const ok = commitTablesTransition(ctx, before, after);
    if (ok && params.onReplied) params.onReplied(Tools.deepClone(reply));
    return ok;
  },
};

export interface IResolveBaseRecordCommentCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  commentId: string;
  resolved?: boolean;
}

export const ResolveBaseRecordCommentCommand: ICommand<IResolveBaseRecordCommentCommandParams> = {
  id: 'bases.command.resolve-record-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || !params.commentId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    const existingList = curTbl?.recordComments?.[params.recordId];
    if (!existingList?.some((c) => c.id === params.commentId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const targetComment = after.tables[tableId].recordComments?.[params.recordId]?.find(
      (c) => c.id === params.commentId
    );
    if (!targetComment) return false;

    targetComment.resolved =
      params.resolved !== undefined ? params.resolved : !targetComment.resolved;

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IDeleteBaseRecordCommentCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  commentId: string;
  replyId?: string;
}

export const DeleteBaseRecordCommentCommand: ICommand<IDeleteBaseRecordCommentCommandParams> = {
  id: 'bases.command.delete-record-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || !params.commentId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    const curTbl = snap.tables[tableId];
    const existingList = curTbl?.recordComments?.[params.recordId];
    if (!existingList?.some((c) => c.id === params.commentId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[tableId];
    const list = table.recordComments?.[params.recordId];
    if (!list) return false;

    if (params.replyId) {
      const target = list.find((c) => c.id === params.commentId);
      if (!target) return false;
      const prevLen = target.replies.length;
      target.replies = target.replies.filter((r) => r.id !== params.replyId);
      if (target.replies.length === prevLen) return false;
    } else {
      const nextList = list.filter((c) => c.id !== params.commentId);
      if (nextList.length === list.length) return false;
      if (nextList.length === 0) {
        delete table.recordComments![params.recordId];
      } else {
        table.recordComments![params.recordId] = nextList;
      }
    }

    return commitTablesTransition(ctx, before, after);
  },
};

// ============================================================================
// 9. Multi-Dashboard Management & Row/Field ACL Commands
// ============================================================================

export interface ICreateBaseDashboardCommandParams {
  unitId?: string;
  dashboardId?: string;
  name: string;
  widgets?: IBaseDashboardWidget[];
  makeActive?: boolean;
  onCreated?: (dashboardId: string) => void;
}

export const CreateBaseDashboardCommand: ICommand<ICreateBaseDashboardCommandParams> = {
  id: 'bases.command.create-dashboard',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.name?.trim()) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = Tools.deepClone(snap.dashboards ?? []);
    const dashId = params.dashboardId || `dash_${generateRandomId(6)}`;
    if (afterDashboards.some((d) => d.id === dashId)) return false;

    afterDashboards.push({
      id: dashId,
      name: params.name.trim(),
      widgets: params.widgets ? Tools.deepClone(params.widgets) : [],
    });

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: params.makeActive !== false ? dashId : snap.activeDashboardId,
      workspaceMode:
        params.makeActive !== false
          ? ('dashboard' as const)
          : (snap.workspaceMode ?? 'table'),
    };

    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
      if (params.onCreated) params.onCreated(dashId);
    }
    return Boolean(ok);
  },
};

export interface IUpdateBaseDashboardCommandParams {
  unitId?: string;
  dashboardId: string;
  patch: { name?: string; widgets?: IBaseDashboardWidget[] };
}

export const UpdateBaseDashboardCommand: ICommand<IUpdateBaseDashboardCommandParams> = {
  id: 'bases.command.update-dashboard',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.dashboardId || !params.patch) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = Tools.deepClone(snap.dashboards ?? []);
    const target = afterDashboards.find((d) => d.id === params.dashboardId);
    if (!target) return false;

    if (params.patch.name !== undefined && params.patch.name.trim()) {
      target.name = params.patch.name.trim();
    }
    if (params.patch.widgets !== undefined) {
      target.widgets = Tools.deepClone(params.patch.widgets);
    }

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: snap.activeDashboardId,
    };

    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
    }
    return Boolean(ok);
  },
};

export interface IDeleteBaseDashboardCommandParams {
  unitId?: string;
  dashboardId: string;
}

export const DeleteBaseDashboardCommand: ICommand<IDeleteBaseDashboardCommandParams> = {
  id: 'bases.command.delete-dashboard',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.dashboardId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const beforeDashboards = Tools.deepClone(snap.dashboards ?? []);
    const afterDashboards = Tools.deepClone(snap.dashboards ?? []).filter(
      (d) => d.id !== params.dashboardId
    );
    if (afterDashboards.length === beforeDashboards.length) return false;

    const nextActiveDashId =
      snap.activeDashboardId === params.dashboardId
        ? afterDashboards[0]?.id
        : snap.activeDashboardId;

    const beforeParams = {
      unitId: ctx.unitId,
      dashboards: beforeDashboards,
      activeDashboardId: snap.activeDashboardId,
      workspaceMode: snap.workspaceMode ?? 'table',
    };
    const afterParams = {
      unitId: ctx.unitId,
      dashboards: afterDashboards,
      activeDashboardId: nextActiveDashId,
      workspaceMode:
        afterDashboards.length === 0
          ? ('table' as const)
          : (snap.workspaceMode ?? 'table'),
    };

    const ok = ctx.commandService.syncExecuteCommand(
      ApplyBaseDashboardsStateMutation.id,
      afterParams
    );
    if (ok) {
      ctx.undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: beforeParams }],
        redoMutations: [{ id: ApplyBaseDashboardsStateMutation.id, params: afterParams }],
      });
    }
    return Boolean(ok);
  },
};

export interface ISetBaseAccessRulesCommandParams {
  unitId?: string;
  rules: IBaseRowAccessRule[];
}

export const SetBaseAccessRulesCommand: ICommand<ISetBaseAccessRulesCommandParams> = {
  id: 'bases.command.set-access-rules',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rules) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.accessRules = Tools.deepClone(params.rules);
    return commitTablesTransition(ctx, before, after);
  },
};
