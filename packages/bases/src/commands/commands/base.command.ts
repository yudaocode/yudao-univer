import {
  allocateBaseFormulaTableName,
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
import {
  getLinkTargetTableId,
  isAllowMultipleLink,
  isCellValueEmpty,
  isRelationalLinkField,
  normalizeLinkIds,
} from '../../engine/base-formula-engine';
import {
  buildDefaultPivotConfig,
  isFormFieldRequired,
  isFormFieldVisible,
} from '../../engine/base-query-engine';
import type { BaseUnitModel } from '../../models/base-unit-model';
import {
  BASE_HIERARCHY_MAX_LEVELS,
  BASE_SELECT_PALETTE,
  type BaseAutomationTriggerType,
  type BaseCellValue,
  type BaseEventSource,
  type BaseFieldType,
  BaseHierarchyError,
  BaseHierarchyErrorCode,
  BaseRecordLinkRole,
  type BaseViewType,
  type IBaseAutomationRule,
  type IBaseAutomationRunLog,
  type IBaseDashboard,
  type IBaseDashboardWidget,
  type IBaseDetailLayout,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseFormulaExternalReference,
  type IBaseGanttViewConfig,
  type IBaseHierarchyChange,
  type IBasePermissionsState,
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
    name: snap.name,
    tableOrder: [...snap.tableOrder],
    tables: Tools.deepClone(snap.tables),
    activeTableId: snap.activeTableId,
    activeViewId: snap.activeViewId,
    workspaceMode: snap.workspaceMode ?? 'table',
    automations: Tools.deepClone(snap.automations ?? []),
    automationLogs: Tools.deepClone(snap.automationLogs ?? []),
    queuedWebhooks: Tools.deepClone(snap.queuedWebhooks ?? []),
    accessRules: Tools.deepClone(snap.accessRules ?? []),
    externalReferences: Tools.deepClone(snap.externalReferences ?? {}),
    permissionsState: Tools.deepClone(snap.permissionsState ?? {}),
  };
}

export function resolveTableHierarchyFieldId(table: IBaseTable): string {
  if (table.hierarchyFieldId && table.fields[table.hierarchyFieldId]) {
    return table.hierarchyFieldId;
  }
  const roleField = Object.values(table.fields).find(
    (f) =>
      isRelationalLinkField(f) &&
      getLinkTargetTableId(f) === table.id &&
      f.config?.role === BaseRecordLinkRole.Parent
  );
  if (roleField) {
    return roleField.id;
  }
  const baseVirtualId = `__hierarchy_parent_${table.id}`;
  if (!table.fields[baseVirtualId]) {
    return baseVirtualId;
  }
  let idx = 2;
  while (table.fields[`${baseVirtualId}_${idx}`]) {
    idx += 1;
  }
  return `${baseVirtualId}_${idx}`;
}

export function checkHierarchyFieldEligibility(
  table: IBaseTable,
  fieldId: string,
  allowVirtualMaterialization: boolean = false
): { valid: true } | { valid: false; message: string } {
  const field = table.fields[fieldId];
  if (!field) {
    if (allowVirtualMaterialization && fieldId === resolveTableHierarchyFieldId(table)) {
      return { valid: true };
    }
    return { valid: false, message: `Field "${fieldId}" does not exist on table "${table.id}".` };
  }
  if (!isRelationalLinkField(field)) {
    return {
      valid: false,
      message: `Field "${fieldId}" is not a RecordLink field.`,
    };
  }
  if (getLinkTargetTableId(field) !== table.id) {
    return {
      valid: false,
      message: `Field "${fieldId}" does not reference its own table.`,
    };
  }
  const isSingle = field.config?.multiple === false || field.config?.allowMultiple === false;
  if (!isSingle) {
    return {
      valid: false,
      message: `Field "${fieldId}" must be configured with multiple: false.`,
    };
  }
  return { valid: true };
}

export function materializeHierarchyFieldInPlace(table: IBaseTable, fieldId: string): IBaseField {
  const existing = table.fields[fieldId];
  if (existing) {
    existing.config = {
      ...(existing.config ?? {}),
      targetTableId: table.id,
      linkedTableId: table.id,
      role: BaseRecordLinkRole.Parent,
      multiple: false,
      allowMultiple: false,
    };
    table.hierarchyFieldId = fieldId;
    return existing;
  }
  const created: IBaseField = {
    id: fieldId,
    name: 'Parent',
    type: 'recordLink',
    width: 150,
    hidden: true,
    system: true,
    config: {
      targetTableId: table.id,
      linkedTableId: table.id,
      role: BaseRecordLinkRole.Parent,
      multiple: false,
      allowMultiple: false,
    },
  };
  table.fields[fieldId] = created;
  if (!table.fieldOrder.includes(fieldId)) {
    table.fieldOrder.push(fieldId);
  }
  table.hierarchyFieldId = fieldId;
  return created;
}

export function getRecordParentIdFromCells(
  record: IBaseRecord | undefined,
  fieldId: string
): string | null {
  if (!record) return null;
  const ids = normalizeLinkIds(record.cells[fieldId]);
  return ids[0] ?? null;
}

export function validateHierarchyGraphWithOverride(
  table: IBaseTable,
  fieldId: string,
  childRecordId?: string,
  nextParentRecordId?: string | null
): void {
  if (childRecordId && nextParentRecordId !== undefined) {
    if (nextParentRecordId === childRecordId) {
      throw new BaseHierarchyError(
        BaseHierarchyErrorCode.SelfParent,
        `Record "${childRecordId}" cannot set itself as parent.`
      );
    }
    if (nextParentRecordId !== null && !table.records[nextParentRecordId]) {
      throw new BaseHierarchyError(
        BaseHierarchyErrorCode.MissingRecord,
        `Parent record "${nextParentRecordId}" does not exist.`
      );
    }
  }

  const getParentOf = (recId: string): string | null => {
    if (childRecordId && recId === childRecordId && nextParentRecordId !== undefined) {
      return nextParentRecordId;
    }
    return getRecordParentIdFromCells(table.records[recId], fieldId);
  };

  for (const recId of Object.keys(table.records)) {
    const firstParent = getParentOf(recId);
    if (firstParent === recId) {
      throw new BaseHierarchyError(
        BaseHierarchyErrorCode.SelfParent,
        `Record "${recId}" cannot be its own parent.`
      );
    }
    const visited = new Set<string>([recId]);
    let cur: string | null = firstParent;
    let levelCount = 1;
    while (cur !== null) {
      if (!table.records[cur]) {
        if (recId === childRecordId) {
          throw new BaseHierarchyError(
            BaseHierarchyErrorCode.MissingRecord,
            `Parent record "${cur}" does not exist.`
          );
        }
        break;
      }
      if (visited.has(cur)) {
        throw new BaseHierarchyError(
          BaseHierarchyErrorCode.Cycle,
          `Circular hierarchy detected involving record "${recId}".`
        );
      }
      visited.add(cur);
      levelCount += 1;
      if (levelCount > BASE_HIERARCHY_MAX_LEVELS) {
        throw new BaseHierarchyError(
          BaseHierarchyErrorCode.MaxDepth,
          `Hierarchy depth exceeds maximum of ${BASE_HIERARCHY_MAX_LEVELS} levels.`
        );
      }
      cur = getParentOf(cur);
    }
  }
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
  const targetTableId = getLinkTargetTableId(linkField);
  const symFieldId = linkField.config?.symmetricFieldId;
  if (!targetTableId || !symFieldId) return;

  const targetTable = tables[targetTableId];
  const sourceTable = tables[sourceTableId];
  if (!targetTable || !sourceTable) return;
  const symField = targetTable.fields[symFieldId];
  if (!symField || !isRelationalLinkField(symField)) return;

  const nextSet = new Set(nextLinkedIds);
  const nowMs = Date.now();

  // 1. Remove back-reference from unlinked target records
  for (const oldTargetId of prevLinkedIds) {
    if (nextSet.has(oldTargetId)) continue;
    const targetRec = targetTable.records[oldTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    const filtered = curBackIds.filter((id) => id !== sourceRecordId);
    if (filtered.length !== curBackIds.length) {
      targetRec.cells[symFieldId] = filtered;
      targetRec.values = targetRec.cells;
      targetRec.lastModifiedTime = timestamp;
      targetRec.updatedAt = nowMs;
    }
  }

  // 2. Add back-reference onto newly linked target records
  for (const newTargetId of nextLinkedIds) {
    const targetRec = targetTable.records[newTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    if (!isAllowMultipleLink(symField)) {
      for (const otherSourceId of curBackIds) {
        if (otherSourceId === sourceRecordId) continue;
        const otherSourceRec = sourceTable.records[otherSourceId];
        if (otherSourceRec) {
          otherSourceRec.cells[linkField.id] = normalizeLinkIds(
            otherSourceRec.cells[linkField.id]
          ).filter((id) => id !== newTargetId);
          otherSourceRec.values = otherSourceRec.cells;
          otherSourceRec.lastModifiedTime = timestamp;
          otherSourceRec.updatedAt = nowMs;
        }
      }
      targetRec.cells[symFieldId] = [sourceRecordId];
      targetRec.values = targetRec.cells;
      targetRec.lastModifiedTime = timestamp;
      targetRec.updatedAt = nowMs;
    } else if (!curBackIds.includes(sourceRecordId)) {
      targetRec.cells[symFieldId] = [...curBackIds, sourceRecordId];
      targetRec.values = targetRec.cells;
      targetRec.lastModifiedTime = timestamp;
      targetRec.updatedAt = nowMs;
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
    case 'progress':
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
    case 'recordLink': {
      const fallbackTarget =
        unitSnap?.tableOrder.find((tid) => tid !== currentTableId) ?? currentTableId;
      return { targetTableId: fallbackTarget, linkedTableId: fallbackTarget, allowMultiple: true, multiple: true };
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
  formulaName?: string;
  description?: string;
  icon?: string;
  index?: number;
  primaryFieldName?: string;
  emptyRecords?: boolean;
  defaultViewName?: string;
  fields?: IBaseField[];
  tableSnapshot?: Partial<IBaseTable>;
  makeActive?: boolean;
  source?: BaseEventSource;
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

    const tableId = params?.tableId || params?.tableSnapshot?.id || `tbl_${generateRandomId(6)}`;
    if (after.tables[tableId]) return false;

    const snapshotFieldsMap = params?.tableSnapshot?.fields;
    const snapshotFieldList = snapshotFieldsMap
      ? (params?.tableSnapshot?.fieldOrder?.length
          ? params.tableSnapshot.fieldOrder.map((fid) => snapshotFieldsMap[fid]).filter(Boolean)
          : Object.values(snapshotFieldsMap))
      : undefined;

    const defaultFields: IBaseField[] =
      params?.fields && params.fields.length > 0
        ? Tools.deepClone(params.fields)
        : snapshotFieldList && snapshotFieldList.length > 0
          ? Tools.deepClone(snapshotFieldList)
          : params?.emptyRecords
            ? [
                {
                  id: params?.tableSnapshot?.primaryFieldId || `fld_${generateRandomId(5)}`,
                  name: params?.primaryFieldName?.trim() || 'Name',
                  type: 'text',
                  isPrimary: true,
                  width: 220,
                },
              ]
            : [
                {
                  id: `fld_${generateRandomId(5)}`,
                  name: params?.primaryFieldName?.trim() || '标题名称',
                  type: 'text',
                  isPrimary: true,
                  width: 220,
                },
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
    const primaryFieldId =
      params?.tableSnapshot?.primaryFieldId && fieldsMap[params.tableSnapshot.primaryFieldId]
        ? params.tableSnapshot.primaryFieldId
        : defaultFields.find((f) => f.isPrimary)?.id ?? defaultFields[0].id;
    fieldsMap[primaryFieldId].isPrimary = true;
    if (params?.primaryFieldName?.trim()) {
      fieldsMap[primaryFieldId].name = params.primaryFieldName.trim();
    }

    const displayName = params?.name?.trim() || params?.tableSnapshot?.name?.trim() || `数据表 ${after.tableOrder.length + 1}`;
    const usedFormulaNames = new Set<string>(
      Object.values(after.tables)
        .map((t) => t.formulaName)
        .filter((n): n is string => Boolean(n))
    );
    const formulaName = allocateBaseFormulaTableName(
      params?.formulaName || params?.tableSnapshot?.formulaName || displayName,
      usedFormulaNames
    );

    const gridViewId = `vw_${generateRandomId(6)}`;
    const now = nowTimestamp();
    const nowMs = Date.now();

    let records: Record<string, IBaseRecord> = {};
    let recordOrder: string[] = [];
    let nextAutoNumber = 1;

    if (params?.tableSnapshot?.records) {
      records = Tools.deepClone(params.tableSnapshot.records);
      for (const rec of Object.values(records)) {
        rec.cells = rec.cells ?? rec.values ?? {};
        rec.values = rec.cells;
        rec.createdTime = rec.createdTime ?? now;
        rec.lastModifiedTime = rec.lastModifiedTime ?? now;
      }
      recordOrder = params.tableSnapshot.recordOrder
        ? params.tableSnapshot.recordOrder.filter((rid) => Boolean(records[rid]))
        : Object.keys(records);
      nextAutoNumber = params.tableSnapshot.nextAutoNumber ?? recordOrder.length + 1;
    } else if (!params?.emptyRecords) {
      const initRecId = `rec_${generateRandomId(6)}`;
      const cells = { [primaryFieldId]: '新建示例记录' };
      records = {
        [initRecId]: {
          id: initRecId,
          autoNumber: 1,
          createdTime: now,
          lastModifiedTime: now,
          createdAt: nowMs,
          updatedAt: nowMs,
          cells,
          values: cells,
        },
      };
      recordOrder = [initRecId];
      nextAutoNumber = 2;
    }

    let views: Record<string, IBaseView> = {
      [gridViewId]: {
        id: gridViewId,
        name: params?.defaultViewName ?? '表格视图',
        type: 'grid',
      },
    };
    let viewOrder = [gridViewId];
    let activeViewId = gridViewId;

    if (params?.tableSnapshot?.views && Object.keys(params.tableSnapshot.views).length > 0) {
      views = Tools.deepClone(params.tableSnapshot.views);
      viewOrder = params.tableSnapshot.viewOrder?.length
        ? params.tableSnapshot.viewOrder.filter((vid) => Boolean(views[vid]))
        : Object.keys(views);
      activeViewId =
        params.tableSnapshot.activeViewId && views[params.tableSnapshot.activeViewId]
          ? params.tableSnapshot.activeViewId
          : viewOrder[0];
    }

    const newTable: IBaseTable = {
      ...(params?.tableSnapshot ? Tools.deepClone(params.tableSnapshot) : {}),
      id: tableId,
      name: displayName,
      formulaName,
      description: params?.description ?? params?.tableSnapshot?.description,
      icon: params?.icon ?? params?.tableSnapshot?.icon,
      primaryFieldId,
      fieldOrder: defaultFields.map((f) => f.id),
      fields: fieldsMap,
      recordOrder,
      records,
      viewOrder,
      views,
      activeViewId,
      nextAutoNumber,
    };

    after.tables[tableId] = newTable;
    if (
      typeof params?.index === 'number' &&
      params.index >= 0 &&
      params.index <= after.tableOrder.length
    ) {
      after.tableOrder.splice(params.index, 0, tableId);
    } else {
      after.tableOrder.push(tableId);
    }
    if (params?.makeActive !== false) {
      after.activeTableId = tableId;
      after.activeViewId = activeViewId;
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
  allowEmptyTables?: boolean;
}

export const DeleteBaseTableCommand: ICommand<IDeleteBaseTableCommandParams> = {
  id: 'bases.command.delete-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    if (!snap.tables[params.tableId]) return false;
    if (!params.allowEmptyTables && snap.tableOrder.length <= 1) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    delete after.tables[params.tableId];
    after.tableOrder = after.tableOrder.filter((id) => id !== params.tableId);

    if (after.activeTableId === params.tableId) {
      after.activeTableId = after.tableOrder[0] ?? '';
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
  readonly?: boolean;
  system?: boolean;
  hidden?: boolean;
  defaultValue?: BaseCellValue;
  description?: string;
  config?: IBaseFieldConfig;
  externalReferences?: IBaseFormulaExternalReference[];
  createSymmetric?: boolean;
  symmetricFieldName?: string;
  index?: number;
  source?: BaseEventSource;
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
    if (params.externalReferences) {
      const cfg = resolvedConfig ?? {};
      cfg.externalReferences = Tools.deepClone(params.externalReferences);
      if (!after.externalReferences) after.externalReferences = {};
      after.externalReferences[fieldId] = Tools.deepClone(params.externalReferences);
    }

    const newField: IBaseField = {
      id: fieldId,
      name: params.name.trim(),
      type: params.type,
      width: params.width ?? 150,
      ...(params.required !== undefined ? { required: params.required } : {}),
      ...(params.readonly !== undefined ? { readonly: params.readonly } : {}),
      ...(params.system !== undefined ? { system: params.system } : {}),
      ...(params.hidden !== undefined ? { hidden: params.hidden } : {}),
      ...(params.defaultValue !== undefined ? { defaultValue: Tools.deepClone(params.defaultValue) } : {}),
      ...(params.description !== undefined ? { description: params.description } : {}),
      ...(resolvedConfig ? { config: resolvedConfig } : {}),
    };

    if (params.externalReferences && newField.config) {
      newField.config.externalReferences = Tools.deepClone(params.externalReferences);
    }

    const targetTableId = getLinkTargetTableId(newField);
    const shouldCreateSymmetric =
      params.type === 'link'
        ? params.createSymmetric !== false && (targetTableId !== tableId || params.createSymmetric === true)
        : params.type === 'recordLink' &&
          (params.createSymmetric === true ||
            newField.config?.allowSymmetric === true ||
            Boolean(newField.config?.symmetricFieldId));

    // Auto-create bidirectional symmetric link field on target table when linking across tables
    if (
      isRelationalLinkField(newField) &&
      targetTableId &&
      after.tables[targetTableId] &&
      shouldCreateSymmetric
    ) {
      const targetTable = after.tables[targetTableId];
      const existingSymId = newField.config?.symmetricFieldId;
      if (existingSymId && targetTable.fields[existingSymId]) {
        targetTable.fields[existingSymId].config = {
          ...targetTable.fields[existingSymId].config,
          targetTableId: tableId,
          linkedTableId: tableId,
          symmetricFieldId: fieldId,
        };
      } else {
        const symId = existingSymId || `fld_sym_${generateRandomId(5)}`;
        const symName = params.symmetricFieldName?.trim() || `关联${table.name}`;
        targetTable.fields[symId] = {
          id: symId,
          name: symName,
          type: params.type,
          width: 180,
          config: {
            targetTableId: tableId,
            linkedTableId: tableId,
            symmetricFieldId: fieldId,
            allowMultiple: true,
            multiple: true,
          },
        };
        targetTable.fieldOrder.push(symId);
        if (!newField.config) newField.config = {};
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
  externalReferences?: IBaseFormulaExternalReference[];
  replaceConfig?: boolean;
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
    if (params.patch.readonly !== undefined) targetField.readonly = params.patch.readonly;
    if (params.patch.system !== undefined) targetField.system = params.patch.system;
    if ('defaultValue' in params.patch) {
      targetField.defaultValue = Tools.deepClone(params.patch.defaultValue);
    }
    if (params.patch.description !== undefined) targetField.description = params.patch.description;
    if (params.patch.config !== undefined) {
      targetField.config = params.replaceConfig
        ? Tools.deepClone(params.patch.config)
        : {
            ...(targetField.config ?? {}),
            ...Tools.deepClone(params.patch.config),
          };
    }
    if (params.externalReferences !== undefined) {
      if (!targetField.config) targetField.config = {};
      targetField.config.externalReferences = Tools.deepClone(params.externalReferences);
      if (!after.externalReferences) after.externalReferences = {};
      after.externalReferences[params.fieldId] = Tools.deepClone(params.externalReferences);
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
    if (
      !curTbl ||
      !targetField ||
      targetField.isPrimary ||
      curTbl.primaryFieldId === params.fieldId ||
      curTbl.fieldOrder.length <= 1
    ) {
      return false;
    }

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const tbl = after.tables[tableId];

    // Unbind symmetric link reference on target table if present
    const linkedTableId = getLinkTargetTableId(targetField);
    if (
      isRelationalLinkField(targetField) &&
      linkedTableId &&
      targetField.config?.symmetricFieldId
    ) {
      const linkedTbl = after.tables[linkedTableId];
      const symField = linkedTbl?.fields[targetField.config.symmetricFieldId];
      if (symField?.config) {
        delete symField.config.symmetricFieldId;
      }
    }

    if (tbl.hierarchyFieldId === params.fieldId) {
      tbl.hierarchyFieldId = undefined;
    }

    delete tbl.fields[params.fieldId];
    tbl.fieldOrder = tbl.fieldOrder.filter((fid) => fid !== params.fieldId);
    for (const rec of Object.values(tbl.records)) {
      delete rec.cells[params.fieldId];
      rec.values = rec.cells;
    }
    if (after.externalReferences) {
      delete after.externalReferences[params.fieldId];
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
  orderKey?: string;
  createdAt?: number;
  updatedAt?: number;
  createdBy?: string;
  updatedBy?: string;
  index?: number;
  source?: BaseEventSource;
  hierarchyChanges?: IBaseHierarchyChange[];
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
    const nowMs = Date.now();
    const autoNumber = table.nextAutoNumber ?? table.recordOrder.length + 1;
    table.nextAutoNumber = autoNumber + 1;

    const virtualHierarchyId = resolveTableHierarchyFieldId(table);
    const cleanCells: Record<string, BaseCellValue> = {};

    // Populate default values for omitted fields
    for (const field of Object.values(table.fields)) {
      if (field.defaultValue !== undefined && !isComputedBaseField(field.type)) {
        cleanCells[field.id] = Tools.deepClone(field.defaultValue);
      }
    }

    for (const [fid, val] of Object.entries(params?.cells ?? {})) {
      let f = table.fields[fid];
      if (!f && fid === virtualHierarchyId) {
        f = materializeHierarchyFieldInPlace(table, fid);
      }
      if (f && isComputedBaseField(f.type)) continue;
      if (f && isRelationalLinkField(f)) {
        const ids = normalizeLinkIds(val);
        cleanCells[fid] = !isAllowMultipleLink(f) ? ids.slice(0, 1) : ids;
      } else {
        cleanCells[fid] = Tools.deepClone(val);
      }
    }

    const newRecord: IBaseRecord = {
      id: recordId,
      autoNumber,
      ...(params?.orderKey !== undefined ? { orderKey: params.orderKey } : {}),
      createdTime: now,
      lastModifiedTime: now,
      createdAt: params?.createdAt ?? nowMs,
      updatedAt: params?.updatedAt ?? nowMs,
      createdBy: params?.createdBy ?? '当前成员',
      lastModifiedBy: params?.updatedBy ?? params?.createdBy ?? '当前成员',
      updatedBy: params?.updatedBy ?? params?.createdBy ?? '当前成员',
      cells: cleanCells,
      values: cleanCells,
    };

    table.records[recordId] = newRecord;

    const activeHierarchyFieldId = table.hierarchyFieldId;
    if (activeHierarchyFieldId && cleanCells[activeHierarchyFieldId] !== undefined) {
      const parentId = normalizeLinkIds(cleanCells[activeHierarchyFieldId])[0] ?? null;
      validateHierarchyGraphWithOverride(table, activeHierarchyFieldId, recordId, parentId);
    }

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
      if (isRelationalLinkField(field)) {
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
  source?: BaseEventSource;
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
    const nowMs = Date.now();
    const virtualHierarchyId = resolveTableHierarchyFieldId(table);

    for (const [fid, val] of Object.entries(params.cells)) {
      let field = table.fields[fid];
      if (!field && fid === virtualHierarchyId) {
        field = materializeHierarchyFieldInPlace(table, fid);
      }
      if (!field || isComputedBaseField(field.type)) continue;

      if (isRelationalLinkField(field)) {
        const prevIds = normalizeLinkIds(record.cells[fid]);
        const rawNextIds = normalizeLinkIds(val);
        const nextIds = !isAllowMultipleLink(field) ? rawNextIds.slice(0, 1) : rawNextIds;
        if (table.hierarchyFieldId === fid) {
          validateHierarchyGraphWithOverride(table, fid, params.recordId, nextIds[0] ?? null);
        }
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

    record.values = record.cells;
    record.lastModifiedTime = now;
    record.updatedAt = nowMs;
    if (params.modifiedBy) {
      record.lastModifiedBy = params.modifiedBy;
      record.updatedBy = params.modifiedBy;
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
    const nowMs = Date.now();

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
        (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === tableId
      );
      if (linkFieldsToDeleted.length === 0) continue;
      for (const rec of Object.values(otherTbl.records)) {
        for (const lf of linkFieldsToDeleted) {
          const curIds = normalizeLinkIds(rec.cells[lf.id]);
          const nextIds = curIds.filter((id) => !delSet.has(id));
          if (nextIds.length !== curIds.length) {
            rec.cells[lf.id] = nextIds;
            rec.values = rec.cells;
            rec.lastModifiedTime = now;
            rec.updatedAt = nowMs;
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
  records: Array<{
    id?: string;
    cells: Record<string, BaseCellValue>;
    orderKey?: string;
    createdAt?: number;
    updatedAt?: number;
    createdBy?: string;
    updatedBy?: string;
  }>;
  source?: BaseEventSource;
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
    const nowMs = Date.now();
    let nextAuto = table.nextAutoNumber ?? table.recordOrder.length + 1;
    const createdIds: string[] = [];

    for (const item of params.records) {
      const rid = item.id || `rec_${generateRandomId(6)}`;
      if (table.records[rid]) continue;
      const cells: Record<string, BaseCellValue> = {};
      for (const field of Object.values(table.fields)) {
        if (field.defaultValue !== undefined && !isComputedBaseField(field.type)) {
          cells[field.id] = Tools.deepClone(field.defaultValue);
        }
      }
      for (const [fid, val] of Object.entries(item.cells ?? {})) {
        const f = table.fields[fid];
        if (f && isComputedBaseField(f.type)) continue;
        if (f && isRelationalLinkField(f)) {
          const ids = normalizeLinkIds(val);
          cells[fid] = !isAllowMultipleLink(f) ? ids.slice(0, 1) : ids;
        } else {
          cells[fid] = Tools.deepClone(val);
        }
      }
      table.records[rid] = {
        id: rid,
        autoNumber: nextAuto++,
        ...(item.orderKey !== undefined ? { orderKey: item.orderKey } : {}),
        createdTime: now,
        lastModifiedTime: now,
        createdAt: item.createdAt ?? nowMs,
        updatedAt: item.updatedAt ?? nowMs,
        createdBy: item.createdBy ?? '批量导入',
        lastModifiedBy: item.updatedBy ?? item.createdBy ?? '批量导入',
        updatedBy: item.updatedBy ?? item.createdBy ?? '批量导入',
        cells,
        values: cells,
      };
      table.recordOrder.push(rid);
      createdIds.push(rid);

      for (const f of Object.values(table.fields)) {
        if (isRelationalLinkField(f)) {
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
  index?: number;
  view?: Partial<IBaseView>;
  makeActive?: boolean;
  source?: BaseEventSource;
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
    const viewId = params.viewId || params.view?.id || `vw_${generateRandomId(6)}`;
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
      (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === tableId
    );
    const rawViewCfg = (params.view?.config ?? {}) as Record<string, unknown>;

    const newView: IBaseView = {
      ...(params.view ? Tools.deepClone(params.view) : {}),
      id: viewId,
      name: params.name?.trim() || params.view?.name || typeLabels[params.type],
      type: params.type,
      ...(params.type === 'list' && !params.view?.listParentFieldId && selfLinkField
        ? { listParentFieldId: selfLinkField.id }
        : {}),
      ...(params.type === 'kanban' &&
      !params.view?.kanbanGroupFieldId &&
      (typeof rawViewCfg.groupFieldId === 'string' || selectField)
        ? {
            kanbanGroupFieldId:
              (typeof rawViewCfg.groupFieldId === 'string' ? rawViewCfg.groupFieldId : undefined) ??
              selectField?.id,
          }
        : {}),
      ...(params.type === 'calendar' &&
      !params.view?.calendarDateFieldId &&
      (typeof rawViewCfg.startDateFieldId === 'string' || dateFields[0])
        ? {
            calendarDateFieldId:
              (typeof rawViewCfg.startDateFieldId === 'string'
                ? rawViewCfg.startDateFieldId
                : undefined) ?? dateFields[0]?.id,
          }
        : {}),
      ...((params.type === 'gantt' || params.type === 'timeline') &&
      !params.view?.ganttStartDateFieldId
        ? {
            ganttStartDateFieldId:
              (typeof rawViewCfg.startDateFieldId === 'string'
                ? rawViewCfg.startDateFieldId
                : undefined) ?? dateFields[0]?.id,
            ganttEndDateFieldId:
              (typeof rawViewCfg.endDateFieldId === 'string'
                ? rawViewCfg.endDateFieldId
                : undefined) ??
              dateFields[1]?.id ??
              dateFields[0]?.id,
            ...(typeof rawViewCfg.progressFieldId === 'string'
              ? { ganttProgressFieldId: rawViewCfg.progressFieldId }
              : {}),
            ...(typeof rawViewCfg.dependencyFieldId === 'string'
              ? { ganttDependencyFieldId: rawViewCfg.dependencyFieldId }
              : {}),
            ganttZoom:
              rawViewCfg.scale === 'day' ||
              rawViewCfg.scale === 'week' ||
              rawViewCfg.scale === 'month'
                ? rawViewCfg.scale
                : params.type === 'timeline'
                  ? 'week'
                  : 'day',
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
    if (
      typeof params.index === 'number' &&
      params.index >= 0 &&
      params.index <= table.viewOrder.length
    ) {
      table.viewOrder.splice(params.index, 0, viewId);
    } else {
      table.viewOrder.push(viewId);
    }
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
  index?: number;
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

    const dashObj: IBaseDashboard = {
      id: dashId,
      name: params.name.trim(),
      widgets: params.widgets ? Tools.deepClone(params.widgets) : [],
    };
    if (
      typeof params.index === 'number' &&
      params.index >= 0 &&
      params.index <= afterDashboards.length
    ) {
      afterDashboards.splice(params.index, 0, dashObj);
    } else {
      afterDashboards.push(dashObj);
    }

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

// ============================================================================
// 10. Base Name, View Order, Record OrderKey, Hierarchy, Gantt Predecessor & Permission Commands
// ============================================================================

export interface ISetBaseNameCommandParams {
  unitId?: string;
  name: string;
}

export const SetBaseNameCommand: ICommand<ISetBaseNameCommandParams> = {
  id: 'base.command.set-base-name',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || typeof params.name !== 'string' || !params.name.trim()) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.name = params.name.trim();
    return commitTablesTransition(ctx, before, after);
  },
};

export interface IReorderBaseViewsCommandParams {
  unitId?: string;
  tableId?: string;
  viewOrder: string[];
}

export const ReorderBaseViewsCommand: ICommand<IReorderBaseViewsCommandParams> = {
  id: 'bases.command.reorder-views',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.viewOrder?.length) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const valid = params.viewOrder.filter((vid) => Boolean(after.tables[tableId].views[vid]));
    for (const vid of after.tables[tableId].viewOrder) {
      if (!valid.includes(vid)) valid.push(vid);
    }
    after.tables[tableId].viewOrder = valid;
    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetBaseRecordOrderKeyCommandParams {
  unitId?: string;
  tableId?: string;
  recordId: string;
  orderKey: string;
}

export const SetBaseRecordOrderKeyCommand: ICommand<ISetBaseRecordOrderKeyCommandParams> = {
  id: 'bases.command.set-record-order-key',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.recordId || typeof params.orderKey !== 'string') return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const tableId = params.tableId || snap.activeTableId;
    if (!snap.tables[tableId]?.records[params.recordId]) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const rec = after.tables[tableId].records[params.recordId];
    rec.orderKey = params.orderKey;
    rec.updatedAt = Date.now();
    rec.lastModifiedTime = nowTimestamp();
    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetBaseHierarchyFieldCommandParams {
  unitId?: string;
  tableId: string;
  fieldId: string | null;
  source?: BaseEventSource;
}

export const SetBaseHierarchyFieldCommand: ICommand<ISetBaseHierarchyFieldCommandParams> = {
  id: 'bases.command.set-hierarchy-field',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curTbl = snap.tables[params.tableId];
    if (!curTbl) return false;

    if (params.fieldId !== null) {
      const check = checkHierarchyFieldEligibility(curTbl, params.fieldId, false);
      if (!check.valid) {
        throw new BaseHierarchyError(BaseHierarchyErrorCode.InvalidField, check.message);
      }
      validateHierarchyGraphWithOverride(curTbl, params.fieldId);
    }

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[params.tableId];

    // Clear previous parent role
    for (const f of Object.values(table.fields)) {
      if (f.config?.role === BaseRecordLinkRole.Parent) {
        delete f.config.role;
      }
    }

    if (params.fieldId === null) {
      table.hierarchyFieldId = undefined;
    } else {
      const field = table.fields[params.fieldId];
      if (!field.config) field.config = {};
      field.config.role = BaseRecordLinkRole.Parent;
      table.hierarchyFieldId = params.fieldId;
    }

    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetBaseRecordParentCommandParams {
  unitId?: string;
  tableId: string;
  fieldId: string;
  recordId: string;
  parentRecordId: string | null;
  orderKey?: string;
  source?: BaseEventSource;
  changes?: IBaseHierarchyChange[];
}

export const SetBaseRecordParentCommand: ICommand<ISetBaseRecordParentCommandParams> = {
  id: 'bases.command.set-record-parent',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId || !params.fieldId || !params.recordId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curTbl = snap.tables[params.tableId];
    if (!curTbl?.records[params.recordId]) return false;

    const check = checkHierarchyFieldEligibility(curTbl, params.fieldId, true);
    if (!check.valid) {
      throw new BaseHierarchyError(BaseHierarchyErrorCode.InvalidField, check.message);
    }

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[params.tableId];

    if (!table.fields[params.fieldId]) {
      materializeHierarchyFieldInPlace(table, params.fieldId);
    }
    validateHierarchyGraphWithOverride(
      table,
      params.fieldId,
      params.recordId,
      params.parentRecordId
    );

    const record = table.records[params.recordId];
    record.cells[params.fieldId] = params.parentRecordId ? [params.parentRecordId] : [];
    record.values = record.cells;
    if (params.orderKey !== undefined) {
      record.orderKey = params.orderKey;
    }
    record.updatedAt = Date.now();
    record.lastModifiedTime = nowTimestamp();

    return commitTablesTransition(ctx, before, after);
  },
};

export interface IGanttPredecessorCommandParams {
  unitId?: string;
  tableId: string;
  viewId: string;
  predecessorId: string;
  successorId: string;
}

function resolveGanttDependencyField(table: IBaseTable, view: IBaseView | undefined): IBaseField | undefined {
  const ganttCfg = (view?.config ?? {}) as Partial<IBaseGanttViewConfig>;
  const explicitId = ganttCfg.dependencyFieldId ?? view?.ganttDependencyFieldId;
  if (explicitId && table.fields[explicitId]) {
    return table.fields[explicitId];
  }
  return Object.values(table.fields).find(
    (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === table.id
  );
}

export const AddGanttPredecessorCommand: ICommand<
  IGanttPredecessorCommandParams,
  boolean | 'cycle'
> = {
  id: 'bases.command.add-gantt-predecessor',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId || !params.predecessorId || !params.successorId) return false;
    if (params.predecessorId === params.successorId) return 'cycle';

    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curTbl = snap.tables[params.tableId];
    if (!curTbl || !curTbl.records[params.predecessorId] || !curTbl.records[params.successorId]) {
      return false;
    }

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const table = after.tables[params.tableId];
    const view = table.views[params.viewId];

    let depField = resolveGanttDependencyField(table, view);
    if (!depField) {
      const depFieldId = `fld_dep_${generateRandomId(5)}`;
      depField = {
        id: depFieldId,
        name: 'Predecessors',
        type: 'recordLink',
        width: 160,
        config: {
          targetTableId: table.id,
          linkedTableId: table.id,
          multiple: true,
          allowMultiple: true,
        },
      };
      table.fields[depFieldId] = depField;
      table.fieldOrder.push(depFieldId);
      if (view) {
        view.ganttDependencyFieldId = depFieldId;
        view.config = { ...(view.config ?? {}), dependencyFieldId: depFieldId };
      }
    }

    const curPreds = normalizeLinkIds(table.records[params.successorId].cells[depField.id]);
    if (curPreds.includes(params.predecessorId)) {
      return true;
    }

    // Cycle check: walk predecessors starting from predecessorId; if successorId is reachable, adding predecessorId -> successorId creates a cycle!
    const visited = new Set<string>();
    const stack: string[] = [params.predecessorId];
    while (stack.length > 0) {
      const nodeId = stack.pop()!;
      if (nodeId === params.successorId) {
        return 'cycle';
      }
      if (visited.has(nodeId)) continue;
      visited.add(nodeId);
      const rec = table.records[nodeId];
      if (!rec) continue;
      for (const upstreamId of normalizeLinkIds(rec.cells[depField.id])) {
        if (!visited.has(upstreamId)) stack.push(upstreamId);
      }
    }

    const nextPreds = isAllowMultipleLink(depField)
      ? [...curPreds, params.predecessorId]
      : [params.predecessorId];
    const succRec = table.records[params.successorId];
    succRec.cells[depField.id] = nextPreds;
    succRec.values = succRec.cells;
    succRec.updatedAt = Date.now();
    succRec.lastModifiedTime = nowTimestamp();

    return commitTablesTransition(ctx, before, after);
  },
};

export const RemoveGanttPredecessorCommand: ICommand<IGanttPredecessorCommandParams, boolean> = {
  id: 'bases.command.remove-gantt-predecessor',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId || !params.predecessorId || !params.successorId) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const curTbl = snap.tables[params.tableId];
    if (!curTbl || !curTbl.records[params.successorId]) return false;

    const depField = resolveGanttDependencyField(curTbl, curTbl.views[params.viewId]);
    if (!depField) return false;

    const curPreds = normalizeLinkIds(curTbl.records[params.successorId].cells[depField.id]);
    if (!curPreds.includes(params.predecessorId)) return false;

    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    const succRec = after.tables[params.tableId].records[params.successorId];
    succRec.cells[depField.id] = curPreds.filter((id) => id !== params.predecessorId);
    succRec.values = succRec.cells;
    succRec.updatedAt = Date.now();
    succRec.lastModifiedTime = nowTimestamp();

    return commitTablesTransition(ctx, before, after);
  },
};

export interface ISetBasePermissionCommandParams {
  unitId?: string;
  permissionsState: IBasePermissionsState;
}

export const SetBasePermissionCommand: ICommand<ISetBasePermissionCommandParams> = {
  id: 'bases.command.set-permission',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.permissionsState) return false;
    const ctx = resolveUnitContext(accessor, params.unitId);
    if (!ctx) return false;
    const snap = ctx.unit.getSnapshot();
    const before = captureTablesState(ctx.unitId, snap);
    const after = captureTablesState(ctx.unitId, snap);
    after.permissionsState = Tools.deepClone(params.permissionsState);
    return commitTablesTransition(ctx, before, after);
  },
};
