import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  computeBaseHierarchicalList,
  type IBaseHierarchicalListNode,
  type IBasePerson,
  type IBaseViewQueryResult,
  UpdateBaseRecordCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React from 'react';
import {
  BaseCalendarIcon,
  BaseChevronDownIcon,
  BaseChevronRightIcon,
  BaseIndentIcon,
  BaseOutdentIcon,
  BasePlusIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const ListView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, snapshot, commandService, selectionService, selectionState } =
    useActiveBaseWorkspace();

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const { table, view, allFields } = query;

  const listResult = computeBaseHierarchicalList(snapshot, table.id, view.id, {
    overrides: {
      searchQuery: selectionState.searchQuery || view.searchQuery,
    },
  });

  const selfLinkFields = allFields.filter(
    (f) => f.type === 'link' && f.config?.linkedTableId === table.id
  );
  const parentField = listResult.parentField;
  const primaryField = table.fields[table.primaryFieldId] ?? allFields[0];
  const statusField = allFields.find((f) => f.type === 'singleSelect');
  const personField = allFields.find((f) => f.type === 'person');
  const dateField = allFields.find((f) => f.type === 'date');
  const progressField = allFields.find((f) => f.type === 'percent');

  const nodeMap = new Map<string, IBaseHierarchicalListNode>();
  const walkRegister = (nodes: IBaseHierarchicalListNode[]) => {
    for (const n of nodes) {
      nodeMap.set(n.recordId, n);
      if (n.children.length > 0) walkRegister(n.children);
    }
  };
  walkRegister(listResult.roots);

  const ensureParentFieldId = (): string | null => {
    if (parentField) return parentField.id;
    let createdFieldId: string | null = null;
    commandService.syncExecuteCommand(AddBaseFieldCommand.id, {
      unitId,
      tableId: table.id,
      name: '上级记录',
      type: 'link',
      config: { linkedTableId: table.id, allowMultiple: false },
      createSymmetric: false,
      onCreated: (fid: string) => {
        createdFieldId = fid;
      },
    });
    if (createdFieldId) {
      commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
        unitId,
        tableId: table.id,
        viewId: view.id,
        patch: { listParentFieldId: createdFieldId },
      });
    }
    return createdFieldId;
  };

  const toggleNodeCollapsed = (recordId: string) => {
    const cur = view.listCollapsedRecordIds ?? [];
    const next = cur.includes(recordId)
      ? cur.filter((id) => id !== recordId)
      : [...cur, recordId];
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch: { listCollapsedRecordIds: next },
    });
  };

  const setAllCollapsed = (collapseAll: boolean) => {
    const parentRecordIds: string[] = [];
    if (collapseAll) {
      for (const n of nodeMap.values()) {
        if (n.children.length > 0) parentRecordIds.push(n.recordId);
      }
    }
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch: { listCollapsedRecordIds: parentRecordIds },
    });
  };

  const handleAddChildRecord = (parentNode: IBaseHierarchicalListNode) => {
    const pFieldId = ensureParentFieldId();
    if (!pFieldId) return;

    if (parentNode.collapsed) {
      toggleNodeCollapsed(parentNode.recordId);
    }

    commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId,
      tableId: table.id,
      cells: {
        ...(primaryField ? { [primaryField.id]: `${parentNode.title} · 子任务` } : {}),
        [pFieldId]: [parentNode.recordId],
      },
    });
  };

  const handlePromoteNode = (node: IBaseHierarchicalListNode) => {
    if (!parentField || !node.parentId) return;
    const parentNode = nodeMap.get(node.parentId);
    const grandParentId = parentNode?.parentId ?? null;
    commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId,
      tableId: table.id,
      recordId: node.recordId,
      cells: {
        [parentField.id]: grandParentId ? [grandParentId] : [],
      },
    });
  };

  const handleDemoteNode = (node: IBaseHierarchicalListNode) => {
    const pFieldId = ensureParentFieldId();
    if (!pFieldId) return;
    const siblings = node.parentId
      ? nodeMap.get(node.parentId)?.children ?? []
      : listResult.roots;
    const idx = siblings.findIndex((s) => s.recordId === node.recordId);
    if (idx <= 0) return;
    const prevSibling = siblings[idx - 1];

    commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId,
      tableId: table.id,
      recordId: node.recordId,
      cells: {
        [pFieldId]: [prevSibling.recordId],
      },
    });
  };

  return (
    <div className="univer-bases-list-view" data-testid="bases-list-view">
      <div className="univer-bases-subbar">
        <div className="univer-bases-inline-flex">
          <span className="univer-bases-subbar__label">层级树父节点字段:</span>
          {selfLinkFields.length > 0 ? (
            <select
              className="univer-bases-select univer-bases-select--xs"
              data-testid="bases-list-parent-field-select"
              value={parentField?.id ?? ''}
              onChange={(e) => {
                commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                  unitId,
                  tableId: table.id,
                  viewId: view.id,
                  patch: { listParentFieldId: e.target.value || undefined },
                });
              }}
            >
              {selfLinkFields.map((lf) => (
                <option key={lf.id} value={lf.id}>
                  {lf.name}
                </option>
              ))}
            </select>
          ) : (
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              onClick={() => ensureParentFieldId()}
            >
              <BasePlusIcon />
              <span>初始化父子层级字段</span>
            </button>
          )}

          <span className="univer-bases-muted-key">
            共 {listResult.totalNodeCount} 项 · 最大深度 {listResult.maxDepth + 1} 层
          </span>
        </div>

        <div className="univer-bases-inline-flex">
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
            onClick={() => setAllCollapsed(false)}
          >
            全部展开
          </button>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
            onClick={() => setAllCollapsed(true)}
          >
            全部折叠
          </button>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            data-testid="bases-list-add-root-btn"
            onClick={() => {
              commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                unitId,
                tableId: table.id,
                cells: primaryField ? { [primaryField.id]: '新建根层级记录' } : {},
              });
            }}
          >
            <BasePlusIcon />
            <span>新增顶层项</span>
          </button>
        </div>
      </div>

      <div className="univer-bases-list-scroll">
        <div className="univer-bases-list-header">
          <span className="univer-bases-list-col-title">层级结构与记录名称</span>
          <span className="univer-bases-list-col-badges">状态 · 负责人 · 排期与进度</span>
          <span className="univer-bases-list-col-actions">快捷层级操作</span>
        </div>

        {listResult.flattenedVisibleNodes.length === 0 ? (
          <div className="univer-bases-empty-hint">暂无匹配记录</div>
        ) : (
          <div className="univer-bases-list-rows">
            {listResult.flattenedVisibleNodes.map((node) => {
              const siblings = node.parentId
                ? nodeMap.get(node.parentId)?.children ?? []
                : listResult.roots;
              const siblingIdx = siblings.findIndex((s) => s.recordId === node.recordId);
              const canPromote = Boolean(parentField && node.parentId);
              const canDemote = siblingIdx > 0;

              const statusVal = statusField ? node.row.displayValues[statusField.id] : '';
              const statusOpt = statusField?.config?.options?.find(
                (o) => o.name === statusVal || o.id === node.row.values[statusField.id]
              );

              const rawPersons = personField ? node.row.values[personField.id] : undefined;
              const personNames = Array.isArray(rawPersons)
                ? (rawPersons as Array<IBasePerson | string>)
                    .map((p) => (typeof p === 'string' ? p : p.name))
                    .filter(Boolean)
                    .join(', ')
                : personField
                  ? node.row.displayValues[personField.id]
                  : '';

              const dateVal = dateField ? node.row.displayValues[dateField.id] : '';
              const progressVal = progressField ? node.row.displayValues[progressField.id] : '';

              return (
                <div
                  key={node.recordId}
                  className="univer-bases-list-row"
                  data-testid={`bases-list-row-${node.recordId}`}
                  data-depth={node.depth}
                  style={
                    node.row.rowColor ? { backgroundColor: node.row.rowColor } : undefined
                  }
                  onClick={() => selectionService.openRecordDrawer(node.recordId)}
                >
                  <div
                    className="univer-bases-list-row__main"
                    style={{ paddingLeft: `${node.depth * 22 + 12}px` }}
                  >
                    {node.depth > 0 && (
                      <span
                        className="univer-bases-list-indent-guide"
                        aria-hidden="true"
                      />
                    )}

                    {node.children.length > 0 ? (
                      <button
                        type="button"
                        className="univer-bases-icon-btn univer-bases-list-chevron"
                        data-testid={`bases-list-toggle-${node.recordId}`}
                        aria-label={node.collapsed ? '展开子项' : '折叠子项'}
                        onClick={(e) => {
                          e.stopPropagation();
                          toggleNodeCollapsed(node.recordId);
                        }}
                      >
                        {node.collapsed ? <BaseChevronRightIcon /> : <BaseChevronDownIcon />}
                      </button>
                    ) : (
                      <span className="univer-bases-list-leaf-dot" aria-hidden="true" />
                    )}

                    <span className="univer-bases-list-row__title">{node.title}</span>

                    {node.descendantCount > 0 && (
                      <span className="univer-bases-badge-count">
                        {node.descendantCount} 子项
                      </span>
                    )}

                    {node.cycleDetected && (
                      <span className="univer-bases-pill univer-bases-pill--neutral">
                        环路保护
                      </span>
                    )}
                  </div>

                  <div className="univer-bases-list-row__badges">
                    {statusVal && (
                      <span
                        className="univer-bases-pill"
                        style={{
                          backgroundColor: statusOpt ? `${statusOpt.color}18` : '#f1f5f9',
                          color: statusOpt?.color ?? '#334155',
                          borderColor: statusOpt ? `${statusOpt.color}40` : '#e2e8f0',
                        }}
                      >
                        {statusVal}
                      </span>
                    )}

                    {personNames && (
                      <span className="univer-bases-pill univer-bases-pill--neutral">
                        {personNames}
                      </span>
                    )}

                    {dateVal && (
                      <span className="univer-bases-inline-flex univer-bases-muted-key">
                        <BaseCalendarIcon />
                        <span>{dateVal}</span>
                      </span>
                    )}

                    {progressVal && (
                      <span className="univer-bases-pill univer-bases-pill--neutral">
                        {progressVal}
                      </span>
                    )}
                  </div>

                  <div
                    className="univer-bases-list-row__actions"
                    onClick={(e) => e.stopPropagation()}
                  >
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      data-testid={`bases-list-add-child-${node.recordId}`}
                      onClick={() => handleAddChildRecord(node)}
                    >
                      <BasePlusIcon />
                      <span>子记录</span>
                    </button>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      title="提升层级 (升级为上级节点同级)"
                      data-testid={`bases-list-promote-${node.recordId}`}
                      disabled={!canPromote}
                      onClick={() => handlePromoteNode(node)}
                    >
                      <BaseOutdentIcon />
                    </button>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      title="降低层级 (缩进为上一同级节点的子项)"
                      data-testid={`bases-list-demote-${node.recordId}`}
                      disabled={!canDemote}
                      onClick={() => handleDemoteNode(node)}
                    >
                      <BaseIndentIcon />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
};
