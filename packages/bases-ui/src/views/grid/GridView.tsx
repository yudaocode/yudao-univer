import {
  AddBaseRecordCommand,
  type BaseSummaryType,
  DeleteBaseRecordsCommand,
  getLinkTargetTableId,
  type IBaseEvaluatedRow,
  type IBaseField,
  type IBaseGroupNode,
  type IBaseViewQueryResult,
  isAllowMultipleLink,
  UpdateBaseRecordCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseChevronDownIcon,
  BaseChevronRightIcon,
  BaseCommentIcon,
  BaseExpandIcon,
  BaseFieldTypeIcon,
  BasePlusIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';
import { FieldConfigPopover } from './FieldConfigPopover';
import { GridCellEditor } from './GridCellEditor';

const SUMMARY_OPTIONS: Array<{ value: BaseSummaryType; label: string }> = [
  { value: 'none', label: '无汇总' },
  { value: 'count', label: '记录总数' },
  { value: 'filled', label: '已填写数' },
  { value: 'empty', label: '未填写数' },
  { value: 'percentFilled', label: '填写率%' },
  { value: 'sum', label: '求和' },
  { value: 'avg', label: '平均值' },
  { value: 'min', label: '最小值' },
  { value: 'max', label: '最大值' },
];

export const GridView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const {
    unit,
    snapshot,
    commandService,
    selectionService,
    selectionState,
    uiState,
    uiStateService,
  } = useActiveBaseWorkspace();
  const [configuringFieldId, setConfiguringFieldId] = useState<string | null>(null);
  const [creatingFieldOpen, setCreatingFieldOpen] = useState(false);
  const [collapsedGroupKeys, setCollapsedGroupKeys] = useState<Record<string, boolean>>({});

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const { table, view, visibleFields, rows, groups, summaryByField, columnColors } = query;
  const selectedSet = new Set(selectionState.selectedRecordIds);
  const activeConfiguringFieldId = configuringFieldId ?? uiState?.configuringFieldId ?? null;
  const resolveColWidth = (field: IBaseField): number =>
    view.fieldSettings?.[field.id]?.width ?? field.width ?? 150;

  const toggleGroupCollapse = (key: string) => {
    setCollapsedGroupKeys((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const renderDataRow = (row: IBaseEvaluatedRow, displayIndex: number) => {
    const isSelected = selectedSet.has(row.recordId);
    return (
      <tr
        key={row.recordId}
        className={`univer-bases-grid__row ${isSelected ? 'is-selected' : ''}`}
        style={row.rowColor ? { backgroundColor: row.rowColor } : undefined}
        data-testid={`bases-grid-row-${row.recordId}`}
      >
        <td className="univer-bases-grid__index-cell">
          <input
            type="checkbox"
            checked={isSelected}
            onChange={() => selectionService.toggleRecordSelected(row.recordId)}
            aria-label={`选择第 ${displayIndex} 行`}
          />
          <span className="univer-bases-grid__row-num">{displayIndex}</span>
          <button
            type="button"
            className="univer-bases-row-expand-btn"
            title="展开记录详情抽屉"
            onClick={() => selectionService.openRecordDrawer(row.recordId)}
          >
            <BaseExpandIcon />
          </button>
          {(table.recordComments?.[row.recordId]?.length ?? 0) > 0 && (
            <button
              type="button"
              className="univer-bases-row-comment-badge"
              data-testid={`bases-record-comment-badge-${row.recordId}`}
              title="查看记录评论串"
              onClick={() => selectionService.openRecordDrawer(row.recordId)}
            >
              <BaseCommentIcon />
              <span>{table.recordComments?.[row.recordId]?.length ?? 0}</span>
            </button>
          )}
        </td>

        {visibleFields.map((field, colIdx) => {
          const colW = resolveColWidth(field);
          const cellBg = row.cellColors?.[field.id] ?? columnColors?.[field.id];
          return (
            <td
              key={field.id}
              className={`univer-bases-grid__cell ${colIdx === 0 ? 'is-primary-sticky' : ''}`}
              style={{
                width: colW,
                minWidth: Math.min(140, colW),
                ...(cellBg ? { backgroundColor: cellBg } : {}),
              }}
            >
              <GridCellEditor
                unitData={snapshot}
                table={table}
                row={row}
                field={field}
                onUpdateCell={(val) => {
                  commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
                    unitId,
                    tableId: table.id,
                    recordId: row.recordId,
                    cells: { [field.id]: val },
                  });
                }}
                onOpenLinkPicker={() => {
                  const targetTid = getLinkTargetTableId(field);
                  if (targetTid) {
                    selectionService.openLinkPicker({
                      tableId: table.id,
                      recordId: row.recordId,
                      fieldId: field.id,
                      linkedTableId: targetTid,
                      allowMultiple: isAllowMultipleLink(field),
                    });
                  }
                }}
                onTriggerButton={(label) => {
                  selectionService.notifyToast(
                    `已触发记录「${row.displayValues[table.primaryFieldId] || row.recordId}」操作：${label}`
                  );
                }}
              />
            </td>
          );
        })}

        <td className="univer-bases-grid__add-col-spacer" />
      </tr>
    );
  };

  const renderGroupNodes = (nodes: IBaseGroupNode[]): React.ReactNode => {
    return nodes.map((group) => {
      const isCollapsed = collapsedGroupKeys[group.key] ?? group.collapsed;
      return (
        <React.Fragment key={group.key}>
          <tr className="univer-bases-grid__group-row" data-testid="bases-grid-group-header">
            <td colSpan={visibleFields.length + 2}>
              <div
                className="univer-bases-group-banner"
                style={{ paddingLeft: `${12 + group.depth * 20}px` }}
                onClick={() => toggleGroupCollapse(group.key)}
              >
                {isCollapsed ? <BaseChevronRightIcon /> : <BaseChevronDownIcon />}
                <span className="univer-bases-group-field-label">{group.fieldName}:</span>
                <span
                  className="univer-bases-pill"
                  style={
                    group.color
                      ? {
                          backgroundColor: `${group.color}20`,
                          color: group.color,
                          borderColor: `${group.color}40`,
                        }
                      : undefined
                  }
                >
                  {group.label}
                </span>
                <span className="univer-bases-badge-count">{group.count} 条</span>
              </div>
            </td>
          </tr>
          {!isCollapsed &&
            (group.children.length > 0
              ? renderGroupNodes(group.children)
              : group.rows.map((r, idx) => renderDataRow(r, idx + 1)))}
        </React.Fragment>
      );
    });
  };

  return (
    <div className="univer-bases-grid-wrapper" data-testid="bases-grid-view">
      {selectionState.selectedRecordIds.length > 0 && (
        <div className="univer-bases-bulk-bar">
          <span>已选中 {selectionState.selectedRecordIds.length} 条记录</span>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--danger univer-bases-btn--sm"
            onClick={() => {
              commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
                unitId,
                tableId: table.id,
                recordIds: selectionState.selectedRecordIds,
              });
              selectionService.clearSelection();
            }}
          >
            <BaseTrashIcon />
            <span>批量删除选中记录</span>
          </button>
        </div>
      )}

      <div className="univer-bases-grid-scroll">
        <table className="univer-bases-grid-table">
          <thead>
            <tr>
              <th className="univer-bases-grid__index-header">
                <input
                  type="checkbox"
                  checked={rows.length > 0 && rows.every((r) => selectedSet.has(r.recordId))}
                  onChange={(e) => {
                    if (e.target.checked) {
                      selectionService.setSelectedRecords(rows.map((r) => r.recordId));
                    } else {
                      selectionService.clearSelection();
                    }
                  }}
                  aria-label="全选所有行"
                />
                <span>#</span>
              </th>

              {visibleFields.map((field: IBaseField, colIdx: number) => {
                const colW = resolveColWidth(field);
                return (
                  <th
                    key={field.id}
                    className={`univer-bases-grid__th ${colIdx === 0 ? 'is-primary-sticky' : ''}`}
                    style={{ width: colW, minWidth: Math.min(140, colW) }}
                  >
                    <div
                      className="univer-bases-grid__th-inner"
                      onClick={() => {
                        setCreatingFieldOpen(false);
                        const next = activeConfiguringFieldId === field.id ? null : field.id;
                        setConfiguringFieldId(next);
                        uiStateService?.setConfiguringFieldId(next);
                      }}
                    >
                      <BaseFieldTypeIcon type={field.type} />
                      <span className="univer-bases-grid__th-title">{field.name}</span>
                      {field.required && <span className="univer-bases-required-dot">*</span>}
                    </div>

                    {activeConfiguringFieldId === field.id && (
                      <FieldConfigPopover
                        mode="edit"
                        unitData={snapshot}
                        table={table}
                        field={field}
                        onExecuteCommand={(cmdId, cmdParams) =>
                          commandService.syncExecuteCommand(cmdId, cmdParams)
                        }
                        onClose={() => {
                          setConfiguringFieldId(null);
                          uiStateService?.setConfiguringFieldId(null);
                        }}
                      />
                    )}
                  </th>
                );
              })}

              <th className="univer-bases-grid__add-field-th">
                <div className="univer-bases-popover-anchor">
                  <button
                    type="button"
                    className="univer-bases-add-field-btn"
                    data-testid="bases-grid-add-field"
                    onClick={() => {
                      setConfiguringFieldId(null);
                      setCreatingFieldOpen((v) => !v);
                    }}
                  >
                    <BasePlusIcon />
                    <span>新增字段</span>
                  </button>

                  {creatingFieldOpen && (
                    <FieldConfigPopover
                      mode="create"
                      unitData={snapshot}
                      table={table}
                      onExecuteCommand={(cmdId, cmdParams) =>
                        commandService.syncExecuteCommand(cmdId, cmdParams)
                      }
                      onClose={() => setCreatingFieldOpen(false)}
                    />
                  )}
                </div>
              </th>
            </tr>
          </thead>

          <tbody>
            {groups.length > 0
              ? renderGroupNodes(groups)
              : rows.map((row, idx) => renderDataRow(row, idx + 1))}

            {/* Quick Append Row */}
            <tr className="univer-bases-grid__append-row">
              <td colSpan={visibleFields.length + 2}>
                <button
                  type="button"
                  className="univer-bases-append-row-btn"
                  data-testid="bases-grid-append-record"
                  onClick={() => {
                    commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                      unitId,
                      tableId: table.id,
                      cells: { [table.primaryFieldId]: '' },
                    });
                  }}
                >
                  <BasePlusIcon />
                  <span>新增记录</span>
                </button>
              </td>
            </tr>
          </tbody>

          <tfoot>
            <tr className="univer-bases-grid__summary-row" data-testid="bases-grid-summary-row">
              <td className="univer-bases-grid__index-cell">汇总</td>
              {visibleFields.map((field, colIdx) => {
                const sumVal = summaryByField[field.id];
                const curMode: BaseSummaryType =
                  view.summaryConfig?.[field.id] ??
                  (field.isPrimary
                    ? 'count'
                    : field.type === 'currency' ||
                        field.type === 'number' ||
                        field.type === 'rollup' ||
                        field.type === 'count'
                      ? 'sum'
                      : field.type === 'percent' || field.type === 'rating'
                        ? 'avg'
                        : 'none');
                const modeLabel =
                  SUMMARY_OPTIONS.find((s) => s.value === curMode)?.label ?? '';

                return (
                  <td
                    key={field.id}
                    className={`univer-bases-grid__summary-cell ${colIdx === 0 ? 'is-primary-sticky' : ''}`}
                  >
                    <div className="univer-bases-summary-box">
                      <select
                        className="univer-bases-summary-select"
                        aria-label={`${field.name} 汇总方式`}
                        value={curMode}
                        onChange={(e) => {
                          const nextMode = e.target.value as BaseSummaryType;
                          commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                            unitId,
                            tableId: table.id,
                            viewId: view.id,
                            patch: {
                              summaryConfig: {
                                ...(view.summaryConfig ?? {}),
                                [field.id]: nextMode,
                              },
                            },
                          });
                        }}
                      >
                        {SUMMARY_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </select>
                      <span className="univer-bases-summary-value">
                        {curMode !== 'none' && sumVal !== null && sumVal !== undefined
                          ? `${modeLabel}: ${sumVal}`
                          : ''}
                      </span>
                    </div>
                  </td>
                );
              })}
              <td />
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
};
