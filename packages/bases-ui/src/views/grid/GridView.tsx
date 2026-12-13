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
import React, { useEffect, useRef, useState } from 'react';
import {
  BaseChevronDownIcon,
  BaseChevronRightIcon,
  BaseCommentIcon,
  BaseExpandIcon,
  BaseFieldTypeIcon,
  BasePlusIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
import {
  DEFAULT_BASE_GUTTER_WIDTH,
  DEFAULT_BASE_HEADER_HEIGHT,
  DEFAULT_BASE_VIEWPORT_HEIGHT,
  DEFAULT_BASE_VIEWPORT_WIDTH,
  resolveBaseGridRowHeight,
} from '../../services/base-ui-state.service';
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

  const scrollContainerRef = useRef<HTMLDivElement | null>(null);
  const theadRef = useRef<HTMLTableSectionElement | null>(null);
  const gutterThRef = useRef<HTMLTableCellElement | null>(null);

  const { table, view, visibleFields, rows, groups, summaryByField, columnColors } = query;
  const disableEdit = Boolean(uiState?.disableEdit);
  const resolveColWidth = (field: IBaseField): number =>
    view.fieldSettings?.[field.id]?.width ?? field.width ?? 150;

  const rowHeightMode = (view.config as { rowHeight?: string } | undefined)?.rowHeight;
  const computedRowHeight = resolveBaseGridRowHeight(rowHeightMode);
  const fieldIdsKey = visibleFields.map((f) => `${f.id}:${resolveColWidth(f)}`).join(',');
  const recordIdsKey = rows.map((r) => r.recordId).join(',');

  // Register live DOM + model layout metrics for FBaseRenderedView.getViewport() & hitTest()
  useEffect(() => {
    if (!uiStateService) return;
    const syncLayout = () => {
      const container = scrollContainerRef.current;
      const measuredW = container?.clientWidth ?? 0;
      const measuredH = container?.clientHeight ?? 0;
      const measuredHeaderH = theadRef.current?.getBoundingClientRect().height ?? 0;
      const measuredGutterW = gutterThRef.current?.getBoundingClientRect().width ?? 0;

      uiStateService.setViewLayout(view.id, {
        viewId: view.id,
        viewType: view.type,
        gutterWidth: measuredGutterW > 0 ? Math.round(measuredGutterW) : DEFAULT_BASE_GUTTER_WIDTH,
        headerHeight:
          measuredHeaderH > 0 ? Math.round(measuredHeaderH) : DEFAULT_BASE_HEADER_HEIGHT,
        rowHeight: computedRowHeight,
        fieldIds: visibleFields.map((f) => f.id),
        fieldWidths: visibleFields.map((f) => resolveColWidth(f)),
        recordIds: rows.map((r) => r.recordId),
        viewportWidth: measuredW > 0 ? measuredW : DEFAULT_BASE_VIEWPORT_WIDTH,
        viewportHeight: measuredH > 0 ? measuredH : DEFAULT_BASE_VIEWPORT_HEIGHT,
      });
    };

    syncLayout();

    const container = scrollContainerRef.current;
    if (container && typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(() => syncLayout());
      ro.observe(container);
      return () => ro.disconnect();
    }
    return undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [uiStateService, view.id, view.type, computedRowHeight, fieldIdsKey, recordIdsKey]);

  // Apply scrollToField / scrollToRecord offsets onto live DOM scroll container
  const desiredScroll = uiState?.scrollOffsets[view.id];
  useEffect(() => {
    if (!desiredScroll) return;
    const el = scrollContainerRef.current;
    if (!el) return;
    if (el.scrollLeft !== desiredScroll.x || el.scrollTop !== desiredScroll.y) {
      if (typeof el.scrollTo === 'function') {
        try {
          el.scrollTo({ left: desiredScroll.x, top: desiredScroll.y });
        } catch {
          // JSDOM may not implement scrollTo options
        }
      }
      el.scrollLeft = desiredScroll.x;
      el.scrollTop = desiredScroll.y;
    }
  }, [desiredScroll?.x, desiredScroll?.y]);

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const selectedSet = new Set(selectionState.selectedRecordIds);
  const activeConfiguringFieldId = disableEdit
    ? null
    : (configuringFieldId ?? uiState?.configuringFieldId ?? null);

  const toggleGroupCollapse = (key: string) => {
    setCollapsedGroupKeys((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const syncRowSelection = (nextRecordIds: string[]) => {
    selectionService.setSelectedRecords(nextRecordIds);
    uiStateService?.setSelection(
      nextRecordIds.length > 0
        ? {
            type: 'records',
            tableId: table.id,
            viewId: view.id,
            recordId: nextRecordIds[0],
            recordIds: nextRecordIds,
          }
        : null
    );
  };

  const renderDataRow = (row: IBaseEvaluatedRow, displayIndex: number) => {
    const isSelected = selectedSet.has(row.recordId);
    const rowIdxZeroBased = Math.max(0, displayIndex - 1);
    return (
      <tr
        key={row.recordId}
        className={`univer-bases-grid__row ${isSelected ? 'is-selected' : ''}`}
        style={{
          height: computedRowHeight,
          ...(row.rowColor ? { backgroundColor: row.rowColor } : {}),
        }}
        data-testid={`bases-grid-row-${row.recordId}`}
      >
        <td className="univer-bases-grid__index-cell">
          <input
            type="checkbox"
            checked={isSelected}
            onChange={() => {
              const nextIds = isSelected
                ? selectionState.selectedRecordIds.filter((id) => id !== row.recordId)
                : [...selectionState.selectedRecordIds, row.recordId];
              syncRowSelection(nextIds);
            }}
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
          const isCellSelected =
            uiState?.selection?.recordId === row.recordId &&
            uiState?.selection?.fieldId === field.id;
          const isCellExternalEditing = Boolean(
            !disableEdit &&
              uiState?.editingCell?.recordId === row.recordId &&
              uiState?.editingCell?.fieldId === field.id
          );

          return (
            <td
              key={field.id}
              className={`univer-bases-grid__cell ${colIdx === 0 ? 'is-primary-sticky' : ''} ${isCellSelected ? 'is-selected-cell' : ''}`}
              data-testid={`bases-grid-cell-${row.recordId}-${field.id}`}
              data-selected-cell={isCellSelected || undefined}
              style={{
                width: colW,
                minWidth: Math.min(140, colW),
                ...(cellBg ? { backgroundColor: cellBg } : {}),
              }}
              onClick={() => {
                selectionService.setSelectedRecords([row.recordId]);
                uiStateService?.setSelection({
                  type: 'cell',
                  tableId: table.id,
                  viewId: view.id,
                  recordId: row.recordId,
                  recordIds: [row.recordId],
                  fieldId: field.id,
                  fieldIds: [field.id],
                  startRow: rowIdxZeroBased,
                  endRow: rowIdxZeroBased,
                  startColumn: colIdx,
                  endColumn: colIdx,
                });
              }}
            >
              <GridCellEditor
                unitData={snapshot}
                table={table}
                row={row}
                field={field}
                readOnly={disableEdit}
                externalEditing={isCellExternalEditing}
                externalInitialValue={
                  isCellExternalEditing ? uiState?.editingCell?.initialValue : undefined
                }
                personOptions={uiState?.personOptions ?? []}
                groupOptions={uiState?.groupOptions ?? []}
                onStartEditing={() => {
                  uiStateService?.setEditingCell({
                    tableId: table.id,
                    viewId: view.id,
                    recordId: row.recordId,
                    fieldId: field.id,
                  });
                }}
                onStopEditing={() => {
                  if (
                    uiState?.editingCell?.recordId === row.recordId &&
                    uiState?.editingCell?.fieldId === field.id
                  ) {
                    uiStateService?.setEditingCell(null);
                  }
                }}
                onUpdateCell={(val) => {
                  if (disableEdit) return;
                  commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
                    unitId,
                    tableId: table.id,
                    recordId: row.recordId,
                    cells: { [field.id]: val },
                  });
                }}
                onOpenLinkPicker={() => {
                  if (disableEdit) return;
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
    <div
      className="univer-bases-grid-wrapper"
      data-testid="bases-grid-view"
      data-disable-edit={disableEdit}
    >
      {selectionState.selectedRecordIds.length > 0 && !disableEdit && (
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
              syncRowSelection([]);
            }}
          >
            <BaseTrashIcon />
            <span>批量删除选中记录</span>
          </button>
        </div>
      )}

      <div
        className="univer-bases-grid-scroll"
        data-testid="bases-grid-scroll-container"
        ref={scrollContainerRef}
        onScroll={(e) => {
          const target = e.currentTarget;
          uiStateService?.setScrollOffset(view.id, {
            x: target.scrollLeft,
            y: target.scrollTop,
          });
        }}
      >
        <table className="univer-bases-grid-table">
          <thead ref={theadRef}>
            <tr>
              <th className="univer-bases-grid__index-header" ref={gutterThRef}>
                <input
                  type="checkbox"
                  checked={rows.length > 0 && rows.every((r) => selectedSet.has(r.recordId))}
                  onChange={(e) => {
                    if (e.target.checked) {
                      syncRowSelection(rows.map((r) => r.recordId));
                    } else {
                      syncRowSelection([]);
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
                        if (disableEdit) return;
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

                    {activeConfiguringFieldId === field.id && !disableEdit && (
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
                {!disableEdit && (
                  <div className="univer-bases-popover-anchor">
                    <button
                      type="button"
                      className="univer-bases-add-field-btn"
                      data-testid="bases-grid-add-field"
                      onClick={() => {
                        setConfiguringFieldId(null);
                        uiStateService?.setConfiguringFieldId(null);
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
                )}
              </th>
            </tr>
          </thead>

          <tbody>
            {groups.length > 0
              ? renderGroupNodes(groups)
              : rows.map((row, idx) => renderDataRow(row, idx + 1))}

            {/* Quick Append Row */}
            {!disableEdit && (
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
            )}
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
                        disabled={disableEdit}
                        value={curMode}
                        onChange={(e) => {
                          if (disableEdit) return;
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
