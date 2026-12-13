import { generateRandomId } from '@univerjs/core';
import {
  AddBaseRecordCommand,
  AddBaseViewCommand,
  BASE_ROW_COLOR_PALETTE,
  type BaseFilterConjunction,
  type BaseFilterOperator,
  type BaseViewType,
  exportBasePrintHtml,
  exportBaseToPdfBytes,
  type IBaseColorRule,
  type IBaseField,
  type IBaseFilterRule,
  type IBaseGroupRule,
  type IBaseSortRule,
  type IBaseTable,
  type IBaseView,
  SetActiveBaseViewCommand,
  SetBaseWorkspaceModeCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCloseIcon,
  BaseColorIcon,
  BaseDownloadIcon,
  BaseFilterIcon,
  BaseGroupIcon,
  BasePdfIcon,
  BasePlusIcon,
  BasePrintIcon,
  BaseSearchIcon,
  BaseSortIcon,
  BaseTrashIcon,
  BaseUploadIcon,
  BaseViewTypeIcon,
} from '../../icons/base-icons';
import { SwitchBaseViewTypeOperation } from '../../operations/base-ui.operation';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const FILTER_OPERATOR_OPTIONS: Array<{ value: BaseFilterOperator; label: string }> = [
  { value: 'is', label: '等于' },
  { value: 'isNot', label: '不等于' },
  { value: 'contains', label: '包含' },
  { value: 'notContains', label: '不包含' },
  { value: 'gt', label: '大于' },
  { value: 'gte', label: '大于等于' },
  { value: 'lt', label: '小于' },
  { value: 'lte', label: '小于等于' },
  { value: 'isEmpty', label: '为空' },
  { value: 'isNotEmpty', label: '不为空' },
];

const QUICK_VIEW_MODES: Array<{ type: BaseViewType | 'dashboard'; label: string }> = [
  { type: 'grid', label: '表格视图' },
  { type: 'list', label: '列表视图' },
  { type: 'kanban', label: '看板' },
  { type: 'calendar', label: '日历' },
  { type: 'gallery', label: '画廊' },
  { type: 'gantt', label: '甘特图' },
  { type: 'timeline', label: '时间轴' },
  { type: 'form', label: '表单' },
  { type: 'pivot', label: '透视表' },
  { type: 'dashboard', label: '仪表盘' },
];

function triggerToolbarDownload(
  content: Uint8Array | string,
  fileName: string,
  mimeType: string
): void {
  if (typeof window === 'undefined' || typeof document === 'undefined') return;
  const blob =
    typeof content === 'string'
      ? new Blob([content], { type: mimeType })
      : new Blob([content as unknown as BlobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

type ToolbarPopoverType = null | 'filter' | 'sort' | 'group' | 'color' | 'newView';

export const BasesViewToolbar: React.FC<{
  table: IBaseTable;
  activeView: IBaseView;
  workspaceMode: 'table' | 'dashboard';
}> = ({ table, activeView, workspaceMode }) => {
  const { unit, commandService, selectionService, selectionState, uiState, uiStateService } =
    useActiveBaseWorkspace();
  const [openPopover, setOpenPopover] = useState<ToolbarPopoverType>(null);
  const [newViewName, setNewViewName] = useState('');
  const [newViewType, setNewViewType] = useState<BaseViewType>('grid');

  if (!unit) return null;
  const unitId = unit.getUnitId();
  const disableEdit = Boolean(uiState?.disableEdit);
  const configuringViewId = uiState?.configuringViewId ?? null;
  const configuringView = configuringViewId
    ? (table.views[configuringViewId] ?? (activeView.id === configuringViewId ? activeView : null))
    : null;
  const fields: IBaseField[] = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  const filters = activeView.filters ?? [];
  const sorts = activeView.sorts ?? [];
  const groups = activeView.groups ?? [];
  const colorRules = activeView.colorRules ?? [];
  const conjunction: BaseFilterConjunction = activeView.filterConjunction ?? 'and';

  const patchView = (patch: Partial<Omit<IBaseView, 'id'>>) => {
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: activeView.id,
      patch,
    });
  };

  const togglePopover = (target: ToolbarPopoverType) => {
    setOpenPopover((prev) => (prev === target ? null : target));
  };

  return (
    <div className="univer-bases-toolbar" data-testid="bases-view-toolbar">
      {/* Row 1: View Switcher Tabs + Quick Mode Switcher */}
      <div className="univer-bases-toolbar__tabs">
        {table.viewOrder.map((vid) => {
          const vw = table.views[vid];
          if (!vw) return null;
          const isActive = workspaceMode === 'table' && activeView.id === vw.id;
          return (
            <button
              key={vw.id}
              type="button"
              className={`univer-bases-view-tab ${isActive ? 'is-active' : ''}`}
              data-testid={`bases-view-tab-${vw.type}`}
              onClick={() => {
                commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
                  unitId,
                  tableId: table.id,
                  viewId: vw.id,
                });
              }}
            >
              <BaseViewTypeIcon type={vw.type} />
              <span>{vw.name}</span>
            </button>
          );
        })}

        <button
          type="button"
          className={`univer-bases-view-tab ${workspaceMode === 'dashboard' ? 'is-active' : ''}`}
          data-testid="bases-view-tab-dashboard"
          onClick={() => {
            commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
              unitId,
              mode: 'dashboard',
            });
          }}
        >
          <BaseViewTypeIcon type="dashboard" />
          <span>数据仪表盘</span>
        </button>

        {/* Ensure every view mode can be switched to in 1 click even on custom imported tables */}
        <div className="univer-bases-toolbar__quick-modes" aria-label="视图模式快捷切换">
          {QUICK_VIEW_MODES.map((m) => {
            const existsInTabs =
              m.type === 'dashboard' ||
              table.viewOrder.some((vid) => table.views[vid]?.type === m.type);
            if (existsInTabs) return null;
            return (
              <button
                key={m.type}
                type="button"
                className="univer-bases-view-tab is-ghost"
                onClick={() => {
                  commandService.syncExecuteCommand(SwitchBaseViewTypeOperation.id, {
                    viewType: m.type,
                  });
                }}
              >
                <BaseViewTypeIcon type={m.type} />
                <span>{m.label}</span>
              </button>
            );
          })}
        </div>

        {!disableEdit && (
          <div className="univer-bases-popover-anchor">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
              data-testid="bases-new-view-btn"
              onClick={() => togglePopover('newView')}
            >
              <BasePlusIcon />
              <span>新建视图</span>
            </button>

            {openPopover === 'newView' && (
              <div className="univer-bases-popover" data-testid="bases-new-view-popover">
                <div className="univer-bases-popover__header">
                  <strong>新建多维视图</strong>
                  <button
                    type="button"
                    className="univer-bases-icon-btn"
                    onClick={() => setOpenPopover(null)}
                  >
                    <BaseCloseIcon />
                  </button>
                </div>
                <div className="univer-bases-form-row">
                  <label>视图名称</label>
                  <input
                    type="text"
                    className="univer-bases-input"
                    placeholder="例如：本周冲刺看板"
                    value={newViewName}
                    onChange={(e) => setNewViewName(e.target.value)}
                  />
                </div>
                <div className="univer-bases-form-row">
                  <label>视图类型</label>
                  <select
                    className="univer-bases-select"
                    value={newViewType}
                    onChange={(e) => setNewViewType(e.target.value as BaseViewType)}
                  >
                    <option value="grid">表格视图 (Grid)</option>
                    <option value="list">列表视图 (List)</option>
                    <option value="kanban">看板视图 (Kanban)</option>
                    <option value="calendar">日历视图 (Calendar)</option>
                    <option value="gallery">画廊视图 (Gallery)</option>
                    <option value="gantt">甘特图 (Gantt)</option>
                    <option value="timeline">时间轴 (Timeline)</option>
                    <option value="form">表单收集 (Form)</option>
                    <option value="pivot">透视视图 (Pivot)</option>
                  </select>
                </div>
                <div className="univer-bases-popover__footer">
                  <button
                    type="button"
                    className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                    onClick={() => {
                      commandService.syncExecuteCommand(AddBaseViewCommand.id, {
                        unitId,
                        tableId: table.id,
                        name: newViewName.trim() || undefined,
                        type: newViewType,
                        makeActive: true,
                      });
                      setNewViewName('');
                      setOpenPopover(null);
                    }}
                  >
                    创建并切换
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {configuringView && (
          <div className="univer-bases-popover-anchor">
            <div
              className="univer-bases-popover"
              data-testid="bases-view-settings-panel"
              data-view-id={configuringView.id}
            >
              <div className="univer-bases-popover__header">
                <strong>视图设置 ({configuringView.name})</strong>
                <button
                  type="button"
                  className="univer-bases-icon-btn"
                  data-testid="bases-view-settings-close"
                  onClick={() => uiStateService?.setConfiguringViewId(null)}
                >
                  <BaseCloseIcon />
                </button>
              </div>
              <div className="univer-bases-form-row">
                <label>视图名称</label>
                <input
                  type="text"
                  className="univer-bases-input"
                  data-testid="bases-view-settings-name-input"
                  disabled={disableEdit}
                  value={configuringView.name}
                  onChange={(e) => {
                    if (disableEdit) return;
                    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                      unitId,
                      tableId: table.id,
                      viewId: configuringView.id,
                      patch: { name: e.target.value },
                    });
                  }}
                />
              </div>
              <div className="univer-bases-form-row">
                <label>行高密度</label>
                <select
                  className="univer-bases-select"
                  data-testid="bases-view-settings-row-height"
                  disabled={disableEdit}
                  value={
                    ((configuringView.config as { rowHeight?: string } | undefined)?.rowHeight ??
                      'medium')
                  }
                  onChange={(e) => {
                    if (disableEdit) return;
                    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                      unitId,
                      tableId: table.id,
                      viewId: configuringView.id,
                      patch: {
                        config: {
                          ...((configuringView.config as Record<string, unknown> | undefined) ?? {}),
                          rowHeight: e.target.value,
                        },
                      },
                    });
                  }}
                >
                  <option value="compact">紧凑 (Compact)</option>
                  <option value="short">偏低 (Short)</option>
                  <option value="medium">标准 (Medium)</option>
                  <option value="tall">加高 (Tall)</option>
                  <option value="extraTall">超高 (Extra Tall)</option>
                </select>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Row 2: Query Controls (Filter, Sort, Group, Row Color, Search, Import/Export) */}
      {workspaceMode === 'table' && (
        <div className="univer-bases-toolbar__actions">
          <div className="univer-bases-toolbar__left">
            {!disableEdit && (
              <button
                type="button"
                className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                data-testid="bases-toolbar-add-record"
                onClick={() => {
                  commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                    unitId,
                    tableId: table.id,
                    cells: { [table.primaryFieldId]: '新记录' },
                    onCreated: (rid: string) => selectionService.openRecordDrawer(rid),
                  });
                }}
              >
                <BasePlusIcon />
                <span>新增记录</span>
              </button>
            )}

            {/* Filter Popover */}
            <div className="univer-bases-popover-anchor">
              <button
                type="button"
                className={`univer-bases-btn univer-bases-btn--sm ${filters.length > 0 ? 'is-tinted' : 'univer-bases-btn--outline'}`}
                data-testid="bases-filter-btn"
                onClick={() => togglePopover('filter')}
              >
                <BaseFilterIcon />
                <span>筛选{filters.length > 0 ? ` (${filters.length})` : ''}</span>
              </button>

              {openPopover === 'filter' && (
                <div className="univer-bases-popover univer-bases-popover--wide" data-testid="bases-filter-popover">
                  <div className="univer-bases-popover__header">
                    <div className="univer-bases-inline-flex">
                      <strong>筛选条件</strong>
                      <select
                        className="univer-bases-select univer-bases-select--xs"
                        value={conjunction}
                        onChange={(e) =>
                          patchView({ filterConjunction: e.target.value as BaseFilterConjunction })
                        }
                      >
                        <option value="and">满足全部 (AND)</option>
                        <option value="or">满足任一 (OR)</option>
                      </select>
                    </div>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      onClick={() => setOpenPopover(null)}
                    >
                      <BaseCloseIcon />
                    </button>
                  </div>

                  {filters.length === 0 ? (
                    <div className="univer-bases-empty-hint">暂无筛选规则，点击下方按钮添加条件</div>
                  ) : (
                    <div className="univer-bases-rule-list">
                      {filters.map((rule) => (
                        <div key={rule.id} className="univer-bases-rule-row">
                          <select
                            className="univer-bases-select"
                            value={rule.fieldId}
                            onChange={(e) => {
                              const next: IBaseFilterRule[] = filters.map((r) =>
                                r.id === rule.id ? { ...r, fieldId: e.target.value } : r
                              );
                              patchView({ filters: next });
                            }}
                          >
                            {fields.map((f) => (
                              <option key={f.id} value={f.id}>
                                {f.name}
                              </option>
                            ))}
                          </select>
                          <select
                            className="univer-bases-select"
                            value={rule.operator}
                            onChange={(e) => {
                              const next: IBaseFilterRule[] = filters.map((r) =>
                                r.id === rule.id
                                  ? { ...r, operator: e.target.value as BaseFilterOperator }
                                  : r
                              );
                              patchView({ filters: next });
                            }}
                          >
                            {FILTER_OPERATOR_OPTIONS.map((op) => (
                              <option key={op.value} value={op.value}>
                                {op.label}
                              </option>
                            ))}
                          </select>
                          {rule.operator !== 'isEmpty' && rule.operator !== 'isNotEmpty' && (
                            <input
                              type="text"
                              className="univer-bases-input"
                              placeholder="比较值..."
                              value={String(rule.value ?? '')}
                              onChange={(e) => {
                                const next: IBaseFilterRule[] = filters.map((r) =>
                                  r.id === rule.id ? { ...r, value: e.target.value } : r
                                );
                                patchView({ filters: next });
                              }}
                            />
                          )}
                          <button
                            type="button"
                            className="univer-bases-icon-btn"
                            onClick={() =>
                              patchView({ filters: filters.filter((r) => r.id !== rule.id) })
                            }
                          >
                            <BaseTrashIcon />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="univer-bases-popover__footer">
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      onClick={() => {
                        const firstField = fields[0];
                        if (!firstField) return;
                        patchView({
                          filters: [
                            ...filters,
                            {
                              id: `flt_${generateRandomId(5)}`,
                              fieldId: firstField.id,
                              operator: 'contains',
                              value: '',
                            },
                          ],
                        });
                      }}
                    >
                      <BasePlusIcon />
                      <span>添加筛选条件</span>
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Sort Popover */}
            <div className="univer-bases-popover-anchor">
              <button
                type="button"
                className={`univer-bases-btn univer-bases-btn--sm ${sorts.length > 0 ? 'is-tinted' : 'univer-bases-btn--outline'}`}
                data-testid="bases-sort-btn"
                onClick={() => togglePopover('sort')}
              >
                <BaseSortIcon />
                <span>排序{sorts.length > 0 ? ` (${sorts.length})` : ''}</span>
              </button>

              {openPopover === 'sort' && (
                <div className="univer-bases-popover univer-bases-popover--wide" data-testid="bases-sort-popover">
                  <div className="univer-bases-popover__header">
                    <strong>多列排序规则</strong>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      onClick={() => setOpenPopover(null)}
                    >
                      <BaseCloseIcon />
                    </button>
                  </div>
                  {sorts.length === 0 ? (
                    <div className="univer-bases-empty-hint">当前按默认记录顺序排列</div>
                  ) : (
                    <div className="univer-bases-rule-list">
                      {sorts.map((sr) => (
                        <div key={sr.id} className="univer-bases-rule-row">
                          <select
                            className="univer-bases-select"
                            value={sr.fieldId}
                            onChange={(e) => {
                              const next: IBaseSortRule[] = sorts.map((s) =>
                                s.id === sr.id ? { ...s, fieldId: e.target.value } : s
                              );
                              patchView({ sorts: next });
                            }}
                          >
                            {fields.map((f) => (
                              <option key={f.id} value={f.id}>
                                {f.name}
                              </option>
                            ))}
                          </select>
                          <select
                            className="univer-bases-select"
                            value={sr.direction}
                            onChange={(e) => {
                              const next: IBaseSortRule[] = sorts.map((s) =>
                                s.id === sr.id
                                  ? { ...s, direction: e.target.value as 'asc' | 'desc' }
                                  : s
                              );
                              patchView({ sorts: next });
                            }}
                          >
                            <option value="asc">升序 (A → Z / 0 → 9)</option>
                            <option value="desc">降序 (Z → A / 9 → 0)</option>
                          </select>
                          <button
                            type="button"
                            className="univer-bases-icon-btn"
                            onClick={() =>
                              patchView({ sorts: sorts.filter((s) => s.id !== sr.id) })
                            }
                          >
                            <BaseTrashIcon />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                  <div className="univer-bases-popover__footer">
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      onClick={() => {
                        const firstField = fields[0];
                        if (!firstField) return;
                        patchView({
                          sorts: [
                            ...sorts,
                            {
                              id: `srt_${generateRandomId(5)}`,
                              fieldId: firstField.id,
                              direction: 'asc',
                            },
                          ],
                        });
                      }}
                    >
                      <BasePlusIcon />
                      <span>添加排序字段</span>
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Group Popover */}
            <div className="univer-bases-popover-anchor">
              <button
                type="button"
                className={`univer-bases-btn univer-bases-btn--sm ${groups.length > 0 ? 'is-tinted' : 'univer-bases-btn--outline'}`}
                data-testid="bases-group-btn"
                onClick={() => togglePopover('group')}
              >
                <BaseGroupIcon />
                <span>分组{groups.length > 0 ? ` (${groups.length})` : ''}</span>
              </button>

              {openPopover === 'group' && (
                <div className="univer-bases-popover" data-testid="bases-group-popover">
                  <div className="univer-bases-popover__header">
                    <strong>层级分组设置</strong>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      onClick={() => setOpenPopover(null)}
                    >
                      <BaseCloseIcon />
                    </button>
                  </div>
                  {groups.length === 0 ? (
                    <div className="univer-bases-empty-hint">未启用分组，支持多级字段嵌套分组</div>
                  ) : (
                    <div className="univer-bases-rule-list">
                      {groups.map((gr, idx) => (
                        <div key={`${gr.fieldId}-${idx}`} className="univer-bases-rule-row">
                          <select
                            className="univer-bases-select"
                            value={gr.fieldId}
                            onChange={(e) => {
                              const next: IBaseGroupRule[] = groups.map((g, i) =>
                                i === idx ? { ...g, fieldId: e.target.value } : g
                              );
                              patchView({ groups: next });
                            }}
                          >
                            {fields.map((f) => (
                              <option key={f.id} value={f.id}>
                                {f.name}
                              </option>
                            ))}
                          </select>
                          <button
                            type="button"
                            className="univer-bases-icon-btn"
                            onClick={() =>
                              patchView({ groups: groups.filter((_, i) => i !== idx) })
                            }
                          >
                            <BaseTrashIcon />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                  <div className="univer-bases-popover__footer">
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      disabled={groups.length >= 3}
                      onClick={() => {
                        const candidate =
                          fields.find(
                            (f) =>
                              !groups.some((g) => g.fieldId === f.id) &&
                              (f.type === 'singleSelect' || f.type === 'person' || f.type === 'text')
                          ) ?? fields[0];
                        if (!candidate) return;
                        patchView({
                          groups: [...groups, { fieldId: candidate.id, direction: 'asc' }],
                        });
                      }}
                    >
                      <BasePlusIcon />
                      <span>添加分组层级</span>
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Row Color Popover */}
            <div className="univer-bases-popover-anchor">
              <button
                type="button"
                className={`univer-bases-btn univer-bases-btn--sm ${colorRules.length > 0 ? 'is-tinted' : 'univer-bases-btn--outline'}`}
                data-testid="bases-color-btn"
                onClick={() => togglePopover('color')}
              >
                <BaseColorIcon />
                <span>条件着色{colorRules.length > 0 ? ` (${colorRules.length})` : ''}</span>
              </button>

              {openPopover === 'color' && (
                <div className="univer-bases-popover univer-bases-popover--wide" data-testid="bases-color-popover">
                  <div className="univer-bases-popover__header">
                    <strong>条件行着色规则</strong>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      onClick={() => setOpenPopover(null)}
                    >
                      <BaseCloseIcon />
                    </button>
                  </div>
                  {colorRules.length === 0 ? (
                    <div className="univer-bases-empty-hint">按字段条件自动高亮整行背景色</div>
                  ) : (
                    <div className="univer-bases-rule-list">
                      {colorRules.map((cr) => (
                        <div key={cr.id} className="univer-bases-rule-row">
                          <select
                            className="univer-bases-select univer-bases-select--xs"
                            value={cr.color}
                            style={{ backgroundColor: cr.color }}
                            onChange={(e) => {
                              const next: IBaseColorRule[] = colorRules.map((c) =>
                                c.id === cr.id ? { ...c, color: e.target.value } : c
                              );
                              patchView({ colorRules: next });
                            }}
                          >
                            {BASE_ROW_COLOR_PALETTE.map((sw) => (
                              <option key={sw.color} value={sw.color}>
                                {sw.label}
                              </option>
                            ))}
                          </select>
                          <select
                            className="univer-bases-select"
                            value={cr.fieldId}
                            onChange={(e) => {
                              const next: IBaseColorRule[] = colorRules.map((c) =>
                                c.id === cr.id ? { ...c, fieldId: e.target.value } : c
                              );
                              patchView({ colorRules: next });
                            }}
                          >
                            {fields.map((f) => (
                              <option key={f.id} value={f.id}>
                                {f.name}
                              </option>
                            ))}
                          </select>
                          <select
                            className="univer-bases-select univer-bases-select--xs"
                            value={cr.operator}
                            onChange={(e) => {
                              const next: IBaseColorRule[] = colorRules.map((c) =>
                                c.id === cr.id
                                  ? { ...c, operator: e.target.value as BaseFilterOperator }
                                  : c
                              );
                              patchView({ colorRules: next });
                            }}
                          >
                            {FILTER_OPERATOR_OPTIONS.map((op) => (
                              <option key={op.value} value={op.value}>
                                {op.label}
                              </option>
                            ))}
                          </select>
                          <input
                            type="text"
                            className="univer-bases-input"
                            placeholder="匹配值..."
                            value={String(cr.value ?? '')}
                            onChange={(e) => {
                              const next: IBaseColorRule[] = colorRules.map((c) =>
                                c.id === cr.id ? { ...c, value: e.target.value } : c
                              );
                              patchView({ colorRules: next });
                            }}
                          />
                          <button
                            type="button"
                            className="univer-bases-icon-btn"
                            onClick={() =>
                              patchView({ colorRules: colorRules.filter((c) => c.id !== cr.id) })
                            }
                          >
                            <BaseTrashIcon />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                  <div className="univer-bases-popover__footer">
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      onClick={() => {
                        const firstField = fields[0];
                        if (!firstField) return;
                        patchView({
                          colorRules: [
                            ...colorRules,
                            {
                              id: `clr_${generateRandomId(5)}`,
                              fieldId: firstField.id,
                              operator: 'contains',
                              value: '',
                              color: BASE_ROW_COLOR_PALETTE[0].color,
                            },
                          ],
                        });
                      }}
                    >
                      <BasePlusIcon />
                      <span>添加着色条件</span>
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>

          <div className="univer-bases-toolbar__right">
            <div className="univer-bases-search-box">
              <BaseSearchIcon />
              <input
                type="text"
                placeholder="搜索记录..."
                data-testid="bases-search-input"
                value={selectionState.searchQuery}
                onChange={(e) => selectionService.setSearchQuery(e.target.value)}
              />
              {selectionState.searchQuery && (
                <button
                  type="button"
                  className="univer-bases-icon-btn"
                  onClick={() => selectionService.setSearchQuery('')}
                >
                  <BaseCloseIcon />
                </button>
              )}
            </div>

            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-print-btn"
              onClick={() => {
                const snap = unit.getSnapshot();
                const html = exportBasePrintHtml(snap, {
                  tableId: table.id,
                  viewId: activeView.id,
                });
                if (typeof window !== 'undefined' && typeof window.open === 'function') {
                  const win = window.open('', '_blank');
                  if (win) {
                    win.document.write(html);
                    win.document.close();
                    win.print();
                  }
                }
                selectionService.notifyToast(`已生成「${activeView.name}」分页打印视图`);
              }}
            >
              <BasePrintIcon />
              <span>打印</span>
            </button>
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-export-pdf-btn"
              onClick={() => {
                const snap = unit.getSnapshot();
                const pdfBytes = exportBaseToPdfBytes(snap, {
                  tableId: table.id,
                  viewId: activeView.id,
                });
                triggerToolbarDownload(
                  pdfBytes,
                  `${table.name}-${activeView.name}.pdf`,
                  'application/pdf'
                );
                selectionService.notifyToast(
                  `已导出矢量 PDF (${pdfBytes.byteLength.toLocaleString('en-US')} 字节)`
                );
              }}
            >
              <BasePdfIcon />
              <span>导出 PDF</span>
            </button>
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-import-btn"
              onClick={() => selectionService.openModal('import')}
            >
              <BaseUploadIcon />
              <span>导入</span>
            </button>
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-export-btn"
              onClick={() => selectionService.openModal('export')}
            >
              <BaseDownloadIcon />
              <span>导出</span>
            </button>
          </div>
        </div>
      )}

      {workspaceMode === 'dashboard' && (
        <div className="univer-bases-toolbar__actions">
          <div className="univer-bases-toolbar__left">
            <span className="univer-bases-muted-key">
              当前模式：12 列自由布局仪表盘（支持全局筛选器与聚合公式）
            </span>
          </div>
          <div className="univer-bases-toolbar__right">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-print-btn"
              onClick={() => {
                const snap = unit.getSnapshot();
                const html = exportBasePrintHtml(snap, { mode: 'dashboard' });
                if (typeof window !== 'undefined' && typeof window.open === 'function') {
                  const win = window.open('', '_blank');
                  if (win) {
                    win.document.write(html);
                    win.document.close();
                    win.print();
                  }
                }
                selectionService.notifyToast('已生成数据仪表盘分页打印视图');
              }}
            >
              <BasePrintIcon />
              <span>打印仪表盘</span>
            </button>
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              data-testid="bases-export-pdf-btn"
              onClick={() => {
                const snap = unit.getSnapshot();
                const pdfBytes = exportBaseToPdfBytes(snap, { mode: 'dashboard' });
                triggerToolbarDownload(
                  pdfBytes,
                  `${snap.name || 'dashboard'}.pdf`,
                  'application/pdf'
                );
                selectionService.notifyToast(
                  `已导出仪表盘矢量 PDF (${pdfBytes.byteLength.toLocaleString('en-US')} 字节)`
                );
              }}
            >
              <BasePdfIcon />
              <span>导出 PDF</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
