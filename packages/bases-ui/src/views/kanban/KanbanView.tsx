import {
  AddBaseRecordCommand,
  extractHyperlinkValue,
  type IBaseEvaluatedRow,
  type IBaseViewQueryResult,
  type IKanbanViewConfig,
  isRelationalLinkField,
  roundToPrecision,
  toNumericValue,
  UpdateBaseRecordCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCalendarIcon,
  BaseChevronLeftIcon,
  BaseChevronRightIcon,
  BaseCommentIcon,
  BasePlusIcon,
  BaseStarSvg,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

interface IKanbanColumn {
  key: string;
  label: string;
  color: string;
  assignValue: unknown;
  rows: IBaseEvaluatedRow[];
}

export const KanbanView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, commandService, selectionService } = useActiveBaseWorkspace();
  const [draggingRecordId, setDraggingRecordId] = useState<string | null>(null);
  const [dragOverColKey, setDragOverColKey] = useState<string | null>(null);

  if (!unit) return null;
  const unitId = unit.getUnitId();
  const { table, view, allFields, rows } = query;

  const kanbanCfg = (view.config ?? {}) as Partial<IKanbanViewConfig>;

  const groupableFields = allFields.filter(
    (f) =>
      f.type === 'singleSelect' ||
      f.type === 'person' ||
      f.type === 'group' ||
      f.type === 'text' ||
      f.type === 'date'
  );
  const numericFields = allFields.filter(
    (f) =>
      f.type === 'number' ||
      f.type === 'currency' ||
      f.type === 'rollup' ||
      f.type === 'count' ||
      f.type === 'formula'
  );

  const resolvedGroupFieldId = kanbanCfg.groupFieldId ?? view.kanbanGroupFieldId;
  const groupField =
    (resolvedGroupFieldId ? table.fields[resolvedGroupFieldId] : undefined) ??
    allFields.find((f) => f.type === 'singleSelect' || f.type === 'person') ??
    groupableFields[0];
  const sumField = view.kanbanSumFieldId ? table.fields[view.kanbanSumFieldId] : numericFields[0];
  const primaryField =
    (kanbanCfg.card?.titleFieldId ? table.fields[kanbanCfg.card.titleFieldId] : undefined) ??
    table.fields[table.primaryFieldId] ??
    allFields[0];

  const explicitCardFieldIds = kanbanCfg.card?.fieldIds ?? view.cardVisibleFieldIds;
  const cardFields = (
    explicitCardFieldIds?.length
      ? explicitCardFieldIds.map((fid) => table.fields[fid]).filter(Boolean)
      : allFields.filter((f) => f.id !== primaryField?.id && f.id !== groupField?.id).slice(0, 5)
  ).filter((f): f is NonNullable<typeof f> => Boolean(f));

  const columns: IKanbanColumn[] = [];
  if (groupField?.type === 'singleSelect' && groupField.config?.options?.length) {
    const usesOptionIds = rows.some((r) => {
      const rv = r.values[groupField.id];
      return groupField.config?.options?.some((o) => o.id === rv && o.id !== o.name);
    });
    for (const opt of groupField.config.options) {
      const colSetting = kanbanCfg.columnSettings?.[opt.id] ?? kanbanCfg.columnSettings?.[opt.name];
      columns.push({
        key: opt.name,
        label: colSetting?.title ?? opt.name,
        color: colSetting?.color ?? opt.color,
        assignValue: usesOptionIds ? opt.id : opt.name,
        rows: [],
      });
    }
    columns.push({
      key: '__uncategorized__',
      label: '未分类',
      color: '#94a3b8',
      assignValue: '',
      rows: [],
    });

    for (const row of rows) {
      const rawVal = row.values[groupField.id];
      const disp = row.displayValues[groupField.id] || '';
      const matchedOpt = groupField.config.options.find(
        (o) => o.id === rawVal || o.name === rawVal || o.name === disp
      );
      const target =
        (matchedOpt ? columns.find((c) => c.key === matchedOpt.name) : undefined) ??
        columns[columns.length - 1];
      target.rows.push(row);
    }
  } else if (groupField) {
    const map = new Map<string, IKanbanColumn>();
    for (const row of rows) {
      const disp = row.displayValues[groupField.id] || '未分配';
      const existing = map.get(disp);
      if (existing) {
        existing.rows.push(row);
      } else {
        map.set(disp, {
          key: disp,
          label: disp,
          color: disp === '未分配' ? '#94a3b8' : '#2563eb',
          assignValue:
            groupField.type === 'person' || groupField.type === 'group'
              ? disp === '未分配'
                ? []
                : [{ id: `usr_${disp}`, name: disp, avatarColor: '#2563eb' }]
              : disp === '未分配'
                ? ''
                : disp,
          rows: [row],
        });
      }
    }
    columns.push(...map.values());
  } else {
    columns.push({
      key: 'all',
      label: '全部记录',
      color: '#2563eb',
      assignValue: '',
      rows,
    });
  }

  const moveRecordToColumn = (recordId: string, col: IKanbanColumn) => {
    if (!groupField) return;
    commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId,
      tableId: table.id,
      recordId,
      cells: { [groupField.id]: col.assignValue as never },
    });
  };

  return (
    <div className="univer-bases-kanban" data-testid="bases-kanban-view">
      <div className="univer-bases-subbar">
        <div className="univer-bases-inline-flex">
          <span className="univer-bases-subbar__label">分组依据:</span>
          <select
            className="univer-bases-select univer-bases-select--xs"
            value={groupField?.id ?? ''}
            onChange={(e) => {
              commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                unitId,
                tableId: table.id,
                viewId: view.id,
                patch: { kanbanGroupFieldId: e.target.value },
              });
            }}
          >
            {groupableFields.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>

          <span className="univer-bases-subbar__label" style={{ marginLeft: 12 }}>
            数值合计字段:
          </span>
          <select
            className="univer-bases-select univer-bases-select--xs"
            value={sumField?.id ?? ''}
            onChange={(e) => {
              commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                unitId,
                tableId: table.id,
                viewId: view.id,
                patch: { kanbanSumFieldId: e.target.value || undefined },
              });
            }}
          >
            <option value="">不显示合计</option>
            {numericFields.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>
        </div>
      </div>

      <div className="univer-bases-kanban__board">
        {columns.map((col, colIdx) => {
          const sumVal = sumField
            ? roundToPrecision(
                col.rows.reduce(
                  (acc, r) => acc + (toNumericValue(r.values[sumField.id]) ?? 0),
                  0
                ),
                2
              )
            : null;

          return (
            <div
              key={col.key}
              className={`univer-bases-kanban__column ${dragOverColKey === col.key ? 'is-drag-over' : ''}`}
              data-testid={`bases-kanban-col-${col.key}`}
              onDragOver={(e) => {
                e.preventDefault();
                setDragOverColKey(col.key);
              }}
              onDragLeave={() => setDragOverColKey(null)}
              onDrop={(e) => {
                e.preventDefault();
                setDragOverColKey(null);
                const recId = e.dataTransfer.getData('text/plain') || draggingRecordId;
                if (recId) {
                  moveRecordToColumn(recId, col);
                }
                setDraggingRecordId(null);
              }}
            >
              <div className="univer-bases-kanban__col-header">
                <div className="univer-bases-inline-flex">
                  <span
                    className="univer-bases-color-dot"
                    style={{ backgroundColor: col.color }}
                  />
                  <strong className="univer-bases-kanban__col-title">{col.label}</strong>
                  <span className="univer-bases-badge-count">{col.rows.length}</span>
                </div>
                {sumField && sumVal !== null && (
                  <span className="univer-bases-kanban__sum-badge" title={`${sumField.name} 合计`}>
                    Σ {sumVal.toLocaleString('en-US')}
                  </span>
                )}
              </div>

              <div className="univer-bases-kanban__cards">
                {col.rows.map((row) => (
                  <div
                    key={row.recordId}
                    className="univer-bases-kanban__card"
                    draggable
                    data-testid={`bases-kanban-card-${row.recordId}`}
                    onDragStart={(e) => {
                      setDraggingRecordId(row.recordId);
                      e.dataTransfer.setData('text/plain', row.recordId);
                    }}
                    onClick={() => selectionService.openRecordDrawer(row.recordId)}
                  >
                    <div className="univer-bases-kanban__card-top">
                        <span className="univer-bases-kanban__card-title">
                          {row.displayValues[primaryField.id] || '未命名记录'}
                        </span>
                        {(table.recordComments?.[row.recordId]?.length ?? 0) > 0 && (
                          <span
                            className="univer-bases-row-comment-badge"
                            data-testid={`bases-kanban-comment-badge-${row.recordId}`}
                          >
                            <BaseCommentIcon />
                            <span>{table.recordComments?.[row.recordId]?.length ?? 0}</span>
                          </span>
                        )}
                      <div
                        className="univer-bases-kanban__card-moves"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          className="univer-bases-icon-btn"
                          title="左移一列"
                          disabled={colIdx === 0}
                          onClick={() => {
                            if (colIdx > 0) moveRecordToColumn(row.recordId, columns[colIdx - 1]);
                          }}
                        >
                          <BaseChevronLeftIcon />
                        </button>
                        <button
                          type="button"
                          className="univer-bases-icon-btn"
                          title="右移一列"
                          disabled={colIdx >= columns.length - 1}
                          onClick={() => {
                            if (colIdx < columns.length - 1) {
                              moveRecordToColumn(row.recordId, columns[colIdx + 1]);
                            }
                          }}
                        >
                          <BaseChevronRightIcon />
                        </button>
                      </div>
                    </div>

                    <div className="univer-bases-kanban__card-meta">
                      {cardFields.map((cf) => {
                        const disp = row.displayValues[cf.id];
                        if (!disp) return null;
                        if (cf.type === 'rating') {
                          const stars = Math.round(toNumericValue(row.values[cf.id]) ?? 0);
                          return (
                            <div key={cf.id} className="univer-bases-rating-stars">
                              {Array.from({ length: cf.config?.maxRating ?? 5 }, (_, sIdx) => (
                                <BaseStarSvg key={sIdx} filled={sIdx + 1 <= stars} />
                              ))}
                            </div>
                          );
                        }
                        if (cf.type === 'progress') {
                          const pct = Math.max(
                            0,
                            Math.min(100, Math.round(toNumericValue(row.values[cf.id]) ?? 0))
                          );
                          return (
                            <div
                              key={cf.id}
                              className="univer-bases-kanban__field-line"
                              data-testid="bases-progress-bar"
                            >
                              {kanbanCfg.showFieldNames !== false && (
                                <span className="univer-bases-muted-key">{cf.name}:</span>
                              )}
                              <div
                                style={{
                                  flex: 1,
                                  height: 6,
                                  borderRadius: 3,
                                  backgroundColor: '#e2e8f0',
                                  overflow: 'hidden',
                                }}
                              >
                                <div
                                  style={{
                                    width: `${pct}%`,
                                    height: '100%',
                                    backgroundColor: pct >= 100 ? '#059669' : '#2563eb',
                                  }}
                                />
                              </div>
                              <span style={{ fontSize: 11, color: '#475569' }}>{pct}%</span>
                            </div>
                          );
                        }
                        if ((cf.type === 'link' && !isRelationalLinkField(cf)) || cf.type === 'url') {
                          const link = extractHyperlinkValue(row.values[cf.id]);
                          if (link) {
                            return (
                              <div key={cf.id} className="univer-bases-kanban__field-line">
                                {kanbanCfg.showFieldNames !== false && (
                                  <span className="univer-bases-muted-key">{cf.name}:</span>
                                )}
                                <a
                                  href={link.url}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  className="univer-bases-link-text"
                                  data-testid="bases-hyperlink-anchor"
                                  onClick={(e) => e.stopPropagation()}
                                >
                                  {link.text || link.url}
                                </a>
                              </div>
                            );
                          }
                        }
                        if (cf.type === 'date') {
                          return (
                            <span key={cf.id} className="univer-bases-meta-chip">
                              <BaseCalendarIcon />
                              <span>{disp}</span>
                            </span>
                          );
                        }
                        return (
                          <div key={cf.id} className="univer-bases-kanban__field-line">
                            {kanbanCfg.showFieldNames !== false && (
                              <span className="univer-bases-muted-key">{cf.name}:</span>
                            )}
                            <span className="univer-bases-pill univer-bases-pill--neutral">
                              {disp}
                            </span>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                ))}
              </div>

              <button
                type="button"
                className="univer-bases-kanban__add-card"
                onClick={() => {
                  commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                    unitId,
                    tableId: table.id,
                    cells: {
                      [primaryField.id]: '新卡片任务',
                      ...(groupField ? { [groupField.id]: col.assignValue as never } : {}),
                    },
                    onCreated: (rid: string) => selectionService.openRecordDrawer(rid),
                  });
                }}
              >
                <BasePlusIcon />
                <span>添加卡片</span>
              </button>
            </div>
          );
        })}
      </div>
    </div>
  );
};
