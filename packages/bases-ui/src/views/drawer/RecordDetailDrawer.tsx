import {
  DeleteBaseRecordsCommand,
  formatBaseCellValue,
  isComputedBaseField,
  resolveBaseCellValue,
  resolveLinkedRecordItems,
  toNumericValue,
  UpdateBaseRecordCommand,
} from '@yudaocode/univer-bases';
import React from 'react';
import {
  BaseCloseIcon,
  BaseFieldTypeIcon,
  BaseLinkIcon,
  BasePlusIcon,
  BaseStarSvg,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const RecordDetailDrawer: React.FC = () => {
  const { unit, snapshot, commandService, selectionService, selectionState } =
    useActiveBaseWorkspace();

  const recordId = selectionState.activeRecordDrawerId;
  if (!unit || !snapshot || !recordId) return null;

  const table = unit.getActiveTable();
  const record = table?.records[recordId];
  if (!table || !record) return null;

  const unitId = unit.getUnitId();
  const fields = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is NonNullable<typeof f> => Boolean(f));

  const updateCell = (fieldId: string, value: unknown) => {
    commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId,
      tableId: table.id,
      recordId: record.id,
      cells: { [fieldId]: value as never },
    });
  };

  const primaryField = table.fields[table.primaryFieldId] ?? fields[0];
  const recordTitle = primaryField
    ? formatBaseCellValue(
        snapshot,
        table.id,
        primaryField,
        resolveBaseCellValue(snapshot, table.id, record, primaryField)
      )
    : record.id;

  return (
    <div className="univer-bases-drawer-backdrop" onClick={() => selectionService.openRecordDrawer(null)}>
      <aside
        className="univer-bases-drawer"
        data-testid="bases-record-detail-drawer"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="univer-bases-drawer__header">
          <div>
            <span className="univer-bases-muted-key">{table.name} · 记录详情</span>
            <h3 className="univer-bases-drawer__title">{recordTitle || '未命名记录'}</h3>
          </div>
          <div className="univer-bases-inline-flex">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--danger univer-bases-btn--sm"
              onClick={() => {
                commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
                  unitId,
                  tableId: table.id,
                  recordIds: [record.id],
                });
                selectionService.openRecordDrawer(null);
              }}
            >
              <BaseTrashIcon />
              <span>删除</span>
            </button>
            <button
              type="button"
              className="univer-bases-icon-btn"
              onClick={() => selectionService.openRecordDrawer(null)}
            >
              <BaseCloseIcon />
            </button>
          </div>
        </div>

        <div className="univer-bases-drawer__body">
          {fields.map((field) => {
            const val = resolveBaseCellValue(snapshot, table.id, record, field);
            const disp = formatBaseCellValue(snapshot, table.id, field, val);

            return (
              <div key={field.id} className="univer-bases-drawer__field">
                <label className="univer-bases-form-field-label">
                  <BaseFieldTypeIcon type={field.type} />
                  <span>{field.name}</span>
                  {isComputedBaseField(field.type) && (
                    <span className="univer-bases-computed-badge">自动计算</span>
                  )}
                </label>

                {isComputedBaseField(field.type) ? (
                  <div className="univer-bases-drawer__readonly">{disp || '—'}</div>
                ) : field.type === 'checkbox' ? (
                  <label className="univer-bases-checkbox-label">
                    <input
                      type="checkbox"
                      checked={Boolean(val)}
                      onChange={(e) => updateCell(field.id, e.target.checked)}
                    />
                    <span>{val ? '已勾选' : '未勾选'}</span>
                  </label>
                ) : field.type === 'singleSelect' ? (
                  <select
                    className="univer-bases-select"
                    value={String(val ?? '')}
                    onChange={(e) => updateCell(field.id, e.target.value)}
                  >
                    <option value="">-- 未选择 --</option>
                    {(field.config?.options ?? []).map((opt) => (
                      <option key={opt.id} value={opt.name}>
                        {opt.name}
                      </option>
                    ))}
                  </select>
                ) : field.type === 'multiSelect' ? (
                  <div className="univer-bases-tag-wrap">
                    {(field.config?.options ?? []).map((opt) => {
                      const arr = Array.isArray(val) ? val.map(String) : [];
                      const active = arr.includes(opt.name);
                      return (
                        <label key={opt.id} className="univer-bases-checkbox-label">
                          <input
                            type="checkbox"
                            checked={active}
                            onChange={() => {
                              const next = active
                                ? arr.filter((v) => v !== opt.name)
                                : [...arr, opt.name];
                              updateCell(field.id, next);
                            }}
                          />
                          <span>{opt.name}</span>
                        </label>
                      );
                    })}
                  </div>
                ) : field.type === 'rating' ? (
                  <div className="univer-bases-rating-stars">
                    {Array.from(
                      { length: field.config?.maxRating ?? 5 },
                      (_, idx) => (
                        <BaseStarSvg
                          key={idx}
                          filled={idx + 1 <= Math.round(toNumericValue(val) ?? 0)}
                          onClick={() => updateCell(field.id, idx + 1)}
                        />
                      )
                    )}
                  </div>
                ) : field.type === 'link' ? (
                  <div className="univer-bases-link-cell">
                    {resolveLinkedRecordItems(snapshot, record, field).map((item) => (
                      <span key={item.id} className="univer-bases-link-chip">
                        <BaseLinkIcon />
                        <span>{item.title}</span>
                      </span>
                    ))}
                    {field.config?.linkedTableId && (
                      <button
                        type="button"
                        className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                        onClick={() => {
                          selectionService.openLinkPicker({
                            tableId: table.id,
                            recordId: record.id,
                            fieldId: field.id,
                            linkedTableId: field.config!.linkedTableId!,
                            allowMultiple: field.config?.allowMultiple !== false,
                          });
                        }}
                      >
                        <BasePlusIcon />
                        <span>配置关联记录</span>
                      </button>
                    )}
                  </div>
                ) : field.type === 'date' ? (
                  <input
                    type="date"
                    className="univer-bases-input"
                    value={typeof val === 'string' ? val.slice(0, 10) : ''}
                    onChange={(e) => updateCell(field.id, e.target.value)}
                  />
                ) : (
                  <input
                    type="text"
                    className="univer-bases-input"
                    value={disp}
                    onChange={(e) => {
                      const raw = e.target.value;
                      if (
                        field.type === 'number' ||
                        field.type === 'currency' ||
                        field.type === 'percent'
                      ) {
                        updateCell(field.id, toNumericValue(raw) ?? raw);
                      } else {
                        updateCell(field.id, raw);
                      }
                    }}
                  />
                )}
              </div>
            );
          })}
        </div>

        <div className="univer-bases-drawer__footer">
          <span>创建时间: {record.createdTime}</span>
          <span>最后更新: {record.lastModifiedTime}</span>
        </div>
      </aside>
    </div>
  );
};
