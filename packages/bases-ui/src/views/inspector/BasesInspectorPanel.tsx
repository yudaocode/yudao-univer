import { UpdateBaseTableCommand } from '@yudaocode/univer-bases';
import React from 'react';
import { BaseFieldTypeIcon } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const BasesInspectorPanel: React.FC = () => {
  const { unit, snapshot, commandService } = useActiveBaseWorkspace();
  if (!unit || !snapshot) return null;

  const activeTable = unit.getActiveTable();
  if (!activeTable) return null;
  const unitId = unit.getUnitId();

  const fields = activeTable.fieldOrder
    .map((fid) => activeTable.fields[fid])
    .filter((f): f is NonNullable<typeof f> => Boolean(f));

  return (
    <div className="univer-bases-inspector" data-testid="bases-inspector-panel">
      <section className="univer-bases-inspector__section">
        <h4>当前数据表属性</h4>
        <div className="univer-bases-form-row">
          <label>数据表名称</label>
          <input
            type="text"
            className="univer-bases-input"
            value={activeTable.name}
            onChange={(e) => {
              commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
                unitId,
                tableId: activeTable.id,
                patch: { name: e.target.value },
              });
            }}
          />
        </div>
        <div className="univer-bases-form-row">
          <label>业务描述</label>
          <textarea
            className="univer-bases-textarea"
            rows={2}
            value={activeTable.description ?? ''}
            onChange={(e) => {
              commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
                unitId,
                tableId: activeTable.id,
                patch: { description: e.target.value },
              });
            }}
          />
        </div>
      </section>

      <section className="univer-bases-inspector__section">
        <h4>字段模型清单 ({fields.length})</h4>
        <div className="univer-bases-inspector__field-list">
          {fields.map((f) => (
            <div key={f.id} className="univer-bases-inspector__field-item">
              <div className="univer-bases-inline-flex">
                <BaseFieldTypeIcon type={f.type} />
                <span>{f.name}</span>
              </div>
              <span className="univer-bases-pill univer-bases-pill--neutral">{f.type}</span>
            </div>
          ))}
        </div>
      </section>

      <section className="univer-bases-inspector__section">
        <h4>自动化触发规则 ({snapshot.automations?.length ?? 0})</h4>
        {(snapshot.automations ?? []).length === 0 ? (
          <p className="univer-bases-muted-key">暂无自动化规则</p>
        ) : (
          (snapshot.automations ?? []).map((rule) => (
            <div key={rule.id} className="univer-bases-inspector__auto-card">
              <strong>{rule.name}</strong>
              <span className="univer-bases-muted-key">
                触发器: {rule.trigger} → 动作: {rule.action}
              </span>
            </div>
          ))
        )}
      </section>
    </div>
  );
};
