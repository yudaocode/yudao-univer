import {
  DeleteBaseAutomationRuleCommand,
  type IBaseAutomationRunLog,
  normalizeAutomationSteps,
  ToggleBaseAutomationRuleCommand,
  TriggerBaseAutomationCommand,
  UpdateBaseTableCommand,
} from '@yudaocode/univer-bases';
import React from 'react';
import {
  BaseBoltIcon,
  BaseEditIcon,
  BaseFieldTypeIcon,
  BasePlayIcon,
  BasePlusIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const BasesInspectorPanel: React.FC = () => {
  const { unit, snapshot, commandService, selectionService, uiState, uiStateService } =
    useActiveBaseWorkspace();
  if (!unit || !snapshot) return null;

  const activeTable = unit.getActiveTable();
  if (!activeTable) return null;
  const unitId = unit.getUnitId();
  const disableEdit = Boolean(uiState?.disableEdit);
  const configuringFieldId = uiState?.configuringFieldId ?? null;

  const fields = activeTable.fieldOrder
    .map((fid) => activeTable.fields[fid])
    .filter((f): f is NonNullable<typeof f> => Boolean(f));

  const rules = snapshot.automations ?? [];
  const recentLogs = [...(snapshot.automationLogs ?? [])].reverse().slice(0, 8);

  return (
    <div className="univer-bases-inspector" data-testid="bases-inspector-panel">
      <section className="univer-bases-inspector__section">
        <h4>当前数据表属性</h4>
        <div className="univer-bases-form-row">
          <label>数据表名称</label>
          <input
            type="text"
            className="univer-bases-input"
            disabled={disableEdit}
            value={activeTable.name}
            onChange={(e) => {
              if (disableEdit) return;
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
            disabled={disableEdit}
            value={activeTable.description ?? ''}
            onChange={(e) => {
              if (disableEdit) return;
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
          {fields.map((f) => {
            const isFocused = configuringFieldId === f.id;
            return (
              <div
                key={f.id}
                className={`univer-bases-inspector__field-item ${isFocused ? 'is-active' : ''}`}
                data-testid={`bases-inspector-field-${f.id}`}
                data-configuring={isFocused || undefined}
                onClick={() => {
                  if (!disableEdit) {
                    uiStateService?.setConfiguringFieldId(isFocused ? null : f.id);
                  }
                }}
              >
                <div className="univer-bases-inline-flex">
                  <BaseFieldTypeIcon type={f.type} />
                  <span>{f.name}</span>
                </div>
                <span className="univer-bases-pill univer-bases-pill--neutral">{f.type}</span>
              </div>
            );
          })}
        </div>
      </section>

      <section className="univer-bases-inspector__section">
        <div
          className="univer-bases-inline-flex"
          style={{ justifyContent: 'space-between', width: '100%', marginBottom: 8 }}
        >
          <h4 style={{ margin: 0 }}>自动化触发规则 ({rules.length})</h4>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
            data-testid="bases-new-automation-btn"
            onClick={() => selectionService.openAutomationBuilder(null)}
          >
            <BasePlusIcon />
            <span>新建自动化流程</span>
          </button>
        </div>

        {rules.length === 0 ? (
          <p className="univer-bases-muted-key">暂无自动化规则</p>
        ) : (
          <div className="univer-bases-inspector__field-list">
            {rules.map((rule) => {
              const stepCount = normalizeAutomationSteps(rule).length;
              return (
                <div
                  key={rule.id}
                  className="univer-bases-inspector__auto-card"
                  data-testid={`bases-inspector-auto-${rule.id}`}
                >
                  <div
                    className="univer-bases-inline-flex"
                    style={{ justifyContent: 'space-between', width: '100%' }}
                  >
                    <div className="univer-bases-inline-flex">
                      <BaseBoltIcon />
                      <strong>{rule.name}</strong>
                    </div>
                    <label className="univer-bases-checkbox-label">
                      <input
                        type="checkbox"
                        checked={rule.enabled}
                        onChange={(e) => {
                          commandService.syncExecuteCommand(
                            ToggleBaseAutomationRuleCommand.id,
                            {
                              unitId,
                              ruleId: rule.id,
                              enabled: e.target.checked,
                            }
                          );
                        }}
                      />
                      <span>{rule.enabled ? '已启用' : '已停用'}</span>
                    </label>
                  </div>

                  <span className="univer-bases-muted-key">
                    触发器: {rule.trigger} → 共 {stepCount} 个动作步骤
                  </span>

                  <div className="univer-bases-inline-flex" style={{ marginTop: 4 }}>
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      onClick={() => selectionService.openAutomationBuilder(rule.id)}
                    >
                      <BaseEditIcon />
                      <span>编辑</span>
                    </button>
                    <button
                      type="button"
                      className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                      onClick={() => {
                        commandService.syncExecuteCommand(
                          TriggerBaseAutomationCommand.id,
                          {
                            unitId,
                            ruleId: rule.id,
                            tableId: rule.tableId,
                            onExecuted: (logs: IBaseAutomationRunLog[]) => {
                              const latest = logs[logs.length - 1];
                              selectionService.notifyToast(
                                latest
                                  ? `试运行 [${rule.name}]：${latest.summary}`
                                  : `已触发试运行 [${rule.name}]`
                              );
                            },
                          }
                        );
                      }}
                    >
                      <BasePlayIcon />
                      <span>立即试运行</span>
                    </button>
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      title="删除自动化规则"
                      onClick={() => {
                        commandService.syncExecuteCommand(
                          DeleteBaseAutomationRuleCommand.id,
                          {
                            unitId,
                            ruleId: rule.id,
                          }
                        );
                      }}
                    >
                      <BaseTrashIcon />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      <section className="univer-bases-inspector__section" data-testid="bases-inspector-logs">
        <h4>执行日志 ({snapshot.automationLogs?.length ?? 0})</h4>
        {recentLogs.length === 0 ? (
          <p className="univer-bases-muted-key">暂无执行记录</p>
        ) : (
          <div className="univer-bases-inspector__field-list">
            {recentLogs.map((log) => (
              <div key={log.id} className="univer-bases-inspector__auto-card">
                <div
                  className="univer-bases-inline-flex"
                  style={{ justifyContent: 'space-between', width: '100%' }}
                >
                  <strong>{log.ruleName}</strong>
                  <span className="univer-bases-pill univer-bases-pill--neutral">
                    {log.status} · {log.executedSteps}步
                  </span>
                </div>
                <span className="univer-bases-muted-key">{log.summary}</span>
              </div>
            ))}
          </div>
        )}
      </section>
    </div>
  );
};
