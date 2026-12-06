import { generateRandomId } from '@univerjs/core';
import {
  type BaseAutomationStepType,
  type BaseAutomationTriggerType,
  type BaseFilterConjunction,
  type BaseFilterOperator,
  type IBaseAutomationRule,
  type IBaseAutomationRunLog,
  type IBaseAutomationStep,
  type IBaseFilterRule,
  normalizeAutomationSteps,
  SaveBaseAutomationRuleCommand,
  TriggerBaseAutomationCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseBoltIcon,
  BaseCloseIcon,
  BasePlayIcon,
  BasePlusIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const TRIGGER_OPTIONS: Array<{ value: BaseAutomationTriggerType; label: string }> = [
  { value: 'recordCreated', label: '当新建记录时 (recordCreated)' },
  { value: 'recordUpdated', label: '当记录更新时 (recordUpdated)' },
  { value: 'fieldChanged', label: '当指定字段变更时 (fieldChanged)' },
  { value: 'conditionMatched', label: '当记录满足条件时 (conditionMatched)' },
  { value: 'scheduled', label: '定时周期触发 (scheduled)' },
  { value: 'webhookReceived', label: '收到外部 Webhook 回调时 (webhookReceived)' },
];

const OPERATOR_OPTIONS: Array<{ value: BaseFilterOperator; label: string }> = [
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

const STEP_TYPE_LABELS: Record<BaseAutomationStepType, string> = {
  updateRecord: '修改记录',
  createLinkedRecord: '新建关联记录',
  evaluateTransform: '公式派生转换',
  ifElse: 'If/Else 条件分支',
  loopRecords: '循环处理记录',
  httpWebhook: '发送 Webhook',
  notify: '发送消息通知',
};

export const AutomationBuilderModal: React.FC = () => {
  const { unit, snapshot, commandService, selectionService, selectionState } =
    useActiveBaseWorkspace();

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const activeTable = unit.getActiveTable();
  const tables = snapshot.tableOrder
    .map((tid) => snapshot.tables[tid])
    .filter((t): t is NonNullable<typeof t> => Boolean(t));

  const editingRule: IBaseAutomationRule | undefined = selectionState.editingAutomationRuleId
    ? (snapshot.automations ?? []).find((r) => r.id === selectionState.editingAutomationRuleId)
    : undefined;

  const defaultTableId = editingRule?.tableId ?? activeTable?.id ?? tables[0]?.id ?? '';
  const initialDefaultFieldId =
    snapshot.tables[defaultTableId]?.fieldOrder[0] ?? '';

  const [activeTab, setActiveTab] = useState<'pipeline' | 'logs'>('pipeline');
  const [name, setName] = useState(editingRule?.name ?? '多步业务自动化流水线');
  const [tableId, setTableId] = useState(defaultTableId);
  const [enabled, setEnabled] = useState(editingRule?.enabled ?? true);
  const [trigger, setTrigger] = useState<BaseAutomationTriggerType>(
    editingRule?.trigger === 'fieldMatches'
      ? 'fieldChanged'
      : editingRule?.trigger ?? 'recordCreated'
  );
  const [triggerFieldIds, setTriggerFieldIds] = useState<string[]>(
    editingRule?.triggerFieldIds ??
      (editingRule?.triggerFieldId ? [editingRule.triggerFieldId] : [])
  );
  const [scheduleCron, setScheduleCron] = useState(editingRule?.scheduleCron ?? '0 9 * * 1-5');
  const [conditionConjunction, setConditionConjunction] = useState<BaseFilterConjunction>(
    editingRule?.conditionConjunction ?? 'and'
  );
  const [conditions, setConditions] = useState<IBaseFilterRule[]>(
    editingRule?.conditions ?? []
  );
  const [steps, setSteps] = useState<IBaseAutomationStep[]>(() => {
    if (editingRule) {
      const normalized = normalizeAutomationSteps(editingRule);
      if (normalized.length > 0) return normalized;
    }
    return [
      {
        id: `stp_${generateRandomId(5)}`,
        type: 'updateRecord',
        fieldUpdates: initialDefaultFieldId ? { [initialDefaultFieldId]: '{' + (snapshot.tables[defaultTableId]?.fields[initialDefaultFieldId]?.name ?? '标题') + '}' } : {},
      },
    ];
  });

  const currentTable = snapshot.tables[tableId] ?? tables[0];
  const currentFields = currentTable
    ? currentTable.fieldOrder
        .map((fid) => currentTable.fields[fid])
        .filter((f): f is NonNullable<typeof f> => Boolean(f))
    : [];

  const closeModal = () => {
    selectionService.openModal(null);
  };

  const addStep = (type: BaseAutomationStepType) => {
    const firstFid = currentFields[0]?.id ?? '';
    const otherTable = tables.find((t) => t.id !== tableId) ?? currentTable;
    const otherPrimaryFid = otherTable?.primaryFieldId ?? '';

    let newStep: IBaseAutomationStep;
    switch (type) {
      case 'updateRecord':
        newStep = {
          id: `stp_${generateRandomId(5)}`,
          type: 'updateRecord',
          fieldUpdates: firstFid ? { [firstFid]: '已自动处理' } : {},
        };
        break;
      case 'createLinkedRecord':
        newStep = {
          id: `stp_${generateRandomId(5)}`,
          type: 'createLinkedRecord',
          targetTableId: otherTable?.id ?? tableId,
          recordCells: otherPrimaryFid
            ? { [otherPrimaryFid]: `[自动关联] {${currentFields[0]?.name ?? '标题'}}` }
            : {},
        };
        break;
      case 'ifElse':
        newStep = {
          id: `stp_${generateRandomId(5)}`,
          type: 'ifElse',
          conditions: firstFid
            ? [{ id: `cnd_${generateRandomId(4)}`, fieldId: firstFid, operator: 'isNotEmpty' }]
            : [],
          thenSteps: [
            {
              id: `stp_${generateRandomId(4)}`,
              type: 'updateRecord',
              fieldUpdates: firstFid ? { [firstFid]: '分支通过' } : {},
            },
          ],
          elseSteps: [],
        };
        break;
      case 'loopRecords':
        newStep = {
          id: `stp_${generateRandomId(5)}`,
          type: 'loopRecords',
          loopTableId: tableId,
          loopConditions: [],
          loopSteps: [
            {
              id: `stp_${generateRandomId(4)}`,
              type: 'updateRecord',
              fieldUpdates: firstFid ? { [firstFid]: '批量更新项' } : {},
            },
          ],
        };
        break;
      case 'httpWebhook':
      default:
        newStep = {
          id: `stp_${generateRandomId(5)}`,
          type: 'httpWebhook',
          webhookMethod: 'POST',
          webhookUrl: 'https://api.example.com/webhooks/bases-sync',
          webhookBodyTemplate: `{"recordId": "{recordId}", "title": "{${currentFields[0]?.name ?? '标题'}}"}`,
        };
        break;
    }

    setSteps((prev) => [...prev, newStep]);
  };

  const updateStepAt = (idx: number, patch: Partial<IBaseAutomationStep>) => {
    setSteps((prev) => prev.map((s, i) => (i === idx ? { ...s, ...patch } : s)));
  };

  const buildRulePayload = (): Omit<IBaseAutomationRule, 'id'> & { id?: string } => ({
    ...(editingRule?.id ? { id: editingRule.id } : {}),
    name: name.trim() || '未命名自动化流程',
    tableId,
    enabled,
    trigger,
    triggerFieldIds: trigger === 'fieldChanged' ? triggerFieldIds : undefined,
    scheduleCron: trigger === 'scheduled' ? scheduleCron : undefined,
    conditionConjunction,
    conditions,
    steps,
  });

  const handleSave = () => {
    commandService.syncExecuteCommand(SaveBaseAutomationRuleCommand.id, {
      unitId,
      rule: buildRulePayload(),
      onSaved: () => {
        selectionService.notifyToast(`已保存自动化流程「${name.trim() || '未命名流程'}」`);
      },
    });
    closeModal();
  };

  const handleSaveAndDryRun = () => {
    let savedId = editingRule?.id ?? '';
    const ok = commandService.syncExecuteCommand(SaveBaseAutomationRuleCommand.id, {
      unitId,
      rule: buildRulePayload(),
      onSaved: (rid: string) => {
        savedId = rid;
      },
    });
    if (ok && savedId) {
      commandService.syncExecuteCommand(TriggerBaseAutomationCommand.id, {
        unitId,
        ruleId: savedId,
        tableId,
        onExecuted: (logs: IBaseAutomationRunLog[]) => {
          const latest = logs[logs.length - 1];
          selectionService.notifyToast(
            latest
              ? `试运行完成 [${latest.status}]：${latest.summary}`
              : '试运行已执行'
          );
        },
      });
      setActiveTab('logs');
    }
  };

  const logs = [...(snapshot.automationLogs ?? [])].reverse();

  return (
    <div className="univer-bases-modal-backdrop" onClick={closeModal}>
      <div
        className="univer-bases-modal univer-bases-modal--automation"
        data-testid="bases-automation-builder-modal"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="univer-bases-popover__header">
          <div className="univer-bases-inline-flex">
            <BaseBoltIcon />
            <strong>
              {editingRule ? `编辑自动化流程 · ${editingRule.name}` : '新建可视化多步自动化流程'}
            </strong>
          </div>
          <div className="univer-bases-inline-flex">
            <div className="univer-bases-segmented" role="tablist">
              <button
                type="button"
                className={`univer-bases-segmented__item ${activeTab === 'pipeline' ? 'is-active' : ''}`}
                onClick={() => setActiveTab('pipeline')}
              >
                流程编排
              </button>
              <button
                type="button"
                className={`univer-bases-segmented__item ${activeTab === 'logs' ? 'is-active' : ''}`}
                data-testid="bases-auto-modal-logs-tab"
                onClick={() => setActiveTab('logs')}
              >
                执行日志 ({logs.length})
              </button>
            </div>
            <button type="button" className="univer-bases-icon-btn" onClick={closeModal}>
              <BaseCloseIcon />
            </button>
          </div>
        </div>

        {activeTab === 'logs' ? (
          <div className="univer-bases-auto-logs-panel" data-testid="bases-auto-modal-logs-list">
            {logs.length === 0 ? (
              <div className="univer-bases-empty-hint">
                暂无自动化运行日志，可点击下方「立即试运行」验证流水线效果
              </div>
            ) : (
              logs.map((log) => (
                <div key={log.id} className="univer-bases-auto-log-item">
                  <div className="univer-bases-inline-flex" style={{ justifyContent: 'space-between', width: '100%' }}>
                    <div className="univer-bases-inline-flex">
                      <span
                        className={`univer-bases-pill ${
                          log.status === 'success'
                            ? 'univer-bases-auto-status--success'
                            : log.status === 'error'
                              ? 'univer-bases-auto-status--error'
                              : 'univer-bases-pill--neutral'
                        }`}
                      >
                        {log.status === 'success'
                          ? '成功'
                          : log.status === 'error'
                            ? '异常'
                            : '已跳过'}
                      </span>
                      <strong>{log.ruleName}</strong>
                      <span className="univer-bases-muted-key">
                        执行 {log.executedSteps} 步
                      </span>
                    </div>
                    <span className="univer-bases-muted-key">{log.timestamp}</span>
                  </div>
                  <div className="univer-bases-muted-key">{log.summary}</div>
                </div>
              ))
            )}
          </div>
        ) : (
          <div className="univer-bases-auto-builder-body">
            {/* Header Info */}
            <div className="univer-bases-auto-grid-2">
              <div className="univer-bases-form-row">
                <label>自动化流程名称</label>
                <input
                  type="text"
                  className="univer-bases-input"
                  data-testid="bases-auto-name-input"
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                />
              </div>
              <div className="univer-bases-form-row">
                <label>监听目标数据表</label>
                <div className="univer-bases-inline-flex">
                  <select
                    className="univer-bases-select"
                    value={tableId}
                    onChange={(e) => {
                      setTableId(e.target.value);
                      setTriggerFieldIds([]);
                    }}
                  >
                    {tables.map((t) => (
                      <option key={t.id} value={t.id}>
                        {t.name}
                      </option>
                    ))}
                  </select>
                  <label className="univer-bases-checkbox-label">
                    <input
                      type="checkbox"
                      checked={enabled}
                      onChange={(e) => setEnabled(e.target.checked)}
                    />
                    <span>启用</span>
                  </label>
                </div>
              </div>
            </div>

            {/* Stage 1: Trigger */}
            <div className="univer-bases-auto-stage-card">
              <div className="univer-bases-auto-stage-title">1. 触发器 (Trigger)</div>
              <div className="univer-bases-form-row">
                <select
                  className="univer-bases-select"
                  data-testid="bases-auto-trigger-select"
                  value={trigger}
                  onChange={(e) => setTrigger(e.target.value as BaseAutomationTriggerType)}
                >
                  {TRIGGER_OPTIONS.map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </div>

              {trigger === 'fieldChanged' && (
                <div className="univer-bases-form-row" style={{ marginTop: 8 }}>
                  <label>选择监听变更的字段（不选则任意字段变更均触发）</label>
                  <div className="univer-bases-tag-wrap">
                    {currentFields.map((f) => {
                      const checked = triggerFieldIds.includes(f.id);
                      return (
                        <label key={f.id} className="univer-bases-checkbox-label">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => {
                              setTriggerFieldIds((prev) =>
                                checked
                                  ? prev.filter((id) => id !== f.id)
                                  : [...prev, f.id]
                              );
                            }}
                          />
                          <span>{f.name}</span>
                        </label>
                      );
                    })}
                  </div>
                </div>
              )}

              {trigger === 'scheduled' && (
                <div className="univer-bases-form-row" style={{ marginTop: 8 }}>
                  <label>Cron 周期表达式</label>
                  <input
                    type="text"
                    className="univer-bases-input"
                    value={scheduleCron}
                    onChange={(e) => setScheduleCron(e.target.value)}
                  />
                </div>
              )}
            </div>

            {/* Stage 2: Filter Conditions */}
            <div className="univer-bases-auto-stage-card">
              <div className="univer-bases-inline-flex" style={{ justifyContent: 'space-between', width: '100%' }}>
                <span className="univer-bases-auto-stage-title">2. 触发准入条件 (Conditions)</span>
                <div className="univer-bases-inline-flex">
                  <select
                    className="univer-bases-select univer-bases-select--xs"
                    value={conditionConjunction}
                    onChange={(e) =>
                      setConditionConjunction(e.target.value as BaseFilterConjunction)
                    }
                  >
                    <option value="and">满足全部 (AND)</option>
                    <option value="or">满足任一 (OR)</option>
                  </select>
                  <button
                    type="button"
                    className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                    onClick={() => {
                      const f0 = currentFields[0];
                      if (!f0) return;
                      setConditions((prev) => [
                        ...prev,
                        {
                          id: `acnd_${generateRandomId(5)}`,
                          fieldId: f0.id,
                          operator: 'is',
                          value: '',
                        },
                      ]);
                    }}
                  >
                    <BasePlusIcon />
                    <span>添加条件</span>
                  </button>
                </div>
              </div>

              {conditions.length > 0 && (
                <div className="univer-bases-rule-list" style={{ marginTop: 8 }}>
                  {conditions.map((cnd) => (
                    <div key={cnd.id} className="univer-bases-rule-row">
                      <select
                        className="univer-bases-select"
                        value={cnd.fieldId}
                        onChange={(e) =>
                          setConditions((prev) =>
                            prev.map((c) =>
                              c.id === cnd.id ? { ...c, fieldId: e.target.value } : c
                            )
                          )
                        }
                      >
                        {currentFields.map((f) => (
                          <option key={f.id} value={f.id}>
                            {f.name}
                          </option>
                        ))}
                      </select>
                      <select
                        className="univer-bases-select univer-bases-select--xs"
                        value={cnd.operator}
                        onChange={(e) =>
                          setConditions((prev) =>
                            prev.map((c) =>
                              c.id === cnd.id
                                ? { ...c, operator: e.target.value as BaseFilterOperator }
                                : c
                            )
                          )
                        }
                      >
                        {OPERATOR_OPTIONS.map((op) => (
                          <option key={op.value} value={op.value}>
                            {op.label}
                          </option>
                        ))}
                      </select>
                      {cnd.operator !== 'isEmpty' && cnd.operator !== 'isNotEmpty' && (
                        <input
                          type="text"
                          className="univer-bases-input"
                          placeholder="条件值..."
                          value={String(cnd.value ?? '')}
                          onChange={(e) =>
                            setConditions((prev) =>
                              prev.map((c) =>
                                c.id === cnd.id ? { ...c, value: e.target.value } : c
                              )
                            )
                          }
                        />
                      )}
                      <button
                        type="button"
                        className="univer-bases-icon-btn"
                        onClick={() =>
                          setConditions((prev) => prev.filter((c) => c.id !== cnd.id))
                        }
                      >
                        <BaseTrashIcon />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>

            {/* Stage 3: Multi-Step Pipeline */}
            <div className="univer-bases-auto-stage-card">
              <div className="univer-bases-auto-stage-title">
                3. 多步执行动作流水线 ({steps.length} 个步骤)
              </div>

              <div className="univer-bases-auto-step-list">
                {steps.map((step, idx) => {
                  const targetTbl = step.targetTableId
                    ? snapshot.tables[step.targetTableId]
                    : currentTable;
                  const targetTblFields = targetTbl
                    ? targetTbl.fieldOrder
                        .map((fid) => targetTbl.fields[fid])
                        .filter(Boolean)
                    : [];

                  const updateEntries = Object.entries(step.fieldUpdates ?? {});
                  const firstUpdateFid = updateEntries[0]?.[0] ?? currentFields[0]?.id ?? '';
                  const firstUpdateVal = String(updateEntries[0]?.[1] ?? '');

                  const createEntries = Object.entries(step.recordCells ?? {});
                  const firstCreateFid = createEntries[0]?.[0] ?? targetTblFields[0]?.id ?? '';
                  const firstCreateVal = String(createEntries[0]?.[1] ?? '');

                  const ifCond = step.conditions?.[0];

                  return (
                    <div
                      key={step.id}
                      className="univer-bases-auto-step-card"
                      data-testid={`bases-auto-step-${idx}`}
                    >
                      <div className="univer-bases-inline-flex" style={{ justifyContent: 'space-between', width: '100%' }}>
                        <div className="univer-bases-inline-flex">
                          <span className="univer-bases-badge-count">{idx + 1}</span>
                          <strong>{STEP_TYPE_LABELS[step.type] ?? step.type}</strong>
                        </div>
                        <button
                          type="button"
                          className="univer-bases-icon-btn"
                          onClick={() =>
                            setSteps((prev) => prev.filter((_, i) => i !== idx))
                          }
                        >
                          <BaseTrashIcon />
                        </button>
                      </div>

                      {step.type === 'updateRecord' && (
                        <div className="univer-bases-rule-row" style={{ marginTop: 6 }}>
                          <select
                            className="univer-bases-select"
                            value={firstUpdateFid}
                            onChange={(e) =>
                              updateStepAt(idx, {
                                fieldUpdates: { [e.target.value]: firstUpdateVal },
                              })
                            }
                          >
                            {currentFields.map((f) => (
                              <option key={f.id} value={f.id}>
                                {f.name}
                              </option>
                            ))}
                          </select>
                          <input
                            type="text"
                            className="univer-bases-input"
                            placeholder="写入值，支持 {字段名} 或 =公式..."
                            value={firstUpdateVal}
                            onChange={(e) =>
                              updateStepAt(idx, {
                                fieldUpdates: { [firstUpdateFid]: e.target.value },
                              })
                            }
                          />
                        </div>
                      )}

                      {step.type === 'createLinkedRecord' && (
                        <div className="univer-bases-rule-list" style={{ marginTop: 6 }}>
                          <div className="univer-bases-rule-row">
                            <span className="univer-bases-muted-key">目标表:</span>
                            <select
                              className="univer-bases-select"
                              value={step.targetTableId ?? ''}
                              onChange={(e) =>
                                updateStepAt(idx, { targetTableId: e.target.value })
                              }
                            >
                              {tables.map((t) => (
                                <option key={t.id} value={t.id}>
                                  {t.name}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div className="univer-bases-rule-row">
                            <select
                              className="univer-bases-select"
                              value={firstCreateFid}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  recordCells: { [e.target.value]: firstCreateVal },
                                })
                              }
                            >
                              {targetTblFields.map((f) => (
                                <option key={f.id} value={f.id}>
                                  {f.name}
                                </option>
                              ))}
                            </select>
                            <input
                              type="text"
                              className="univer-bases-input"
                              placeholder="关联新记录标题/模板，如 {任务标题}..."
                              value={firstCreateVal}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  recordCells: { [firstCreateFid]: e.target.value },
                                })
                              }
                            />
                          </div>
                        </div>
                      )}

                      {step.type === 'ifElse' && (
                        <div className="univer-bases-rule-list" style={{ marginTop: 6 }}>
                          <div className="univer-bases-rule-row">
                            <span className="univer-bases-muted-key">若:</span>
                            <select
                              className="univer-bases-select"
                              value={ifCond?.fieldId ?? currentFields[0]?.id ?? ''}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  conditions: [
                                    {
                                      id: ifCond?.id ?? `ifc_${generateRandomId(4)}`,
                                      fieldId: e.target.value,
                                      operator: ifCond?.operator ?? 'is',
                                      value: ifCond?.value ?? '',
                                    },
                                  ],
                                })
                              }
                            >
                              {currentFields.map((f) => (
                                <option key={f.id} value={f.id}>
                                  {f.name}
                                </option>
                              ))}
                            </select>
                            <select
                              className="univer-bases-select univer-bases-select--xs"
                              value={ifCond?.operator ?? 'is'}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  conditions: [
                                    {
                                      id: ifCond?.id ?? `ifc_${generateRandomId(4)}`,
                                      fieldId: ifCond?.fieldId ?? currentFields[0]?.id ?? '',
                                      operator: e.target.value as BaseFilterOperator,
                                      value: ifCond?.value ?? '',
                                    },
                                  ],
                                })
                              }
                            >
                              {OPERATOR_OPTIONS.map((op) => (
                                <option key={op.value} value={op.value}>
                                  {op.label}
                                </option>
                              ))}
                            </select>
                            <input
                              type="text"
                              className="univer-bases-input"
                              placeholder="比较值..."
                              value={String(ifCond?.value ?? '')}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  conditions: [
                                    {
                                      id: ifCond?.id ?? `ifc_${generateRandomId(4)}`,
                                      fieldId: ifCond?.fieldId ?? currentFields[0]?.id ?? '',
                                      operator: ifCond?.operator ?? 'is',
                                      value: e.target.value,
                                    },
                                  ],
                                })
                              }
                            />
                          </div>
                          <div className="univer-bases-muted-key">
                            满足条件执行 Then 分支 ({step.thenSteps?.length ?? 0} 步) / 否则执行 Else 分支 ({step.elseSteps?.length ?? 0} 步)
                          </div>
                        </div>
                      )}

                      {step.type === 'httpWebhook' && (
                        <div className="univer-bases-rule-list" style={{ marginTop: 6 }}>
                          <div className="univer-bases-rule-row">
                            <select
                              className="univer-bases-select univer-bases-select--xs"
                              value={step.webhookMethod ?? 'POST'}
                              onChange={(e) =>
                                updateStepAt(idx, {
                                  webhookMethod: e.target.value as 'POST' | 'GET' | 'PUT',
                                })
                              }
                            >
                              <option value="POST">POST</option>
                              <option value="PUT">PUT</option>
                              <option value="GET">GET</option>
                            </select>
                            <input
                              type="text"
                              className="univer-bases-input"
                              placeholder="https://api.example.com/webhook"
                              value={step.webhookUrl ?? ''}
                              onChange={(e) =>
                                updateStepAt(idx, { webhookUrl: e.target.value })
                              }
                            />
                          </div>
                          <textarea
                            className="univer-bases-textarea"
                            rows={2}
                            placeholder='JSON 请求体模板，支持 {字段名} 变量'
                            value={
                              typeof step.webhookBodyTemplate === 'string'
                                ? step.webhookBodyTemplate
                                : JSON.stringify(step.webhookBodyTemplate ?? {})
                            }
                            onChange={(e) =>
                              updateStepAt(idx, { webhookBodyTemplate: e.target.value })
                            }
                          />
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>

              <div className="univer-bases-inline-flex" style={{ marginTop: 10, flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                  onClick={() => addStep('updateRecord')}
                >
                  <BasePlusIcon />
                  <span>修改记录</span>
                </button>
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                  onClick={() => addStep('createLinkedRecord')}
                >
                  <BasePlusIcon />
                  <span>新建关联记录</span>
                </button>
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                  onClick={() => addStep('ifElse')}
                >
                  <BasePlusIcon />
                  <span>If/Else 分支</span>
                </button>
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                  onClick={() => addStep('httpWebhook')}
                >
                  <BasePlusIcon />
                  <span>发送 Webhook</span>
                </button>
              </div>
            </div>
          </div>
        )}

        <div className="univer-bases-popover__footer">
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            data-testid="bases-auto-dry-run-btn"
            onClick={handleSaveAndDryRun}
          >
            <BasePlayIcon />
            <span>立即试运行</span>
          </button>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
            data-testid="bases-auto-save-btn"
            onClick={handleSave}
          >
            保存自动化流程
          </button>
        </div>
      </div>
    </div>
  );
};
