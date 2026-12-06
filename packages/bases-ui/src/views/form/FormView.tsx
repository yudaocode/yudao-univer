import { generateRandomId } from '@univerjs/core';
import {
  type BaseCellValue,
  type BaseFilterOperator,
  type IBaseFilterRule,
  type IBaseFormConfig,
  type IBaseFormFieldItem,
  type IBaseViewQueryResult,
  isCellValueEmpty,
  isComputedBaseField,
  isFormFieldRequired,
  isFormFieldVisible,
  SubmitBaseFormResponseCommand,
  toNumericValue,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCheckIcon,
  BaseFieldTypeIcon,
  BaseFilterIcon,
  BasePlusIcon,
  BaseStarSvg,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const CONDITION_OPERATORS: Array<{ value: BaseFilterOperator; label: string }> = [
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

export const FormView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, snapshot, commandService } = useActiveBaseWorkspace();
  const [formMode, setFormMode] = useState<'fill' | 'design'>('fill');
  const [values, setValues] = useState<Record<string, BaseCellValue>>({});
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [submittedRecordId, setSubmittedRecordId] = useState<string | null>(null);

  if (!unit || !snapshot) return null;
  const unitId = unit.getUnitId();
  const { table, view, allFields } = query;

  const editableFields = allFields.filter(
    (f) => !isComputedBaseField(f.type) && f.type !== 'button'
  );

  const resolvedConfig: IBaseFormConfig = view.formConfig ?? {
    title: `${table.name} 信息提报表单`,
    description: '请准确填写以下数据项，提交后将自动写入多维关系数据表。',
    submitButtonText: '提交表单',
    successMessage: '提交成功！记录已录入数据表。',
    fields: editableFields.map((f) => ({
      fieldId: f.id,
      visible: true,
      required: Boolean(f.isPrimary || f.required),
      label: f.name,
    })),
  };

  // Merge any newly added table fields into formConfig items
  const configMap = new Map(resolvedConfig.fields.map((item) => [item.fieldId, item]));
  const mergedFormItems: IBaseFormFieldItem[] = editableFields.map((f) => {
    const existing = configMap.get(f.id);
    const ruleOverride = resolvedConfig.fieldRules?.[f.id];
    const baseItem =
      existing ?? {
        fieldId: f.id,
        visible: true,
        required: Boolean(f.isPrimary || f.required),
        label: f.name,
      };
    if (ruleOverride && !baseItem.visibleWhen) {
      return {
        ...baseItem,
        visibleWhen: ruleOverride.visibleWhen,
        visibleWhenConjunction: ruleOverride.visibleWhenConjunction,
        conditionalRequired: baseItem.conditionalRequired ?? ruleOverride.conditionalRequired,
      };
    }
    return baseItem;
  });

  const saveFormConfig = (nextConfig: IBaseFormConfig) => {
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch: { formConfig: nextConfig },
    });
  };

  const updateFieldItemAt = (idx: number, patch: Partial<IBaseFormFieldItem>) => {
    const nextItems = mergedFormItems.map((it, i) => (i === idx ? { ...it, ...patch } : it));
    saveFormConfig({ ...resolvedConfig, fields: nextItems });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);

    for (const item of mergedFormItems) {
      if (!isFormFieldVisible(item, values, table, snapshot, resolvedConfig)) continue;
      if (!isFormFieldRequired(item, values, table, snapshot, resolvedConfig)) continue;
      const f = table.fields[item.fieldId];
      if (!f) continue;
      const v = values[f.id];
      const empty = f.type === 'checkbox' ? !v : isCellValueEmpty(v);
      if (empty) {
        setErrorMsg(`请填写必填字段：「${item.label || f.name}」`);
        return;
      }
    }

    let createdId: string | null = null;
    const ok = commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      values,
      onSubmitted: (rid: string) => {
        createdId = rid;
      },
    });

    if (ok) {
      setSubmittedRecordId(createdId || 'submitted');
      setValues({});
    } else {
      setErrorMsg('表单校验未通过，请检查必填项后重试。');
    }
  };

  const visibleFillItems = mergedFormItems.filter((item) =>
    isFormFieldVisible(item, values, table, snapshot, resolvedConfig)
  );

  return (
    <div className="univer-bases-form-view" data-testid="bases-form-view">
      <div className="univer-bases-subbar" style={{ justifyContent: 'center' }}>
        <div className="univer-bases-segmented" role="tablist">
          <button
            type="button"
            className={`univer-bases-segmented__item ${formMode === 'fill' ? 'is-active' : ''}`}
            data-testid="bases-form-mode-fill"
            onClick={() => {
              setFormMode('fill');
              setSubmittedRecordId(null);
            }}
          >
            填写预览 (Fill &amp; Submit)
          </button>
          <button
            type="button"
            className={`univer-bases-segmented__item ${formMode === 'design' ? 'is-active' : ''}`}
            data-testid="bases-form-mode-design"
            onClick={() => setFormMode('design')}
          >
            表单设计 (Design)
          </button>
        </div>
      </div>

      <div className="univer-bases-form-container">
        {formMode === 'design' ? (
          <div className="univer-bases-form-card" data-testid="bases-form-designer">
            <div className="univer-bases-form-banner" />
            <div className="univer-bases-form-body">
              <div className="univer-bases-form-row">
                <label>表单标题</label>
                <input
                  type="text"
                  className="univer-bases-input"
                  value={resolvedConfig.title}
                  onChange={(e) =>
                    saveFormConfig({
                      ...resolvedConfig,
                      fields: mergedFormItems,
                      title: e.target.value,
                    })
                  }
                />
              </div>

              <div className="univer-bases-form-row">
                <label>表单填写说明</label>
                <textarea
                  className="univer-bases-textarea"
                  rows={2}
                  value={resolvedConfig.description ?? ''}
                  onChange={(e) =>
                    saveFormConfig({
                      ...resolvedConfig,
                      fields: mergedFormItems,
                      description: e.target.value,
                    })
                  }
                />
              </div>

              <div className="univer-bases-form-design-list">
                <strong>字段显隐、必填与条件联动配置</strong>
                {mergedFormItems.map((item, idx) => {
                  const field = table.fields[item.fieldId];
                  if (!field) return null;
                  const condRules = item.visibleWhen ?? [];
                  const candidateTriggerFields = editableFields.filter(
                    (ef) => ef.id !== field.id
                  );

                  return (
                    <div
                      key={item.fieldId}
                      className="univer-bases-form-design-block"
                      data-testid={`bases-form-design-item-${field.id}`}
                    >
                      <div className="univer-bases-form-design-item">
                        <div className="univer-bases-inline-flex" style={{ flex: 1 }}>
                          <BaseFieldTypeIcon type={field.type} />
                          <input
                            type="text"
                            className="univer-bases-input"
                            value={item.label ?? field.name}
                            onChange={(e) => updateFieldItemAt(idx, { label: e.target.value })}
                          />
                        </div>

                        <label className="univer-bases-checkbox-label">
                          <input
                            type="checkbox"
                            checked={item.visible}
                            disabled={Boolean(field.isPrimary)}
                            onChange={(e) =>
                              updateFieldItemAt(idx, { visible: e.target.checked })
                            }
                          />
                          <span>显示</span>
                        </label>

                        <label className="univer-bases-checkbox-label">
                          <input
                            type="checkbox"
                            checked={Boolean(item.required)}
                            onChange={(e) =>
                              updateFieldItemAt(idx, { required: e.target.checked })
                            }
                          />
                          <span>必填</span>
                        </label>

                        {!field.isPrimary && candidateTriggerFields.length > 0 && (
                          <button
                            type="button"
                            className={`univer-bases-btn univer-bases-btn--sm ${condRules.length > 0 ? 'is-tinted' : 'univer-bases-btn--outline'}`}
                            data-testid={`bases-form-add-cond-${field.id}`}
                            onClick={() => {
                              const refField = candidateTriggerFields[0];
                              const defaultVal =
                                refField.type === 'singleSelect'
                                  ? refField.config?.options?.[0]?.name ?? ''
                                  : '';
                              const nextRule: IBaseFilterRule = {
                                id: `fvis_${generateRandomId(5)}`,
                                fieldId: refField.id,
                                operator: 'is',
                                value: defaultVal,
                              };
                              updateFieldItemAt(idx, {
                                visibleWhen: [...condRules, nextRule],
                              });
                            }}
                          >
                            <BaseFilterIcon />
                            <span>显示条件{condRules.length > 0 ? ` (${condRules.length})` : ''}</span>
                          </button>
                        )}
                      </div>

                      {condRules.length > 0 && (
                        <div
                          className="univer-bases-form-cond-box"
                          data-testid={`bases-form-cond-box-${field.id}`}
                        >
                          <div className="univer-bases-inline-flex" style={{ justifyContent: 'space-between', width: '100%' }}>
                            <span className="univer-bases-muted-key">
                              显示条件（如：当 任务状态 = 代码评审 时显示）
                            </span>
                            <label className="univer-bases-checkbox-label">
                              <input
                                type="checkbox"
                                checked={Boolean(item.conditionalRequired)}
                                onChange={(e) =>
                                  updateFieldItemAt(idx, {
                                    conditionalRequired: e.target.checked,
                                  })
                                }
                              />
                              <span>显示时设为必填</span>
                            </label>
                          </div>

                          {condRules.map((rule) => (
                            <div key={rule.id} className="univer-bases-rule-row">
                              <span className="univer-bases-muted-key">当</span>
                              <select
                                className="univer-bases-select"
                                value={rule.fieldId}
                                onChange={(e) => {
                                  const next = condRules.map((r) =>
                                    r.id === rule.id ? { ...r, fieldId: e.target.value } : r
                                  );
                                  updateFieldItemAt(idx, { visibleWhen: next });
                                }}
                              >
                                {candidateTriggerFields.map((tf) => (
                                  <option key={tf.id} value={tf.id}>
                                    {tf.name}
                                  </option>
                                ))}
                              </select>
                              <select
                                className="univer-bases-select univer-bases-select--xs"
                                value={rule.operator}
                                onChange={(e) => {
                                  const next = condRules.map((r) =>
                                    r.id === rule.id
                                      ? { ...r, operator: e.target.value as BaseFilterOperator }
                                      : r
                                  );
                                  updateFieldItemAt(idx, { visibleWhen: next });
                                }}
                              >
                                {CONDITION_OPERATORS.map((op) => (
                                  <option key={op.value} value={op.value}>
                                    {op.label}
                                  </option>
                                ))}
                              </select>
                              {rule.operator !== 'isEmpty' && rule.operator !== 'isNotEmpty' && (
                                <input
                                  type="text"
                                  className="univer-bases-input"
                                  placeholder="触发匹配值..."
                                  value={String(rule.value ?? '')}
                                  onChange={(e) => {
                                    const next = condRules.map((r) =>
                                      r.id === rule.id ? { ...r, value: e.target.value } : r
                                    );
                                    updateFieldItemAt(idx, { visibleWhen: next });
                                  }}
                                />
                              )}
                              <span className="univer-bases-muted-key">时显示</span>
                              <button
                                type="button"
                                className="univer-bases-icon-btn"
                                onClick={() => {
                                  const next = condRules.filter((r) => r.id !== rule.id);
                                  updateFieldItemAt(idx, {
                                    visibleWhen: next.length > 0 ? next : undefined,
                                  });
                                }}
                              >
                                <BaseTrashIcon />
                              </button>
                            </div>
                          ))}

                          <div>
                            <button
                              type="button"
                              className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
                              onClick={() => {
                                const refField = candidateTriggerFields[0];
                                if (!refField) return;
                                updateFieldItemAt(idx, {
                                  visibleWhen: [
                                    ...condRules,
                                    {
                                      id: `fvis_${generateRandomId(5)}`,
                                      fieldId: refField.id,
                                      operator: 'is',
                                      value: '',
                                    },
                                  ],
                                });
                              }}
                            >
                              <BasePlusIcon />
                              <span>追加联动条件</span>
                            </button>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        ) : submittedRecordId ? (
          <div className="univer-bases-form-card univer-bases-form-success" data-testid="bases-form-success">
            <div className="univer-bases-success-icon">
              <BaseCheckIcon />
            </div>
            <h3>{resolvedConfig.successMessage || '表单已成功提交！'}</h3>
            <p className="univer-bases-muted-key">记录编号：{submittedRecordId}</p>
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary"
              onClick={() => setSubmittedRecordId(null)}
            >
              继续填写下一份
            </button>
          </div>
        ) : (
          <form className="univer-bases-form-card" onSubmit={handleSubmit}>
            <div className="univer-bases-form-banner" />
            <div className="univer-bases-form-body">
              <h2 className="univer-bases-form-title">{resolvedConfig.title}</h2>
              {resolvedConfig.description && (
                <p className="univer-bases-form-desc">{resolvedConfig.description}</p>
              )}

              {errorMsg && <div className="univer-bases-alert-error">{errorMsg}</div>}

              {visibleFillItems.map((item) => {
                const field = table.fields[item.fieldId];
                if (!field) return null;
                const curVal = values[field.id];
                const isReq = isFormFieldRequired(item, values, table, snapshot, resolvedConfig);
                const hasCond = Boolean(
                  (item.visibleWhen && item.visibleWhen.length > 0) ||
                    resolvedConfig.fieldRules?.[field.id]?.visibleWhen?.length
                );

                return (
                  <div
                    key={field.id}
                    className="univer-bases-form-row"
                    data-testid={`bases-form-field-${field.id}`}
                  >
                    <label className="univer-bases-form-field-label">
                      <BaseFieldTypeIcon type={field.type} />
                      <span>{item.label || field.name}</span>
                      {isReq && <span className="univer-bases-required-dot">*</span>}
                      {hasCond && (
                        <span className="univer-bases-computed-badge">条件联动</span>
                      )}
                    </label>

                    {field.type === 'singleSelect' ? (
                      <select
                        className="univer-bases-select"
                        value={String(curVal ?? '')}
                        onChange={(e) =>
                          setValues((prev) => ({ ...prev, [field.id]: e.target.value }))
                        }
                      >
                        <option value="">请选择...</option>
                        {(field.config?.options ?? []).map((opt) => (
                          <option key={opt.id} value={opt.name}>
                            {opt.name}
                          </option>
                        ))}
                      </select>
                    ) : field.type === 'multiSelect' ? (
                      <div className="univer-bases-tag-wrap">
                        {(field.config?.options ?? []).map((opt) => {
                          const arr = Array.isArray(curVal) ? curVal.map(String) : [];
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
                                  setValues((prev) => ({ ...prev, [field.id]: next }));
                                }}
                              />
                              <span>{opt.name}</span>
                            </label>
                          );
                        })}
                      </div>
                    ) : field.type === 'checkbox' ? (
                      <label className="univer-bases-checkbox-label">
                        <input
                          type="checkbox"
                          checked={Boolean(curVal)}
                          onChange={(e) =>
                            setValues((prev) => ({ ...prev, [field.id]: e.target.checked }))
                          }
                        />
                        <span>确认勾选</span>
                      </label>
                    ) : field.type === 'rating' ? (
                      <div className="univer-bases-rating-stars">
                        {Array.from(
                          { length: field.config?.maxRating ?? 5 },
                          (_, sIdx) => (
                            <BaseStarSvg
                              key={sIdx}
                              filled={sIdx + 1 <= Math.round(toNumericValue(curVal) ?? 0)}
                              onClick={() =>
                                setValues((prev) => ({ ...prev, [field.id]: sIdx + 1 }))
                              }
                            />
                          )
                        )}
                      </div>
                    ) : field.type === 'date' ? (
                      <input
                        type="date"
                        className="univer-bases-input"
                        value={String(curVal ?? '')}
                        onChange={(e) =>
                          setValues((prev) => ({ ...prev, [field.id]: e.target.value }))
                        }
                      />
                    ) : (
                      <input
                        type={
                          field.type === 'number' ||
                          field.type === 'currency' ||
                          field.type === 'percent'
                            ? 'number'
                            : field.type === 'email'
                              ? 'email'
                              : 'text'
                        }
                        className="univer-bases-input"
                        placeholder={
                          item.placeholder || `请输入${item.label || field.name}...`
                        }
                        value={curVal === undefined || curVal === null ? '' : String(curVal)}
                        onChange={(e) => {
                          const raw = e.target.value;
                          const parsed =
                            field.type === 'number' ||
                            field.type === 'currency' ||
                            field.type === 'percent'
                              ? toNumericValue(raw) ?? raw
                              : raw;
                          setValues((prev) => ({ ...prev, [field.id]: parsed }));
                        }}
                      />
                    )}
                  </div>
                );
              })}

              <div style={{ marginTop: 18 }}>
                <button
                  type="submit"
                  className="univer-bases-btn univer-bases-btn--primary"
                  data-testid="bases-form-submit-btn"
                >
                  {resolvedConfig.submitButtonText || '提交记录'}
                </button>
              </div>
            </div>
          </form>
        )}
      </div>
    </div>
  );
};
