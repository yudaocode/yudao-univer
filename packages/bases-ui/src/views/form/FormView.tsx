import {
  type BaseCellValue,
  type IBaseFormConfig,
  type IBaseFormFieldItem,
  type IBaseViewQueryResult,
  isCellValueEmpty,
  isComputedBaseField,
  SubmitBaseFormResponseCommand,
  toNumericValue,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import { BaseCheckIcon, BaseFieldTypeIcon, BaseStarSvg } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const FormView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, commandService } = useActiveBaseWorkspace();
  const [formMode, setFormMode] = useState<'fill' | 'design'>('fill');
  const [values, setValues] = useState<Record<string, BaseCellValue>>({});
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [submittedRecordId, setSubmittedRecordId] = useState<string | null>(null);

  if (!unit) return null;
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
    return (
      existing ?? {
        fieldId: f.id,
        visible: true,
        required: Boolean(f.isPrimary || f.required),
        label: f.name,
      }
    );
  });

  const saveFormConfig = (nextConfig: IBaseFormConfig) => {
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch: { formConfig: nextConfig },
    });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);

    for (const item of mergedFormItems) {
      if (!item.visible || !item.required) continue;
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
                <strong>字段显隐与必填配置</strong>
                {mergedFormItems.map((item, idx) => {
                  const field = table.fields[item.fieldId];
                  if (!field) return null;
                  return (
                    <div key={item.fieldId} className="univer-bases-form-design-item">
                      <div className="univer-bases-inline-flex" style={{ flex: 1 }}>
                        <BaseFieldTypeIcon type={field.type} />
                        <input
                          type="text"
                          className="univer-bases-input"
                          value={item.label ?? field.name}
                          onChange={(e) => {
                            const nextItems = mergedFormItems.map((it, i) =>
                              i === idx ? { ...it, label: e.target.value } : it
                            );
                            saveFormConfig({ ...resolvedConfig, fields: nextItems });
                          }}
                        />
                      </div>

                      <label className="univer-bases-checkbox-label">
                        <input
                          type="checkbox"
                          checked={item.visible}
                          disabled={Boolean(field.isPrimary)}
                          onChange={(e) => {
                            const nextItems = mergedFormItems.map((it, i) =>
                              i === idx ? { ...it, visible: e.target.checked } : it
                            );
                            saveFormConfig({ ...resolvedConfig, fields: nextItems });
                          }}
                        />
                        <span>显示</span>
                      </label>

                      <label className="univer-bases-checkbox-label">
                        <input
                          type="checkbox"
                          checked={Boolean(item.required)}
                          onChange={(e) => {
                            const nextItems = mergedFormItems.map((it, i) =>
                              i === idx ? { ...it, required: e.target.checked } : it
                            );
                            saveFormConfig({ ...resolvedConfig, fields: nextItems });
                          }}
                        />
                        <span>必填</span>
                      </label>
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

              {mergedFormItems
                .filter((it) => it.visible)
                .map((item) => {
                  const field = table.fields[item.fieldId];
                  if (!field) return null;
                  const curVal = values[field.id];

                  return (
                    <div key={field.id} className="univer-bases-form-row">
                      <label className="univer-bases-form-field-label">
                        <BaseFieldTypeIcon type={field.type} />
                        <span>{item.label || field.name}</span>
                        {item.required && <span className="univer-bases-required-dot">*</span>}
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
                          placeholder={`请输入${item.label || field.name}...`}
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
