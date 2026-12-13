import { generateRandomId } from '@univerjs/core';
import {
  AddBaseFieldCommand,
  BASE_SELECT_PALETTE,
  type BaseFieldType,
  type BaseRollupFunction,
  DeleteBaseFieldCommand,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseSelectOption,
  type IBaseTable,
  type IBaseUnitData,
  UpdateBaseFieldCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import { BaseCloseIcon, BasePlusIcon, BaseTrashIcon } from '../../icons/base-icons';

export const FIELD_TYPE_LABELS: ReadonlyArray<{ type: BaseFieldType; label: string; group: string }> = [
  { type: 'text', label: '单行/多行文本 (Text)', group: '基础字段' },
  { type: 'number', label: '数字 (Number)', group: '基础字段' },
  { type: 'currency', label: '货币金额 (Currency)', group: '基础字段' },
  { type: 'percent', label: '百分比 (Percent)', group: '基础字段' },
  { type: 'progress', label: '进度条 (Progress)', group: '基础字段' },
  { type: 'singleSelect', label: '单选标签 (Single Select)', group: '基础字段' },
  { type: 'multiSelect', label: '多选标签 (Multi Select)', group: '基础字段' },
  { type: 'date', label: '日期时间 (Date)', group: '基础字段' },
  { type: 'duration', label: '时长 (Duration)', group: '基础字段' },
  { type: 'checkbox', label: '复选框 (Checkbox)', group: '基础字段' },
  { type: 'rating', label: '星级评分 (Rating)', group: '基础字段' },
  { type: 'person', label: '成员协作人 (Person)', group: '协作与富媒体' },
  { type: 'group', label: '协作群组 (Group)', group: '协作与富媒体' },
  { type: 'attachment', label: '文件附件 (Attachment)', group: '协作与富媒体' },
  { type: 'url', label: '超链接 (URL)', group: '协作与富媒体' },
  { type: 'email', label: '电子邮箱 (Email)', group: '协作与富媒体' },
  { type: 'phone', label: '电话号码 (Phone)', group: '协作与富媒体' },
  { type: 'barcode', label: '条形码/追踪码 (Barcode)', group: '协作与富媒体' },
  { type: 'button', label: '交互按钮 (Button)', group: '协作与富媒体' },
  { type: 'link', label: '双向关联表记录 (Link)', group: '关系与公式计算' },
  { type: 'lookup', label: '查找引用透视 (Lookup)', group: '关系与公式计算' },
  { type: 'rollup', label: '汇总统计 (Rollup)', group: '关系与公式计算' },
  { type: 'count', label: '关联记录计数 (Count)', group: '关系与公式计算' },
  { type: 'formula', label: '公式表达式 (Formula)', group: '关系与公式计算' },
  { type: 'autoNumber', label: '自增编号 (Auto Number)', group: '系统自动字段' },
  { type: 'createdTime', label: '创建时间 (Created Time)', group: '系统自动字段' },
  { type: 'lastModifiedTime', label: '最后修改时间 (Modified Time)', group: '系统自动字段' },
  { type: 'createdBy', label: '创建人 (Created By)', group: '系统自动字段' },
  { type: 'lastModifiedBy', label: '最后修改人 (Modified By)', group: '系统自动字段' },
];

export const FieldConfigPopover: React.FC<{
  mode: 'create' | 'edit';
  unitData: IBaseUnitData;
  table: IBaseTable;
  field?: IBaseField;
  onExecuteCommand: (id: string, params: Record<string, unknown>) => void;
  onClose: () => void;
}> = ({ mode, unitData, table, field, onExecuteCommand, onClose }) => {
  const [name, setName] = useState(field?.name ?? '新字段');
  const [type, setType] = useState<BaseFieldType>(field?.type ?? 'text');
  const [currencySymbol, setCurrencySymbol] = useState(field?.config?.currencySymbol ?? '¥');
  const [precision, setPrecision] = useState<number>(field?.config?.precision ?? 2);
  const [options, setOptions] = useState<IBaseSelectOption[]>(
    field?.config?.options ?? [
      { id: 'opt_1', name: '待处理', color: BASE_SELECT_PALETTE[0] },
      { id: 'opt_2', name: '进行中', color: BASE_SELECT_PALETTE[1] },
      { id: 'opt_3', name: '已完成', color: BASE_SELECT_PALETTE[2] },
    ]
  );
  const [linkedTableId, setLinkedTableId] = useState(
    field?.config?.linkedTableId ??
      unitData.tableOrder.find((tid) => tid !== table.id) ??
      table.id
  );
  const [createSymmetric, setCreateSymmetric] = useState(true);
  const linkFieldsInTable = Object.values(table.fields).filter((f) => f.type === 'link');
  const [linkFieldId, setLinkFieldId] = useState(
    field?.config?.linkFieldId ?? linkFieldsInTable[0]?.id ?? ''
  );

  const selectedLinkField = table.fields[linkFieldId];
  const lookupTargetTable = selectedLinkField?.config?.linkedTableId
    ? unitData.tables[selectedLinkField.config.linkedTableId]
    : undefined;
  const lookupTargetFields = lookupTargetTable
    ? lookupTargetTable.fieldOrder.map((id) => lookupTargetTable.fields[id]).filter(Boolean)
    : [];

  const [lookupFieldId, setLookupFieldId] = useState(
    field?.config?.lookupFieldId ?? lookupTargetFields[0]?.id ?? ''
  );
  const [rollupFunction, setRollupFunction] = useState<BaseRollupFunction>(
    field?.config?.rollupFunction ?? 'sum'
  );
  const [formula, setFormula] = useState(
    field?.config?.formula ?? 'IF({任务状态} = "已完成", "达标", "进行中")'
  );
  const [buttonLabel, setButtonLabel] = useState(field?.config?.buttonLabel ?? '触发流程');

  const handleSave = () => {
    const config: IBaseFieldConfig = { ...(field?.config ?? {}) };
    if (type === 'singleSelect' || type === 'multiSelect') {
      config.options = options.filter((o) => o.name.trim() !== '');
    }
    if (type === 'currency') {
      config.currencySymbol = currencySymbol || '¥';
      config.precision = precision;
    }
    if (type === 'number' || type === 'percent') {
      config.precision = precision;
    }
    if (type === 'link') {
      config.linkedTableId = linkedTableId;
      config.allowMultiple = true;
    }
    if (type === 'lookup' || type === 'rollup' || type === 'count') {
      config.linkFieldId = linkFieldId;
      if (type !== 'count') {
        config.lookupFieldId = lookupFieldId || lookupTargetFields[0]?.id;
      }
      if (type === 'rollup') {
        config.rollupFunction = rollupFunction;
      }
    }
    if (type === 'formula') {
      config.formula = formula;
    }
    if (type === 'button') {
      config.buttonLabel = buttonLabel || '执行操作';
    }

    if (mode === 'create') {
      onExecuteCommand(AddBaseFieldCommand.id, {
        unitId: unitData.id,
        tableId: table.id,
        name: name.trim() || '未命名字段',
        type,
        config,
        createSymmetric: type === 'link' ? createSymmetric : false,
      });
    } else if (field) {
      onExecuteCommand(UpdateBaseFieldCommand.id, {
        unitId: unitData.id,
        tableId: table.id,
        fieldId: field.id,
        patch: {
          name: name.trim() || field.name,
          type,
          config,
        },
      });
    }
    onClose();
  };

  return (
    <div
      className="univer-bases-popover univer-bases-popover--field"
      data-testid="bases-field-config-popover"
      onClick={(e) => e.stopPropagation()}
    >
      <div className="univer-bases-popover__header">
        <strong>{mode === 'create' ? '新增数据字段' : `配置字段：${field?.name}`}</strong>
        <button type="button" className="univer-bases-icon-btn" onClick={onClose}>
          <BaseCloseIcon />
        </button>
      </div>

      <div className="univer-bases-form-row">
        <label>字段名称</label>
        <input
          type="text"
          className="univer-bases-input"
          value={name}
          onChange={(e) => setName(e.target.value)}
        />
      </div>

      <div className="univer-bases-form-row">
        <label>字段类型 (27 种内置类型)</label>
        <select
          className="univer-bases-select"
          value={type}
          disabled={Boolean(field?.isPrimary)}
          onChange={(e) => setType(e.target.value as BaseFieldType)}
        >
          {FIELD_TYPE_LABELS.map((item) => (
            <option key={item.type} value={item.type}>
              [{item.group}] {item.label}
            </option>
          ))}
        </select>
      </div>

      {(type === 'singleSelect' || type === 'multiSelect') && (
        <div className="univer-bases-form-row">
          <label>预设标签项</label>
          <div className="univer-bases-rule-list">
            {options.map((opt, idx) => (
              <div key={opt.id} className="univer-bases-rule-row">
                <input
                  type="color"
                  value={opt.color}
                  onChange={(e) =>
                    setOptions(
                      options.map((o, i) => (i === idx ? { ...o, color: e.target.value } : o))
                    )
                  }
                  style={{ width: 28, height: 26, border: 'none', padding: 0, cursor: 'pointer' }}
                />
                <input
                  type="text"
                  className="univer-bases-input"
                  value={opt.name}
                  onChange={(e) =>
                    setOptions(
                      options.map((o, i) => (i === idx ? { ...o, name: e.target.value } : o))
                    )
                  }
                />
                <button
                  type="button"
                  className="univer-bases-icon-btn"
                  onClick={() => setOptions(options.filter((_, i) => i !== idx))}
                >
                  <BaseTrashIcon />
                </button>
              </div>
            ))}
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
              onClick={() =>
                setOptions([
                  ...options,
                  {
                    id: `opt_${generateRandomId(4)}`,
                    name: `选项 ${options.length + 1}`,
                    color: BASE_SELECT_PALETTE[options.length % BASE_SELECT_PALETTE.length],
                  },
                ])
              }
            >
              <BasePlusIcon />
              <span>新增选项</span>
            </button>
          </div>
        </div>
      )}

      {(type === 'currency' || type === 'number' || type === 'percent') && (
        <div className="univer-bases-rule-row">
          {type === 'currency' && (
            <div className="univer-bases-form-row" style={{ flex: 1 }}>
              <label>货币符号</label>
              <input
                type="text"
                className="univer-bases-input"
                value={currencySymbol}
                onChange={(e) => setCurrencySymbol(e.target.value)}
              />
            </div>
          )}
          <div className="univer-bases-form-row" style={{ flex: 1 }}>
            <label>小数位数</label>
            <select
              className="univer-bases-select"
              value={precision}
              onChange={(e) => setPrecision(Number(e.target.value))}
            >
              <option value={0}>0 位整数</option>
              <option value={1}>1 位小数</option>
              <option value={2}>2 位小数</option>
            </select>
          </div>
        </div>
      )}

      {type === 'link' && (
        <>
          <div className="univer-bases-form-row">
            <label>目标关联数据表</label>
            <select
              className="univer-bases-select"
              value={linkedTableId}
              onChange={(e) => setLinkedTableId(e.target.value)}
            >
              {unitData.tableOrder.map((tid) => {
                const t = unitData.tables[tid];
                return t ? (
                  <option key={tid} value={tid}>
                    {t.name}
                  </option>
                ) : null;
              })}
            </select>
          </div>
          {mode === 'create' && linkedTableId !== table.id && (
            <label className="univer-bases-checkbox-label">
              <input
                type="checkbox"
                checked={createSymmetric}
                onChange={(e) => setCreateSymmetric(e.target.checked)}
              />
              <span>在目标表中自动创建双向同步关联字段</span>
            </label>
          )}
        </>
      )}

      {(type === 'lookup' || type === 'rollup' || type === 'count') && (
        <>
          <div className="univer-bases-form-row">
            <label>通过本表关联字段</label>
            <select
              className="univer-bases-select"
              value={linkFieldId}
              onChange={(e) => setLinkFieldId(e.target.value)}
            >
              {linkFieldsInTable.map((lf) => (
                <option key={lf.id} value={lf.id}>
                  {lf.name}
                </option>
              ))}
            </select>
          </div>
          {type !== 'count' && (
            <div className="univer-bases-form-row">
              <label>目标表提取字段</label>
              <select
                className="univer-bases-select"
                value={lookupFieldId}
                onChange={(e) => setLookupFieldId(e.target.value)}
              >
                {lookupTargetFields.map((tf) => (
                  <option key={tf.id} value={tf.id}>
                    {tf.name}
                  </option>
                ))}
              </select>
            </div>
          )}
          {type === 'rollup' && (
            <div className="univer-bases-form-row">
              <label>汇总聚合函数</label>
              <select
                className="univer-bases-select"
                value={rollupFunction}
                onChange={(e) => setRollupFunction(e.target.value as BaseRollupFunction)}
              >
                <option value="sum">求和 (SUM)</option>
                <option value="avg">平均值 (AVG)</option>
                <option value="min">最小值 (MIN)</option>
                <option value="max">最大值 (MAX)</option>
                <option value="count">关联行数 (COUNT)</option>
                <option value="countValues">非空值计数 (COUNT_VALUES)</option>
                <option value="values">去重拼接 (VALUES)</option>
              </select>
            </div>
          )}
        </>
      )}

      {type === 'formula' && (
        <div className="univer-bases-form-row">
          <label>公式表达式 (支持 &#123;字段名&#125;, IF, ROUND, SUM, CONCAT 等)</label>
          <textarea
            className="univer-bases-textarea"
            rows={3}
            value={formula}
            onChange={(e) => setFormula(e.target.value)}
          />
        </div>
      )}

      {type === 'button' && (
        <div className="univer-bases-form-row">
          <label>按钮文案</label>
          <input
            type="text"
            className="univer-bases-input"
            value={buttonLabel}
            onChange={(e) => setButtonLabel(e.target.value)}
          />
        </div>
      )}

      <div className="univer-bases-popover__footer" style={{ justifyContent: 'space-between' }}>
        {mode === 'edit' && field && !field.isPrimary ? (
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--danger univer-bases-btn--sm"
            onClick={() => {
              onExecuteCommand(DeleteBaseFieldCommand.id, {
                unitId: unitData.id,
                tableId: table.id,
                fieldId: field.id,
              });
              onClose();
            }}
          >
            <BaseTrashIcon />
            <span>删除字段</span>
          </button>
        ) : (
          <span />
        )}
        <button
          type="button"
          className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
          onClick={handleSave}
        >
          {mode === 'create' ? '确认新增' : '保存配置'}
        </button>
      </div>
    </div>
  );
};
