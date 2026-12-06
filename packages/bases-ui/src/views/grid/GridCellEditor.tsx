import {
  type BaseCellValue,
  buildLinearBarcodeBars,
  extractHyperlinkValue,
  type IBaseAttachment,
  type IBaseEvaluatedRow,
  type IBaseField,
  type IBasePerson,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
  isRelationalLinkField,
  resolveLinkedRecordItems,
  toBaseIsoDate,
  toNumericValue,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import { BaseCheckIcon, BaseLinkIcon, BasePlusIcon, BaseStarSvg } from '../../icons/base-icons';

export const GridCellEditor: React.FC<{
  unitData: IBaseUnitData;
  table: IBaseTable;
  row: IBaseEvaluatedRow;
  field: IBaseField;
  onUpdateCell: (value: BaseCellValue) => void;
  onOpenLinkPicker: () => void;
  onTriggerButton: (label: string) => void;
}> = ({
  unitData,
  table,
  row,
  field,
  onUpdateCell,
  onOpenLinkPicker,
  onTriggerButton,
}) => {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState('');

  const rawValue = row.values[field.id];
  const displayValue = row.displayValues[field.id] ?? '';

  // 1. Read-only Computed & System Auto Fields
  if (isComputedBaseField(field.type)) {
    return (
      <div className="univer-bases-cell-computed" title={`自动计算 (${field.type})`}>
        {field.type === 'lookup' && Array.isArray(rawValue) && rawValue.length > 0 ? (
          <div className="univer-bases-tag-wrap">
            {rawValue.map((item, idx) => (
              <span key={`${String(item)}-${idx}`} className="univer-bases-pill univer-bases-pill--neutral">
                {String(item)}
              </span>
            ))}
          </div>
        ) : (
          <span className="univer-bases-computed-text">{displayValue || '—'}</span>
        )}
      </div>
    );
  }

  // 2. Checkbox
  if (field.type === 'checkbox') {
    const checked = Boolean(rawValue);
    return (
      <button
        type="button"
        className={`univer-bases-checkbox-box ${checked ? 'is-checked' : ''}`}
        aria-checked={checked}
        role="checkbox"
        onClick={() => onUpdateCell(!checked)}
      >
        {checked && <BaseCheckIcon />}
      </button>
    );
  }

  // 3. Rating (interactive SVG stars)
  if (field.type === 'rating') {
    const maxStars = field.config?.maxRating ?? 5;
    const current = Math.round(toNumericValue(rawValue) ?? 0);
    return (
      <div className="univer-bases-rating-stars">
        {Array.from({ length: maxStars }, (_, idx) => {
          const starVal = idx + 1;
          return (
            <BaseStarSvg
              key={starVal}
              filled={starVal <= current}
              onClick={() => onUpdateCell(starVal === current ? 0 : starVal)}
            />
          );
        })}
      </div>
    );
  }

  // 4. Single Select
  if (field.type === 'singleSelect') {
    const opts = field.config?.options ?? [];
    const matched = opts.find((o) => o.id === rawValue || o.name === rawValue || o.name === displayValue);
    return (
      <div className="univer-bases-select-cell">
        {matched ? (
          <span
            className="univer-bases-pill"
            style={{
              backgroundColor: `${matched.color}18`,
              color: matched.color,
              borderColor: `${matched.color}40`,
            }}
          >
            {matched.name}
          </span>
        ) : displayValue ? (
          <span className="univer-bases-pill univer-bases-pill--neutral">{displayValue}</span>
        ) : null}
        <select
          className="univer-bases-cell-overlay-select"
          aria-label={field.name}
          value={matched?.name ?? String(rawValue ?? '')}
          onChange={(e) => onUpdateCell(e.target.value)}
        >
          <option value="">-- 清空 --</option>
          {opts.map((o) => (
            <option key={o.id} value={o.name}>
              {o.name}
            </option>
          ))}
        </select>
      </div>
    );
  }

  // 5. Multi Select
  if (field.type === 'multiSelect') {
    const opts = field.config?.options ?? [];
    const currentArr = Array.isArray(rawValue)
      ? rawValue.map(String)
      : displayValue
        ? displayValue.split(',').map((s) => s.trim()).filter(Boolean)
        : [];
    return (
      <div className="univer-bases-tag-wrap" onClick={() => setEditing((v) => !v)}>
        {currentArr.map((val) => {
          const opt = opts.find((o) => o.id === val || o.name === val);
          const color = opt?.color ?? '#475569';
          return (
            <span
              key={val}
              className="univer-bases-pill"
              style={{
                backgroundColor: `${color}18`,
                color,
                borderColor: `${color}40`,
              }}
            >
              {opt?.name ?? val}
            </span>
          );
        })}
        {editing && (
          <div className="univer-bases-inline-dropdown" onClick={(e) => e.stopPropagation()}>
            {opts.map((opt) => {
              const active = currentArr.includes(opt.name) || currentArr.includes(opt.id);
              return (
                <label key={opt.id} className="univer-bases-checkbox-label">
                  <input
                    type="checkbox"
                    checked={active}
                    onChange={() => {
                      const next = active
                        ? currentArr.filter((v) => v !== opt.name && v !== opt.id)
                        : [...currentArr, opt.name];
                      onUpdateCell(next);
                    }}
                  />
                  <span>{opt.name}</span>
                </label>
              );
            })}
          </div>
        )}
      </div>
    );
  }

  // 6. Cross-Table RecordLink / Relational Link Field
  if (isRelationalLinkField(field)) {
    const linkedItems = resolveLinkedRecordItems(unitData, row.record, field);
    return (
      <div className="univer-bases-link-cell">
        {linkedItems.map((item) => (
          <span key={item.id} className="univer-bases-link-chip">
            <BaseLinkIcon />
            <span>{item.title}</span>
          </span>
        ))}
        <button
          type="button"
          className="univer-bases-link-add-btn"
          title="选择关联记录"
          onClick={onOpenLinkPicker}
        >
          <BasePlusIcon />
        </button>
      </div>
    );
  }

  // 6b. Progress Visual Bar Field
  if (field.type === 'progress' && !editing) {
    const start = field.config?.start ?? 0;
    const end = field.config?.end ?? 100;
    const span = end - start || 100;
    const numVal = toNumericValue(rawValue);
    const pct =
      numVal !== null
        ? Math.max(0, Math.min(100, Math.round(((numVal - start) / span) * 100)))
        : 0;
    return (
      <div
        className="univer-bases-progress-cell"
        data-testid="bases-progress-bar"
        style={{ display: 'flex', alignItems: 'center', gap: 8, width: '100%', cursor: 'pointer' }}
        onClick={() => {
          setDraft(numVal === null ? '' : String(numVal));
          setEditing(true);
        }}
      >
        <div
          className="univer-bases-progress-track"
          style={{
            flex: 1,
            height: 8,
            borderRadius: 4,
            backgroundColor: '#e2e8f0',
            overflow: 'hidden',
          }}
        >
          <div
            className="univer-bases-progress-fill"
            style={{
              width: `${pct}%`,
              height: '100%',
              borderRadius: 4,
              backgroundColor: pct >= 100 ? '#059669' : '#2563eb',
            }}
          />
        </div>
        <span style={{ fontSize: 12, color: '#475569', minWidth: 34, textAlign: 'right' }}>
          {displayValue || `${pct}%`}
        </span>
      </div>
    );
  }

  // 7. Barcode Preview Badge
  if (field.type === 'barcode') {
    const codeText = displayValue.trim();
    if (!editing && codeText) {
      const { bars, totalWidth } = buildLinearBarcodeBars(codeText);
      return (
        <div
          className="univer-bases-barcode-badge"
          onClick={() => {
            setDraft(codeText);
            setEditing(true);
          }}
        >
          <svg
            viewBox={`0 0 ${totalWidth} 18`}
            width="68"
            height="16"
            className="univer-bases-barcode-svg"
          >
            {bars.map((b, idx) => (
              <rect key={idx} x={b.x} y={1} width={b.width} height={16} fill="#0f172a" />
            ))}
          </svg>
          <span className="univer-bases-barcode-text">{codeText}</span>
        </div>
      );
    }
  }

  // 8. Action Button Field
  if (field.type === 'button') {
    const label = field.config?.buttonLabel || '执行操作';
    return (
      <button
        type="button"
        className="univer-bases-action-btn"
        onClick={() => onTriggerButton(label)}
      >
        {label}
      </button>
    );
  }

  // 9. Person & Group Field
  if ((field.type === 'person' || field.type === 'group') && !editing) {
    const people: IBasePerson[] = Array.isArray(rawValue)
      ? (rawValue as Array<IBasePerson | string>).map((p, idx) =>
          typeof p === 'string'
            ? { id: `p_${idx}`, name: p, avatarColor: '#2563eb' }
            : p
        )
      : displayValue
        ? [{ id: 'p_0', name: displayValue, avatarColor: '#2563eb' }]
        : [];
    return (
      <div
        className="univer-bases-tag-wrap"
        onClick={() => {
          setDraft(people.map((p) => p.name).join(', '));
          setEditing(true);
        }}
      >
        {people.map((p) => (
          <span key={p.id} className="univer-bases-person-chip">
            <span
              className="univer-bases-avatar"
              style={{ backgroundColor: p.avatarColor || '#2563eb' }}
            >
              {p.name.slice(0, 1)}
            </span>
            <span>{p.name}</span>
          </span>
        ))}
      </div>
    );
  }

  // 10. Attachment Field
  if (field.type === 'attachment' && !editing) {
    const files: IBaseAttachment[] = Array.isArray(rawValue)
      ? (rawValue as Array<IBaseAttachment | string>).map((a, idx) =>
          typeof a === 'string' ? { id: `att_${idx}`, name: a } : a
        )
      : [];
    return (
      <div
        className="univer-bases-tag-wrap"
        onClick={() => {
          setDraft(files.map((f) => f.name).join(', '));
          setEditing(true);
        }}
      >
        {files.length > 0 ? (
          files.map((f) => (
            <span key={f.id} className="univer-bases-pill univer-bases-pill--neutral">
              {f.name}
            </span>
          ))
        ) : (
          <span className="univer-bases-placeholder">点击添加附件名</span>
        )}
      </div>
    );
  }

  // 11. Date Inline Input
  if (field.type === 'date') {
    const dateVal = toBaseIsoDate(rawValue) ?? '';
    return (
      <input
        type="date"
        className="univer-bases-date-input"
        value={dateVal}
        onChange={(e) => onUpdateCell(e.target.value)}
      />
    );
  }

  // 12. Standard Inline Text / Number / Currency / Percent / URL / Email / Phone / Duration Editor
  if (editing) {
    const commit = () => {
      setEditing(false);
      const trimmed = draft.trim();
      if (
        field.type === 'number' ||
        field.type === 'currency' ||
        field.type === 'percent' ||
        field.type === 'progress'
      ) {
        const parsed = toNumericValue(trimmed);
        onUpdateCell(parsed ?? (trimmed === '' ? null : trimmed));
      } else if (field.type === 'person' || field.type === 'group') {
        const names = trimmed
          .split(',')
          .map((s) => s.trim())
          .filter(Boolean);
        onUpdateCell(
          names.map((n, idx) => ({ id: `usr_${idx}_${n}`, name: n, avatarColor: '#2563eb' }))
        );
      } else if (field.type === 'attachment') {
        const names = trimmed
          .split(',')
          .map((s) => s.trim())
          .filter(Boolean);
        onUpdateCell(names.map((n, idx) => ({ id: `att_${idx}`, name: n })));
      } else {
        onUpdateCell(draft);
      }
    };

    return (
      <input
        type="text"
        className="univer-bases-cell-input"
        autoFocus
        value={draft}
        onChange={(e) => setDraft(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === 'Enter') commit();
          if (e.key === 'Escape') setEditing(false);
        }}
      />
    );
  }

  void table;
  const isRightAligned =
    field.type === 'number' || field.type === 'currency' || field.type === 'percent';

  if (field.type === 'link' || field.type === 'url') {
    const hyperlink = extractHyperlinkValue(rawValue);
    return (
      <div
        className="univer-bases-cell-text"
        onClick={() => {
          setDraft(hyperlink?.url ?? displayValue);
          setEditing(true);
        }}
      >
        {hyperlink ? (
          <a
            href={hyperlink.url}
            target="_blank"
            rel="noopener noreferrer"
            className="univer-bases-link-text"
            data-testid="bases-hyperlink-anchor"
            onClick={(e) => e.stopPropagation()}
          >
            {hyperlink.text || hyperlink.url}
          </a>
        ) : (
          displayValue
        )}
      </div>
    );
  }

  return (
    <div
      className={`univer-bases-cell-text ${isRightAligned ? 'is-numeric' : ''}`}
      onClick={() => {
        setDraft(
          rawValue === null || rawValue === undefined ? '' : String(rawValue)
        );
        setEditing(true);
      }}
    >
      {displayValue}
    </div>
  );
};
