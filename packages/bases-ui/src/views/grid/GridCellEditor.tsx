import {
  type BaseCellValue,
  buildLinearBarcodeBars,
  extractHyperlinkValue,
  type IBaseAttachment,
  type IBaseEvaluatedRow,
  type IBaseField,
  type IBasePeopleOption,
  type IBasePerson,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
  isRelationalLinkField,
  resolveLinkedRecordItems,
  toBaseIsoDate,
  toNumericValue,
} from '@yudaocode/univer-bases';
import React, { useEffect, useRef, useState } from 'react';
import { BaseCheckIcon, BaseLinkIcon, BasePlusIcon, BaseStarSvg } from '../../icons/base-icons';

export function buildHyperlinkValueFromInputs(
  textInput: string,
  urlInput: string
): BaseCellValue {
  const url = urlInput.trim();
  const text = textInput.trim();
  if (!url && !text) return '';
  if (!url && text) return { text, url: '' };
  if (text && text !== url) {
    return { text, url };
  }
  return url;
}

export function normalizePeopleList(
  rawValue: BaseCellValue,
  displayValue: string
): IBasePerson[] {
  if (Array.isArray(rawValue)) {
    return (rawValue as Array<IBasePerson | string>)
      .map((p, idx) =>
        typeof p === 'string'
          ? { id: p, name: p, avatarColor: '#2563eb' }
          : {
              ...p,
              id: p.id || `p_${idx}`,
              name: p.name || p.id || `p_${idx}`,
              avatarColor: p.avatarColor || '#2563eb',
            }
      )
      .filter((p) => Boolean(p.name));
  }
  if (rawValue && typeof rawValue === 'object' && ('name' in rawValue || 'id' in rawValue)) {
    const obj = rawValue as { id?: unknown; name?: unknown; avatarColor?: string; email?: string };
    const id = String(obj.id ?? obj.name ?? 'p_0');
    const name = String(obj.name ?? obj.id ?? '');
    return name ? [{ id, name, email: obj.email, avatarColor: obj.avatarColor || '#2563eb' }] : [];
  }
  if (displayValue) {
    return [{ id: displayValue, name: displayValue, avatarColor: '#2563eb' }];
  }
  return [];
}

function deriveInitialHyperlinkDrafts(
  rawValue: BaseCellValue,
  displayValue: string
): { text: string; url: string } {
  if (rawValue && typeof rawValue === 'object' && !Array.isArray(rawValue) && 'url' in rawValue) {
    const obj = rawValue as { text?: unknown; url?: unknown };
    const url = typeof obj.url === 'string' ? obj.url : '';
    const text = typeof obj.text === 'string' ? obj.text : '';
    return { text, url };
  }
  const hl = extractHyperlinkValue(rawValue);
  if (hl) {
    return {
      text: hl.text !== hl.url ? hl.text : '',
      url: hl.url,
    };
  }
  return { text: '', url: displayValue };
}

function deriveInitialTextDraft(
  field: IBaseField,
  rawValue: BaseCellValue,
  displayValue: string
): string {
  if (field.type === 'progress') {
    const numVal = toNumericValue(rawValue);
    return numVal === null ? '' : String(numVal);
  }
  if (field.type === 'person' || field.type === 'group') {
    return normalizePeopleList(rawValue, displayValue)
      .map((p) => p.name)
      .join(', ');
  }
  if (field.type === 'attachment') {
    const files: IBaseAttachment[] = Array.isArray(rawValue)
      ? (rawValue as Array<IBaseAttachment | string>).map((a, idx) =>
          typeof a === 'string' ? { id: `att_${idx}`, name: a } : a
        )
      : [];
    return files.map((f) => f.name).join(', ');
  }
  if (field.type === 'barcode') {
    return displayValue.trim();
  }
  return rawValue === null || rawValue === undefined ? '' : String(rawValue);
}

export const GridCellEditor: React.FC<{
  unitData: IBaseUnitData;
  table: IBaseTable;
  row: IBaseEvaluatedRow;
  field: IBaseField;
  readOnly?: boolean;
  externalEditing?: boolean;
  externalInitialValue?: unknown;
  personOptions?: IBasePeopleOption[];
  groupOptions?: IBasePeopleOption[];
  onUpdateCell: (value: BaseCellValue) => void;
  onOpenLinkPicker: () => void;
  onTriggerButton: (label: string) => void;
  onStartEditing?: () => void;
  onStopEditing?: () => void;
}> = ({
  unitData,
  table,
  row,
  field,
  readOnly = false,
  externalEditing = false,
  externalInitialValue,
  personOptions = [],
  groupOptions = [],
  onUpdateCell,
  onOpenLinkPicker,
  onTriggerButton,
  onStartEditing,
  onStopEditing,
}) => {
  const rawValue = row.values[field.id];
  const displayValue = row.displayValues[field.id] ?? '';
  const isReadonly = Boolean(readOnly || field.readonly);
  const isUrlField =
    field.type === 'url' || (field.type === 'link' && !isRelationalLinkField(field));

  const effectiveSourceValue = (
    externalEditing && externalInitialValue !== undefined ? externalInitialValue : rawValue
  ) as BaseCellValue;

  const [editing, setEditing] = useState(Boolean(externalEditing && !isReadonly));
  const [draft, setDraft] = useState(() =>
    deriveInitialTextDraft(field, effectiveSourceValue, displayValue)
  );
  const [draftLinkText, setDraftLinkText] = useState(
    () => deriveInitialHyperlinkDrafts(effectiveSourceValue, displayValue).text
  );
  const [draftLinkUrl, setDraftLinkUrl] = useState(
    () => deriveInitialHyperlinkDrafts(effectiveSourceValue, displayValue).url
  );

  const dirtyRef = useRef(false);
  const prevExternalEditingRef = useRef(Boolean(externalEditing));

  const commitTextDraft = (currentDraft: string) => {
    const trimmed = currentDraft.trim();
    if (
      field.type === 'number' ||
      field.type === 'currency' ||
      field.type === 'percent' ||
      field.type === 'progress'
    ) {
      const parsed = toNumericValue(trimmed);
      onUpdateCell(parsed ?? (trimmed === '' ? null : trimmed));
    } else if (field.type === 'person' || field.type === 'group') {
      const opts = field.type === 'group' ? groupOptions : personOptions;
      const names = trimmed
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
      const mapped = names.map((n, idx) => {
        const matchedOpt = opts.find((o) => o.name === n || o.id === n);
        if (matchedOpt) {
          return {
            id: matchedOpt.id,
            name: matchedOpt.name,
            email: matchedOpt.email,
            avatar: matchedOpt.avatar,
            avatarColor: matchedOpt.avatarColor || '#2563eb',
          };
        }
        return { id: `usr_${idx}_${n}`, name: n, avatarColor: '#2563eb' };
      });
      if (
        rawValue &&
        !Array.isArray(rawValue) &&
        typeof rawValue === 'object' &&
        mapped.length === 1
      ) {
        onUpdateCell(mapped[0]);
      } else {
        onUpdateCell(mapped);
      }
    } else if (field.type === 'attachment') {
      const names = trimmed
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
      onUpdateCell(names.map((n, idx) => ({ id: `att_${idx}`, name: n })));
    } else {
      onUpdateCell(currentDraft);
    }
  };

  useEffect(() => {
    const wasExternal = prevExternalEditingRef.current;
    prevExternalEditingRef.current = Boolean(externalEditing);

    if (externalEditing && !wasExternal && !isReadonly) {
      const seedVal = (
        externalInitialValue !== undefined ? externalInitialValue : rawValue
      ) as BaseCellValue;
      if (isUrlField) {
        const hlDrafts = deriveInitialHyperlinkDrafts(seedVal, displayValue);
        setDraftLinkText(hlDrafts.text);
        setDraftLinkUrl(hlDrafts.url);
      } else {
        setDraft(deriveInitialTextDraft(field, seedVal, displayValue));
      }
      dirtyRef.current = externalInitialValue !== undefined;
      setEditing(true);
    } else if (!externalEditing && wasExternal) {
      if (dirtyRef.current && !isReadonly) {
        if (isUrlField) {
          onUpdateCell(buildHyperlinkValueFromInputs(draftLinkText, draftLinkUrl));
        } else {
          commitTextDraft(draft);
        }
        dirtyRef.current = false;
      }
      setEditing(false);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [externalEditing, isReadonly]);

  const isEditing = !isReadonly && (editing || Boolean(externalEditing));

  const beginEditing = () => {
    if (isReadonly) return;
    if (isUrlField) {
      const hlDrafts = deriveInitialHyperlinkDrafts(rawValue, displayValue);
      setDraftLinkText(hlDrafts.text);
      setDraftLinkUrl(hlDrafts.url);
    } else {
      setDraft(deriveInitialTextDraft(field, rawValue, displayValue));
    }
    dirtyRef.current = false;
    setEditing(true);
    onStartEditing?.();
  };

  const closeEditing = () => {
    dirtyRef.current = false;
    setEditing(false);
    onStopEditing?.();
  };

  // 1. Read-only Computed & System Auto Fields
  if (isComputedBaseField(field.type)) {
    return (
      <div className="univer-bases-cell-computed" title={`自动计算 (${field.type})`}>
        {field.type === 'lookup' && Array.isArray(rawValue) && rawValue.length > 0 ? (
          <div className="univer-bases-tag-wrap">
            {rawValue.map((item, idx) => (
              <span
                key={`${String(item)}-${idx}`}
                className="univer-bases-pill univer-bases-pill--neutral"
              >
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
        disabled={isReadonly}
        role="checkbox"
        onClick={() => {
          if (!isReadonly) onUpdateCell(!checked);
        }}
      >
        {checked && <BaseCheckIcon />}
      </button>
    );
  }

  // 3. Rating (interactive SVG stars)
  if (field.type === 'rating') {
    const maxStars = field.config?.maxRating ?? field.config?.max ?? 5;
    const current = Math.round(toNumericValue(rawValue) ?? 0);
    return (
      <div className="univer-bases-rating-stars">
        {Array.from({ length: maxStars }, (_, idx) => {
          const starVal = idx + 1;
          return (
            <BaseStarSvg
              key={starVal}
              filled={starVal <= current}
              onClick={() => {
                if (!isReadonly) {
                  onUpdateCell(starVal === current ? 0 : starVal);
                }
              }}
            />
          );
        })}
      </div>
    );
  }

  // 4. Single Select
  if (field.type === 'singleSelect') {
    const opts = field.config?.options ?? [];
    const matched = opts.find(
      (o) => o.id === rawValue || o.name === rawValue || o.name === displayValue
    );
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
        {!isReadonly && (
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
        )}
      </div>
    );
  }

  // 5. Multi Select
  if (field.type === 'multiSelect') {
    const opts = field.config?.options ?? [];
    const currentArr = Array.isArray(rawValue)
      ? rawValue.map(String)
      : displayValue
        ? displayValue
            .split(',')
            .map((s) => s.trim())
            .filter(Boolean)
        : [];
    return (
      <div
        className="univer-bases-tag-wrap"
        onClick={() => {
          if (isReadonly) return;
          if (isEditing) {
            closeEditing();
          } else {
            beginEditing();
          }
        }}
      >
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
        {isEditing && (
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
        {!isReadonly && (
          <button
            type="button"
            className="univer-bases-link-add-btn"
            title="选择关联记录"
            onClick={onOpenLinkPicker}
          >
            <BasePlusIcon />
          </button>
        )}
      </div>
    );
  }

  // 6b. Progress Visual Bar Field
  if (field.type === 'progress' && !isEditing) {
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
        style={{
          display: 'flex',
          alignItems: 'center',
          gap: 8,
          width: '100%',
          cursor: isReadonly ? 'default' : 'pointer',
        }}
        onClick={beginEditing}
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
    if (!isEditing && codeText) {
      const { bars, totalWidth } = buildLinearBarcodeBars(codeText);
      return (
        <div className="univer-bases-barcode-badge" onClick={beginEditing}>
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
        disabled={isReadonly}
        onClick={() => {
          if (!isReadonly) onTriggerButton(label);
        }}
      >
        {label}
      </button>
    );
  }

  // 9. Person & Group Field (with configured personOptions / groupOptions picker!)
  if (field.type === 'person' || field.type === 'group') {
    const people = normalizePeopleList(rawValue, displayValue);
    const availableOptions = field.type === 'group' ? groupOptions : personOptions;

    if (!isEditing) {
      return (
        <div className="univer-bases-tag-wrap" onClick={beginEditing}>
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

    if (availableOptions.length > 0) {
      const isSingleObject = Boolean(
        rawValue && !Array.isArray(rawValue) && typeof rawValue === 'object'
      );
      return (
        <div
          className="univer-bases-inline-dropdown"
          data-testid={`bases-${field.type}-options-picker`}
          onClick={(e) => e.stopPropagation()}
        >
          {availableOptions.map((opt) => {
            const active = people.some((p) => p.id === opt.id || p.name === opt.name);
            return (
              <label
                key={opt.id}
                className="univer-bases-checkbox-label"
                data-testid={`bases-people-option-${opt.id}`}
              >
                <input
                  type="checkbox"
                  checked={active}
                  onChange={() => {
                    const entry: IBasePerson = {
                      id: opt.id,
                      name: opt.name,
                      email: opt.email,
                      avatar: opt.avatar,
                      avatarColor: opt.avatarColor || '#2563eb',
                    };
                    if (isSingleObject) {
                      onUpdateCell(active ? null : entry);
                    } else {
                      const next = active
                        ? people.filter((p) => p.id !== opt.id && p.name !== opt.name)
                        : [...people, entry];
                      onUpdateCell(next);
                    }
                  }}
                />
                <span>{opt.name}</span>
              </label>
            );
          })}
          <input
            type="text"
            className="univer-bases-cell-input"
            placeholder="输入或回车确认..."
            value={draft}
            onChange={(e) => {
              dirtyRef.current = true;
              setDraft(e.target.value);
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                commitTextDraft(draft);
                closeEditing();
              }
              if (e.key === 'Escape') {
                closeEditing();
              }
            }}
          />
        </div>
      );
    }
  }

  // 10. Attachment Field
  if (field.type === 'attachment' && !isEditing) {
    const files: IBaseAttachment[] = Array.isArray(rawValue)
      ? (rawValue as Array<IBaseAttachment | string>).map((a, idx) =>
          typeof a === 'string' ? { id: `att_${idx}`, name: a } : a
        )
      : [];
    return (
      <div className="univer-bases-tag-wrap" onClick={beginEditing}>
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
        disabled={isReadonly}
        value={dateVal}
        onChange={(e) => {
          if (!isReadonly) onUpdateCell(e.target.value);
        }}
      />
    );
  }

  // 12. Dual-Field { text, url } Hyperlink Editor
  if (isUrlField && isEditing) {
    const commitHyperlink = () => {
      onUpdateCell(buildHyperlinkValueFromInputs(draftLinkText, draftLinkUrl));
      closeEditing();
    };

    return (
      <div
        className="univer-bases-hyperlink-editor"
        data-testid="bases-hyperlink-editor"
        style={{ display: 'flex', flexDirection: 'column', gap: 4, width: '100%' }}
        onClick={(e) => e.stopPropagation()}
        onBlur={(e) => {
          const nextFocused = e.relatedTarget as Node | null;
          if (nextFocused && e.currentTarget.contains(nextFocused)) {
            return;
          }
          commitHyperlink();
        }}
      >
        <input
          type="text"
          className="univer-bases-cell-input"
          data-testid="bases-hyperlink-text-input"
          aria-label="显示文本"
          placeholder="显示文本 / Label"
          value={draftLinkText}
          onChange={(e) => {
            dirtyRef.current = true;
            setDraftLinkText(e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') commitHyperlink();
            if (e.key === 'Escape') closeEditing();
          }}
        />
        <input
          type="text"
          className="univer-bases-cell-input"
          data-testid="bases-hyperlink-url-input"
          aria-label="链接地址"
          placeholder="链接地址 / URL"
          autoFocus
          value={draftLinkUrl}
          onChange={(e) => {
            dirtyRef.current = true;
            setDraftLinkUrl(e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') commitHyperlink();
            if (e.key === 'Escape') closeEditing();
          }}
        />
      </div>
    );
  }

  // 13. Standard Inline Text / Number / Currency / Percent / Progress / Email / Phone / Duration Editor
  if (isEditing) {
    const commit = () => {
      commitTextDraft(draft);
      closeEditing();
    };

    return (
      <input
        type="text"
        className="univer-bases-cell-input"
        data-testid="bases-cell-inline-input"
        autoFocus
        value={draft}
        onChange={(e) => {
          dirtyRef.current = true;
          setDraft(e.target.value);
        }}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === 'Enter') commit();
          if (e.key === 'Escape') closeEditing();
        }}
      />
    );
  }

  void table;
  const isRightAligned =
    field.type === 'number' || field.type === 'currency' || field.type === 'percent';

  if (isUrlField) {
    const hyperlink = extractHyperlinkValue(rawValue);
    return (
      <div className="univer-bases-cell-text" onClick={beginEditing}>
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
      onClick={beginEditing}
    >
      {displayValue}
    </div>
  );
};
