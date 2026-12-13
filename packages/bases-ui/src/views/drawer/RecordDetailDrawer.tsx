import { generateRandomId } from '@univerjs/core';
import {
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  type BaseCellValue,
  DeleteBaseRecordCommentCommand,
  DeleteBaseRecordsCommand,
  extractHyperlinkValue,
  formatBaseCellValue,
  getLinkTargetTableId,
  type IBaseDetailLayout,
  type IBaseDetailSection,
  type IBaseField,
  type IBasePerson,
  type IBaseRecord,
  type IBaseRecordComment,
  isAllowMultipleLink,
  isComputedBaseField,
  isRelationalLinkField,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  resolveBaseCellValue,
  resolveBaseDetailLayout,
  resolveLinkedRecordItems,
  toBaseIsoDate,
  toNumericValue,
  UpdateBaseDetailLayoutCommand,
  UpdateBaseRecordCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCheckIcon,
  BaseChevronDownIcon,
  BaseChevronRightIcon,
  BaseCloseIcon,
  BaseColumnsIcon,
  BaseCommentIcon,
  BaseFieldTypeIcon,
  BaseLinkIcon,
  BasePlusIcon,
  BaseSendIcon,
  BaseStarSvg,
  BaseTrashIcon,
} from '../../icons/base-icons';
import {
  buildHyperlinkValueFromInputs,
  normalizePeopleList,
} from '../grid/GridCellEditor';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const RecordDetailDrawer: React.FC = () => {
  const {
    unit,
    snapshot,
    commandService,
    selectionService,
    selectionState,
    uiState,
    uiStateService,
  } = useActiveBaseWorkspace();
  const [creatingSection, setCreatingSection] = useState(false);
  const [newSectionTitle, setNewSectionTitle] = useState('');
  const [newSectionFieldIds, setNewSectionFieldIds] = useState<string[]>([]);
  const [commentText, setCommentText] = useState('');
  const [commentAuthor, setCommentAuthor] = useState('当前成员');
  const [hideResolvedComments, setHideResolvedComments] = useState(false);
  const [replyingCommentId, setReplyingCommentId] = useState<string | null>(null);
  const [replyText, setReplyText] = useState('');

  const recordId = selectionState.activeRecordDrawerId;
  const draftValues = uiState?.draftRecordValues ?? null;
  const isDraftMode = !recordId && draftValues !== null;
  if (!unit || !snapshot || (!recordId && !isDraftMode)) return null;

  const table = unit.getActiveTable();
  const activeView = unit.getActiveView();
  if (!table) return null;

  const record: IBaseRecord | undefined = isDraftMode
    ? {
        id: '__draft__',
        createdTime: '',
        lastModifiedTime: '',
        cells: draftValues as Record<string, BaseCellValue>,
        values: draftValues as Record<string, BaseCellValue>,
      }
    : recordId
      ? table.records[recordId]
      : undefined;
  if (!record) return null;

  const unitId = unit.getUnitId();
  const disableEdit = Boolean(uiState?.disableEdit);
  const personOptions = uiState?.personOptions ?? [];
  const groupOptions = uiState?.groupOptions ?? [];
  const fields = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  const currentLayout: IBaseDetailLayout = activeView?.detailLayout ?? table.detailLayout ?? {
    columns: 1,
  };
  const resolvedLayout = resolveBaseDetailLayout(table, activeView);

  const commitDetailLayout = (nextLayout: IBaseDetailLayout) => {
    commandService.syncExecuteCommand(UpdateBaseDetailLayoutCommand.id, {
      unitId,
      tableId: table.id,
      ...(activeView?.detailLayout ? { viewId: activeView.id } : {}),
      detailLayout: nextLayout,
    });
  };

  const toggleSectionCollapsed = (sectionId: string) => {
    const existingSections: IBaseDetailSection[] =
      currentLayout.sections && currentLayout.sections.length > 0
        ? currentLayout.sections
        : resolvedLayout.sections.map((s) => ({
            id: s.id,
            title: s.title,
            collapsed: s.collapsed,
            fieldIds: s.fields.map((f) => f.id),
          }));

    commitDetailLayout({
      ...currentLayout,
      sections: existingSections.map((s) =>
        s.id === sectionId ? { ...s, collapsed: !s.collapsed } : s
      ),
    });
  };

  const handleCreateSection = () => {
    const title = newSectionTitle.trim() || `自定义分组 ${(currentLayout.sections?.length ?? 0) + 1}`;
    const chosenFieldIds =
      newSectionFieldIds.length > 0
        ? newSectionFieldIds
        : fields.slice(0, Math.min(3, fields.length)).map((f) => f.id);

    const prevSections = currentLayout.sections ?? [];
    const cleanedPrev = prevSections.map((sec) => ({
      ...sec,
      fieldIds: sec.fieldIds.filter((fid) => !chosenFieldIds.includes(fid)),
    }));

    const nextSections: IBaseDetailSection[] = [
      ...cleanedPrev,
      {
        id: `sec_${generateRandomId(5)}`,
        title,
        collapsed: false,
        fieldIds: chosenFieldIds,
      },
    ];

    commitDetailLayout({
      ...currentLayout,
      sections: nextSections,
    });
    setNewSectionTitle('');
    setNewSectionFieldIds([]);
    setCreatingSection(false);
  };

  const handleDeleteSection = (sectionId: string) => {
    if (!currentLayout.sections) return;
    const nextSections = currentLayout.sections.filter((s) => s.id !== sectionId);
    commitDetailLayout({
      ...currentLayout,
      sections: nextSections.length > 0 ? nextSections : undefined,
    });
  };

  const updateCell = (fieldId: string, value: unknown) => {
    if (disableEdit) return;
    if (isDraftMode && uiStateService) {
      uiStateService.setDraftRecordValues({
        ...(draftValues ?? {}),
        [fieldId]: value,
      });
      return;
    }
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

  const renderFieldControl = (field: IBaseField) => {
    const val = resolveBaseCellValue(snapshot, table.id, record, field);
    const disp = formatBaseCellValue(snapshot, table.id, field, val);

    return (
      <div
        key={field.id}
        className="univer-bases-drawer__field"
        data-testid={`bases-detail-field-${field.id}`}
      >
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
              disabled={disableEdit}
              checked={Boolean(val)}
              onChange={(e) => updateCell(field.id, e.target.checked)}
            />
            <span>{val ? '已勾选' : '未勾选'}</span>
          </label>
        ) : field.type === 'singleSelect' ? (
          <select
            className="univer-bases-select"
            disabled={disableEdit}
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
                    disabled={disableEdit}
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
            {Array.from({ length: field.config?.maxRating ?? 5 }, (_, idx) => (
              <BaseStarSvg
                key={idx}
                filled={idx + 1 <= Math.round(toNumericValue(val) ?? 0)}
                onClick={() => {
                  if (!disableEdit) updateCell(field.id, idx + 1);
                }}
              />
            ))}
          </div>
        ) : isRelationalLinkField(field) ? (
          <div className="univer-bases-link-cell">
            {resolveLinkedRecordItems(snapshot, record, field).map((item) => (
              <span key={item.id} className="univer-bases-link-chip">
                <BaseLinkIcon />
                <span>{item.title}</span>
              </span>
            ))}
            {getLinkTargetTableId(field) && !isDraftMode && !disableEdit && (
              <button
                type="button"
                className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
                onClick={() => {
                  selectionService.openLinkPicker({
                    tableId: table.id,
                    recordId: record.id,
                    fieldId: field.id,
                    linkedTableId: getLinkTargetTableId(field)!,
                    allowMultiple: isAllowMultipleLink(field),
                  });
                }}
              >
                <BasePlusIcon />
                <span>配置关联记录</span>
              </button>
            )}
          </div>
        ) : field.type === 'person' || field.type === 'group' ? (
          (() => {
            const people = normalizePeopleList(val, disp);
            const opts = field.type === 'group' ? groupOptions : personOptions;
            const isSingleObject = Boolean(val && !Array.isArray(val) && typeof val === 'object');
            return (
              <div
                style={{ display: 'flex', flexDirection: 'column', gap: 6 }}
                data-testid={`bases-drawer-${field.type}-editor-${field.id}`}
              >
                {opts.length > 0 && (
                  <div className="univer-bases-tag-wrap">
                    {opts.map((opt) => {
                      const active = people.some((p) => p.id === opt.id || p.name === opt.name);
                      return (
                        <label
                          key={opt.id}
                          className="univer-bases-checkbox-label"
                          data-testid={`bases-drawer-people-option-${opt.id}`}
                        >
                          <input
                            type="checkbox"
                            disabled={disableEdit}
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
                                updateCell(field.id, active ? null : entry);
                              } else {
                                const next = active
                                  ? people.filter((p) => p.id !== opt.id && p.name !== opt.name)
                                  : [...people, entry];
                                updateCell(field.id, next);
                              }
                            }}
                          />
                          <span>{opt.name}</span>
                        </label>
                      );
                    })}
                  </div>
                )}
                <input
                  type="text"
                  className="univer-bases-input"
                  disabled={disableEdit}
                  value={people.map((p) => p.name).join(', ')}
                  onChange={(e) => {
                    const names = e.target.value
                      .split(',')
                      .map((s) => s.trim())
                      .filter(Boolean);
                    const mapped: IBasePerson[] = names.map((n, idx) => {
                      const matched = opts.find((o) => o.name === n || o.id === n);
                      return matched
                        ? {
                            id: matched.id,
                            name: matched.name,
                            email: matched.email,
                            avatar: matched.avatar,
                            avatarColor: matched.avatarColor || '#2563eb',
                          }
                        : { id: `usr_${idx}_${n}`, name: n, avatarColor: '#2563eb' };
                    });
                    updateCell(
                      field.id,
                      isSingleObject && mapped.length === 1 ? mapped[0] : mapped
                    );
                  }}
                />
              </div>
            );
          })()
        ) : field.type === 'progress' ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }} data-testid="bases-progress-bar">
            <input
              type="range"
              disabled={disableEdit}
              min={field.config?.start ?? 0}
              max={field.config?.end ?? 100}
              value={Math.round(toNumericValue(val) ?? 0)}
              onChange={(e) => updateCell(field.id, Number(e.target.value))}
              style={{ flex: 1 }}
            />
            <span>{disp || '0%'}</span>
          </div>
        ) : field.type === 'link' || field.type === 'url' ? (
          (() => {
            const rawObj =
              val && typeof val === 'object' && !Array.isArray(val) && 'url' in val
                ? (val as { text?: unknown; url?: unknown })
                : null;
            const link = extractHyperlinkValue(val);
            const currentUrl = rawObj
              ? typeof rawObj.url === 'string'
                ? rawObj.url
                : ''
              : (link?.url ?? disp);
            const currentText = rawObj
              ? typeof rawObj.text === 'string'
                ? rawObj.text
                : ''
              : link && link.text !== link.url
                ? link.text
                : '';

            return (
              <div
                style={{ display: 'flex', flexDirection: 'column', gap: 4 }}
                data-testid="bases-drawer-hyperlink-editor"
              >
                <input
                  type="text"
                  className="univer-bases-input"
                  data-testid={`bases-hyperlink-text-input-${field.id}`}
                  aria-label={`${field.name} 显示文本`}
                  placeholder="显示文本 / Label"
                  disabled={disableEdit}
                  value={currentText}
                  onChange={(e) =>
                    updateCell(field.id, buildHyperlinkValueFromInputs(e.target.value, currentUrl))
                  }
                />
                <input
                  type="text"
                  className="univer-bases-input"
                  data-testid={`bases-hyperlink-url-input-${field.id}`}
                  aria-label={`${field.name} 链接地址`}
                  placeholder="链接地址 / URL"
                  disabled={disableEdit}
                  value={currentUrl}
                  onChange={(e) =>
                    updateCell(field.id, buildHyperlinkValueFromInputs(currentText, e.target.value))
                  }
                />
                {link && link.url && (
                  <a
                    href={link.url}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="univer-bases-link-text"
                    data-testid="bases-hyperlink-anchor"
                  >
                    {link.text || link.url}
                  </a>
                )}
              </div>
            );
          })()
        ) : field.type === 'date' ? (
          <input
            type="date"
            className="univer-bases-input"
            disabled={disableEdit}
            value={toBaseIsoDate(val) ?? ''}
            onChange={(e) => updateCell(field.id, e.target.value)}
          />
        ) : (
          <input
            type="text"
            className="univer-bases-input"
            disabled={disableEdit}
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
  };

  const closeDrawer = () => {
    selectionService.openRecordDrawer(null);
    uiStateService?.setDraftRecordValues(null);
  };

  return (
    <div
      className="univer-bases-drawer-backdrop"
      onClick={closeDrawer}
    >
      <aside
        className={`univer-bases-drawer ${resolvedLayout.columns === 2 ? 'is-two-col' : ''}`}
        data-testid="bases-record-detail-drawer"
        data-columns={resolvedLayout.columns}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="univer-bases-drawer__header">
          <div>
            <span className="univer-bases-muted-key">{table.name} · 记录详情</span>
            <h3 className="univer-bases-drawer__title">{recordTitle || '未命名记录'}</h3>
          </div>
          <div className="univer-bases-inline-flex">
            {!disableEdit &&
              (isDraftMode ? (
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                  onClick={() => {
                    commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                      unitId,
                      tableId: table.id,
                      cells: (draftValues ?? {}) as Record<string, BaseCellValue>,
                    });
                    closeDrawer();
                  }}
                >
                  <span>保存记录</span>
                </button>
              ) : (
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--danger univer-bases-btn--sm"
                  onClick={() => {
                    commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
                      unitId,
                      tableId: table.id,
                      recordIds: [record.id],
                    });
                    closeDrawer();
                  }}
                >
                  <BaseTrashIcon />
                  <span>删除</span>
                </button>
              ))}
            <button
              type="button"
              className="univer-bases-icon-btn"
              onClick={() => selectionService.openRecordDrawer(null)}
            >
              <BaseCloseIcon />
            </button>
          </div>
        </div>

        {/* Custom Detail Layout Controls: 1-Column / 2-Column & Add Section */}
        <div className="univer-bases-drawer__layout-bar" data-testid="bases-detail-layout-bar">
          <div className="univer-bases-inline-flex">
            <BaseColumnsIcon />
            <div className="univer-bases-segmented" role="group" aria-label="单栏双栏切换">
              <button
                type="button"
                className={`univer-bases-segmented__item ${resolvedLayout.columns === 1 ? 'is-active' : ''}`}
                data-testid="bases-detail-col-1"
                onClick={() => commitDetailLayout({ ...currentLayout, columns: 1 })}
              >
                单栏
              </button>
              <button
                type="button"
                className={`univer-bases-segmented__item ${resolvedLayout.columns === 2 ? 'is-active' : ''}`}
                data-testid="bases-detail-col-2"
                onClick={() => commitDetailLayout({ ...currentLayout, columns: 2 })}
              >
                双栏
              </button>
            </div>
          </div>

          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            data-testid="bases-detail-add-section-btn"
            onClick={() => setCreatingSection((prev) => !prev)}
          >
            <BasePlusIcon />
            <span>新建字段分组</span>
          </button>
        </div>

        {creatingSection && (
          <div className="univer-bases-drawer__new-section" data-testid="bases-detail-new-section-box">
            <div className="univer-bases-form-row">
              <label>分组标题</label>
              <input
                type="text"
                className="univer-bases-input"
                placeholder="例如：排期与预算信息"
                value={newSectionTitle}
                onChange={(e) => setNewSectionTitle(e.target.value)}
              />
            </div>
            <div className="univer-bases-form-row">
              <label>选择纳入该分组的字段</label>
              <div className="univer-bases-tag-wrap">
                {fields.map((f) => {
                  const checked = newSectionFieldIds.includes(f.id);
                  return (
                    <label key={f.id} className="univer-bases-checkbox-label">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() =>
                          setNewSectionFieldIds((prev) =>
                            checked
                              ? prev.filter((id) => id !== f.id)
                              : [...prev, f.id]
                          )
                        }
                      />
                      <span>{f.name}</span>
                    </label>
                  );
                })}
              </div>
            </div>
            <div className="univer-bases-inline-flex" style={{ justifyContent: 'flex-end' }}>
              <button
                type="button"
                className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
                onClick={() => setCreatingSection(false)}
              >
                取消
              </button>
              <button
                type="button"
                className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                onClick={handleCreateSection}
              >
                创建分组
              </button>
            </div>
          </div>
        )}

        <div className="univer-bases-drawer__body">
          {resolvedLayout.sections.map((section) => {
            const isCustom = Boolean(
              currentLayout.sections?.some((s) => s.id === section.id)
            );
            return (
              <section
                key={section.id}
                className="univer-bases-drawer__section"
                data-testid={`bases-detail-section-${section.id}`}
              >
                <div className="univer-bases-drawer__section-header">
                  <button
                    type="button"
                    className="univer-bases-drawer__section-toggle"
                    onClick={() => toggleSectionCollapsed(section.id)}
                  >
                    {section.collapsed ? (
                      <BaseChevronRightIcon />
                    ) : (
                      <BaseChevronDownIcon />
                    )}
                    <strong>{section.title}</strong>
                    <span className="univer-bases-badge-count">
                      {section.fields.length}
                    </span>
                  </button>
                  {isCustom && (
                    <button
                      type="button"
                      className="univer-bases-icon-btn"
                      title="移除此分组（字段自动归还）"
                      onClick={() => handleDeleteSection(section.id)}
                    >
                      <BaseTrashIcon />
                    </button>
                  )}
                </div>

                {!section.collapsed && (
                  <div
                    className={`univer-bases-drawer__fields-grid ${
                      resolvedLayout.columns === 2
                        ? 'is-two-columns'
                        : 'is-one-column'
                    }`}
                    data-testid={`bases-detail-grid-${section.id}`}
                  >
                    {section.fields.map((field) => renderFieldControl(field))}
                  </div>
                )}
              </section>
            );
          })}

          {/* Record-Anchored Thread Comments Panel */}
          <section
            className="univer-bases-drawer__section univer-bases-comments-panel"
            data-testid="bases-record-comments-panel"
          >
            <div className="univer-bases-drawer__section-header">
              <div className="univer-bases-inline-flex">
                <BaseCommentIcon />
                <strong>记录评论与讨论串</strong>
                <span className="univer-bases-badge-count">
                  {(table.recordComments?.[record.id] ?? []).length}
                </span>
              </div>
              <label className="univer-bases-checkbox-label">
                <input
                  type="checkbox"
                  checked={hideResolvedComments}
                  onChange={(e) => setHideResolvedComments(e.target.checked)}
                />
                <span>仅看未解决</span>
              </label>
            </div>

            {(snapshot.collaborators?.length ?? 0) > 0 && (
              <div
                className="univer-bases-comment-mentions-bar"
                data-testid="bases-comment-mentions-bar"
              >
                <span className="univer-bases-muted-key">快捷提及:</span>
                {(snapshot.collaborators ?? []).map((collab) => (
                  <button
                    key={collab.id}
                    type="button"
                    className="univer-bases-mention-chip-btn"
                    data-testid={`bases-mention-btn-${collab.id}`}
                    onClick={() =>
                      setCommentText((prev) =>
                        prev ? `${prev} @${collab.name} ` : `@${collab.name} `
                      )
                    }
                  >
                    @{collab.name}
                  </button>
                ))}
              </div>
            )}

            <div className="univer-bases-comment-composer">
              <div className="univer-bases-inline-flex" style={{ width: '100%' }}>
                <input
                  type="text"
                  className="univer-bases-input"
                  style={{ maxWidth: 110 }}
                  aria-label="评论署名"
                  value={commentAuthor}
                  onChange={(e) => setCommentAuthor(e.target.value)}
                />
                <input
                  type="text"
                  className="univer-bases-input"
                  placeholder="输入评论内容，支持 @成员 协作讨论..."
                  data-testid="bases-comment-input"
                  value={commentText}
                  onChange={(e) => setCommentText(e.target.value)}
                />
                <button
                  type="button"
                  className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                  data-testid="bases-comment-submit-btn"
                  disabled={!commentText.trim()}
                  onClick={() => {
                    if (!commentText.trim()) return;
                    commandService.syncExecuteCommand(AddBaseRecordCommentCommand.id, {
                      unitId,
                      tableId: table.id,
                      recordId: record.id,
                      author: commentAuthor.trim() || '当前成员',
                      text: commentText.trim(),
                    });
                    setCommentText('');
                  }}
                >
                  <BaseSendIcon />
                  <span>发送</span>
                </button>
              </div>
            </div>

            <div className="univer-bases-comment-list">
              {(table.recordComments?.[record.id] ?? [])
                .filter((cmt: IBaseRecordComment) => !hideResolvedComments || !cmt.resolved)
                .map((cmt: IBaseRecordComment) => (
                  <div
                    key={cmt.id}
                    className={`univer-bases-comment-card ${cmt.resolved ? 'is-resolved' : ''}`}
                    data-testid={`bases-comment-item-${cmt.id}`}
                  >
                    <div className="univer-bases-comment-card__top">
                      <div className="univer-bases-inline-flex">
                        <strong className="univer-bases-comment-author">{cmt.author}</strong>
                        <span className="univer-bases-muted-key">{cmt.createdAt}</span>
                        {cmt.resolved && (
                          <span
                            className="univer-bases-pill univer-bases-auto-status--success"
                            data-testid={`bases-comment-resolved-badge-${cmt.id}`}
                          >
                            已解决
                          </span>
                        )}
                      </div>

                      <div className="univer-bases-inline-flex">
                        <button
                          type="button"
                          className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
                          data-testid={`bases-comment-resolve-btn-${cmt.id}`}
                          onClick={() =>
                            commandService.syncExecuteCommand(
                              ResolveBaseRecordCommentCommand.id,
                              {
                                unitId,
                                tableId: table.id,
                                recordId: record.id,
                                commentId: cmt.id,
                                resolved: !cmt.resolved,
                              }
                            )
                          }
                        >
                          <BaseCheckIcon />
                          <span>{cmt.resolved ? '重新打开' : '解决'}</span>
                        </button>

                        <button
                          type="button"
                          className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
                          data-testid={`bases-comment-reply-toggle-${cmt.id}`}
                          onClick={() =>
                            setReplyingCommentId((prev) => (prev === cmt.id ? null : cmt.id))
                          }
                        >
                          <span>回复</span>
                        </button>

                        <button
                          type="button"
                          className="univer-bases-icon-btn"
                          title="删除该讨论串"
                          data-testid={`bases-comment-delete-btn-${cmt.id}`}
                          onClick={() =>
                            commandService.syncExecuteCommand(
                              DeleteBaseRecordCommentCommand.id,
                              {
                                unitId,
                                tableId: table.id,
                                recordId: record.id,
                                commentId: cmt.id,
                              }
                            )
                          }
                        >
                          <BaseTrashIcon />
                        </button>
                      </div>
                    </div>

                    <div className="univer-bases-comment-text">{cmt.text}</div>

                    {(cmt.mentions?.length ?? 0) > 0 && (
                      <div className="univer-bases-inline-flex" style={{ flexWrap: 'wrap' }}>
                        {(cmt.mentions ?? []).map((m) => (
                          <span key={m} className="univer-bases-link-chip">
                            @{m}
                          </span>
                        ))}
                      </div>
                    )}

                    {cmt.replies.length > 0 && (
                      <div className="univer-bases-comment-replies">
                        {cmt.replies.map((rpl) => (
                          <div
                            key={rpl.id}
                            className="univer-bases-comment-reply-item"
                            data-testid={`bases-comment-reply-${rpl.id}`}
                          >
                            <div className="univer-bases-inline-flex">
                              <strong>{rpl.author}</strong>
                              <span className="univer-bases-muted-key">{rpl.createdAt}</span>
                            </div>
                            <div>{rpl.text}</div>
                          </div>
                        ))}
                      </div>
                    )}

                    {replyingCommentId === cmt.id && (
                      <div className="univer-bases-inline-flex" style={{ marginTop: 6 }}>
                        <input
                          type="text"
                          className="univer-bases-input"
                          placeholder={`回复 ${cmt.author}...`}
                          data-testid={`bases-comment-reply-input-${cmt.id}`}
                          value={replyText}
                          onChange={(e) => setReplyText(e.target.value)}
                        />
                        <button
                          type="button"
                          className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
                          disabled={!replyText.trim()}
                          onClick={() => {
                            if (!replyText.trim()) return;
                            commandService.syncExecuteCommand(
                              ReplyBaseRecordCommentCommand.id,
                              {
                                unitId,
                                tableId: table.id,
                                recordId: record.id,
                                commentId: cmt.id,
                                author: commentAuthor.trim() || '当前成员',
                                text: replyText.trim(),
                              }
                            );
                            setReplyText('');
                            setReplyingCommentId(null);
                          }}
                        >
                          发送回复
                        </button>
                      </div>
                    )}
                  </div>
                ))}

              {(table.recordComments?.[record.id] ?? []).length === 0 && (
                <div className="univer-bases-empty-hint">
                  暂无评论讨论，发起首条 @成员 协作评论吧
                </div>
              )}
            </div>
          </section>
        </div>

        <div className="univer-bases-drawer__footer">
          <span>创建时间: {record.createdTime}</span>
          <span>最后更新: {record.lastModifiedTime}</span>
        </div>
      </aside>
    </div>
  );
};
