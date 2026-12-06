import { ICommandService } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  AddSlidePageCommand,
  AddSlideSectionCommand,
  createElementsFromLayout,
  DeleteSlidePageCommand,
  DeleteSlideSectionCommand,
  DuplicateSlidePageCommand,
  type ISlidePage,
  type ISlideSection,
  ISlideSelectionService,
  ReorderSlidePagesCommand,
  renderSlidePageToSvg,
  SetActiveSlidePageCommand,
  type SlideLayoutType,
  UpdateSlidePagePropsCommand,
  UpdateSlideSectionCommand,
} from '@yudaocode/univer-slides';
import React, { useState } from 'react';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

const LAYOUT_OPTIONS: Array<{ type: SlideLayoutType; label: string; desc: string }> = [
  { type: 'titleAndContent', label: '标题和内容', desc: '顶部标题 + 正文核心区' },
  { type: 'title', label: '标题幻灯片', desc: '居中主副标题封面' },
  { type: 'sectionHeader', label: '节标题', desc: '章节过渡导读页' },
  { type: 'twoColumn', label: '两栏内容', desc: '左右双栏并列要点' },
  { type: 'comparison', label: '对比版式', desc: '带子标题的方案对比' },
  { type: 'blank', label: '空白版式', desc: '自由排布画布' },
];

export const SlidesLeftSidebar: React.FC = () => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const { unit, snapshot, selection, activeSlide } = useActiveSlideUnit();

  const [layoutMenuOpen, setLayoutMenuOpen] = useState(false);
  const [editingSecId, setEditingSecId] = useState<string | null>(null);
  const [editingSecTitle, setEditingSecTitle] = useState('');

  if (!unit || !snapshot) {
    return (
      <div className="univer-slides-left-sidebar univer-slides-empty">
        <span>暂无活动的幻灯片文稿</span>
      </div>
    );
  }

  const unitId = unit.getUnitId();
  const totalSlides = snapshot.slideOrder.length;

  const handleAddSlide = (layoutType: SlideLayoutType = 'titleAndContent') => {
    commandService.syncExecuteCommand(AddSlidePageCommand.id, {
      unitId,
      layoutId: layoutType,
    });
    setLayoutMenuOpen(false);
  };

  const handleAddSection = () => {
    commandService.syncExecuteCommand(AddSlideSectionCommand.id, {
      unitId,
      title: `章节 ${snapshot.sections.length + 1}`,
      slideIds: activeSlide ? [activeSlide.id] : [],
    });
  };

  const handleToggleSection = (sec: ISlideSection) => {
    commandService.syncExecuteCommand(UpdateSlideSectionCommand.id, {
      unitId,
      sectionId: sec.id,
      patch: { collapsed: !sec.collapsed },
    });
  };

  const commitSectionTitle = (sectionId: string) => {
    if (editingSecTitle.trim()) {
      commandService.syncExecuteCommand(UpdateSlideSectionCommand.id, {
        unitId,
        sectionId,
        patch: { title: editingSecTitle.trim() },
      });
    }
    setEditingSecId(null);
  };

  // Group slides into sections; any unassigned slide goes into a virtual group so nothing is ever lost
  const assignedSet = new Set<string>();
  for (const sec of snapshot.sections) {
    for (const sid of sec.slideIds) assignedSet.add(sid);
  }
  const unassignedIds = snapshot.slideOrder.filter((id) => !assignedSet.has(id));
  const effectiveSections: ISlideSection[] =
    snapshot.sections.length > 0
      ? snapshot.sections.map((sec, idx) =>
          idx === snapshot.sections.length - 1 && unassignedIds.length > 0
            ? { ...sec, slideIds: [...sec.slideIds, ...unassignedIds] }
            : sec
        )
      : [{ id: 'sec-virtual', title: '全部幻灯片', slideIds: snapshot.slideOrder, collapsed: false }];

  const renderSlideCard = (slide: ISlidePage) => {
    const globalIndex = snapshot.slideOrder.indexOf(slide.id);
    const slideNum = globalIndex + 1;
    const isActive = activeSlide?.id === slide.id;
    const svgMarkup = renderSlidePageToSvg(slide, snapshot, slideNum);
    const hasTransition = Boolean(slide.transition?.type && slide.transition.type !== 'none');
    const hasNotes = Boolean(slide.speakerNotes && slide.speakerNotes.trim().length > 0);
    const animCount = slide.animations?.length ?? 0;

    return (
      <div
        key={slide.id}
        className={`univer-slides-thumb-card${isActive ? ' is-active' : ''}${slide.hidden ? ' is-hidden' : ''}`}
        onClick={() =>
          commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
            unitId,
            slideId: slide.id,
          })
        }
      >
        <div className="univer-slides-thumb-top">
          <span className="univer-slides-thumb-index">{slideNum}</span>
          <span className="univer-slides-thumb-title" title={slide.title}>
            {slide.title || `幻灯片 ${slideNum}`}
          </span>
          <div className="univer-slides-thumb-badges">
            {slide.hidden && (
              <span className="univer-slides-badge is-muted" title="放映时隐藏">
                隐藏
              </span>
            )}
            {hasTransition && (
              <span className="univer-slides-badge is-accent" title={`切换动画: ${slide.transition?.type}`}>
                切换
              </span>
            )}
            {animCount > 0 && (
              <span className="univer-slides-badge is-violet" title={`元素动画: ${animCount} 项`}>
                动画 {animCount}
              </span>
            )}
            {hasNotes && (
              <span className="univer-slides-badge is-emerald" title="含演讲者备注">
                备注
              </span>
            )}
          </div>
        </div>

        <div
          className="univer-slides-thumb-preview"
          dangerouslySetInnerHTML={{ __html: svgMarkup }}
        />

        <div
          className="univer-slides-thumb-actions"
          onClick={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            className="univer-slides-icon-btn"
            title="复制幻灯片"
            onClick={() =>
              commandService.syncExecuteCommand(DuplicateSlidePageCommand.id, {
                unitId,
                slideId: slide.id,
              })
            }
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <rect x="4.5" y="4.5" width="9" height="8" rx="1.2" strokeWidth="1.3" />
              <path d="M2.5 10V3.5C2.5 2.9 2.9 2.5 3.5 2.5H10" strokeWidth="1.3" strokeLinecap="round" />
            </svg>
          </button>

          <button
            type="button"
            className="univer-slides-icon-btn"
            title={slide.hidden ? '取消隐藏' : '隐藏此页'}
            onClick={() =>
              commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                unitId,
                slideId: slide.id,
                patch: { hidden: !slide.hidden },
              })
            }
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              {slide.hidden ? (
                <path d="M2.5 2.5L13.5 13.5M3 8C4.5 5 6.3 4 8 4C10.5 4 12.5 5.5 13.5 8" strokeWidth="1.3" strokeLinecap="round" />
              ) : (
                <>
                  <path d="M1.8 8C3 5.2 5.3 3.8 8 3.8C10.7 3.8 13 5.2 14.2 8C13 10.8 10.7 12.2 8 12.2C5.3 12.2 3 10.8 1.8 8Z" strokeWidth="1.3" />
                  <circle cx="8" cy="8" r="1.8" strokeWidth="1.3" />
                </>
              )}
            </svg>
          </button>

          <button
            type="button"
            className="univer-slides-icon-btn"
            title="上移"
            disabled={globalIndex <= 0}
            onClick={() =>
              commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
                unitId,
                slideId: slide.id,
                direction: 'up',
              })
            }
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path d="M8 12.5V3.5M8 3.5L4.5 7M8 3.5L11.5 7" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>

          <button
            type="button"
            className="univer-slides-icon-btn"
            title="下移"
            disabled={globalIndex >= totalSlides - 1}
            onClick={() =>
              commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
                unitId,
                slideId: slide.id,
                direction: 'down',
              })
            }
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path d="M8 3.5V12.5M8 12.5L4.5 9M8 12.5L11.5 9" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>

          <button
            type="button"
            className="univer-slides-icon-btn is-danger"
            title="删除幻灯片"
            disabled={totalSlides <= 1}
            onClick={() =>
              commandService.syncExecuteCommand(DeleteSlidePageCommand.id, {
                unitId,
                slideId: slide.id,
              })
            }
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path d="M3.2 4.5H12.8M6.2 4.5V3H9.8V4.5M4.6 4.5L5.2 13H10.8L11.4 4.5" strokeWidth="1.3" strokeLinecap="round" />
            </svg>
          </button>
        </div>
      </div>
    );
  };

  if (selection.masterViewOpen) {
    const primaryMaster =
      snapshot.masters.find((m) => m.id === selection.activeMasterId) ?? snapshot.masters[0];
    const masterPreviewPage: ISlidePage = {
      id: `preview-${primaryMaster?.id || 'master'}`,
      title: primaryMaster?.name || '主母版',
      layoutId: 'layout-blank',
      showSlideNumber: false,
      background: primaryMaster?.background ?? {
        type: 'solid',
        color: snapshot.theme.colors.background,
      },
      animations: [],
      elementOrder: [],
      elements: {},
    };
    const masterSvg = renderSlidePageToSvg(masterPreviewPage, snapshot);

    return (
      <div className="univer-slides-left-sidebar is-master-mode">
        <div className="univer-slides-sorter-header">
          <span className="univer-slides-section-title">母版与版式结构</span>
          <button
            type="button"
            className="univer-slides-sec-add-btn is-active"
            onClick={() => selectionService.setMasterViewOpen(false)}
          >
            <span>退出母版视图</span>
          </button>
        </div>

        <div className="univer-slides-sorter-scroll">
          {primaryMaster && (
            <div className="univer-slides-section-group">
              <div
                className={`univer-slides-thumb-card${!selection.activeLayoutId ? ' is-active' : ''}`}
                onClick={() => selectionService.setActiveMasterTarget(primaryMaster.id, null)}
              >
                <div className="univer-slides-thumb-top">
                  <span className="univer-slides-badge is-accent">母版</span>
                  <span className="univer-slides-thumb-title">{primaryMaster.name}</span>
                </div>
                <div
                  className="univer-slides-thumb-preview"
                  dangerouslySetInnerHTML={{ __html: masterSvg }}
                />
              </div>

              <div className="univer-slides-master-layout-list">
                {snapshot.layouts.map((layout, idx) => {
                  const built = createElementsFromLayout(layout, snapshot.theme, snapshot.slideSize);
                  const layoutPreview: ISlidePage = {
                    id: `preview-${layout.id}`,
                    title: layout.name,
                    layoutId: layout.id,
                    showSlideNumber: false,
                    background:
                      layout.background ??
                      primaryMaster.background ?? {
                        type: 'solid',
                        color: snapshot.theme.colors.background,
                      },
                    animations: [],
                    elementOrder: built.elementOrder,
                    elements: built.elements,
                  };
                  const isLayoutActive = selection.activeLayoutId === layout.id;
                  return (
                    <div
                      key={layout.id}
                      className={`univer-slides-thumb-card is-layout-child${isLayoutActive ? ' is-active' : ''}`}
                      onClick={() =>
                        selectionService.setActiveMasterTarget(primaryMaster.id, layout.id)
                      }
                    >
                      <div className="univer-slides-thumb-top">
                        <span className="univer-slides-thumb-index">{idx + 1}</span>
                        <span className="univer-slides-thumb-title">{layout.name}</span>
                        <span className="univer-slides-badge is-muted">
                          占位 {layout.placeholders.length}
                        </span>
                      </div>
                      <div
                        className="univer-slides-thumb-preview"
                        dangerouslySetInnerHTML={{
                          __html: renderSlidePageToSvg(layoutPreview, snapshot),
                        }}
                      />
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      </div>
    );
  }

  const isEditorEnabled = selection.editorEnabled !== false;

  return (
    <div className="univer-slides-left-sidebar" data-viewer-mode={!isEditorEnabled ? 'true' : undefined}>
      {isEditorEnabled && (
        <div className="univer-slides-sorter-header">
          <div className="univer-slides-new-btn-group">
            <button
              type="button"
              className="univer-slides-primary-btn"
              onClick={() => handleAddSlide('titleAndContent')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <path d="M8 3V13M3 8H13" strokeWidth="1.6" strokeLinecap="round" />
              </svg>
              <span>新建幻灯片</span>
            </button>
            <button
              type="button"
              className="univer-slides-split-caret"
              title="选择版式新建幻灯片"
              onClick={() => setLayoutMenuOpen((v) => !v)}
            >
              <svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor">
                <path d="M4 6L8 10L12 6" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </button>
          </div>

          <button
            type="button"
            className="univer-slides-sec-add-btn"
            title="新建章节分组"
            onClick={handleAddSection}
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <path d="M2 4.2H6L7.4 5.6H14V12.5H2V4.2Z" strokeWidth="1.3" strokeLinejoin="round" />
            </svg>
            <span>章节分组</span>
          </button>

          <button
            type="button"
            className="univer-slides-sec-add-btn"
            title="进入母版与版式可视化编辑视图"
            onClick={() =>
              selectionService.setMasterViewOpen(true, {
                masterId: snapshot.masters[0]?.id ?? 'master-default',
                layoutId: null,
              })
            }
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.3" />
              <path d="M2 6H14M6 6V13.5" strokeWidth="1.2" />
            </svg>
            <span>母版</span>
          </button>
        </div>
      )}

      {isEditorEnabled && layoutMenuOpen && (
        <div className="univer-slides-layout-chooser">
          {LAYOUT_OPTIONS.map((opt) => (
            <button
              key={opt.type}
              type="button"
              className="univer-slides-layout-option"
              onClick={() => handleAddSlide(opt.type)}
            >
              <span className="univer-slides-layout-option-title">{opt.label}</span>
              <span className="univer-slides-layout-option-desc">{opt.desc}</span>
            </button>
          ))}
        </div>
      )}

      <div className="univer-slides-sorter-scroll">
        {effectiveSections.map((sec) => {
          const secSlides = sec.slideIds
            .map((id) => snapshot.slides[id])
            .filter((s): s is ISlidePage => Boolean(s));

          return (
            <div key={sec.id} className="univer-slides-section-group">
              <div className="univer-slides-section-bar">
                <button
                  type="button"
                  className="univer-slides-section-toggle"
                  onClick={() => handleToggleSection(sec)}
                >
                  <svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor">
                    {sec.collapsed ? (
                      <path d="M6 4L10 8L6 12" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                    ) : (
                      <path d="M4 6L8 10L12 6" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                    )}
                  </svg>
                </button>

                {editingSecId === sec.id ? (
                  <input
                    className="univer-slides-sec-input"
                    value={editingSecTitle}
                    autoFocus
                    onChange={(e) => setEditingSecTitle(e.target.value)}
                    onBlur={() => commitSectionTitle(sec.id)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') commitSectionTitle(sec.id);
                    }}
                  />
                ) : (
                  <span
                    className="univer-slides-section-title"
                    onDoubleClick={() => {
                      setEditingSecId(sec.id);
                      setEditingSecTitle(sec.title);
                    }}
                    title="双击重命名章节"
                  >
                    {sec.title}
                  </span>
                )}

                <span className="univer-slides-section-count">{secSlides.length}</span>

                {snapshot.sections.length > 1 && sec.id !== 'sec-virtual' && (
                  <button
                    type="button"
                    className="univer-slides-icon-btn"
                    title="删除章节（保留幻灯片）"
                    onClick={() =>
                      commandService.syncExecuteCommand(DeleteSlideSectionCommand.id, {
                        unitId,
                        sectionId: sec.id,
                      })
                    }
                  >
                    <svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor">
                      <path d="M4 4L12 12M12 4L4 12" strokeWidth="1.4" strokeLinecap="round" />
                    </svg>
                  </button>
                )}
              </div>

              {!sec.collapsed && (
                <div className="univer-slides-section-cards">
                  {secSlides.map((slide) => renderSlideCard(slide))}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};
