import { generateRandomId, ICommandService, Tools } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  AddSlideCommentCommand,
  AlignSlideElementsCommand,
  compileSlidesWithDataset,
  createDefaultSlideElement,
  DeleteSlideCommentCommand,
  DeleteSlideElementsCommand,
  extractSlideDatasetCodes,
  getDefaultSmartArtUrnForLayout,
  getSlideEffectiveReadingOrder,
  GroupSlideElementsCommand,
  inspectSlideDeckAccessibility,
  type ISlideAnimation,
  type ISlideChartElement,
  type ISlideConnectorElement,
  type ISlideElement,
  type ISlideElementAction,
  type ISlideGroupElement,
  type ISlideMediaElement,
  ISlideSelectionService,
  type ISlideShapeElement,
  type ISlideSmartArtElement,
  type ISlideSmartArtItem,
  type ISlideTableElement,
  type ISlideTextElement,
  MergeSlideShapesCommand,
  rebuildSmartArtPresentationShapes,
  ReorderSlideElementLayerCommand,
  ReorderSlideReadingOrderCommand,
  ReplaceSlideSnapshotCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  resolveSmartArtCategoryAndLayout,
  SetSlideAnimationsCommand,
  SetSlideSizeCommand,
  ShapeTypeEnum,
  SLIDE_THEME_PRESETS,
  type SlideActionTrigger,
  type SlideActionType,
  type SlideAnimationCategory,
  type SlideAnimationEffect,
  type SlideAnimationTrigger,
  type SlideChartType,
  type SlideDirection,
  type SlideElementAlignMode,
  type SlideInspectorTab,
  type SlideShapeBooleanMode,
  type SlideShapeKind,
  type SlideSizePreset,
  type SlideTextWarpPreset,
  type SlideTransitionType,
  SMARTART_OFFICEART_LAYOUT_CATALOG,
  SmartArtDirectionEnum,
  smartArtDataToItems,
  smartArtItemsToData,
  UngroupSlideElementsCommand,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideShowSettingsCommand,
  UpdateSlideThemeCommand,
} from '@yudaocode/univer-slides';
import React, { useState } from 'react';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

const SAMPLE_DATASET_JSON = JSON.stringify(
  {
    meta: { quarter: '2026 Q4' },
    kpi: { revenue: '6.82 亿', margin: '+4.6 pct' },
    quarterlyTrend: [
      { quarter: 'Q1', revenue: 145, profit: 58 },
      { quarter: 'Q2', revenue: 172, profit: 74 },
      { quarter: 'Q3', revenue: 206, profit: 95 },
      { quarter: 'Q4', revenue: 258, profit: 126 },
    ],
    sales: [
      { region: '华东大区', owner: '林远航', amount: '9,860' },
      { region: '华南大区', owner: '陈思源', amount: '7,420' },
      { region: '华北大区', owner: '周明哲', amount: '6,150' },
    ],
  },
  null,
  2
);

const SMARTART_CATALOG_GROUPS: Array<{
  groupKey: string;
  groupZh: string;
  items: Array<(typeof SMARTART_OFFICEART_LAYOUT_CATALOG)[number]>;
}> = [];

for (const entry of SMARTART_OFFICEART_LAYOUT_CATALOG) {
  let grp = SMARTART_CATALOG_GROUPS.find((g) => g.groupKey === entry.groupKey);
  if (!grp) {
    grp = { groupKey: entry.groupKey, groupZh: entry.groupZh, items: [] };
    SMARTART_CATALOG_GROUPS.push(grp);
  }
  grp.items.push(entry);
}

function countSmartArtTreeNodes(list: ISlideSmartArtItem[]): number {
  return list.reduce((sum, item) => sum + 1 + countSmartArtTreeNodes(item.children ?? []), 0);
}

function getSmartArtListAtParentPath(
  rootList: ISlideSmartArtItem[],
  parentPath: number[]
): { list: ISlideSmartArtItem[]; parentNode: ISlideSmartArtItem | null } {
  let currentList = rootList;
  let parentNode: ISlideSmartArtItem | null = null;
  for (const step of parentPath) {
    const target = currentList[step];
    if (!target) {
      return { list: currentList, parentNode };
    }
    if (!target.children) {
      target.children = [];
    }
    parentNode = target;
    currentList = target.children;
  }
  return { list: currentList, parentNode };
}

export const SlidesInspectorPanel: React.FC = () => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const { unit, snapshot, selection, activeSlide } = useActiveSlideUnit();

  const [datasetJson, setDatasetJson] = useState(SAMPLE_DATASET_JSON);
  const [maxRowsInput, setMaxRowsInput] = useState(5);
  const [datasetError, setDatasetError] = useState<string | null>(null);
  const [commentAuthor, setCommentAuthor] = useState('审阅人');
  const [commentDraft, setCommentDraft] = useState('');
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});

  if (!unit || !snapshot || !activeSlide) {
    return (
      <div className="univer-slides-inspector">
        <div className="univer-slides-empty">未选中活动幻灯片</div>
      </div>
    );
  }

  const unitId = unit.getUnitId();
  const tab = selection.inspectorTab;
  const isMasterMode = Boolean(selection.masterViewOpen);
  const activeMaster =
    snapshot.masters.find((m) => m.id === selection.activeMasterId) ?? snapshot.masters[0];
  const activeLayout = selection.activeLayoutId
    ? snapshot.layouts.find((l) => l.id === selection.activeLayoutId) ?? null
    : null;

  const selectedId = selection.selectedElementIds[0];
  const selectedEl: ISlideElement | null = selectedId
    ? isMasterMode && !activeLayout
      ? ((activeMaster?.masterElements ?? []).find((e) => e.id === selectedId) ?? null)
      : (activeSlide.elements[selectedId] ?? null)
    : null;

  const patchElement = (patch: Partial<ISlideElement>) => {
    if (!selectedEl) return;
    if (isMasterMode && activeMaster && !activeLayout) {
      const nextMasterEls = (activeMaster.masterElements ?? []).map((item) =>
        item.id === selectedEl.id ? ({ ...item, ...patch, id: item.id } as ISlideElement) : item
      );
      commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId,
        masterId: activeMaster.id,
        patch: { masterElements: nextMasterEls },
      });
      return;
    }
    commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId,
      slideId: activeSlide.id,
      updates: [{ id: selectedEl.id, patch }],
    });
  };

  const extractedCodes = extractSlideDatasetCodes(snapshot);

  const handleRunTemplateCompile = () => {
    try {
      const parsed = JSON.parse(datasetJson) as Record<string, unknown>;
      setDatasetError(null);
      const compiled = compileSlidesWithDataset(snapshot, parsed, {
        maxRowsPerSlide: maxRowsInput > 0 ? maxRowsInput : undefined,
      });
      commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
        unitId,
        snapshot: compiled,
      });
    } catch (err) {
      setDatasetError((err as Error)?.message || 'JSON 格式解析失败');
    }
  };

  const handleAddAnimation = (
    category: SlideAnimationCategory = 'entrance',
    effect: SlideAnimationEffect = 'fadeIn'
  ) => {
    const targetId = selectedEl?.id ?? activeSlide.elementOrder[0];
    if (!targetId) return;
    const nextAnims: ISlideAnimation[] = [
      ...(activeSlide.animations ?? []),
      {
        id: `anim-${generateRandomId(6)}`,
        elementId: targetId,
        category,
        effect,
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
      },
    ];
    commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
      unitId,
      slideId: activeSlide.id,
      animations: nextAnims,
    });
  };

  const updateAnimationItem = (animId: string, patch: Partial<ISlideAnimation>) => {
    const nextAnims = (activeSlide.animations ?? []).map((a) =>
      a.id === animId ? { ...a, ...patch } : a
    );
    commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
      unitId,
      slideId: activeSlide.id,
      animations: nextAnims,
    });
  };

  const removeAnimationItem = (animId: string) => {
    const nextAnims = (activeSlide.animations ?? []).filter((a) => a.id !== animId);
    commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
      unitId,
      slideId: activeSlide.id,
      animations: nextAnims,
    });
  };

  return (
    <div className="univer-slides-inspector">
      {/* Inspector Tabs */}
      <div className="univer-slides-inspector-tabs">
        {(
          [
            { key: 'page', label: '页面与母版' },
            { key: 'element', label: '元素样式与数据' },
            { key: 'animation', label: '动画时间轴' },
            {
              key: 'comments',
              label:
                (activeSlide.comments ?? []).length > 0
                  ? `批注评论 (${(activeSlide.comments ?? []).length})`
                  : '批注评论',
            },
          ] as Array<{ key: SlideInspectorTab; label: string }>
        ).map((item) => (
          <button
            key={item.key}
            type="button"
            className={`univer-slides-inspector-tab${tab === item.key ? ' is-active' : ''}`}
            onClick={() => selectionService.setInspectorTab(item.key)}
          >
            {item.label}
          </button>
        ))}
      </div>

      <div className="univer-slides-inspector-body">
        {tab === 'page' && (
          <>
            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">幻灯片标题与尺寸</div>
              <label className="univer-slides-field-row">
                <span>本页标题</span>
                <input
                  className="univer-slides-input"
                  value={activeSlide.title}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                      unitId,
                      slideId: activeSlide.id,
                      patch: { title: e.target.value },
                    })
                  }
                />
              </label>

              <div className="univer-slides-size-pills">
                {(
                  [
                    { preset: '16:9', label: '宽屏 16:9 (960×540)' },
                    { preset: '4:3', label: '标准 4:3 (960×720)' },
                    { preset: 'A4', label: 'A4 横向讲义' },
                  ] as Array<{ preset: SlideSizePreset; label: string }>
                ).map((sp) => (
                  <button
                    key={sp.preset}
                    type="button"
                    className={`univer-slides-pill-btn${snapshot.slideSize.preset === sp.preset ? ' is-active' : ''}`}
                    onClick={() =>
                      commandService.syncExecuteCommand(SetSlideSizeCommand.id, {
                        unitId,
                        preset: sp.preset,
                      })
                    }
                  >
                    {sp.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">主题配色方案</div>
              <div className="univer-slides-theme-list">
                {SLIDE_THEME_PRESETS.map((preset) => {
                  const active = snapshot.theme.name === preset.name;
                  return (
                    <button
                      key={preset.name}
                      type="button"
                      className={`univer-slides-theme-card${active ? ' is-active' : ''}`}
                      onClick={() =>
                        commandService.syncExecuteCommand(UpdateSlideThemeCommand.id, {
                          unitId,
                          theme: preset,
                        })
                      }
                    >
                      <span className="univer-slides-theme-name">{preset.name}</span>
                      <span className="univer-slides-theme-swatches">
                        {[
                          preset.colors.primary,
                          preset.colors.accent1,
                          preset.colors.accent2,
                          preset.colors.accent3,
                          preset.colors.accent4,
                        ].map((c, idx) => (
                          <i key={idx} style={{ backgroundColor: c }} />
                        ))}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">页面背景</div>
              <label className="univer-slides-field-row">
                <span>背景类型</span>
                <select
                  className="univer-slides-select"
                  value={activeSlide.background?.type ?? 'solid'}
                  onChange={(e) => {
                    const nextType = e.target.value as 'solid' | 'gradient' | 'image';
                    commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                      unitId,
                      slideId: activeSlide.id,
                      patch: {
                        background:
                          nextType === 'gradient'
                            ? {
                                type: 'gradient',
                                gradientFrom: '#0f172a',
                                gradientTo: '#1d4ed8',
                                gradientAngleDeg: 135,
                              }
                            : nextType === 'image'
                              ? { type: 'image', imageSrc: activeSlide.background?.imageSrc ?? '' }
                              : { type: 'solid', color: snapshot.theme.colors.background },
                      },
                    });
                  }}
                >
                  <option value="solid">纯色背景</option>
                  <option value="gradient">双色线性渐变</option>
                  <option value="image">背景图片</option>
                </select>
              </label>

              {(activeSlide.background?.type ?? 'solid') === 'solid' && (
                <label className="univer-slides-field-row">
                  <span>背景颜色</span>
                  <input
                    type="color"
                    value={activeSlide.background?.color ?? snapshot.theme.colors.background}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        patch: { background: { type: 'solid', color: e.target.value } },
                      })
                    }
                  />
                </label>
              )}

              {activeSlide.background?.type === 'gradient' && (
                <div className="univer-slides-grid-2">
                  <label className="univer-slides-field-row">
                    <span>起始色</span>
                    <input
                      type="color"
                      value={activeSlide.background.gradientFrom ?? '#0f172a'}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                          unitId,
                          slideId: activeSlide.id,
                          patch: {
                            background: {
                              ...activeSlide.background!,
                              gradientFrom: e.target.value,
                            },
                          },
                        })
                      }
                    />
                  </label>
                  <label className="univer-slides-field-row">
                    <span>结束色</span>
                    <input
                      type="color"
                      value={activeSlide.background.gradientTo ?? '#1d4ed8'}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                          unitId,
                          slideId: activeSlide.id,
                          patch: {
                            background: {
                              ...activeSlide.background!,
                              gradientTo: e.target.value,
                            },
                          },
                        })
                      }
                    />
                  </label>
                </div>
              )}
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">页面切换动画与自动换片</div>
              <label className="univer-slides-field-row">
                <span>切换效果</span>
                <select
                  className="univer-slides-select"
                  value={activeSlide.transition?.type ?? 'none'}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                      unitId,
                      slideId: activeSlide.id,
                      patch: {
                        transition: {
                          ...(activeSlide.transition ?? { durationMs: 500 }),
                          type: e.target.value as SlideTransitionType,
                        },
                      },
                    })
                  }
                >
                  <option value="none">无切换</option>
                  <option value="fade">平滑淡入 (Fade)</option>
                  <option value="push">推入 (Push)</option>
                  <option value="wipe">擦除 (Wipe)</option>
                  <option value="split">分割 (Split)</option>
                  <option value="zoom">缩放 (Zoom)</option>
                  <option value="morph">变形 (Morph)</option>
                </select>
              </label>

              <div className="univer-slides-grid-2">
                <label className="univer-slides-field-row">
                  <span>时长 (ms)</span>
                  <input
                    type="number"
                    className="univer-slides-input"
                    min={100}
                    max={3000}
                    step={50}
                    value={activeSlide.transition?.durationMs ?? 500}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        patch: {
                          transition: {
                            type: activeSlide.transition?.type ?? 'fade',
                            ...activeSlide.transition,
                            durationMs: Number(e.target.value) || 500,
                          },
                        },
                      })
                    }
                  />
                </label>

                <label className="univer-slides-field-row">
                  <span>自动换片(ms)</span>
                  <input
                    type="number"
                    className="univer-slides-input"
                    min={0}
                    step={500}
                    placeholder="0 为手动"
                    value={activeSlide.transition?.advanceAfterMs ?? 0}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        patch: {
                          transition: {
                            type: activeSlide.transition?.type ?? 'fade',
                            ...activeSlide.transition,
                            advanceAfterMs: Number(e.target.value) || undefined,
                          },
                        },
                      })
                    }
                  />
                </label>
              </div>

              <button
                type="button"
                className="univer-slides-secondary-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                    unitId,
                    slideId: activeSlide.id,
                    applyToAllSlides: true,
                    patch: {
                      transition: activeSlide.transition ?? { type: 'fade', durationMs: 500 },
                    },
                  })
                }
              >
                将当前切换效果应用到全部幻灯片
              </button>
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">母版与版式全局配置 (Slide Master)</div>
              <button
                type="button"
                className="univer-slides-primary-btn is-block"
                onClick={() =>
                  selectionService.setMasterViewOpen(!isMasterMode, {
                    masterId: activeMaster?.id ?? 'master-default',
                    layoutId: null,
                  })
                }
              >
                {isMasterMode ? '退出母版视图' : '进入母版可视化编辑视图'}
              </button>

              {activeMaster && (
                <>
                  <label className="univer-slides-field-row">
                    <span>母版名称</span>
                    <input
                      className="univer-slides-input"
                      value={activeMaster.name}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                          unitId,
                          masterId: activeMaster.id,
                          patch: { name: e.target.value },
                        })
                      }
                    />
                  </label>

                  <label className="univer-slides-field-row">
                    <span>全局页脚</span>
                    <input
                      className="univer-slides-input"
                      placeholder="底部全局页脚文字"
                      value={activeMaster.footerText ?? ''}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                          unitId,
                          masterId: activeMaster.id,
                          patch: { footerText: e.target.value },
                        })
                      }
                    />
                  </label>

                  <div className="univer-slides-grid-2">
                    <label className="univer-slides-field-row">
                      <span>母版底色</span>
                      <input
                        type="color"
                        value={activeMaster.background?.color ?? snapshot.theme.colors.background}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                            unitId,
                            masterId: activeMaster.id,
                            patch: {
                              background: { type: 'solid', color: e.target.value },
                            },
                          })
                        }
                      />
                    </label>

                    <label className="univer-slides-checkbox-label">
                      <input
                        type="checkbox"
                        checked={Boolean(activeMaster.accentBar)}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                            unitId,
                            masterId: activeMaster.id,
                            patch: { accentBar: e.target.checked },
                          })
                        }
                      />
                      <span>顶部强调条</span>
                    </label>
                  </div>

                  <button
                    type="button"
                    className="univer-slides-secondary-btn"
                    onClick={() => {
                      const badge = createDefaultSlideElement(
                        'shape',
                        {
                          name: '母版全局徽标',
                          shapeType: 'roundRect',
                          x: Math.max(20, (snapshot.slideSize.widthPt || 960) - 168),
                          y: 16,
                          width: 144,
                          height: 30,
                          fillColor: snapshot.theme.colors.primary,
                          strokeColor: snapshot.theme.colors.accent1,
                          strokeWidth: 1,
                          cornerRadius: 15,
                          text: 'CONFIDENTIAL',
                          textColor: '#ffffff',
                          fontSize: 11,
                          fontWeight: 'bold',
                        } as Partial<ISlideShapeElement>,
                        snapshot.theme
                      );
                      commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                        unitId,
                        masterId: activeMaster.id,
                        patch: {
                          masterElements: [...(activeMaster.masterElements ?? []), badge],
                        },
                      });
                    }}
                  >
                    + 添加全局母版徽标元素
                  </button>
                </>
              )}

              {isMasterMode && activeLayout && (
                <div className="univer-slides-layout-slots-editor">
                  <div className="univer-slides-hint">
                    当前版式：{activeLayout.name}（占位符 {activeLayout.placeholders.length} 个）
                  </div>
                  {activeLayout.placeholders.map((slot, sIdx) => (
                    <div key={slot.id} className="univer-slides-anim-card">
                      <div className="univer-slides-anim-target">{slot.role}</div>
                      <div className="univer-slides-grid-2">
                        <label className="univer-slides-field-row">
                          <span>X</span>
                          <input
                            type="number"
                            className="univer-slides-input"
                            value={slot.x}
                            onChange={(e) => {
                              const nextSlots = Tools.deepClone(activeLayout.placeholders);
                              nextSlots[sIdx].x = Number(e.target.value) || 0;
                              commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
                                unitId,
                                layoutId: activeLayout.id,
                                patch: { placeholders: nextSlots },
                              });
                            }}
                          />
                        </label>
                        <label className="univer-slides-field-row">
                          <span>Y</span>
                          <input
                            type="number"
                            className="univer-slides-input"
                            value={slot.y}
                            onChange={(e) => {
                              const nextSlots = Tools.deepClone(activeLayout.placeholders);
                              nextSlots[sIdx].y = Number(e.target.value) || 0;
                              commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
                                unitId,
                                layoutId: activeLayout.id,
                                patch: { placeholders: nextSlots },
                              });
                            }}
                          />
                        </label>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">排练自动轮播与循环放映</div>
              <label className="univer-slides-field-row">
                <span>全局换片(ms)</span>
                <input
                  type="number"
                  min={0}
                  step={500}
                  placeholder="0 为手动换片"
                  className="univer-slides-input"
                  value={snapshot.slideshowSettings?.autoAdvanceDefaultMs ?? 0}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
                      unitId,
                      patch: { autoAdvanceDefaultMs: Number(e.target.value) || 0 },
                    })
                  }
                />
              </label>

              <label className="univer-slides-checkbox-label">
                <input
                  type="checkbox"
                  checked={Boolean(snapshot.slideshowSettings?.loopContinuously)}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
                      unitId,
                      patch: { loopContinuously: e.target.checked },
                    })
                  }
                />
                <span>循环放映直到按 Esc 结束</span>
              </label>

              <label className="univer-slides-checkbox-label">
                <input
                  type="checkbox"
                  checked={snapshot.slideshowSettings?.showMediaControls !== false}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
                      unitId,
                      patch: { showMediaControls: e.target.checked },
                    })
                  }
                />
                <span>放映时显示音视频控制栏</span>
              </label>
            </div>

            {(() => {
              const a11yReport = inspectSlideDeckAccessibility(snapshot);
              const readingOrderIds = getSlideEffectiveReadingOrder(activeSlide);
              const slideIssues = a11yReport.issues.filter((iss) => iss.slideId === activeSlide.id);
              return (
                <div className="univer-slides-field-section">
                  <div className="univer-slides-section-heading">
                    阅读顺序与无障碍检查 (Accessibility)
                  </div>
                  <div className="univer-slides-hint">
                    全文稿无障碍评分：{a11yReport.score} / 100（
                    {a11yReport.passed ? '无阻断项' : `本页待完善 ${slideIssues.length} 项`}）
                  </div>
                  {slideIssues.slice(0, 3).map((iss, idx) => (
                    <div key={idx} className="univer-slides-a11y-issue">
                      {iss.message}
                    </div>
                  ))}
                  {readingOrderIds.length > 0 && (
                    <div className="univer-slides-reading-list">
                      {readingOrderIds.map((rid, rIdx) => {
                        const rEl = activeSlide.elements[rid];
                        if (!rEl) return null;
                        return (
                          <div key={rid} className="univer-slides-reading-order-row">
                            <span className="univer-slides-thumb-index">{rIdx + 1}</span>
                            <span
                              className="univer-slides-reading-order-name"
                              onClick={() => selectionService.selectElements([rid])}
                            >
                              {rEl.name || rEl.altText || rEl.type}
                            </span>
                            <button
                              type="button"
                              className="univer-slides-icon-btn"
                              disabled={rIdx === 0}
                              title="上移阅读顺序"
                              onClick={() =>
                                commandService.syncExecuteCommand(
                                  ReorderSlideReadingOrderCommand.id,
                                  {
                                    unitId,
                                    slideId: activeSlide.id,
                                    elementId: rid,
                                    direction: 'up',
                                  }
                                )
                              }
                            >
                              <svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor">
                                <path d="M4 10L8 6L12 10" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                              </svg>
                            </button>
                            <button
                              type="button"
                              className="univer-slides-icon-btn"
                              disabled={rIdx === readingOrderIds.length - 1}
                              title="下移阅读顺序"
                              onClick={() =>
                                commandService.syncExecuteCommand(
                                  ReorderSlideReadingOrderCommand.id,
                                  {
                                    unitId,
                                    slideId: activeSlide.id,
                                    elementId: rid,
                                    direction: 'down',
                                  }
                                )
                              }
                            >
                              <svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor">
                                <path d="M4 6L8 10L12 6" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                              </svg>
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              );
            })()}
          </>
        )}

        {tab === 'element' && (
          <>
            {!selectedEl ? (
              <div className="univer-slides-field-section">
                <div className="univer-slides-hint">
                  在画布中点击任意元素可编辑其几何尺寸、填充描边、艺术字、图表或表格数据；下方可执行动态数据集模板编译。
                </div>
              </div>
            ) : (
              <>
                <div className="univer-slides-field-section">
                  <div className="univer-slides-section-heading">对齐与图层顺序</div>
                  <div className="univer-slides-align-row">
                    {(
                      [
                        { mode: 'left', label: '左' },
                        { mode: 'center', label: '水平中' },
                        { mode: 'right', label: '右' },
                        { mode: 'top', label: '顶' },
                        { mode: 'middle', label: '垂直中' },
                        { mode: 'bottom', label: '底' },
                      ] as Array<{ mode: SlideElementAlignMode; label: string }>
                    ).map((al) => (
                      <button
                        key={al.mode}
                        type="button"
                        className="univer-slides-mini-btn"
                        onClick={() =>
                          commandService.syncExecuteCommand(AlignSlideElementsCommand.id, {
                            unitId,
                            slideId: activeSlide.id,
                            mode: al.mode,
                          })
                        }
                      >
                        {al.label}
                      </button>
                    ))}
                  </div>

                  <div className="univer-slides-align-row">
                    {(
                      [
                        { action: 'front', label: '置于顶层' },
                        { action: 'forward', label: '上移一层' },
                        { action: 'backward', label: '下移一层' },
                        { action: 'back', label: '置于底层' },
                      ] as const
                    ).map((ly) => (
                      <button
                        key={ly.action}
                        type="button"
                        className="univer-slides-mini-btn"
                        onClick={() =>
                          commandService.syncExecuteCommand(ReorderSlideElementLayerCommand.id, {
                            unitId,
                            slideId: activeSlide.id,
                            elementId: selectedEl.id,
                            action: ly.action,
                          })
                        }
                      >
                        {ly.label}
                      </button>
                    ))}
                    <button
                      type="button"
                      className="univer-slides-mini-btn is-danger"
                      onClick={() => {
                        if (isMasterMode && activeMaster && !activeLayout) {
                          commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
                            unitId,
                            masterId: activeMaster.id,
                            patch: {
                              masterElements: (activeMaster.masterElements ?? []).filter(
                                (item) => item.id !== selectedEl.id
                              ),
                            },
                          });
                          selectionService.selectElements([]);
                        } else {
                          commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
                            unitId,
                            slideId: activeSlide.id,
                            elementIds: [selectedEl.id],
                          });
                        }
                      }}
                    >
                      删除
                    </button>
                  </div>

                  {!isMasterMode && (
                    <div className="univer-slides-align-row">
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        disabled={selection.selectedElementIds.length < 2}
                        onClick={() =>
                          commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
                            unitId,
                            slideId: activeSlide.id,
                          })
                        }
                      >
                        组合 (Group)
                      </button>
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        disabled={selectedEl.type !== 'group'}
                        onClick={() =>
                          commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
                            unitId,
                            slideId: activeSlide.id,
                            groupId: selectedEl.id,
                          })
                        }
                      >
                        取消组合 (Ungroup)
                      </button>
                      {(
                        [
                          { mode: 'union', label: '布尔联合' },
                          { mode: 'combine', label: '布尔组合 (异或)' },
                          { mode: 'intersect', label: '布尔相交' },
                          { mode: 'subtract', label: '布尔剪除' },
                          { mode: 'fragment', label: '布尔拆分' },
                        ] as Array<{ mode: SlideShapeBooleanMode; label: string }>
                      ).map((bm) => (
                        <button
                          key={bm.mode}
                          type="button"
                          className="univer-slides-mini-btn"
                          disabled={selection.selectedElementIds.length < 2}
                          onClick={() =>
                            commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
                              unitId,
                              slideId: activeSlide.id,
                              mode: bm.mode,
                            })
                          }
                        >
                          {bm.label}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                {selectedEl.type === 'group' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">组合对象信息 (Group)</div>
                    <div className="univer-slides-hint">
                      当前组合包含 {(selectedEl as ISlideGroupElement).children.length} 个子元素；缩放组合边框时将自动按比例同步内部元素坐标与尺寸。
                    </div>
                  </div>
                )}

                <div className="univer-slides-field-section">
                  <div className="univer-slides-section-heading">位置与尺寸 (pt)</div>
                  <div className="univer-slides-grid-2">
                    <label className="univer-slides-field-row">
                      <span>X</span>
                      <input
                        type="number"
                        className="univer-slides-input"
                        value={Math.round(selectedEl.x)}
                        onChange={(e) => patchElement({ x: Number(e.target.value) || 0 })}
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>Y</span>
                      <input
                        type="number"
                        className="univer-slides-input"
                        value={Math.round(selectedEl.y)}
                        onChange={(e) => patchElement({ y: Number(e.target.value) || 0 })}
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>宽</span>
                      <input
                        type="number"
                        className="univer-slides-input"
                        value={Math.round(selectedEl.width)}
                        onChange={(e) => patchElement({ width: Math.max(16, Number(e.target.value) || 16) })}
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>高</span>
                      <input
                        type="number"
                        className="univer-slides-input"
                        value={Math.round(selectedEl.height)}
                        onChange={(e) => patchElement({ height: Math.max(16, Number(e.target.value) || 16) })}
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>旋转°</span>
                      <input
                        type="number"
                        className="univer-slides-input"
                        value={selectedEl.rotation ?? 0}
                        onChange={(e) => patchElement({ rotation: Number(e.target.value) || 0 })}
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>透明度</span>
                      <input
                        type="number"
                        step={0.1}
                        min={0.1}
                        max={1}
                        className="univer-slides-input"
                        value={selectedEl.opacity ?? 1}
                        onChange={(e) => patchElement({ opacity: Math.min(1, Math.max(0.1, Number(e.target.value) || 1)) })}
                      />
                    </label>
                  </div>
                </div>

                {/* Accessibility Alt-Text & Decorative Flag Card */}
                <div className="univer-slides-field-section">
                  <div className="univer-slides-section-heading">无障碍替代文本 (Alt Text)</div>
                  <label className="univer-slides-field-row">
                    <span>替代描述</span>
                    <input
                      className="univer-slides-input"
                      placeholder="用于屏幕阅读器及 .pptx descr 属性..."
                      value={selectedEl.altText ?? ''}
                      onChange={(e) => patchElement({ altText: e.target.value || undefined })}
                    />
                  </label>
                  <label className="univer-slides-checkbox-label">
                    <input
                      type="checkbox"
                      checked={Boolean(selectedEl.isDecorative)}
                      onChange={(e) => patchElement({ isDecorative: e.target.checked })}
                    />
                    <span>标记为纯装饰性元素 (忽略无障碍朗读)</span>
                  </label>
                </div>

                {/* Action & Morph Configuration Card */}
                <div className="univer-slides-field-section">
                  <div className="univer-slides-section-heading">交互动作与平滑变形 (Action & Morph)</div>

                  <label className="univer-slides-field-row">
                    <span>变形匹配名</span>
                    <input
                      className="univer-slides-input"
                      placeholder="如 !!hero-card 或 kpi-box"
                      value={selectedEl.morphName ?? ''}
                      onChange={(e) =>
                        patchElement({ morphName: e.target.value || undefined })
                      }
                    />
                  </label>

                  <label className="univer-slides-field-row">
                    <span>交互动作</span>
                    <select
                      className="univer-slides-select"
                      value={selectedEl.action?.type ?? 'none'}
                      onChange={(e) => {
                        const nextType = e.target.value as SlideActionType;
                        if (nextType === 'none') {
                          patchElement({ action: undefined });
                          return;
                        }
                        const nextAction: ISlideElementAction = {
                          trigger: selectedEl.action?.trigger ?? 'click',
                          type: nextType,
                          ...(nextType === 'slide'
                            ? {
                                targetSlideId:
                                  selectedEl.action?.targetSlideId ??
                                  snapshot.slideOrder[0],
                              }
                            : {}),
                          ...(nextType === 'url'
                            ? { url: selectedEl.action?.url ?? 'https://example.com' }
                            : {}),
                          ...(selectedEl.action?.tooltip
                            ? { tooltip: selectedEl.action.tooltip }
                            : {}),
                        };
                        patchElement({ action: nextAction });
                      }}
                    >
                      <option value="none">无交互动作</option>
                      <option value="nextSlide">跳至下一页 (Next Slide)</option>
                      <option value="prevSlide">跳至上一页 (Previous Slide)</option>
                      <option value="firstSlide">跳至第一页 (First Slide)</option>
                      <option value="lastSlide">跳至最后一页 (Last Slide)</option>
                      <option value="slide">跳转到指定幻灯片</option>
                      <option value="endShow">结束放映 (End Show)</option>
                      <option value="url">打开外部链接 (URL)</option>
                    </select>
                  </label>

                  {selectedEl.action && selectedEl.action.type !== 'none' && (
                    <>
                      <label className="univer-slides-field-row">
                        <span>触发方式</span>
                        <select
                          className="univer-slides-select"
                          value={selectedEl.action.trigger}
                          onChange={(e) =>
                            patchElement({
                              action: {
                                ...selectedEl.action!,
                                trigger: e.target.value as SlideActionTrigger,
                              },
                            })
                          }
                        >
                          <option value="click">单击时触发 (Click)</option>
                          <option value="hover">悬停时触发 (Hover)</option>
                        </select>
                      </label>

                      {selectedEl.action.type === 'slide' && (
                        <label className="univer-slides-field-row">
                          <span>目标页面</span>
                          <select
                            className="univer-slides-select"
                            value={selectedEl.action.targetSlideId ?? snapshot.slideOrder[0]}
                            onChange={(e) =>
                              patchElement({
                                action: {
                                  ...selectedEl.action!,
                                  targetSlideId: e.target.value,
                                },
                              })
                            }
                          >
                            {snapshot.slideOrder.map((sid, sIdx) => {
                              const s = snapshot.slides[sid];
                              return (
                                <option key={sid} value={sid}>
                                  {sIdx + 1}. {s?.title || sid}
                                </option>
                              );
                            })}
                          </select>
                        </label>
                      )}

                      {selectedEl.action.type === 'url' && (
                        <label className="univer-slides-field-row">
                          <span>链接地址</span>
                          <input
                            className="univer-slides-input"
                            placeholder="https://..."
                            value={selectedEl.action.url ?? ''}
                            onChange={(e) =>
                              patchElement({
                                action: {
                                  ...selectedEl.action!,
                                  url: e.target.value,
                                },
                              })
                            }
                          />
                        </label>
                      )}

                      <label className="univer-slides-field-row">
                        <span>提示文字</span>
                        <input
                          className="univer-slides-input"
                          placeholder="鼠标悬停提示说明"
                          value={selectedEl.action.tooltip ?? ''}
                          onChange={(e) =>
                            patchElement({
                              action: {
                                ...selectedEl.action!,
                                tooltip: e.target.value || undefined,
                              },
                            })
                          }
                        />
                      </label>
                    </>
                  )}
                </div>

                {selectedEl.type === 'text' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">文本排版与艺术字 (WordArt)</div>
                    <div className="univer-slides-grid-2">
                      <label className="univer-slides-field-row">
                        <span>字号</span>
                        <input
                          type="number"
                          className="univer-slides-input"
                          value={(selectedEl as ISlideTextElement).fontSize ?? 18}
                          onChange={(e) =>
                            patchElement({ fontSize: Number(e.target.value) || 18 } as Partial<ISlideTextElement>)
                          }
                        />
                      </label>
                      <label className="univer-slides-field-row">
                        <span>颜色</span>
                        <input
                          type="color"
                          value={(selectedEl as ISlideTextElement).color ?? snapshot.theme.colors.text}
                          onChange={(e) => patchElement({ color: e.target.value } as Partial<ISlideTextElement>)}
                        />
                      </label>
                    </div>

                    <div className="univer-slides-align-row">
                      <button
                        type="button"
                        className={`univer-slides-mini-btn${(selectedEl as ISlideTextElement).fontWeight === 'bold' ? ' is-active' : ''}`}
                        onClick={() =>
                          patchElement({
                            fontWeight: (selectedEl as ISlideTextElement).fontWeight === 'bold' ? 'normal' : 'bold',
                          } as Partial<ISlideTextElement>)
                        }
                      >
                        加粗 B
                      </button>
                      <button
                        type="button"
                        className={`univer-slides-mini-btn${(selectedEl as ISlideTextElement).italic ? ' is-active' : ''}`}
                        onClick={() =>
                          patchElement({ italic: !(selectedEl as ISlideTextElement).italic } as Partial<ISlideTextElement>)
                        }
                      >
                        斜体 I
                      </button>
                      <button
                        type="button"
                        className={`univer-slides-mini-btn${(selectedEl as ISlideTextElement).bullet ? ' is-active' : ''}`}
                        onClick={() =>
                          patchElement({
                            bullet: (selectedEl as ISlideTextElement).bullet ? false : 'disc',
                          } as Partial<ISlideTextElement>)
                        }
                      >
                        项目符号
                      </button>
                    </div>

                    <label className="univer-slides-checkbox-label">
                      <input
                        type="checkbox"
                        checked={Boolean((selectedEl as ISlideTextElement).wordArt?.enabled)}
                        onChange={(e) =>
                          patchElement({
                            wordArt: {
                              enabled: e.target.checked,
                              gradientFrom:
                                (selectedEl as ISlideTextElement).wordArt?.gradientFrom ?? '#2563eb',
                              gradientTo:
                                (selectedEl as ISlideTextElement).wordArt?.gradientTo ?? '#10b981',
                              shadowColor: 'rgba(15,23,42,0.35)',
                              shadowBlur: 5,
                              shadowOffsetY: 3,
                            },
                          } as Partial<ISlideTextElement>)
                        }
                      />
                      <span>启用艺术字渐变与投影 (WordArt)</span>
                    </label>

                    <label className="univer-slides-field-row">
                      <span>艺术字弯曲</span>
                      <select
                        className="univer-slides-select"
                        value={(selectedEl as ISlideTextElement).textWarp ?? 'none'}
                        onChange={(e) =>
                          patchElement({
                            textWarp: e.target.value as SlideTextWarpPreset,
                          } as Partial<ISlideTextElement>)
                        }
                      >
                        <option value="none">无弯曲 (None)</option>
                        <option value="archUp">上弯弧 (Arch Up)</option>
                        <option value="archDown">下弯弧 (Arch Down)</option>
                        <option value="wave">波浪形 (Wave)</option>
                        <option value="inflate">中部凸起 (Inflate)</option>
                        <option value="slantUp">斜向抬升 (Slant Up)</option>
                      </select>
                    </label>
                  </div>
                )}

                {selectedEl.type === 'shape' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">几何形状样式</div>
                    <label className="univer-slides-field-row">
                      <span>几何类型</span>
                      <select
                        className="univer-slides-select"
                        value={(selectedEl as ISlideShapeElement).shapeType}
                        onChange={(e) =>
                          patchElement({ shapeType: e.target.value as SlideShapeKind } as Partial<ISlideShapeElement>)
                        }
                      >
                        <option value="rect">矩形</option>
                        <option value="roundRect">圆角矩形</option>
                        <option value="ellipse">椭圆</option>
                        <option value="triangle">三角形</option>
                        <option value="diamond">菱形</option>
                        <option value="pentagon">五边形</option>
                        <option value="hexagon">六边形</option>
                        <option value="octagon">八边形</option>
                        <option value="star5">五角星</option>
                        <option value="star">标准星形</option>
                        <option value="rightArrow">右箭头</option>
                        <option value="arrowRight">标准右箭头</option>
                        <option value="leftArrow">左箭头</option>
                        <option value="chevron">燕尾块</option>
                        <option value="callout">气泡框</option>
                        <option value="cloud">云朵框</option>
                        <option value="plus">加号</option>
                        <option value="custom">布尔合并自定义路径</option>
                      </select>
                    </label>
                    <div className="univer-slides-grid-2">
                      <label className="univer-slides-field-row">
                        <span>填充色</span>
                        <input
                          type="color"
                          value={(selectedEl as ISlideShapeElement).fillColor || '#2563eb'}
                          onChange={(e) =>
                            patchElement({ fillColor: e.target.value } as Partial<ISlideShapeElement>)
                          }
                        />
                      </label>
                      <label className="univer-slides-field-row">
                        <span>描边色</span>
                        <input
                          type="color"
                          value={(selectedEl as ISlideShapeElement).strokeColor || '#1d4ed8'}
                          onChange={(e) =>
                            patchElement({ strokeColor: e.target.value } as Partial<ISlideShapeElement>)
                          }
                        />
                      </label>
                    </div>
                    <label className="univer-slides-field-row">
                      <span>形状字弯曲</span>
                      <select
                        className="univer-slides-select"
                        value={(selectedEl as ISlideShapeElement).textWarp ?? 'none'}
                        onChange={(e) =>
                          patchElement({
                            textWarp: e.target.value as SlideTextWarpPreset,
                          } as Partial<ISlideShapeElement>)
                        }
                      >
                        <option value="none">无弯曲 (None)</option>
                        <option value="archUp">上弯弧 (Arch Up)</option>
                        <option value="archDown">下弯弧 (Arch Down)</option>
                        <option value="wave">波浪形 (Wave)</option>
                        <option value="inflate">中部凸起 (Inflate)</option>
                        <option value="slantUp">斜向抬升 (Slant Up)</option>
                      </select>
                    </label>
                  </div>
                )}

                {selectedEl.type === 'connector' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">连接线属性</div>
                    <label className="univer-slides-field-row">
                      <span>连接文本</span>
                      <input
                        className="univer-slides-input"
                        value={(selectedEl as ISlideConnectorElement).label ?? ''}
                        onChange={(e) =>
                          patchElement({ label: e.target.value } as Partial<ISlideConnectorElement>)
                        }
                      />
                    </label>
                  </div>
                )}

                {selectedEl.type === 'chart' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">图表类型与数据集绑定</div>
                    <label className="univer-slides-field-row">
                      <span>图表类型</span>
                      <select
                        className="univer-slides-select"
                        value={(selectedEl as ISlideChartElement).chartType}
                        onChange={(e) =>
                          patchElement({ chartType: e.target.value as SlideChartType } as Partial<ISlideChartElement>)
                        }
                      >
                        <option value="column">簇状柱形图</option>
                        <option value="columnStacked">堆积柱形图</option>
                        <option value="column3d">三维柱形图</option>
                        <option value="bar">水平条形图</option>
                        <option value="barStacked">堆积条形图</option>
                        <option value="bar3d">三维条形图</option>
                        <option value="line">折线图</option>
                        <option value="area">面积图</option>
                        <option value="combo">柱线组合图</option>
                        <option value="pie">饼图</option>
                        <option value="pie3d">三维饼图</option>
                        <option value="doughnut">环形图</option>
                        <option value="scatter">散点图</option>
                        <option value="bubble">气泡图</option>
                        <option value="radar">雷达图</option>
                        <option value="funnel">漏斗图</option>
                        <option value="waterfall">瀑布图</option>
                        <option value="treemap">矩形树图</option>
                        <option value="sunburst">旭日图</option>
                        <option value="histogram">直方图</option>
                        <option value="boxplot">箱线图</option>
                        <option value="sankey">桑基图</option>
                        <option value="heatmap">热力图</option>
                        <option value="gauge">仪表盘</option>
                        <option value="candlestick">K线蜡烛图</option>
                      </select>
                    </label>

                    <label className="univer-slides-field-row">
                      <span>图表标题</span>
                      <input
                        className="univer-slides-input"
                        value={(selectedEl as ISlideChartElement).title ?? ''}
                        onChange={(e) =>
                          patchElement({ title: e.target.value } as Partial<ISlideChartElement>)
                        }
                      />
                    </label>

                    <label className="univer-slides-field-row">
                      <span>分类轴(逗号)</span>
                      <input
                        className="univer-slides-input"
                        value={(selectedEl as ISlideChartElement).categories.join(', ')}
                        onChange={(e) =>
                          patchElement({
                            categories: e.target.value.split(',').map((s) => s.trim()),
                          } as Partial<ISlideChartElement>)
                        }
                      />
                    </label>

                    <label className="univer-slides-field-row">
                      <span>数据集编码</span>
                      <input
                        className="univer-slides-input"
                        placeholder="如 quarterlyTrend"
                        value={(selectedEl as ISlideChartElement).datasetCode ?? ''}
                        onChange={(e) =>
                          patchElement({ datasetCode: e.target.value } as Partial<ISlideChartElement>)
                        }
                      />
                    </label>

                    <div className="univer-slides-section-heading" style={{ marginTop: 8 }}>
                      图表数据系列 (Series)
                    </div>
                    {(selectedEl as ISlideChartElement).series.map((ser, sIdx) => (
                      <div key={`${ser.name}-${sIdx}`} className="univer-slides-smartart-row">
                        <input
                          className="univer-slides-input"
                          placeholder="系列名称"
                          value={ser.name}
                          onChange={(e) => {
                            const nextSeries = Tools.deepClone((selectedEl as ISlideChartElement).series);
                            nextSeries[sIdx].name = e.target.value;
                            patchElement({ series: nextSeries } as Partial<ISlideChartElement>);
                          }}
                        />
                        <input
                          className="univer-slides-input"
                          placeholder="数值(逗号分隔)"
                          value={ser.values.join(', ')}
                          onChange={(e) => {
                            const nextSeries = Tools.deepClone((selectedEl as ISlideChartElement).series);
                            nextSeries[sIdx].values = e.target.value
                              .split(',')
                              .map((v) => {
                                const n = Number(v.trim());
                                return Number.isFinite(n) ? n : 0;
                              });
                            patchElement({ series: nextSeries } as Partial<ISlideChartElement>);
                          }}
                        />
                        <input
                          type="color"
                          title="系列颜色"
                          value={ser.color || '#2563eb'}
                          onChange={(e) => {
                            const nextSeries = Tools.deepClone((selectedEl as ISlideChartElement).series);
                            nextSeries[sIdx].color = e.target.value;
                            patchElement({ series: nextSeries } as Partial<ISlideChartElement>);
                          }}
                        />
                        {(selectedEl as ISlideChartElement).series.length > 1 && (
                          <button
                            type="button"
                            className="univer-slides-mini-btn"
                            onClick={() => {
                              const nextSeries = Tools.deepClone(
                                (selectedEl as ISlideChartElement).series
                              ).filter((_, idx) => idx !== sIdx);
                              patchElement({ series: nextSeries } as Partial<ISlideChartElement>);
                            }}
                          >
                            删除
                          </button>
                        )}
                      </div>
                    ))}
                    <button
                      type="button"
                      className="univer-slides-secondary-btn"
                      onClick={() => {
                        const ch = selectedEl as ISlideChartElement;
                        const nextSeries = [
                          ...Tools.deepClone(ch.series),
                          {
                            name: `系列 ${ch.series.length + 1}`,
                            values: ch.categories.map((_, idx) => (idx + 1) * 25),
                          },
                        ];
                        patchElement({ series: nextSeries } as Partial<ISlideChartElement>);
                      }}
                    >
                      + 添加数据系列
                    </button>
                  </div>
                )}

                {selectedEl.type === 'smartArt' && (() => {
                  const saEl = selectedEl as ISlideSmartArtElement;
                  const currentUrn =
                    saEl.layoutId ||
                    saEl.smartArtData?.layout?.id ||
                    getDefaultSmartArtUrnForLayout(saEl.layout);
                  const isKnownCatalogUrn = SMARTART_OFFICEART_LAYOUT_CATALOG.some(
                    (entry) => entry.urn === currentUrn
                  );
                  const treeItems: ISlideSmartArtItem[] =
                    saEl.items && saEl.items.length > 0
                      ? saEl.items
                      : saEl.smartArtData
                        ? smartArtDataToItems(saEl.smartArtData)
                        : [];
                  const totalTreeNodes = countSmartArtTreeNodes(treeItems);

                  const applySmartArtPatch = (
                    nextItems: ISlideSmartArtItem[],
                    nextUrn = currentUrn,
                    nextDirection?: SmartArtDirectionEnum
                  ) => {
                    const resolvedUrn =
                      nextUrn ||
                      saEl.layoutId ||
                      saEl.smartArtData?.layout?.id ||
                      getDefaultSmartArtUrnForLayout(saEl.layout);
                    const { internalLayout } = resolveSmartArtCategoryAndLayout(resolvedUrn);
                    const direction =
                      nextDirection ??
                      saEl.smartArtData?.direction ??
                      SmartArtDirectionEnum.LeftToRight;
                    const baseData = smartArtItemsToData({
                      layout: internalLayout,
                      layoutId: resolvedUrn,
                      items: nextItems,
                      width: saEl.width,
                      height: saEl.height,
                      direction,
                      smartArtData: saEl.smartArtData,
                      rebuildFromItems: true,
                    });
                    const synced = rebuildSmartArtPresentationShapes(
                      baseData,
                      saEl.width,
                      saEl.height
                    );
                    patchElement({
                      layout: internalLayout,
                      smartArtType: internalLayout,
                      layoutId: resolvedUrn,
                      items: nextItems,
                      smartArtData: synced,
                      presentationShapes: synced.presentationShapes,
                      presentationShapeOrder: synced.presentationShapeOrder,
                      shapeData: {
                        ...(saEl.shapeData ?? { shapeType: ShapeTypeEnum.SmartArt }),
                        shapeType: ShapeTypeEnum.SmartArt,
                        smartArt: synced,
                      },
                    } as Partial<ISlideSmartArtElement>);
                  };

                  const renderOutlineTree = (
                    nodes: ISlideSmartArtItem[],
                    parentPath: number[],
                    depth: number
                  ): React.ReactNode =>
                    nodes.map((node, idx) => {
                      const currentPath = [...parentPath, idx];
                      const pathKey = `${node.id}-${currentPath.join('.')}`;
                      return (
                        <div
                          key={pathKey}
                          className="univer-slides-smartart-node-group"
                          data-smartart-depth={depth}
                        >
                          <div
                            className="univer-slides-smartart-row"
                            style={{ paddingLeft: depth * 16 }}
                          >
                            <span
                              className="univer-slides-hint"
                              style={{ minWidth: 22, fontWeight: 600 }}
                            >
                              L{depth + 1}
                            </span>
                            <input
                              className="univer-slides-input"
                              value={node.title}
                              onChange={(e) => {
                                const nextItems = Tools.deepClone(treeItems);
                                const { list } = getSmartArtListAtParentPath(nextItems, parentPath);
                                if (list[idx]) {
                                  list[idx].title = e.target.value;
                                  applySmartArtPatch(nextItems);
                                }
                              }}
                            />
                            <input
                              className="univer-slides-input"
                              placeholder="副标题"
                              value={node.subtitle ?? ''}
                              onChange={(e) => {
                                const nextItems = Tools.deepClone(treeItems);
                                const { list } = getSmartArtListAtParentPath(nextItems, parentPath);
                                if (list[idx]) {
                                  list[idx].subtitle = e.target.value;
                                  applySmartArtPatch(nextItems);
                                }
                              }}
                            />
                            <button
                              type="button"
                              className="univer-slides-mini-btn"
                              title="添加子级节点 (Add Child)"
                              onClick={() => {
                                const nextItems = Tools.deepClone(treeItems);
                                const { list } = getSmartArtListAtParentPath(nextItems, parentPath);
                                const target = list[idx];
                                if (target) {
                                  target.children = [
                                    ...(target.children ?? []),
                                    {
                                      id: `sa-${generateRandomId(4)}`,
                                      title: '新子级节点',
                                      subtitle: '',
                                    },
                                  ];
                                  applySmartArtPatch(nextItems);
                                }
                              }}
                            >
                              +子项
                            </button>
                            <button
                              type="button"
                              className="univer-slides-mini-btn"
                              title="升级至上一层级 (Promote)"
                              disabled={depth === 0}
                              onClick={() => {
                                if (depth === 0) return;
                                const nextItems = Tools.deepClone(treeItems);
                                const grandParentPath = parentPath.slice(0, -1);
                                const parentIdx = parentPath[parentPath.length - 1];
                                const { list: parentSiblings } = getSmartArtListAtParentPath(
                                  nextItems,
                                  grandParentPath
                                );
                                const parentNode = parentSiblings[parentIdx];
                                if (!parentNode || !parentNode.children) return;
                                const [promoted] = parentNode.children.splice(idx, 1);
                                if (parentNode.children.length === 0) {
                                  delete parentNode.children;
                                }
                                if (promoted) {
                                  parentSiblings.splice(parentIdx + 1, 0, promoted);
                                  applySmartArtPatch(nextItems);
                                }
                              }}
                            >
                              升级
                            </button>
                            <button
                              type="button"
                              className="univer-slides-mini-btn"
                              title="降级为上一同级节点子项 (Demote)"
                              disabled={idx === 0}
                              onClick={() => {
                                if (idx === 0) return;
                                const nextItems = Tools.deepClone(treeItems);
                                const { list } = getSmartArtListAtParentPath(nextItems, parentPath);
                                const prevSibling = list[idx - 1];
                                if (!prevSibling) return;
                                const [moved] = list.splice(idx, 1);
                                if (moved) {
                                  prevSibling.children = [...(prevSibling.children ?? []), moved];
                                  applySmartArtPatch(nextItems);
                                }
                              }}
                            >
                              降级
                            </button>
                            {totalTreeNodes > 1 && (
                              <button
                                type="button"
                                className="univer-slides-mini-btn"
                                title="删除节点 (Delete)"
                                onClick={() => {
                                  const nextItems = Tools.deepClone(treeItems);
                                  const { list, parentNode } = getSmartArtListAtParentPath(
                                    nextItems,
                                    parentPath
                                  );
                                  list.splice(idx, 1);
                                  if (parentNode && parentNode.children && parentNode.children.length === 0) {
                                    delete parentNode.children;
                                  }
                                  applySmartArtPatch(nextItems);
                                }}
                              >
                                删除
                              </button>
                            )}
                          </div>
                          {node.children && node.children.length > 0 &&
                            renderOutlineTree(node.children, currentPath, depth + 1)}
                        </div>
                      );
                    });

                  return (
                    <div className="univer-slides-field-section">
                      <div className="univer-slides-section-heading">智能图示 SmartArt 节点</div>
                      <label className="univer-slides-field-row">
                        <span>图示布局</span>
                        <select
                          className="univer-slides-select"
                          value={currentUrn}
                          onChange={(e) => {
                            const nextUrn = e.target.value;
                            applySmartArtPatch(Tools.deepClone(treeItems), nextUrn);
                          }}
                        >
                          {!isKnownCatalogUrn && (
                            <option value={currentUrn}>{currentUrn}</option>
                          )}
                          {SMARTART_CATALOG_GROUPS.map((grp) => (
                            <optgroup key={grp.groupKey} label={grp.groupZh}>
                              {grp.items.map((opt) => (
                                <option key={opt.urn} value={opt.urn}>
                                  {opt.labelZh}
                                </option>
                              ))}
                            </optgroup>
                          ))}
                        </select>
                      </label>

                      <label className="univer-slides-field-row">
                        <span>排列方向</span>
                        <select
                          className="univer-slides-select"
                          value={
                            saEl.smartArtData?.direction ??
                            SmartArtDirectionEnum.LeftToRight
                          }
                          onChange={(e) => {
                            const dir = e.target.value as SmartArtDirectionEnum;
                            applySmartArtPatch(Tools.deepClone(treeItems), currentUrn, dir);
                          }}
                        >
                          <option value="leftToRight">从左到右 (LTR)</option>
                          <option value="rightToLeft">从右到左 (RTL)</option>
                        </select>
                      </label>

                      <div className="univer-slides-smartart-tree">
                        {renderOutlineTree(treeItems, [], 0)}
                      </div>

                      <button
                        type="button"
                        className="univer-slides-secondary-btn"
                        onClick={() => {
                          const nextItems = [
                            ...Tools.deepClone(treeItems),
                            {
                              id: `sa-${generateRandomId(4)}`,
                              title: '新阶段节点',
                              subtitle: '关键动作',
                            },
                          ];
                          applySmartArtPatch(nextItems);
                        }}
                      >
                        + 添加图示节点
                      </button>
                    </div>
                  );
                })()}

                {selectedEl.type === 'table' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">表格结构与 #{} 循环绑定</div>
                    <label className="univer-slides-field-row">
                      <span>循环数据集</span>
                      <input
                        className="univer-slides-input"
                        placeholder="如 sales（配合 #{sales.field}）"
                        value={(selectedEl as ISlideTableElement).datasetLoopCode ?? ''}
                        onChange={(e) =>
                          patchElement({ datasetLoopCode: e.target.value } as Partial<ISlideTableElement>)
                        }
                      />
                    </label>
                    <label className="univer-slides-field-row">
                      <span>表头填充色</span>
                      <input
                        type="color"
                        value={(selectedEl as ISlideTableElement).headerBg || snapshot.theme.colors.primary}
                        onChange={(e) =>
                          patchElement({ headerBg: e.target.value } as Partial<ISlideTableElement>)
                        }
                      />
                    </label>
                    <div className="univer-slides-align-row">
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        onClick={() => {
                          const tbl = selectedEl as ISlideTableElement;
                          const newCells = [
                            ...Tools.deepClone(tbl.cells),
                            Array.from({ length: tbl.cols }, () => ({ text: '' })),
                          ];
                          patchElement({
                            rows: tbl.rows + 1,
                            rowHeights: [...tbl.rowHeights, 40],
                            height: tbl.height + 40,
                            cells: newCells,
                          } as Partial<ISlideTableElement>);
                        }}
                      >
                        + 添加行
                      </button>
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        onClick={() => {
                          const tbl = selectedEl as ISlideTableElement;
                          const newCells = Tools.deepClone(tbl.cells).map((r, rIdx) => [
                            ...r,
                            { text: rIdx === 0 ? '新列' : '', bold: rIdx === 0 },
                          ]);
                          patchElement({
                            cols: tbl.cols + 1,
                            colWidths: [...tbl.colWidths, 120],
                            width: tbl.width + 120,
                            cells: newCells,
                          } as Partial<ISlideTableElement>);
                        }}
                      >
                        + 添加列
                      </button>
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        disabled={(selectedEl as ISlideTableElement).cols < 2}
                        onClick={() => {
                          const tbl = selectedEl as ISlideTableElement;
                          if (tbl.cols < 2) return;
                          const targetRow =
                            selection.editingTableCell?.elementId === tbl.id
                              ? selection.editingTableCell.row
                              : 0;
                          const nextCells = Tools.deepClone(tbl.cells);
                          for (let c = 0; c < tbl.cols; c++) {
                            if (!nextCells[targetRow]?.[c]) continue;
                            if (c === 0) {
                              nextCells[targetRow][c].colSpan = tbl.cols;
                              nextCells[targetRow][c].rowSpan = 1;
                              delete nextCells[targetRow][c].mergedInto;
                            } else {
                              delete nextCells[targetRow][c].colSpan;
                              delete nextCells[targetRow][c].rowSpan;
                              nextCells[targetRow][c].mergedInto = { r: targetRow, c: 0 };
                            }
                          }
                          patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
                        }}
                      >
                        合并单元格
                      </button>
                      <button
                        type="button"
                        className="univer-slides-mini-btn"
                        onClick={() => {
                          const tbl = selectedEl as ISlideTableElement;
                          const nextCells = Tools.deepClone(tbl.cells);
                          for (const row of nextCells) {
                            for (const c of row) {
                              delete c.rowSpan;
                              delete c.colSpan;
                              delete c.mergedInto;
                            }
                          }
                          patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
                        }}
                      >
                        拆分单元格
                      </button>
                    </div>
                  </div>
                )}

                {(selectedEl.type === 'video' || selectedEl.type === 'audio') && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">
                      {selectedEl.type === 'video' ? '视频媒体播放配置' : '音频媒体播放配置'}
                    </div>
                    <label className="univer-slides-field-row">
                      <span>媒体地址</span>
                      <input
                        className="univer-slides-input"
                        placeholder="https://...mp4 或 data:..."
                        value={(selectedEl as ISlideMediaElement).src}
                        onChange={(e) =>
                          patchElement({ src: e.target.value } as Partial<ISlideMediaElement>)
                        }
                      />
                    </label>

                    {selectedEl.type === 'video' && (
                      <label className="univer-slides-field-row">
                        <span>封面海报</span>
                        <input
                          className="univer-slides-input"
                          placeholder="可选封面图片 URL"
                          value={(selectedEl as ISlideMediaElement).poster ?? ''}
                          onChange={(e) =>
                            patchElement({
                              poster: e.target.value || undefined,
                            } as Partial<ISlideMediaElement>)
                          }
                        />
                      </label>
                    )}

                    <div className="univer-slides-grid-2">
                      <label className="univer-slides-field-row">
                        <span>起始秒</span>
                        <input
                          type="number"
                          min={0}
                          className="univer-slides-input"
                          value={(selectedEl as ISlideMediaElement).startTimeSec ?? 0}
                          onChange={(e) =>
                            patchElement({
                              startTimeSec: Number(e.target.value) || undefined,
                            } as Partial<ISlideMediaElement>)
                          }
                        />
                      </label>
                      <label className="univer-slides-field-row">
                        <span>结束秒</span>
                        <input
                          type="number"
                          min={0}
                          className="univer-slides-input"
                          value={(selectedEl as ISlideMediaElement).endTimeSec ?? 0}
                          onChange={(e) =>
                            patchElement({
                              endTimeSec: Number(e.target.value) || undefined,
                            } as Partial<ISlideMediaElement>)
                          }
                        />
                      </label>
                    </div>

                    <label className="univer-slides-checkbox-label">
                      <input
                        type="checkbox"
                        checked={Boolean((selectedEl as ISlideMediaElement).autoPlay)}
                        onChange={(e) =>
                          patchElement({ autoPlay: e.target.checked } as Partial<ISlideMediaElement>)
                        }
                      />
                      <span>进入该页时自动播放</span>
                    </label>
                    <label className="univer-slides-checkbox-label">
                      <input
                        type="checkbox"
                        checked={Boolean((selectedEl as ISlideMediaElement).loop)}
                        onChange={(e) =>
                          patchElement({ loop: e.target.checked } as Partial<ISlideMediaElement>)
                        }
                      />
                      <span>单曲/视频循环播放</span>
                    </label>
                    <label className="univer-slides-checkbox-label">
                      <input
                        type="checkbox"
                        checked={Boolean((selectedEl as ISlideMediaElement).muted)}
                        onChange={(e) =>
                          patchElement({ muted: e.target.checked } as Partial<ISlideMediaElement>)
                        }
                      />
                      <span>默认静音播放</span>
                    </label>
                  </div>
                )}
              </>
            )}

            {/* Dataset ${} / #{} Template Engine Panel */}
            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">
                动态报告引擎 (${'{}'} / #{'{}'} 数据集绑定)
              </div>
              <div className="univer-slides-hint">
                已识别数据集编码：{extractedCodes.codes.length > 0 ? extractedCodes.codes.join(', ') : '暂无'}
              </div>
              <label className="univer-slides-field-row">
                <span>单页最大行数</span>
                <input
                  type="number"
                  min={1}
                  max={50}
                  className="univer-slides-input"
                  value={maxRowsInput}
                  onChange={(e) => setMaxRowsInput(Number(e.target.value) || 5)}
                />
              </label>
              <textarea
                className="univer-slides-code-textarea"
                rows={6}
                value={datasetJson}
                onChange={(e) => setDatasetJson(e.target.value)}
              />
              {datasetError && <div className="univer-slides-error-msg">{datasetError}</div>}
              <button
                type="button"
                className="univer-slides-primary-btn is-block"
                onClick={handleRunTemplateCompile}
              >
                注入数据集并自动分页渲染
              </button>
            </div>
          </>
        )}

        {tab === 'animation' && (
          <div className="univer-slides-field-section">
            <div className="univer-slides-section-heading">元素动画时间轴</div>
            <div className="univer-slides-align-row">
              <button
                type="button"
                className="univer-slides-mini-btn"
                onClick={() => handleAddAnimation('entrance', 'fadeIn')}
              >
                + 进入动画
              </button>
              <button
                type="button"
                className="univer-slides-mini-btn"
                onClick={() => handleAddAnimation('emphasis', 'pulse')}
              >
                + 强调动画
              </button>
              <button
                type="button"
                className="univer-slides-mini-btn"
                onClick={() => handleAddAnimation('exit', 'fadeOut')}
              >
                + 退出动画
              </button>
            </div>

            {(activeSlide.animations ?? []).length === 0 ? (
              <div className="univer-slides-hint">
                当前页暂无元素动画。选中画布元素后点击上方按钮即可添加进入、强调或退出时间轴效果。
              </div>
            ) : (
              <div className="univer-slides-anim-list">
                {activeSlide.animations.map((anim, idx) => {
                  const target = activeSlide.elements[anim.elementId];
                  return (
                    <div key={anim.id} className="univer-slides-anim-card">
                      <div className="univer-slides-anim-card-top">
                        <span className="univer-slides-thumb-index">{idx + 1}</span>
                        <span className="univer-slides-anim-target">
                          {target?.name || target?.type || anim.elementId}
                        </span>
                        <button
                          type="button"
                          className="univer-slides-icon-btn is-danger"
                          onClick={() => removeAnimationItem(anim.id)}
                        >
                          ×
                        </button>
                      </div>

                      <div className="univer-slides-grid-2">
                        <select
                          className="univer-slides-select"
                          value={anim.effect}
                          onChange={(e) =>
                            updateAnimationItem(anim.id, {
                              effect: e.target.value as SlideAnimationEffect,
                            })
                          }
                        >
                          <option value="appear">直接出现 (Appear)</option>
                          <option value="fadeIn">平滑淡入 (Fade In)</option>
                          <option value="flyIn">飞入 (Fly In)</option>
                          <option value="zoomIn">缩放进入 (Zoom In)</option>
                          <option value="wipe">擦除进入 (Wipe)</option>
                          <option value="pulse">脉冲强调 (Pulse)</option>
                          <option value="fadeOut">淡出消失 (Fade Out)</option>
                        </select>

                        <select
                          className="univer-slides-select"
                          value={anim.trigger}
                          onChange={(e) =>
                            updateAnimationItem(anim.id, {
                              trigger: e.target.value as SlideAnimationTrigger,
                            })
                          }
                        >
                          <option value="onClick">单击时</option>
                          <option value="withPrevious">与上一动画同时</option>
                          <option value="afterPrevious">上一动画之后</option>
                        </select>
                      </div>

                      <div className="univer-slides-grid-2">
                        <label className="univer-slides-field-row">
                          <span>时长(ms)</span>
                          <input
                            type="number"
                            className="univer-slides-input"
                            value={anim.durationMs}
                            onChange={(e) =>
                              updateAnimationItem(anim.id, {
                                durationMs: Number(e.target.value) || 500,
                              })
                            }
                          />
                        </label>
                        <label className="univer-slides-field-row">
                          <span>延迟(ms)</span>
                          <input
                            type="number"
                            className="univer-slides-input"
                            value={anim.delayMs}
                            onChange={(e) =>
                              updateAnimationItem(anim.id, {
                                delayMs: Number(e.target.value) || 0,
                              })
                            }
                          />
                        </label>
                      </div>

                      {anim.effect === 'flyIn' && (
                        <label className="univer-slides-field-row">
                          <span>飞入方向</span>
                          <select
                            className="univer-slides-select"
                            value={anim.direction ?? 'up'}
                            onChange={(e) =>
                              updateAnimationItem(anim.id, {
                                direction: e.target.value as SlideDirection,
                              })
                            }
                          >
                            <option value="up">自底部向上</option>
                            <option value="down">自顶部向下</option>
                            <option value="left">自右侧向左</option>
                            <option value="right">自左侧向右</option>
                          </select>
                        </label>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {tab === 'comments' && (
          <>
            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">新建审阅批注线程</div>
              <div className="univer-slides-hint">
                当前锚点：
                {selectedEl
                  ? `选中元素「${selectedEl.name || selectedEl.type}」`
                  : `当前幻灯片画布（${activeSlide.title}）`}
              </div>
              <label className="univer-slides-field-row">
                <span>审阅人</span>
                <input
                  className="univer-slides-input"
                  value={commentAuthor}
                  onChange={(e) => setCommentAuthor(e.target.value)}
                />
              </label>
              <textarea
                className="univer-slides-code-textarea"
                rows={3}
                placeholder="输入批注意见或修订建议..."
                value={commentDraft}
                onChange={(e) => setCommentDraft(e.target.value)}
              />
              <button
                type="button"
                className="univer-slides-primary-btn is-block"
                disabled={!commentDraft.trim()}
                onClick={() => {
                  commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
                    unitId,
                    slideId: activeSlide.id,
                    elementId: selectedEl?.id,
                    author: commentAuthor || '审阅人',
                    text: commentDraft,
                  });
                  setCommentDraft('');
                }}
              >
                发表批注
              </button>
            </div>

            <div className="univer-slides-field-section">
              <div className="univer-slides-section-heading">
                本页批注讨论串 ({(activeSlide.comments ?? []).length})
              </div>
              {(activeSlide.comments ?? []).length === 0 ? (
                <div className="univer-slides-hint">
                  当前幻灯片暂无批注。可选中画布任意元素或直接在上方输入批注意见。
                </div>
              ) : (
                <div className="univer-slides-comment-list">
                  {(activeSlide.comments ?? []).map((thread, idx) => {
                    const isFocused = selection.activeCommentId === thread.id;
                    const anchorTarget = thread.elementId
                      ? activeSlide.elements[thread.elementId]
                      : undefined;
                    const replyValue = replyDrafts[thread.id] ?? '';
                    return (
                      <div
                        key={thread.id}
                        className={`univer-slides-comment-card${isFocused ? ' is-active' : ''}${thread.resolved ? ' is-resolved' : ''}`}
                        onClick={() => {
                          selectionService.setActiveCommentId(thread.id);
                          if (thread.elementId && activeSlide.elements[thread.elementId]) {
                            selectionService.selectElements([thread.elementId]);
                          }
                        }}
                      >
                        <div className="univer-slides-comment-header">
                          <span className="univer-slides-thumb-index">{idx + 1}</span>
                          <strong className="univer-slides-comment-author">{thread.author}</strong>
                          <span
                            className={`univer-slides-badge ${thread.resolved ? 'is-emerald' : 'is-accent'}`}
                          >
                            {thread.resolved ? '已解决' : '待处理'}
                          </span>
                        </div>

                        {anchorTarget && (
                          <div className="univer-slides-comment-anchor">
                            关联元素：{anchorTarget.name || anchorTarget.type}
                          </div>
                        )}

                        <div className="univer-slides-comment-text">{thread.text}</div>

                        {(thread.replies ?? []).length > 0 && (
                          <div className="univer-slides-comment-replies">
                            {thread.replies.map((rep) => (
                              <div key={rep.id} className="univer-slides-comment-reply-item">
                                <strong>{rep.author}：</strong>
                                <span>{rep.text}</span>
                              </div>
                            ))}
                          </div>
                        )}

                        <div className="univer-slides-comment-reply-box">
                          <input
                            className="univer-slides-input"
                            placeholder="添加回复..."
                            value={replyValue}
                            onClick={(ev) => ev.stopPropagation()}
                            onChange={(ev) =>
                              setReplyDrafts((prev) => ({
                                ...prev,
                                [thread.id]: ev.target.value,
                              }))
                            }
                          />
                          <button
                            type="button"
                            className="univer-slides-mini-btn"
                            disabled={!replyValue.trim()}
                            onClick={(ev) => {
                              ev.stopPropagation();
                              commandService.syncExecuteCommand(ReplySlideCommentCommand.id, {
                                unitId,
                                slideId: activeSlide.id,
                                commentId: thread.id,
                                author: commentAuthor || '审阅人',
                                text: replyValue,
                              });
                              setReplyDrafts((prev) => ({ ...prev, [thread.id]: '' }));
                            }}
                          >
                            回复
                          </button>
                        </div>

                        <div className="univer-slides-comment-actions">
                          <button
                            type="button"
                            className="univer-slides-mini-btn"
                            onClick={(ev) => {
                              ev.stopPropagation();
                              commandService.syncExecuteCommand(ResolveSlideCommentCommand.id, {
                                unitId,
                                slideId: activeSlide.id,
                                commentId: thread.id,
                                resolved: !thread.resolved,
                              });
                            }}
                          >
                            {thread.resolved ? '重新打开' : '标记已解决'}
                          </button>
                          <button
                            type="button"
                            className="univer-slides-mini-btn is-danger"
                            onClick={(ev) => {
                              ev.stopPropagation();
                              commandService.syncExecuteCommand(DeleteSlideCommentCommand.id, {
                                unitId,
                                slideId: activeSlide.id,
                                commentId: thread.id,
                              });
                            }}
                          >
                            删除
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          </>
        )}
      </div>
    </div>
  );
};
