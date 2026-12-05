import { generateRandomId, ICommandService, Tools } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  AlignSlideElementsCommand,
  compileSlidesWithDataset,
  DeleteSlideElementsCommand,
  extractSlideDatasetCodes,
  type ISlideAnimation,
  type ISlideChartElement,
  type ISlideConnectorElement,
  type ISlideElement,
  ISlideSelectionService,
  type ISlideShapeElement,
  type ISlideSmartArtElement,
  type ISlideTableElement,
  type ISlideTextElement,
  ReorderSlideElementLayerCommand,
  ReplaceSlideSnapshotCommand,
  SetSlideAnimationsCommand,
  SetSlideSizeCommand,
  SLIDE_THEME_PRESETS,
  type SlideAnimationCategory,
  type SlideAnimationEffect,
  type SlideAnimationTrigger,
  type SlideChartType,
  type SlideDirection,
  type SlideElementAlignMode,
  type SlideInspectorTab,
  type SlideShapeKind,
  type SlideSizePreset,
  type SlideSmartArtLayout,
  type SlideTransitionType,
  UpdateSlideElementsCommand,
  UpdateSlidePagePropsCommand,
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

export const SlidesInspectorPanel: React.FC = () => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const { unit, snapshot, selection, activeSlide } = useActiveSlideUnit();

  const [datasetJson, setDatasetJson] = useState(SAMPLE_DATASET_JSON);
  const [maxRowsInput, setMaxRowsInput] = useState(5);
  const [datasetError, setDatasetError] = useState<string | null>(null);

  if (!unit || !snapshot || !activeSlide) {
    return (
      <div className="univer-slides-inspector">
        <div className="univer-slides-empty">未选中活动幻灯片</div>
      </div>
    );
  }

  const unitId = unit.getUnitId();
  const tab = selection.inspectorTab;
  const selectedEl: ISlideElement | null =
    selection.selectedElementIds.length > 0
      ? (activeSlide.elements[selection.selectedElementIds[0]] ?? null)
      : null;

  const patchElement = (patch: Partial<ISlideElement>) => {
    if (!selectedEl) return;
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
                      onClick={() =>
                        commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
                          unitId,
                          slideId: activeSlide.id,
                          elementIds: [selectedEl.id],
                        })
                      }
                    >
                      删除
                    </button>
                  </div>
                </div>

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
                        <option value="rightArrow">右箭头</option>
                        <option value="leftArrow">左箭头</option>
                        <option value="chevron">燕尾块</option>
                        <option value="callout">气泡框</option>
                        <option value="cloud">云朵框</option>
                        <option value="plus">加号</option>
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
                        <option value="bar">水平条形图</option>
                        <option value="line">折线图</option>
                        <option value="combo">柱线组合图</option>
                        <option value="pie">饼图</option>
                        <option value="doughnut">环形图</option>
                        <option value="area">面积图</option>
                        <option value="radar">雷达图</option>
                        <option value="scatter">散点图</option>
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
                  </div>
                )}

                {selectedEl.type === 'smartArt' && (
                  <div className="univer-slides-field-section">
                    <div className="univer-slides-section-heading">智能图示 SmartArt 节点</div>
                    <label className="univer-slides-field-row">
                      <span>图示布局</span>
                      <select
                        className="univer-slides-select"
                        value={(selectedEl as ISlideSmartArtElement).layout}
                        onChange={(e) =>
                          patchElement({
                            layout: e.target.value as SlideSmartArtLayout,
                          } as Partial<ISlideSmartArtElement>)
                        }
                      >
                        <option value="process">递进流程 (Process)</option>
                        <option value="cycle">闭环循环 (Cycle)</option>
                        <option value="hierarchy">组织架构 (Hierarchy)</option>
                        <option value="list">分组列表 (List)</option>
                        <option value="pyramid">战略金字塔 (Pyramid)</option>
                      </select>
                    </label>

                    {(selectedEl as ISlideSmartArtElement).items.map((item, idx) => (
                      <div key={item.id} className="univer-slides-smartart-row">
                        <input
                          className="univer-slides-input"
                          value={item.title}
                          onChange={(e) => {
                            const nextItems = Tools.deepClone((selectedEl as ISlideSmartArtElement).items);
                            nextItems[idx].title = e.target.value;
                            patchElement({ items: nextItems } as Partial<ISlideSmartArtElement>);
                          }}
                        />
                        <input
                          className="univer-slides-input"
                          placeholder="副标题"
                          value={item.subtitle ?? ''}
                          onChange={(e) => {
                            const nextItems = Tools.deepClone((selectedEl as ISlideSmartArtElement).items);
                            nextItems[idx].subtitle = e.target.value;
                            patchElement({ items: nextItems } as Partial<ISlideSmartArtElement>);
                          }}
                        />
                      </div>
                    ))}

                    <button
                      type="button"
                      className="univer-slides-secondary-btn"
                      onClick={() => {
                        const nextItems = [
                          ...Tools.deepClone((selectedEl as ISlideSmartArtElement).items),
                          { id: `sa-${generateRandomId(4)}`, title: '新阶段节点', subtitle: '关键动作' },
                        ];
                        patchElement({ items: nextItems } as Partial<ISlideSmartArtElement>);
                      }}
                    >
                      + 添加图示节点
                    </button>
                  </div>
                )}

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
                    </div>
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
      </div>
    </div>
  );
};
