import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  AssignBoardBreakoutFrameCommand,
  BOARD_STICKY_PALETTE,
  type BoardAlignmentMode,
  type BoardChartType,
  type BoardConnectorMarker,
  type BoardEntityCardKind,
  type BoardGridStyle,
  type BoardRouteType,
  type BoardShapeType,
  type BoardStickyColor,
  BoardSwimlaneOrientation,
  type BoardUnitModel,
  buildPenSvgPath,
  convertBrushModelToPenModel,
  cycleInkPenAnchorPointType,
  DeleteBoardElementsCommand,
  deleteInkPenAnchor,
  getInkModelBounds,
  GroupBoardElementsInFrameCommand,
  type IBoardContainerElement,
  type IBoardElement,
  type IBoardEntityField,
  type IBoardFrameElement,
  type IBoardInkElement,
  IBoardSelectionService,
  type IBoardSwimlaneLane,
  type IInkBrushModel,
  type IInkPenModel,
  LayoutBoardMindmapCommand,
  ShapeFillEnum,
  ShapeLineTypeEnum,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
} from '@yudaocode/univer-boards';
import React from 'react';
import { of } from 'rxjs';
import {
  BoardAlignCenterIcon,
  BoardAlignLeftIcon,
  BoardAlignRightIcon,
  BoardPlusIcon,
  BoardTrashIcon,
} from '../../icons/board-icons';

const SHAPE_TYPES: Array<{ value: BoardShapeType; label: string }> = [
  { value: 'rect', label: '矩形 (Rect)' },
  { value: 'roundRect', label: '圆角矩形 (Round)' },
  { value: 'diamond', label: '判定菱形 (Diamond)' },
  { value: 'ellipse', label: '椭圆/圆 (Ellipse)' },
  { value: 'parallelogram', label: '平行四边形 (I/O)' },
  { value: 'cylinder', label: '数据库圆柱 (DB)' },
  { value: 'hexagon', label: '六边形网关 (Hex)' },
  { value: 'cloud', label: '云节点 (Cloud)' },
  { value: 'document', label: '文档节点 (Doc)' },
  { value: 'actor', label: '参与者 (Actor)' },
  { value: 'callout', label: '标注气泡 (Callout)' },
];

const MARKER_OPTIONS: Array<{ value: BoardConnectorMarker; label: string }> = [
  { value: 'none', label: '无端点 (None)' },
  { value: 'arrow', label: '标准箭头 (Arrow)' },
  { value: 'triangle', label: 'UML 继承空心三角' },
  { value: 'diamond', label: 'UML 聚合空心菱形' },
  { value: 'filledDiamond', label: 'UML 组合实心菱形' },
  { value: 'crowsFootOne', label: 'ER 一对一 (||)' },
  { value: 'crowsFootMany', label: 'ER 一对多 (o{)' },
];

const CHART_TYPE_OPTIONS: Array<{ value: BoardChartType; label: string }> = [
  { value: 'bar', label: '分组柱状图 (Bar)' },
  { value: 'column', label: '簇状柱形图 (Column)' },
  { value: 'stackedBar', label: '堆叠柱状图 (Stacked)' },
  { value: 'line', label: '趋势折线图 (Line)' },
  { value: 'area', label: '填充面积图 (Area)' },
  { value: 'pie', label: '占比饼图 (Pie)' },
  { value: 'doughnut', label: '环形指标图 (Doughnut)' },
  { value: 'radar', label: '多维雷达图 (Radar)' },
  { value: 'scatter', label: '离散散点图 (Scatter)' },
  { value: 'bubble', label: '权重气泡图 (Bubble)' },
  { value: 'funnel', label: '转化漏斗图 (Funnel)' },
  { value: 'waterfall', label: '增减瀑布图 (Waterfall)' },
  { value: 'treemap', label: '矩形树图 (Treemap)' },
  { value: 'gauge', label: '完成率仪表盘 (Gauge)' },
  { value: 'heatmap', label: '矩阵热力图 (Heatmap)' },
  { value: 'sankey', label: '流量桑基图 (Sankey)' },
];

const LATEX_QUICK_SNIPPETS: Array<{ label: string; latex: string }> = [
  { label: '分式根式', latex: '\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a}' },
  { label: '级数求和', latex: '\\sum_{i=1}^{n} \\alpha_{i} x^{i} \\leq \\infty' },
  { label: '定积分', latex: '\\int_{0}^{\\pi} \\sin(\\theta) \\cdot d\\theta = 2' },
  { label: '矩阵变换', latex: '\\begin{bmatrix} a & b \\\\ c & d \\end{bmatrix}' },
];

export const BoardsInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const selectedIds = useObservable(
    selectionService.selectedIds$,
    selectionService.getSelectedIds()
  );
  const inkAnchorEditId = useObservable(
    selectionService.inkAnchorEditElementId$,
    selectionService.getInkAnchorEditElementId()
  );
  const inkActiveAnchorIndex = useObservable(
    selectionService.inkActiveAnchorIndex$,
    selectionService.getInkActiveAnchorIndex()
  );

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnap || !unit) {
    return <div className="yudao-boards-inspector">暂无活跃白板</div>;
  }

  const unitId = unit.getUnitId();
  const selectedElements = selectedIds
    .map((id) => currentSnap.elements[id])
    .filter((el): el is IBoardElement => Boolean(el));

  const primary = selectedElements[0] ?? null;

  const patchElement = (id: string, patch: Partial<IBoardElement> & Record<string, unknown>) => {
    commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId,
      updates: [{ id, patch }],
    });
  };

  const runAlign = (alignment: BoardAlignmentMode) => {
    commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
      unitId,
      elementIds: selectedIds,
      alignment,
    });
  };

  return (
    <div className="yudao-boards-inspector" data-testid="boards-inspector-panel">
      {/* Canvas Global Settings when nothing is selected */}
      {selectedElements.length === 0 && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">画布全局设置</div>
          <label className="yudao-boards-field-row">
            <span>白板名称</span>
            <input
              type="text"
              value={currentSnap.name}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
                  unitId,
                  patch: { name: e.target.value },
                })
              }
            />
          </label>
          <label className="yudao-boards-field-row">
            <span>网格样式</span>
            <select
              value={currentSnap.gridStyle}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
                  unitId,
                  patch: { gridStyle: e.target.value as BoardGridStyle },
                })
              }
            >
              <option value="dots">点阵网格 (Dots)</option>
              <option value="lines">方格辅助线 (Lines)</option>
              <option value="none">纯色无网格 (None)</option>
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>画布底色</span>
            <input
              type="color"
              value={currentSnap.backgroundColor || '#F8FAFC'}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
                  unitId,
                  patch: { backgroundColor: e.target.value },
                })
              }
            />
          </label>
          <label className="yudao-boards-checkbox-label">
            <input
              type="checkbox"
              checked={currentSnap.snapToGrid !== false}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
                  unitId,
                  patch: { snapToGrid: e.target.checked },
                })
              }
            />
            <span>启用网格智能吸附对齐</span>
          </label>
        </div>
      )}

      {/* Multi-selection Alignment & Frame Grouping */}
      {selectedElements.length >= 1 && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">
            已选中 {selectedElements.length} 个元素 ({primary?.type})
          </div>
          {selectedElements.length >= 2 && (
            <div className="yudao-boards-align-bar" data-testid="boards-align-bar">
              <button type="button" title="左对齐" onClick={() => runAlign('left')}>
                <BoardAlignLeftIcon />
              </button>
              <button type="button" title="水平居中" onClick={() => runAlign('center')}>
                <BoardAlignCenterIcon />
              </button>
              <button type="button" title="右对齐" onClick={() => runAlign('right')}>
                <BoardAlignRightIcon />
              </button>
              <button type="button" title="顶对齐" onClick={() => runAlign('top')}>
                顶
              </button>
              <button type="button" title="垂直居中" onClick={() => runAlign('middle')}>
                中
              </button>
              <button type="button" title="底对齐" onClick={() => runAlign('bottom')}>
                底
              </button>
              {selectedElements.length >= 3 && (
                <>
                  <button type="button" title="水平等距分布" onClick={() => runAlign('distribute-h')}>
                    等宽距
                  </button>
                  <button type="button" title="垂直等距分布" onClick={() => runAlign('distribute-v')}>
                    等高距
                  </button>
                </>
              )}
            </div>
          )}

          <div className="yudao-boards-inline-actions">
            <button
              type="button"
              className="yudao-boards-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(GroupBoardElementsInFrameCommand.id, {
                  unitId,
                  elementIds: selectedIds,
                })
              }
            >
              打包为演示画框
            </button>
            <button
              type="button"
              className="yudao-boards-mini-btn is-danger"
              onClick={() =>
                commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
                  unitId,
                  elementIds: selectedIds,
                })
              }
            >
              <BoardTrashIcon /> 删除
            </button>
          </div>
        </div>
      )}

      {/* Geometry Controls */}
      {primary && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">坐标与尺寸</div>
          <div className="yudao-boards-coord-grid">
            <label>
              <span>X</span>
              <input
                type="number"
                value={Math.round(primary.x)}
                onChange={(e) => patchElement(primary.id, { x: Number(e.target.value) || 0 })}
              />
            </label>
            <label>
              <span>Y</span>
              <input
                type="number"
                value={Math.round(primary.y)}
                onChange={(e) => patchElement(primary.id, { y: Number(e.target.value) || 0 })}
              />
            </label>
            <label>
              <span>W</span>
              <input
                type="number"
                value={Math.round(primary.width)}
                onChange={(e) =>
                  patchElement(primary.id, { width: Math.max(24, Number(e.target.value) || 24) })
                }
              />
            </label>
            <label>
              <span>H</span>
              <input
                type="number"
                value={Math.round(primary.height)}
                onChange={(e) =>
                  patchElement(primary.id, { height: Math.max(20, Number(e.target.value) || 20) })
                }
              />
            </label>
          </div>
        </div>
      )}

      {/* Shape Inspector */}
      {primary?.type === 'shape' && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">流程图形状外观</div>
          <label className="yudao-boards-field-row">
            <span>几何类型</span>
            <select
              value={primary.shapeType}
              onChange={(e) =>
                patchElement(primary.id, { shapeType: e.target.value as BoardShapeType })
              }
            >
              {SHAPE_TYPES.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>填充色</span>
            <input
              type="color"
              value={primary.fill}
              onChange={(e) => patchElement(primary.id, { fill: e.target.value })}
            />
          </label>
          <label className="yudao-boards-field-row">
            <span>描边色</span>
            <input
              type="color"
              value={primary.stroke}
              onChange={(e) => patchElement(primary.id, { stroke: e.target.value })}
            />
          </label>
          <label className="yudao-boards-field-row">
            <span>文字色</span>
            <input
              type="color"
              value={primary.textColor}
              onChange={(e) => patchElement(primary.id, { textColor: e.target.value })}
            />
          </label>
        </div>
      )}

      {/* Sticky Note Inspector */}
      {primary?.type === 'sticky' && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">协作便签样式</div>
          <div className="yudao-boards-swatch-row">
            {(Object.keys(BOARD_STICKY_PALETTE) as BoardStickyColor[]).map((cKey) => (
              <button
                key={cKey}
                type="button"
                className={`yudao-boards-color-dot ${primary.color === cKey ? 'is-selected' : ''}`}
                style={{ backgroundColor: BOARD_STICKY_PALETTE[cKey].fill, borderColor: BOARD_STICKY_PALETTE[cKey].border }}
                onClick={() => patchElement(primary.id, { color: cKey })}
                title={cKey}
              />
            ))}
          </div>
          <label className="yudao-boards-field-row">
            <span>署名作者</span>
            <input
              type="text"
              value={primary.author ?? ''}
              onChange={(e) => patchElement(primary.id, { author: e.target.value })}
            />
          </label>
          <div className="yudao-boards-hint-box">当前赞同票数：{primary.votes.length} 票</div>
        </div>
      )}

      {/* Connector Inspector */}
      {primary?.type === 'connector' && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">智能连线与箭头标记</div>
          <label className="yudao-boards-field-row">
            <span>路由算法</span>
            <select
              value={primary.routeType}
              onChange={(e) =>
                patchElement(primary.id, { routeType: e.target.value as BoardRouteType })
              }
            >
              <option value="orthogonal">正交曼哈顿路由 (Orthogonal)</option>
              <option value="curved">平滑贝塞尔曲线 (Curved)</option>
              <option value="straight">直线连接 (Straight)</option>
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>起点标记</span>
            <select
              value={primary.startMarker ?? 'none'}
              onChange={(e) =>
                patchElement(primary.id, { startMarker: e.target.value as BoardConnectorMarker })
              }
            >
              {MARKER_OPTIONS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>终点标记</span>
            <select
              value={primary.endMarker ?? 'arrow'}
              onChange={(e) =>
                patchElement(primary.id, { endMarker: e.target.value as BoardConnectorMarker })
              }
            >
              {MARKER_OPTIONS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>连线标签</span>
            <input
              type="text"
              value={primary.label ?? ''}
              onChange={(e) => patchElement(primary.id, { label: e.target.value })}
            />
          </label>
          <label className="yudao-boards-checkbox-label">
            <input
              type="checkbox"
              checked={Boolean(primary.dashed)}
              onChange={(e) => patchElement(primary.id, { dashed: e.target.checked })}
            />
            <span>虚线样式</span>
          </label>
        </div>
      )}

      {/* EntityCard (ER / UML) Field Editor */}
      {primary?.type === 'entityCard' && (
        <div className="yudao-boards-inspector-group" data-testid="boards-entity-card-editor">
          <div className="yudao-boards-inspector-heading">ER / UML 实体模型字段编辑</div>
          <label className="yudao-boards-field-row">
            <span>卡片类型</span>
            <select
              value={primary.cardKind}
              onChange={(e) =>
                patchElement(primary.id, { cardKind: e.target.value as BoardEntityCardKind })
              }
            >
              <option value="erd">数据库实体表 (ERD)</option>
              <option value="uml">领域对象类图 (UML)</option>
              <option value="kanbanCard">敏捷需求卡 (Kanban)</option>
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>实体名称</span>
            <input
              type="text"
              value={primary.title}
              onChange={(e) => patchElement(primary.id, { title: e.target.value })}
            />
          </label>
          <div className="yudao-boards-entity-fields-list">
            {primary.fields.map((field, fIdx) => (
              <div key={`${field.name}-${fIdx}`} className="yudao-boards-entity-field-edit">
                <input
                  type="text"
                  value={field.name}
                  placeholder="字段名"
                  onChange={(e) => {
                    const next: IBoardEntityField[] = primary.fields.map((item, idx) =>
                      idx === fIdx ? { ...item, name: e.target.value } : item
                    );
                    patchElement(primary.id, { fields: next });
                  }}
                />
                <input
                  type="text"
                  value={field.type}
                  placeholder="类型"
                  onChange={(e) => {
                    const next: IBoardEntityField[] = primary.fields.map((item, idx) =>
                      idx === fIdx ? { ...item, type: e.target.value } : item
                    );
                    patchElement(primary.id, { fields: next });
                  }}
                />
                <button
                  type="button"
                  className={`yudao-boards-flag-chip ${field.pk ? 'is-pk' : ''}`}
                  onClick={() => {
                    const next = primary.fields.map((item, idx) =>
                      idx === fIdx ? { ...item, pk: !item.pk } : item
                    );
                    patchElement(primary.id, { fields: next });
                  }}
                >
                  PK
                </button>
                <button
                  type="button"
                  className="yudao-boards-icon-ghost"
                  onClick={() => {
                    const next = primary.fields.filter((_, idx) => idx !== fIdx);
                    patchElement(primary.id, { fields: next });
                  }}
                >
                  <BoardTrashIcon />
                </button>
              </div>
            ))}
          </div>
          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            onClick={() => {
              const next: IBoardEntityField[] = [
                ...primary.fields,
                { name: `col_${primary.fields.length + 1}`, type: 'varchar(64)' },
              ];
              patchElement(primary.id, {
                fields: next,
                height: Math.max(primary.height, 64 + next.length * 26),
              });
            }}
          >
            <BoardPlusIcon /> 新增实体字段
          </button>
        </div>
      )}

      {/* Mindmap Inspector */}
      {primary?.type === 'mindmap' && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">思维导图节点控制</div>
          <label className="yudao-boards-field-row">
            <span>分支主色</span>
            <input
              type="color"
              value={primary.branchColor ?? '#2563EB'}
              onChange={(e) => patchElement(primary.id, { branchColor: e.target.value })}
            />
          </label>
          <div className="yudao-boards-inline-actions">
            <button
              type="button"
              className="yudao-boards-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
                  unitId,
                  parentId: primary.id,
                })
              }
            >
              + 子节点
            </button>
            <button
              type="button"
              className="yudao-boards-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
                  unitId,
                  nodeId: primary.id,
                })
              }
            >
              + 同级
            </button>
            <button
              type="button"
              className="yudao-boards-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
                  unitId,
                })
              }
            >
              自动重排
            </button>
          </div>
        </div>
      )}

      {/* Pro Container & Multi-Lane Swimlane Inspector */}
      {primary?.type === 'container' && (() => {
        const containerEl = primary as IBoardContainerElement;
        const cd = containerEl.containerData;
        const isSwimlane = cd?.kind === 'swimlane' || Boolean(cd?.swimlane);
        const sw = cd?.swimlane;
        const sortedLanes: IBoardSwimlaneLane[] = sw
          ? [...sw.lanes].sort((a, b) => a.order - b.order)
          : [];
        const containerTitle = cd?.title ?? containerEl.title ?? '';
        const bgFill = cd?.shapeData?.fill?.color ?? containerEl.backgroundColor ?? '#FFFFFF';
        const headerFill =
          cd?.headerFillColor ?? cd?.style?.headerFillColor ?? '#F8FAFC';
        const borderStroke =
          cd?.shapeData?.stroke?.color ?? containerEl.borderColor ?? '#CBD5E1';
        const headerH = sw?.headerSize ?? cd?.headerSize ?? (isSwimlane ? 40 : 36);
        const isCollapsed = Boolean(cd?.collapsed);

        const commitContainerPatch = (
          mutator: (nextContainer: IBoardContainerElement) => void
        ) => {
          const next = Tools.deepClone(containerEl);
          mutator(next);
          commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
            unitId,
            updates: [{ id: containerEl.id, element: next }],
          });
        };

        return (
          <div
            className="yudao-boards-inspector-group"
            data-testid="boards-container-inspector"
            data-container-kind={cd?.kind ?? 'generic'}
          >
            <div className="yudao-boards-inspector-heading">
              {isSwimlane ? '多泳道流程容器配置' : '分组容器属性配置'}
            </div>

            <label className="yudao-boards-field-row">
              <span>容器标题</span>
              <input
                type="text"
                data-testid="boards-container-title-input"
                value={containerTitle}
                onChange={(e) => {
                  const val = e.target.value;
                  commitContainerPatch((next) => {
                    next.title = val;
                    next.containerData.title = val;
                  });
                }}
              />
            </label>

            <label className="yudao-boards-checkbox-label">
              <input
                type="checkbox"
                data-testid="boards-container-collapse-toggle"
                checked={isCollapsed}
                onChange={(e) => {
                  const nextCollapsed = e.target.checked;
                  commitContainerPatch((next) => {
                    next.containerData.collapsed = nextCollapsed;
                    if (nextCollapsed) {
                      next.containerData.expandedHeight = Math.max(
                        headerH + 80,
                        containerEl.height
                      );
                      next.height = headerH;
                      next.transform = {
                        ...(next.transform ?? {}),
                        height: headerH,
                      };
                    } else {
                      const restored = next.containerData.expandedHeight ?? 360;
                      next.height = restored;
                      next.transform = {
                        ...(next.transform ?? {}),
                        height: restored,
                      };
                    }
                  });
                }}
              />
              <span>折叠容器内容</span>
            </label>

            <label className="yudao-boards-field-row">
              <span>容器背景色</span>
              <input
                type="color"
                data-testid="boards-container-bg-color"
                value={bgFill.startsWith('#') ? bgFill : '#FFFFFF'}
                onChange={(e) => {
                  const color = e.target.value;
                  commitContainerPatch((next) => {
                    next.backgroundColor = color;
                    next.containerData.shapeData.fill = {
                      ...(next.containerData.shapeData.fill ?? {}),
                      fillType: ShapeFillEnum.SolidFill,
                      color,
                    };
                  });
                }}
              />
            </label>

            <label className="yudao-boards-field-row">
              <span>标题栏底色</span>
              <input
                type="color"
                data-testid="boards-container-header-color"
                value={headerFill.startsWith('#') ? headerFill : '#F8FAFC'}
                onChange={(e) => {
                  const color = e.target.value;
                  commitContainerPatch((next) => {
                    next.containerData.headerFillColor = color;
                    next.containerData.style = {
                      ...(next.containerData.style ?? {}),
                      headerFillColor: color,
                    };
                  });
                }}
              />
            </label>

            <label className="yudao-boards-field-row">
              <span>边框颜色</span>
              <input
                type="color"
                data-testid="boards-container-border-color"
                value={borderStroke.startsWith('#') ? borderStroke : '#CBD5E1'}
                onChange={(e) => {
                  const color = e.target.value;
                  commitContainerPatch((next) => {
                    next.borderColor = color;
                    next.containerData.shapeData.stroke = {
                      ...(next.containerData.shapeData.stroke ?? {}),
                      lineStrokeType: ShapeLineTypeEnum.SolidLine,
                      color,
                    };
                  });
                }}
              />
            </label>

            {isSwimlane && sw && (
              <>
                <label className="yudao-boards-field-row">
                  <span>泳道方向</span>
                  <select
                    data-testid="boards-swimlane-orientation"
                    value={sw.orientation}
                    onChange={(e) => {
                      const nextOrient =
                        e.target.value === 'horizontal'
                          ? BoardSwimlaneOrientation.Horizontal
                          : BoardSwimlaneOrientation.Vertical;
                      commitContainerPatch((next) => {
                        if (!next.containerData.swimlane) return;
                        next.containerData.swimlane.orientation = nextOrient;
                        next.containerData.swimlane.headerPosition =
                          nextOrient === 'vertical' ? 'top' : 'left';
                      });
                    }}
                  >
                    <option value="vertical">纵向列泳道 (Vertical)</option>
                    <option value="horizontal">横向行泳道 (Horizontal)</option>
                  </select>
                </label>

                <div className="yudao-boards-entity-fields-list" data-testid="boards-swimlane-lane-list">
                  {sortedLanes.map((lane, lIdx) => (
                    <div key={lane.id} className="yudao-boards-entity-field-edit">
                      <input
                        type="text"
                        data-testid={`boards-swimlane-lane-title-${lane.id}`}
                        value={lane.title}
                        placeholder={`泳道 ${lIdx + 1}`}
                        onChange={(e) => {
                          const nextTitle = e.target.value;
                          commitContainerPatch((next) => {
                            const target = next.containerData.swimlane?.lanes.find(
                              (l) => l.id === lane.id
                            );
                            if (target) target.title = nextTitle;
                          });
                        }}
                      />
                      <button
                        type="button"
                        className="yudao-boards-icon-ghost"
                        data-testid={`boards-swimlane-remove-lane-${lane.id}`}
                        disabled={sortedLanes.length <= 1}
                        title="移除泳道"
                        onClick={() => {
                          if (sortedLanes.length <= 1) return;
                          commitContainerPatch((next) => {
                            if (!next.containerData.swimlane) return;
                            next.containerData.swimlane.lanes = next.containerData.swimlane.lanes
                              .filter((l) => l.id !== lane.id)
                              .map((l, idx) => ({ ...l, order: idx }));
                          });
                        }}
                      >
                        <BoardTrashIcon />
                      </button>
                    </div>
                  ))}
                </div>

                <div className="yudao-boards-inline-actions">
                  <button
                    type="button"
                    className="yudao-boards-mini-btn"
                    data-testid="boards-swimlane-add-lane"
                    onClick={() => {
                      commitContainerPatch((next) => {
                        if (!next.containerData.swimlane) return;
                        const lanes = next.containerData.swimlane.lanes;
                        const nextIdx = lanes.length + 1;
                        const addedSize = 220;
                        lanes.push({
                          id: `lane-${generateRandomId(4)}`,
                          title: `泳道 ${nextIdx}`,
                          order: lanes.length,
                          size: addedSize,
                          minSize: 80,
                          color: nextIdx % 2 === 1 ? '#F8FAFC' : '#FFFFFF',
                        });
                        if (next.containerData.swimlane.orientation === 'vertical') {
                          next.width += addedSize;
                          next.transform = { ...(next.transform ?? {}), width: next.width };
                        } else {
                          next.height += 120;
                          next.transform = { ...(next.transform ?? {}), height: next.height };
                        }
                      });
                    }}
                  >
                    <BoardPlusIcon /> 新增泳道
                  </button>

                  <button
                    type="button"
                    className="yudao-boards-mini-btn"
                    data-testid="boards-swimlane-distribute-lanes"
                    onClick={() => {
                      commitContainerPatch((next) => {
                        const nextSw = next.containerData.swimlane;
                        if (!nextSw || nextSw.lanes.length === 0) return;
                        const activeCount = Math.max(
                          1,
                          nextSw.lanes.filter((l) => !l.collapsed).length
                        );
                        const totalAvail =
                          nextSw.orientation === 'vertical'
                            ? Math.max(240, next.width)
                            : Math.max(160, next.height - headerH);
                        const equalSize = Math.max(80, Math.round(totalAvail / activeCount));
                        nextSw.lanes = nextSw.lanes.map((l) =>
                          l.collapsed ? l : { ...l, size: equalSize }
                        );
                      });
                    }}
                  >
                    均分泳道尺寸
                  </button>
                </div>
              </>
            )}
          </div>
        );
      })()}

      {/* Frame / Legacy Swimlane Inspector */}
      {(primary?.type === 'frame' || primary?.type === 'swimlane') && (
        <div className="yudao-boards-inspector-group">
          <div className="yudao-boards-inspector-heading">容器标题与配色</div>
          <label className="yudao-boards-field-row">
            <span>标题</span>
            <input
              type="text"
              value={primary.title}
              onChange={(e) => patchElement(primary.id, { title: e.target.value })}
            />
          </label>
          <label className="yudao-boards-field-row">
            <span>边框色</span>
            <input
              type="color"
              value={primary.borderColor ?? '#93C5FD'}
              onChange={(e) => patchElement(primary.id, { borderColor: e.target.value })}
            />
          </label>
        </div>
      )}

      {/* Breakout Room Frame Assignment Inspector */}
      {primary?.type === 'frame' && (() => {
        const frameEl = primary as IBoardFrameElement;
        const bg = frameEl.breakoutGroup;
        return (
          <div className="yudao-boards-inspector-group" data-testid="boards-breakout-inspector">
            <div className="yudao-boards-inspector-heading">分组研讨室分配 (Breakout Room)</div>
            <label className="yudao-boards-field-row">
              <span>小组名称</span>
              <input
                type="text"
                placeholder="例如：第 1 架构研讨组"
                value={bg?.groupName ?? ''}
                onChange={(e) =>
                  commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
                    unitId,
                    frameId: frameEl.id,
                    breakoutGroup: {
                      groupName: e.target.value,
                      assigneeNames: bg?.assigneeNames ?? [],
                      durationSeconds: bg?.durationSeconds ?? 600,
                      lockedToAssignees: bg?.lockedToAssignees ?? false,
                    },
                  })
                }
              />
            </label>
            <label className="yudao-boards-field-row">
              <span>指派成员</span>
              <input
                type="text"
                placeholder="逗号分隔成员名"
                value={(bg?.assigneeNames ?? []).join(', ')}
                onChange={(e) =>
                  commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
                    unitId,
                    frameId: frameEl.id,
                    breakoutGroup: {
                      groupName: bg?.groupName || '研讨分组 A',
                      assigneeNames: e.target.value
                        .split(/[,，]/)
                        .map((s) => s.trim())
                        .filter(Boolean),
                      durationSeconds: bg?.durationSeconds ?? 600,
                      lockedToAssignees: bg?.lockedToAssignees ?? false,
                    },
                  })
                }
              />
            </label>
            <label className="yudao-boards-checkbox-label">
              <input
                type="checkbox"
                checked={Boolean(bg?.lockedToAssignees)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
                    unitId,
                    frameId: frameEl.id,
                    breakoutGroup: {
                      groupName: bg?.groupName || '研讨分组 A',
                      assigneeNames: bg?.assigneeNames ?? [],
                      durationSeconds: bg?.durationSeconds ?? 600,
                      lockedToAssignees: e.target.checked,
                    },
                  })
                }
              />
              <span>仅限指派组员编辑此画框</span>
            </label>
            {bg && (
              <button
                type="button"
                className="yudao-boards-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
                    unitId,
                    frameId: frameEl.id,
                    breakoutGroup: null,
                  })
                }
              >
                清除分组指派
              </button>
            )}
          </div>
        );
      })()}

      {/* LaTeX Formula Element Inspector */}
      {primary?.type === 'latex' && (
        <div className="yudao-boards-inspector-group" data-testid="boards-latex-inspector">
          <div className="yudao-boards-inspector-heading">LaTeX 矢量数学公式编辑</div>
          <textarea
            className="yudao-boards-csv-textarea"
            rows={3}
            value={primary.latex}
            onChange={(e) => patchElement(primary.id, { latex: e.target.value })}
            placeholder="输入 LaTeX 数学表达式..."
          />
          <div className="yudao-boards-inline-actions" style={{ flexWrap: 'wrap' }}>
            {LATEX_QUICK_SNIPPETS.map((snip) => (
              <button
                key={snip.label}
                type="button"
                className="yudao-boards-mini-btn"
                onClick={() => patchElement(primary.id, { latex: snip.latex })}
              >
                {snip.label}
              </button>
            ))}
          </div>
          <label className="yudao-boards-field-row">
            <span>公式字号</span>
            <input
              type="number"
              value={primary.fontSize ?? 18}
              onChange={(e) =>
                patchElement(primary.id, {
                  fontSize: Math.max(10, Math.min(48, Number(e.target.value) || 18)),
                })
              }
            />
          </label>
          <label className="yudao-boards-field-row">
            <span>公式颜色</span>
            <input
              type="color"
              value={primary.color ?? '#0F172A'}
              onChange={(e) => patchElement(primary.id, { color: e.target.value })}
            />
          </label>
          <label className="yudao-boards-checkbox-label">
            <input
              type="checkbox"
              checked={primary.displayMode !== false}
              onChange={(e) => patchElement(primary.id, { displayMode: e.target.checked })}
            />
            <span>块级独立公式排版 (Display Mode)</span>
          </label>
        </div>
      )}

      {/* Vector Ink Pen & Cubic Bezier Anchor Editor Inspector */}
      {primary?.type === 'ink' && (() => {
        const inkEl = primary as IBoardInkElement;
        const isAnchorEditing = inkAnchorEditId === inkEl.id;
        const penModel = inkEl.penModel;
        const anchorCount = penModel?.anchors.length ?? 0;
        const safeAnchorIdx =
          anchorCount > 0
            ? Math.max(0, Math.min(anchorCount - 1, inkActiveAnchorIndex ?? 0))
            : 0;
        const activeAnchor = penModel?.anchors[safeAnchorIdx] ?? null;

        const buildPatchFromPen = (nextPen: IInkPenModel): Partial<IBoardInkElement> => {
          const bounds = getInkModelBounds(nextPen);
          const pathData = buildPenSvgPath(nextPen, { x: 0, y: 0 });
          const nextW = Math.max(4, Math.round(bounds.width));
          const nextH = Math.max(4, Math.round(bounds.height));
          return {
            penModel: nextPen,
            pathData,
            closed: nextPen.closed,
            points: nextPen.anchors.map((a) => ({
              x: Number(a.x.toFixed(2)),
              y: Number(a.y.toFixed(2)),
            })),
            x: Math.round(bounds.left),
            y: Math.round(bounds.top),
            width: nextW,
            height: nextH,
            transform: {
              left: bounds.left,
              top: bounds.top,
              width: nextW,
              height: nextH,
              rotation: 0,
            },
          };
        };

        const convertCurrentInkToPen = (): IInkPenModel => {
          const brush: IInkBrushModel = {
            kind: inkEl.tool === 'highlighter' ? 'highlighter' : 'brush',
            points: inkEl.points.map((pt, idx) => ({
              x: pt.x,
              y: pt.y,
              pressure: pt.pressure,
              t: idx,
            })),
            color: inkEl.stroke,
            width: inkEl.strokeWidth,
            opacity: inkEl.opacity,
            closed: inkEl.closed,
          };
          const converted = convertBrushModelToPenModel(brush);
          patchElement(inkEl.id, {
            brushModel: inkEl.brushModel ?? brush,
            ...buildPatchFromPen(converted),
          });
          return converted;
        };

        return (
          <div className="yudao-boards-inspector-group" data-testid="boards-ink-inspector">
            <div className="yudao-boards-inspector-heading">矢量画笔与贝塞尔路径编辑</div>

            <label className="yudao-boards-field-row">
              <span>笔触颜色</span>
              <input
                type="color"
                data-testid="board-ink-stroke-color"
                value={inkEl.stroke.startsWith('#') ? inkEl.stroke : '#2563EB'}
                onChange={(e) => patchElement(inkEl.id, { stroke: e.target.value })}
              />
            </label>

            <label className="yudao-boards-field-row">
              <span>笔触线宽</span>
              <input
                type="number"
                data-testid="board-ink-stroke-width"
                min={1}
                max={48}
                value={inkEl.strokeWidth}
                onChange={(e) =>
                  patchElement(inkEl.id, {
                    strokeWidth: Math.max(1, Math.min(48, Number(e.target.value) || 2)),
                  })
                }
              />
            </label>

            <label className="yudao-boards-checkbox-label">
              <input
                type="checkbox"
                data-testid="board-ink-closed-toggle"
                checked={Boolean(penModel ? penModel.closed : inkEl.closed)}
                onChange={(e) => {
                  const nextClosed = e.target.checked;
                  if (penModel) {
                    patchElement(
                      inkEl.id,
                      buildPatchFromPen({ ...penModel, closed: nextClosed })
                    );
                  } else {
                    patchElement(inkEl.id, { closed: nextClosed });
                  }
                }}
              />
              <span>闭合路径 (Closed Path)</span>
            </label>

            <div className="yudao-boards-inline-actions" style={{ flexWrap: 'wrap' }}>
              <button
                type="button"
                className="yudao-boards-mini-btn"
                data-testid="board-ink-convert-to-pen"
                title="Convert to Pen Path"
                onClick={() => {
                  convertCurrentInkToPen();
                  selectionService.setInkAnchorEditElementId(inkEl.id);
                  selectionService.setInkActiveAnchorIndex(0);
                }}
              >
                转为贝塞尔钢笔路径 (Convert to Pen Path)
              </button>

              <button
                type="button"
                className={`yudao-boards-mini-btn ${isAnchorEditing ? 'is-primary' : ''}`}
                data-testid="board-ink-toggle-anchor-edit"
                aria-pressed={isAnchorEditing}
                title="Edit Anchors"
                onClick={() => {
                  if (isAnchorEditing) {
                    selectionService.setInkAnchorEditElementId(null);
                  } else {
                    if (!penModel || penModel.anchors.length === 0) {
                      convertCurrentInkToPen();
                    }
                    selectionService.setInkAnchorEditElementId(inkEl.id);
                    selectionService.setInkActiveAnchorIndex(0);
                  }
                }}
              >
                {isAnchorEditing ? '退出编辑锚点 (Exit Edit Anchors)' : '编辑锚点 (Edit Anchors)'}
              </button>
            </div>

            {penModel && anchorCount > 0 && (
              <div data-testid="board-ink-anchor-controls">
                <label className="yudao-boards-field-row" style={{ marginTop: 8 }}>
                  <span>当前锚点 ({anchorCount})</span>
                  <select
                    data-testid="board-ink-active-anchor-select"
                    value={safeAnchorIdx}
                    onChange={(e) =>
                      selectionService.setInkActiveAnchorIndex(Number(e.target.value) || 0)
                    }
                  >
                    {penModel.anchors.map((a, idx) => (
                      <option key={a.id} value={idx}>
                        #{idx + 1} ({a.pointType})
                      </option>
                    ))}
                  </select>
                </label>

                {activeAnchor && (
                  <div className="yudao-boards-hint-box" data-testid="board-ink-active-anchor-info">
                    锚点 #{safeAnchorIdx + 1} 类型：{activeAnchor.pointType}（双击画布路径线段可精确插入新锚点）
                  </div>
                )}

                <div className="yudao-boards-inline-actions" style={{ marginTop: 6 }}>
                  <button
                    type="button"
                    className="yudao-boards-mini-btn"
                    data-testid="board-ink-cycle-anchor-type"
                    title="Cycle Anchor Point Type"
                    onClick={() => {
                      const cycled = cycleInkPenAnchorPointType(penModel, safeAnchorIdx);
                      patchElement(inkEl.id, buildPatchFromPen(cycled));
                    }}
                  >
                    切换锚点类型 ({activeAnchor?.pointType ?? 'corner'})
                  </button>

                  <button
                    type="button"
                    className="yudao-boards-mini-btn is-danger"
                    data-testid="board-ink-delete-anchor"
                    title="Delete Active Anchor"
                    disabled={anchorCount <= 2}
                    onClick={() => {
                      if (anchorCount <= 2) return;
                      const deleted = deleteInkPenAnchor(penModel, safeAnchorIdx);
                      patchElement(inkEl.id, buildPatchFromPen(deleted));
                      selectionService.setInkActiveAnchorIndex(
                        Math.max(0, Math.min(deleted.anchors.length - 1, safeAnchorIdx))
                      );
                    }}
                  >
                    <BoardTrashIcon /> 删除锚点
                  </button>
                </div>
              </div>
            )}
          </div>
        );
      })()}

      {/* Extended 16 Chart Types Inspector */}
      {primary?.type === 'chart' && (
        <div className="yudao-boards-inspector-group" data-testid="boards-chart-inspector">
          <div className="yudao-boards-inspector-heading">矢量数据图表类型与配置</div>
          <label className="yudao-boards-field-row">
            <span>图表类型</span>
            <select
              value={primary.chartType}
              onChange={(e) =>
                patchElement(primary.id, { chartType: e.target.value as BoardChartType })
              }
            >
              {CHART_TYPE_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </label>
          <label className="yudao-boards-field-row">
            <span>图表标题</span>
            <input
              type="text"
              value={primary.title}
              onChange={(e) => patchElement(primary.id, { title: e.target.value })}
            />
          </label>
        </div>
      )}
    </div>
  );
};
