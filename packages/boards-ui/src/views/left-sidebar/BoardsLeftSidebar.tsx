import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddBoardElementsCommand,
  ApplyBoardTemplateCommand,
  BOARD_RESOURCE_STENCIL_PACKS,
  BOARD_SCENE_TEMPLATES,
  type BoardResourcePackId,
  type BoardSceneTemplateId,
  type BoardUnitModel,
  createSampleArchitectureBoardData,
  DeleteBoardElementsCommand,
  IBoardSelectionService,
  importCsvToBoardStickies,
  ImportDocumentPagesToBoardCommand,
  ImportMermaidToBoardCommand,
  InsertBoardResourceCommand,
  MERMAID_PRESET_TEMPLATES,
  ReplaceBoardSnapshotCommand,
  searchBoardResourceStencils,
  SetBoardViewportCommand,
} from '@yudaocode/univer-boards';
import React, { useMemo, useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  BoardContainerIcon,
  BoardDocUploadIcon,
  BoardEntityCardIcon,
  BoardFrameIcon,
  BoardLatexIcon,
  BoardMermaidIcon,
  BoardMindmapIcon,
  BoardPlusIcon,
  BoardResourceStencilIcon,
  BoardShapeIcon,
  BoardStickyIcon,
  BoardSwimlaneIcon,
  BoardTrashIcon,
} from '../../icons/board-icons';
import {
  FitBoardToScreenOperation,
  InsertBoardContainerOperation,
  InsertBoardSwimlaneOperation,
  OpenBoardDocImportModalOperation,
  OpenBoardMermaidModalOperation,
  OpenBoardResourceModalOperation,
} from '../../operations/board-ui.operation';
import {
  findBoardElementsByNormalizedText,
  getOrCreateBoardUIRuntime,
} from '../../services/board-ui-runtime.service';

export type BoardsLeftTab = 'frames' | 'elements' | 'resources' | 'templates';

export interface IBoardsLeftSidebarProps {
  defaultTab?: BoardsLeftTab;
}

export const BoardsLeftSidebar: React.FC<IBoardsLeftSidebarProps> = ({ defaultTab }) => {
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

  const runtimeEntry = useMemo(
    () => (unit ? getOrCreateBoardUIRuntime(unit.getUnitId()) : null),
    [unit]
  );

  const [activeTab, setActiveTab] = useState<BoardsLeftTab>(defaultTab ?? 'frames');
  const [elementSearch, setElementSearch] = useState(() => runtimeEntry?.getSearchQuery() ?? '');
  const [resourceSearch, setResourceSearch] = useState('');
  const [resourcePack, setResourcePack] = useState<BoardResourcePackId | 'all'>('all');
  const [csvInput, setCsvInput] = useState(
    'text,color,author,votes\n灰度网关无损切换,green,林工,3\n补充慢查询索引巡检,yellow,陈工,2'
  );
  const quickDocInputRef = useRef<HTMLInputElement | null>(null);
  const runtimePanelOpen = useObservable(
    () => (runtimeEntry ? runtimeEntry.objectListPanelOpen$ : of(true)),
    runtimeEntry ? runtimeEntry.getObjectListPanelOpen() : true,
    false,
    [runtimeEntry]
  );

  const filteredStencils = useMemo(
    () => searchBoardResourceStencils(resourceSearch, resourcePack),
    [resourceSearch, resourcePack]
  );

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnap || !unit) {
    return <div className="yudao-boards-left-sidebar yudao-boards-empty">未挂载白板实例</div>;
  }

  const isPanelOpen =
    runtimeEntry?.isMounted()
      ? runtimePanelOpen
      : (currentSnap.settings?.objectListPanelOpen ?? runtimePanelOpen);
  if (!isPanelOpen) {
    return (
      <aside
        className="yudao-boards-left-sidebar is-collapsed"
        data-testid="boards-left-sidebar-collapsed"
        data-object-list-open="false"
        style={{ display: 'none' }}
      />
    );
  }

  const frames = unit.getFramesOrdered();
  const orderedElements = unit.getElementsOrdered();
  const visibleSidebarElements = elementSearch.trim()
    ? (() => {
        const matchedIds = new Set(
          findBoardElementsByNormalizedText(currentSnap, elementSearch, {
            includeHidden: true,
          }).map((r) => r.elementId)
        );
        return orderedElements.filter((el) => matchedIds.has(el.id));
      })()
    : orderedElements;

  const focusFrame = (frameId: string) => {
    const frame = currentSnap.elements[frameId];
    if (!frame) return;
    selectionService.selectElements([frameId]);
    const zoom = Math.max(0.35, Math.min(1.2, Math.min(920 / frame.width, 600 / frame.height)));
    const panX = Math.round(64 - frame.x * zoom);
    const panY = Math.round(64 - frame.y * zoom);
    commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId: unit.getUnitId(),
      viewport: { panX, panY, zoom: Number(zoom.toFixed(2)) },
    });
  };

  const handleAddFrame = () => {
    const idx = frames.length + 1;
    commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: unit.getUnitId(),
      element: {
        type: 'frame',
        title: `0${idx} · 新建研讨画框`,
        x: 80 + frames.length * 60,
        y: 80 + frames.length * 40,
        width: 760,
        height: 460,
      },
    });
  };

  const handleInsertStencil = (uri: string) => {
    const vp = unit.getViewport();
    const x = Math.round((380 - vp.panX) / vp.zoom);
    const y = Math.round((240 - vp.panY) / vp.zoom);
    commandService.syncExecuteCommand(InsertBoardResourceCommand.id, {
      unitId: unit.getUnitId(),
      resourceUri: uri,
      x,
      y,
    });
  };

  const handleApplySceneTemplate = (templateId: BoardSceneTemplateId) => {
    const ok = commandService.syncExecuteCommand(ApplyBoardTemplateCommand.id, {
      unitId: unit.getUnitId(),
      templateId,
    });
    if (ok) {
      commandService.syncExecuteCommand(FitBoardToScreenOperation.id);
    }
  };

  const handleImportCsv = () => {
    const elements = importCsvToBoardStickies(csvInput, {
      originX: 120,
      originY: 120,
      frameTitle: 'CSV 批量共创便签',
    });
    if (elements.length > 0) {
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId: unit.getUnitId(),
        elements,
      });
    }
  };

  const handleQuickDocUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const ok = await commandService.executeCommand(ImportDocumentPagesToBoardCommand.id, {
        unitId: unit.getUnitId(),
        fileBytes: bytes,
        fileName: file.name,
      });
      if (ok) {
        commandService.syncExecuteCommand(FitBoardToScreenOperation.id);
      }
    } finally {
      if (e.target) e.target.value = '';
    }
  };

  return (
    <aside
      className="yudao-boards-left-sidebar"
      data-testid="boards-left-sidebar"
      data-object-list-open="true"
    >
      <div className="yudao-boards-sidebar-tabs">
        <button
          type="button"
          className={activeTab === 'frames' ? 'is-active' : ''}
          onClick={() => setActiveTab('frames')}
        >
          画框 ({frames.length})
        </button>
        <button
          type="button"
          className={activeTab === 'elements' ? 'is-active' : ''}
          onClick={() => setActiveTab('elements')}
        >
          大纲 ({orderedElements.length})
        </button>
        <button
          type="button"
          data-testid="boards-sidebar-tab-resources"
          className={activeTab === 'resources' ? 'is-active' : ''}
          onClick={() => setActiveTab('resources')}
        >
          模具库
        </button>
        <button
          type="button"
          className={activeTab === 'templates' ? 'is-active' : ''}
          onClick={() => setActiveTab('templates')}
        >
          模板/导入
        </button>
      </div>

      {activeTab === 'frames' && (
        <div className="yudao-boards-sidebar-section">
          <div className="yudao-boards-sidebar-header-row">
            <span>演示画框序列</span>
            <button
              type="button"
              className="yudao-boards-mini-btn"
              onClick={handleAddFrame}
              title="新建画框"
            >
              <BoardPlusIcon /> 新建
            </button>
          </div>
          {frames.length === 0 ? (
            <div className="yudao-boards-hint-box">
              暂无画框，点击「新建」或框选节点创建演示画框。
            </div>
          ) : (
            <div className="yudao-boards-frame-list">
              {frames.map((frame, idx) => {
                const selected = selectedIds.includes(frame.id);
                const memberCount = unit.getElementsInFrame(frame.id).length;
                return (
                  <div
                    key={frame.id}
                    className={`yudao-boards-frame-card ${selected ? 'is-selected' : ''}`}
                    onClick={() => focusFrame(frame.id)}
                  >
                    <div className="yudao-boards-frame-badge">{idx + 1}</div>
                    <div className="yudao-boards-frame-meta">
                      <div className="yudao-boards-frame-title">{frame.title}</div>
                      <div className="yudao-boards-frame-sub">
                        {Math.round(frame.width)} × {Math.round(frame.height)} · {memberCount} 项
                        {frame.breakoutGroup ? ` · ${frame.breakoutGroup.groupName}` : ''}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {activeTab === 'elements' && (
        <div className="yudao-boards-sidebar-section">
          <div className="yudao-boards-inline-actions" style={{ marginBottom: 8 }}>
            <button
              type="button"
              className="yudao-boards-mini-btn"
              data-testid="boards-sidebar-add-container"
              onClick={() =>
                commandService.syncExecuteCommand(InsertBoardContainerOperation.id)
              }
            >
              <BoardContainerIcon /> 分组容器
            </button>
            <button
              type="button"
              className="yudao-boards-mini-btn"
              data-testid="boards-sidebar-add-swimlane"
              onClick={() =>
                commandService.syncExecuteCommand(InsertBoardSwimlaneOperation.id)
              }
            >
              <BoardSwimlaneIcon /> 流程泳道
            </button>
          </div>
          <input
            type="text"
            className="yudao-boards-sidebar-search"
            data-testid="boards-elements-search-input"
            value={elementSearch}
            onChange={(e) => {
              setElementSearch(e.target.value);
              runtimeEntry?.setSearchQuery(e.target.value);
            }}
            placeholder="按文本搜索画布元素..."
          />
          <div className="yudao-boards-element-list">
            {visibleSidebarElements.map((el) => {
              const selected = selectedIds.includes(el.id);
              const label =
                el.type === 'frame' ||
                el.type === 'swimlane' ||
                el.type === 'entityCard' ||
                el.type === 'chart'
                  ? el.title
                  : el.type === 'container'
                    ? (el.containerData?.title ?? el.title ?? 'Container')
                    : el.type === 'sticky' ||
                        el.type === 'shape' ||
                        el.type === 'text' ||
                        el.type === 'mindmap'
                    ? el.text
                    : el.type === 'latex'
                      ? el.latex
                      : el.type === 'image'
                        ? el.caption || el.resourceUri || '矢量图像'
                        : el.type === 'connector'
                          ? el.label || '智能连线'
                          : el.type;

              return (
                <div
                  key={el.id}
                  className={`yudao-boards-layer-row ${selected ? 'is-selected' : ''}`}
                  onClick={() => selectionService.selectElements([el.id])}
                >
                  <span className="yudao-boards-layer-icon">
                    {el.type === 'frame' ? (
                      <BoardFrameIcon />
                    ) : el.type === 'container' ? (
                      el.containerData?.kind === 'swimlane' ? (
                        <BoardSwimlaneIcon />
                      ) : (
                        <BoardContainerIcon />
                      )
                    ) : el.type === 'swimlane' ? (
                      <BoardSwimlaneIcon />
                    ) : el.type === 'sticky' ? (
                      <BoardStickyIcon />
                    ) : el.type === 'mindmap' ? (
                      <BoardMindmapIcon />
                    ) : el.type === 'entityCard' ? (
                      <BoardEntityCardIcon />
                    ) : el.type === 'latex' ? (
                      <BoardLatexIcon />
                    ) : (
                      <BoardShapeIcon />
                    )}
                  </span>
                  <span className="yudao-boards-layer-name">{label || el.id}</span>
                  <button
                    type="button"
                    className="yudao-boards-icon-ghost"
                    title="删除元素"
                    onClick={(ev) => {
                      ev.stopPropagation();
                      commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
                        unitId: unit.getUnitId(),
                        elementIds: [el.id],
                      });
                    }}
                  >
                    <BoardTrashIcon />
                  </button>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {activeTab === 'resources' && (
        <div className="yudao-boards-sidebar-section" data-testid="boards-sidebar-resources-pane">
          <button
            type="button"
            className="yudao-boards-primary-block-btn"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardResourceModalOperation.id, { open: true })
            }
          >
            <BoardResourceStencilIcon /> 打开全屏架构模具与模板画廊
          </button>

          <input
            type="text"
            className="yudao-boards-sidebar-search"
            value={resourceSearch}
            onChange={(e) => setResourceSearch(e.target.value)}
            placeholder="搜索图标模具 (如 Gateway, BPMN)..."
          />

          <div className="yudao-boards-sidebar-pack-chips">
            <button
              type="button"
              className={resourcePack === 'all' ? 'is-active' : ''}
              onClick={() => setResourcePack('all')}
            >
              全部
            </button>
            {BOARD_RESOURCE_STENCIL_PACKS.map((p) => (
              <button
                key={p.id}
                type="button"
                className={resourcePack === p.id ? 'is-active' : ''}
                onClick={() => setResourcePack(p.id)}
              >
                {p.title}
              </button>
            ))}
          </div>

          <div className="yudao-boards-sidebar-stencil-grid">
            {filteredStencils.map((item) => (
              <button
                key={item.uri}
                type="button"
                className="yudao-boards-sidebar-stencil-btn"
                title={`点击插入 ${item.titleZh} (${item.uri})`}
                onClick={() => handleInsertStencil(item.uri)}
              >
                <span
                  className="yudao-boards-sidebar-stencil-svg"
                  dangerouslySetInnerHTML={{ __html: item.svg }}
                />
                <span className="yudao-boards-sidebar-stencil-name">{item.titleZh}</span>
              </button>
            ))}
          </div>
        </div>
      )}

      {activeTab === 'templates' && (
        <div className="yudao-boards-sidebar-section">
          <button
            type="button"
            className="yudao-boards-primary-block-btn"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardResourceModalOperation.id, { open: true })
            }
          >
            <BoardResourceStencilIcon /> 浏览整板模板与静态资源模具库
          </button>

          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardMermaidModalOperation.id, { open: true })
            }
          >
            <BoardMermaidIcon /> 打开 Mermaid 代码互转工作台
          </button>

          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            data-testid="boards-sidebar-import-doc"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardDocImportModalOperation.id, { open: true })
            }
          >
            <BoardDocUploadIcon /> 导入 PDF / PPTX 拆页上墙
          </button>

          <input
            ref={quickDocInputRef}
            type="file"
            accept=".pdf,.pptx,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation"
            style={{ display: 'none' }}
            onChange={(ev) => void handleQuickDocUpload(ev)}
          />
          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            onClick={() => quickDocInputRef.current?.click()}
          >
            <BoardDocUploadIcon /> 快速选择本地 PDF / PPTX 文件
          </button>

          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            onClick={() =>
              commandService.syncExecuteCommand(ReplaceBoardSnapshotCommand.id, {
                unitId: unit.getUnitId(),
                snapshot: createSampleArchitectureBoardData({ id: unit.getUnitId() }),
              })
            }
          >
            加载全场景架构共创示例白板
          </button>

          <div className="yudao-boards-group-label">整板多画框共创模板画廊</div>
          <div className="yudao-boards-preset-list">
            {BOARD_SCENE_TEMPLATES.map((scene) => (
              <button
                key={scene.id}
                type="button"
                className="yudao-boards-preset-item"
                data-testid={`sidebar-scene-${scene.id}`}
                onClick={() => handleApplySceneTemplate(scene.id)}
              >
                <span>{scene.title}</span>
                <span className="yudao-boards-tag">{scene.frameCount} 画框</span>
              </button>
            ))}
          </div>

          <div className="yudao-boards-group-label">快速插入 Mermaid 架构预设</div>
          <div className="yudao-boards-preset-list">
            {MERMAID_PRESET_TEMPLATES.map((tpl) => (
              <button
                key={tpl.key}
                type="button"
                className="yudao-boards-preset-item"
                onClick={() =>
                  commandService.syncExecuteCommand(ImportMermaidToBoardCommand.id, {
                    unitId: unit.getUnitId(),
                    mermaidCode: tpl.code,
                    originX: 120,
                    originY: 120,
                  })
                }
              >
                <span>{tpl.title}</span>
                <span className="yudao-boards-tag">{tpl.diagramType}</span>
              </button>
            ))}
          </div>

          <div className="yudao-boards-group-label">CSV 批量生成便签画框</div>
          <textarea
            className="yudao-boards-csv-textarea"
            rows={4}
            value={csvInput}
            onChange={(e) => setCsvInput(e.target.value)}
          />
          <button
            type="button"
            className="yudao-boards-secondary-block-btn"
            onClick={handleImportCsv}
          >
            导入 CSV 生成分组便签
          </button>
        </div>
      )}
    </aside>
  );
};
