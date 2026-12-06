import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddBoardElementsCommand,
  type BoardUnitModel,
  createSampleArchitectureBoardData,
  DeleteBoardElementsCommand,
  IBoardSelectionService,
  importCsvToBoardStickies,
  ImportDocumentPagesToBoardCommand,
  ImportMermaidToBoardCommand,
  MERMAID_PRESET_TEMPLATES,
  ReplaceBoardSnapshotCommand,
  SetBoardViewportCommand,
} from '@yudaocode/univer-boards';
import React, { useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  BoardDocUploadIcon,
  BoardEntityCardIcon,
  BoardFrameIcon,
  BoardMermaidIcon,
  BoardMindmapIcon,
  BoardPlusIcon,
  BoardShapeIcon,
  BoardStickyIcon,
  BoardSwimlaneIcon,
  BoardTrashIcon,
} from '../../icons/board-icons';
import {
  FitBoardToScreenOperation,
  OpenBoardDocImportModalOperation,
  OpenBoardMermaidModalOperation,
} from '../../operations/board-ui.operation';

export type BoardsLeftTab = 'frames' | 'elements' | 'templates';

export const BoardsLeftSidebar: React.FC = () => {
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

  const [activeTab, setActiveTab] = useState<BoardsLeftTab>('frames');
  const [csvInput, setCsvInput] = useState('text,color,author,votes\n灰度网关无损切换,green,林工,3\n补充慢查询索引巡检,yellow,陈工,2');
  const quickDocInputRef = useRef<HTMLInputElement | null>(null);

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnap || !unit) {
    return <div className="yudao-boards-left-sidebar yudao-boards-empty">未挂载白板实例</div>;
  }

  const frames = unit.getFramesOrdered();
  const orderedElements = unit.getElementsOrdered();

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
    <aside className="yudao-boards-left-sidebar" data-testid="boards-left-sidebar">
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
          <div className="yudao-boards-element-list">
            {orderedElements.map((el) => {
              const selected = selectedIds.includes(el.id);
              const label =
                el.type === 'frame' || el.type === 'swimlane' || el.type === 'entityCard' || el.type === 'chart'
                  ? el.title
                  : el.type === 'sticky' || el.type === 'shape' || el.type === 'text' || el.type === 'mindmap'
                    ? el.text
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
                    ) : el.type === 'swimlane' ? (
                      <BoardSwimlaneIcon />
                    ) : el.type === 'sticky' ? (
                      <BoardStickyIcon />
                    ) : el.type === 'mindmap' ? (
                      <BoardMindmapIcon />
                    ) : el.type === 'entityCard' ? (
                      <BoardEntityCardIcon />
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

      {activeTab === 'templates' && (
        <div className="yudao-boards-sidebar-section">
          <button
            type="button"
            className="yudao-boards-primary-block-btn"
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
