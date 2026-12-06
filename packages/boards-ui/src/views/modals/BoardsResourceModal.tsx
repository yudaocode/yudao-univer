import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  ApplyBoardTemplateCommand,
  BOARD_RESOURCE_STENCIL_PACKS,
  BOARD_SCENE_TEMPLATES,
  type BoardResourcePackId,
  type BoardSceneTemplateId,
  type BoardUnitModel,
  IBoardSelectionService,
  InsertBoardResourceCommand,
  searchBoardResourceStencils,
} from '@yudaocode/univer-boards';
import React, { useMemo, useState } from 'react';
import { BoardPlusIcon, BoardResourceStencilIcon } from '../../icons/board-icons';
import { FitBoardToScreenOperation } from '../../operations/board-ui.operation';

export interface IBoardsResourceModalProps {
  forceOpen?: boolean;
}

export const BoardsResourceModal: React.FC<IBoardsResourceModalProps> = ({ forceOpen }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const isOpen = useObservable(
    selectionService.resourceModalOpen$,
    selectionService.isResourceModalOpen()
  );

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const [searchQuery, setSearchQuery] = useState('');
  const [selectedPack, setSelectedPack] = useState<BoardResourcePackId | 'all'>('all');

  const filteredStencils = useMemo(
    () => searchBoardResourceStencils(searchQuery, selectedPack),
    [searchQuery, selectedPack]
  );

  const filteredTemplates = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return BOARD_SCENE_TEMPLATES;
    return BOARD_SCENE_TEMPLATES.filter(
      (tpl) =>
        tpl.title.toLowerCase().includes(q) ||
        tpl.description.toLowerCase().includes(q) ||
        tpl.category.toLowerCase().includes(q) ||
        tpl.id.toLowerCase().includes(q)
    );
  }, [searchQuery]);

  if ((!isOpen && !forceOpen) || !unit) {
    return null;
  }

  const unitId = unit.getUnitId();

  const handleClose = () => {
    selectionService.setResourceModalOpen(false);
  };

  const handleInsertStencil = (uri: string) => {
    const vp = unit.getViewport();
    const centerX = Math.round((480 - vp.panX) / vp.zoom);
    const centerY = Math.round((300 - vp.panY) / vp.zoom);
    commandService.syncExecuteCommand(InsertBoardResourceCommand.id, {
      unitId,
      resourceUri: uri,
      x: centerX,
      y: centerY,
    });
    selectionService.setResourceModalOpen(false);
  };

  const handleApplyTemplate = (templateId: BoardSceneTemplateId) => {
    const ok = commandService.syncExecuteCommand(ApplyBoardTemplateCommand.id, {
      unitId,
      templateId,
    });
    if (ok) {
      commandService.syncExecuteCommand(FitBoardToScreenOperation.id);
    }
    selectionService.setResourceModalOpen(false);
  };

  return (
    <div
      className="yudao-boards-modal-backdrop"
      data-testid="boards-resource-modal"
      onClick={handleClose}
    >
      <div
        className="yudao-boards-resource-dialog"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="yudao-boards-mermaid-header">
          <div className="yudao-boards-mermaid-title">
            <BoardResourceStencilIcon />
            <span>静态架构模具资源库与整板场景模板画廊</span>
          </div>
          <button type="button" className="yudao-boards-btn-ghost" onClick={handleClose}>
            关闭
          </button>
        </header>

        <div className="yudao-boards-resource-toolbar">
          <input
            type="text"
            className="yudao-boards-resource-search"
            data-testid="boards-resource-search"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="搜索云架构图标、BPMN 模具、界面线框、状态徽章或整板模板..."
          />
          <div className="yudao-boards-resource-pack-pills" data-testid="boards-resource-pack-pills">
            <button
              type="button"
              className={`yudao-boards-preset-pill ${selectedPack === 'all' ? 'is-selected' : ''}`}
              onClick={() => setSelectedPack('all')}
            >
              全部模具 ({BOARD_RESOURCE_STENCIL_PACKS.reduce((acc, p) => acc + p.items.length, 0)})
            </button>
            {BOARD_RESOURCE_STENCIL_PACKS.map((pack) => (
              <button
                key={pack.id}
                type="button"
                data-testid={`resource-pack-filter-${pack.id}`}
                className={`yudao-boards-preset-pill ${selectedPack === pack.id ? 'is-selected' : ''}`}
                onClick={() => setSelectedPack(pack.id)}
              >
                {pack.title} ({pack.items.length})
              </button>
            ))}
          </div>
        </div>

        <div className="yudao-boards-resource-scroll">
          <section className="yudao-boards-resource-section">
            <div className="yudao-boards-pane-toolbar">
              <span>矢量模具组件库 ({filteredStencils.length} 项)</span>
              <span>点击卡片一键插入画布中心</span>
            </div>
            <div className="yudao-boards-stencil-grid" data-testid="boards-stencil-grid">
              {filteredStencils.map((item) => (
                <button
                  key={item.uri}
                  type="button"
                  className="yudao-boards-stencil-card"
                  data-testid={`stencil-item-${item.packId}-${item.id}`}
                  title={`${item.titleZh} (${item.uri})`}
                  onClick={() => handleInsertStencil(item.uri)}
                >
                  <div
                    className="yudao-boards-stencil-preview"
                    dangerouslySetInnerHTML={{ __html: item.svg }}
                  />
                  <div className="yudao-boards-stencil-meta">
                    <strong>{item.titleZh}</strong>
                    <span>{item.name}</span>
                  </div>
                </button>
              ))}
            </div>
          </section>

          <section className="yudao-boards-resource-section">
            <div className="yudao-boards-pane-toolbar">
              <span>整板多画框场景模板画廊 ({filteredTemplates.length} 套)</span>
              <span>一键生成完整多画框产研看板</span>
            </div>
            <div className="yudao-boards-scene-template-grid" data-testid="boards-template-gallery">
              {filteredTemplates.map((tpl) => (
                <div
                  key={tpl.id}
                  className="yudao-boards-scene-card"
                  data-testid={`scene-template-${tpl.id}`}
                >
                  <div className="yudao-boards-scene-card-top">
                    <span className="yudao-boards-tag">{tpl.category}</span>
                    <span className="yudao-boards-scene-frames">{tpl.frameCount} 个画框</span>
                  </div>
                  <div className="yudao-boards-scene-title">{tpl.title}</div>
                  <p className="yudao-boards-scene-desc">{tpl.description}</p>
                  <button
                    type="button"
                    className="yudao-boards-mini-btn is-primary"
                    data-testid={`apply-template-${tpl.id}`}
                    onClick={() => handleApplyTemplate(tpl.id)}
                  >
                    <BoardPlusIcon /> 加载此场景模板
                  </button>
                </div>
              ))}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
};
