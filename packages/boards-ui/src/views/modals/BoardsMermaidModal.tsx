import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BoardUnitModel,
  createDefaultBoardUnitData,
  detectMermaidDiagramType,
  exportBoardToMermaid,
  exportBoardToSvg,
  IBoardSelectionService,
  ImportMermaidToBoardCommand,
  MERMAID_PRESET_TEMPLATES,
  type MermaidDiagramKind,
  parseMermaidToBoardElements,
} from '@yudaocode/univer-boards';
import React, { useMemo, useState } from 'react';
import { BoardMermaidIcon } from '../../icons/board-icons';

export interface IBoardsMermaidModalProps {
  forceOpen?: boolean;
}

export const BoardsMermaidModal: React.FC<IBoardsMermaidModalProps> = ({ forceOpen }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const isOpen = useObservable(
    selectionService.mermaidModalOpen$,
    selectionService.isMermaidModalOpen()
  );

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const [code, setCode] = useState<string>(MERMAID_PRESET_TEMPLATES[0].code);
  const [replaceExisting, setReplaceExisting] = useState<boolean>(false);
  const [reverseKind, setReverseKind] = useState<'auto' | MermaidDiagramKind>('auto');

  const previewInfo = useMemo(() => {
    try {
      const elements = parseMermaidToBoardElements(code, { originX: 40, originY: 40 });
      const detectedType = detectMermaidDiagramType(code);
      const tempSnap = createDefaultBoardUnitData({
        id: 'mermaid-preview',
        name: 'Preview',
        gridStyle: 'dots',
        backgroundColor: '#F8FAFC',
        elements: Object.fromEntries(elements.map((el) => [el.id, el])),
        elementOrder: elements.map((el) => el.id),
        frameOrder: elements.filter((el) => el.type === 'frame').map((el) => el.id),
      });
      const svg = exportBoardToSvg(tempSnap, { padding: 28 });
      const framesCount = elements.filter((e) => e.type === 'frame').length;
      const connectorsCount = elements.filter((e) => e.type === 'connector').length;
      const nodesCount = elements.length - framesCount - connectorsCount;
      return {
        elements,
        detectedType,
        svg,
        framesCount,
        nodesCount,
        connectorsCount,
        error: null as string | null,
      };
    } catch (err) {
      return {
        elements: [],
        detectedType: 'flowchart' as MermaidDiagramKind,
        svg: '',
        framesCount: 0,
        nodesCount: 0,
        connectorsCount: 0,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }, [code]);

  if (!isOpen && !forceOpen) return null;

  const handleClose = () => {
    selectionService.setMermaidModalOpen(false);
  };

  const handleParseAndInsert = () => {
    if (!unit || !code.trim()) return;
    const ok = commandService.syncExecuteCommand(ImportMermaidToBoardCommand.id, {
      unitId: unit.getUnitId(),
      mermaidCode: code,
      originX: 120,
      originY: 120,
      replaceExisting,
    });
    if (ok) {
      selectionService.setMermaidModalOpen(false);
    }
  };

  const handleReverseFromCanvas = () => {
    if (!unit) return;
    const generated = exportBoardToMermaid(unit.save(), {
      diagramType: reverseKind,
    });
    setCode(generated);
  };

  return (
    <div
      className="yudao-boards-modal-backdrop"
      data-testid="boards-mermaid-modal"
      onClick={handleClose}
    >
      <div
        className="yudao-boards-mermaid-dialog"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="yudao-boards-mermaid-header">
          <div className="yudao-boards-mermaid-title">
            <BoardMermaidIcon />
            <span>Mermaid 流程图与架构代码双向互转工作台</span>
          </div>
          <button
            type="button"
            className="yudao-boards-modal-close"
            onClick={handleClose}
          >
            关闭
          </button>
        </header>

        <div className="yudao-boards-mermaid-presets">
          <span className="yudao-boards-presets-label">场景模板：</span>
          {MERMAID_PRESET_TEMPLATES.map((tpl) => (
            <button
              key={tpl.key}
              type="button"
              className="yudao-boards-preset-pill"
              data-testid={`mermaid-preset-${tpl.key}`}
              onClick={() => setCode(tpl.code)}
            >
              {tpl.title}
            </button>
          ))}
        </div>

        <div className="yudao-boards-mermaid-split">
          <div className="yudao-boards-mermaid-editor-pane">
            <div className="yudao-boards-pane-toolbar">
              <span>Mermaid DSL 源码 ({previewInfo.detectedType})</span>
              <div className="yudao-boards-reverse-bar">
                <select
                  value={reverseKind}
                  onChange={(e) => setReverseKind(e.target.value as 'auto' | MermaidDiagramKind)}
                  className="yudao-boards-select-sm"
                >
                  <option value="auto">自动识别图类型</option>
                  <option value="flowchart">flowchart TD</option>
                  <option value="erDiagram">erDiagram</option>
                  <option value="classDiagram">classDiagram</option>
                  <option value="mindmap">mindmap</option>
                  <option value="sequenceDiagram">sequenceDiagram</option>
                </select>
                <button
                  type="button"
                  className="yudao-boards-reverse-btn"
                  data-testid="mermaid-reverse-generate"
                  onClick={handleReverseFromCanvas}
                >
                  从当前画布反向生成代码
                </button>
              </div>
            </div>
            <textarea
              className="yudao-boards-mermaid-textarea"
              data-testid="mermaid-code-input"
              value={code}
              onChange={(e) => setCode(e.target.value)}
              spellCheck={false}
            />
          </div>

          <div className="yudao-boards-mermaid-preview-pane">
            <div className="yudao-boards-pane-toolbar">
              <span>实时原生节点布局预览</span>
              <span className="yudao-boards-preview-stats" data-testid="mermaid-node-stats">
                共 {previewInfo.elements.length} 个原生元素（节点 {previewInfo.nodesCount} · 连线{' '}
                {previewInfo.connectorsCount} · 画框 {previewInfo.framesCount}）
              </span>
            </div>
            <div className="yudao-boards-mermaid-svg-stage">
              {previewInfo.error ? (
                <div className="yudao-boards-error-text">{previewInfo.error}</div>
              ) : (
                <div
                  className="yudao-boards-svg-preview-inner"
                  dangerouslySetInnerHTML={{ __html: previewInfo.svg }}
                />
              )}
            </div>
          </div>
        </div>

        <footer className="yudao-boards-mermaid-footer">
          <label className="yudao-boards-checkbox-label">
            <input
              type="checkbox"
              checked={replaceExisting}
              onChange={(e) => setReplaceExisting(e.target.checked)}
            />
            <span>插入前清空当前画布原有元素</span>
          </label>
          <div className="yudao-boards-footer-actions">
            <button type="button" className="yudao-boards-btn-ghost" onClick={handleClose}>
              取消
            </button>
            <button
              type="button"
              className="yudao-boards-btn-primary"
              data-testid="mermaid-parse-insert"
              disabled={previewInfo.elements.length === 0}
              onClick={handleParseAndInsert}
            >
              解析并插入画布 ({previewInfo.elements.length})
            </button>
          </div>
        </footer>
      </div>
    </div>
  );
};
