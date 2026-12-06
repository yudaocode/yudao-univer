import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BoardUnitModel,
  IBoardSelectionService,
  ImportDocumentPagesToBoardCommand,
} from '@yudaocode/univer-boards';
import React, { useRef, useState } from 'react';
import { BoardDocUploadIcon } from '../../icons/board-icons';
import { FitBoardToScreenOperation } from '../../operations/board-ui.operation';

export interface IBoardsDocImportModalProps {
  forceOpen?: boolean;
}

export const BoardsDocImportModal: React.FC<IBoardsDocImportModalProps> = ({ forceOpen }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const isOpen = useObservable(
    selectionService.docImportModalOpen$,
    selectionService.isDocImportModalOpen()
  );

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [columns, setColumns] = useState<number>(3);
  const [replaceExisting, setReplaceExisting] = useState<boolean>(false);
  const [busy, setBusy] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<string>('');

  if (!isOpen && !forceOpen) return null;

  const handleClose = () => {
    selectionService.setDocImportModalOpen(false);
    setStatusMessage('');
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !unit) return;
    setBusy(true);
    setStatusMessage(`正在解析 ${file.name}...`);
    try {
      const ab = await file.arrayBuffer();
      const bytes = new Uint8Array(ab);
      const ok = await commandService.executeCommand(ImportDocumentPagesToBoardCommand.id, {
        unitId: unit.getUnitId(),
        fileBytes: bytes,
        fileName: file.name,
        columns,
        replaceExisting,
      });
      if (ok) {
        commandService.syncExecuteCommand(FitBoardToScreenOperation.id);
        selectionService.setDocImportModalOpen(false);
        setStatusMessage('');
      } else {
        setStatusMessage('未能识别有效的 PDF 或 PPTX 页面结构，请检查文件格式。');
      }
    } catch (err) {
      setStatusMessage(err instanceof Error ? err.message : '文档解析失败');
    } finally {
      setBusy(false);
      if (e.target) {
        e.target.value = '';
      }
    }
  };

  return (
    <div
      className="yudao-boards-modal-backdrop"
      data-testid="boards-doc-import-modal"
      onClick={handleClose}
    >
      <div
        className="yudao-boards-doc-import-dialog"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="yudao-boards-mermaid-header">
          <div className="yudao-boards-mermaid-title">
            <BoardDocUploadIcon />
            <span>导入 PDF / PPTX 拆页上墙工作台</span>
          </div>
          <button
            type="button"
            className="yudao-boards-btn-ghost"
            onClick={handleClose}
          >
            关闭
          </button>
        </header>

        <div className="yudao-boards-doc-import-body">
          <p className="yudao-boards-doc-desc">
            支持将多页演示文稿（<code>.pptx</code>）或方案评审文档（<code>.pdf</code>
            ）自动按页拆分为有序白板画框（Frame）矩阵平铺到无限画布：PPTX
            幻灯片自动还原为可编辑原生形状、文本、表格与图片，PDF
            页面生成标准评审画框以便直接贴便签、连线和画笔圈阅。
          </p>

          <div className="yudao-boards-doc-options">
            <div className="yudao-boards-voting-field">
              <span>平铺网格列数</span>
              <div className="yudao-boards-quota-pills">
                {([2, 3, 4] as const).map((colCount) => (
                  <button
                    key={colCount}
                    type="button"
                    className={`yudao-boards-preset-pill ${columns === colCount ? 'is-selected' : ''}`}
                    onClick={() => setColumns(colCount)}
                  >
                    每行 {colCount} 页
                  </button>
                ))}
              </div>
            </div>

            <label className="yudao-boards-checkbox-label">
              <input
                type="checkbox"
                checked={replaceExisting}
                onChange={(e) => setReplaceExisting(e.target.checked)}
              />
              <span>拆页上墙前清空当前画布原有元素</span>
            </label>
          </div>

          <input
            ref={fileInputRef}
            type="file"
            accept=".pdf,.pptx,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation"
            data-testid="boards-doc-file-input"
            style={{ display: 'none' }}
            onChange={(ev) => void handleFileChange(ev)}
          />

          <div
            className="yudao-boards-upload-dropzone"
            onClick={() => fileInputRef.current?.click()}
          >
            <BoardDocUploadIcon />
            <strong>{busy ? '正在拆页平铺至无限画布...' : '点击选择本地 .PDF 或 .PPTX 文档拆页上墙'}</strong>
            <span>纯前端流式解析 · 自动生成有序评审画框序列</span>
          </div>

          {statusMessage && <div className="yudao-boards-hint-box">{statusMessage}</div>}
        </div>
      </div>
    </div>
  );
};
