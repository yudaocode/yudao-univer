import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BoardPrintBackgroundMode,
  type BoardPrintDpiScale,
  type BoardPrintExportFormat,
  type BoardPrintOrientation,
  type BoardPrintScope,
  type BoardUnitModel,
  exportBoardToSvg,
  IBoardSelectionService,
} from '@yudaocode/univer-boards';
import React, { useMemo, useState } from 'react';
import { of } from 'rxjs';
import { BoardDownloadIcon, BoardPrintIcon } from '../../icons/board-icons';
import { ExportBoardFileOperation } from '../../operations/board-ui.operation';

export interface IBoardsPrintExportModalProps {
  forceOpen?: boolean;
}

const SCOPE_OPTIONS: Array<{ value: BoardPrintScope; label: string }> = [
  { value: 'board', label: '整张画布' },
  { value: 'selection', label: '仅选中元素' },
  { value: 'frames', label: '按画框分页导出每页一框' },
];

const ORIENTATION_OPTIONS: Array<{ value: BoardPrintOrientation; label: string }> = [
  { value: 'landscape', label: '横向' },
  { value: 'portrait', label: '纵向' },
];

const DPI_OPTIONS: BoardPrintDpiScale[] = [1, 2, 3, 4];

const BG_OPTIONS: Array<{ value: BoardPrintBackgroundMode; label: string }> = [
  { value: 'grid', label: '包含网格背景' },
  { value: 'white', label: '纯白底' },
  { value: 'transparent', label: '透明底' },
];

const FORMAT_OPTIONS: Array<{ value: BoardPrintExportFormat; label: string }> = [
  { value: 'png', label: 'PNG' },
  { value: 'jpeg', label: 'JPEG' },
  { value: 'svg', label: 'SVG' },
  { value: 'pdf', label: '多页矢量 PDF' },
  { value: 'print', label: '打印预览' },
];

export const BoardsPrintExportModal: React.FC<IBoardsPrintExportModalProps> = ({ forceOpen }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const isOpen = useObservable(
    selectionService.printModalOpen$,
    selectionService.isPrintModalOpen()
  );
  const selectedIds = useObservable(
    selectionService.selectedIds$,
    selectionService.getSelectedIds()
  );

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

  const [scope, setScope] = useState<BoardPrintScope>('board');
  const [orientation, setOrientation] = useState<BoardPrintOrientation>('landscape');
  const [dpiScale, setDpiScale] = useState<BoardPrintDpiScale>(2);
  const [background, setBackground] = useState<BoardPrintBackgroundMode>('white');
  const [format, setFormat] = useState<BoardPrintExportFormat>('pdf');

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;

  const previewSvg = useMemo(() => {
    if (!currentSnap) return '';
    const bgOpts =
      background === 'transparent'
        ? { includeBackground: false, includeGrid: false }
        : background === 'white'
          ? { includeBackground: true, includeGrid: false, backgroundColorOverride: '#FFFFFF' }
          : { includeBackground: true, includeGrid: true };

    if (scope === 'frames' && currentSnap.frameOrder.length > 0) {
      return exportBoardToSvg(currentSnap, {
        frameId: currentSnap.frameOrder[0],
        ...bgOpts,
      });
    }
    if (scope === 'selection' && selectedIds.length > 0) {
      return exportBoardToSvg(currentSnap, {
        elementIds: selectedIds,
        ...bgOpts,
      });
    }
    return exportBoardToSvg(currentSnap, bgOpts);
  }, [currentSnap, scope, background, selectedIds]);

  if ((!isOpen && !forceOpen) || !currentSnap || !unit) {
    return null;
  }

  const frames = unit.getFramesOrdered();
  const pageCount = scope === 'frames' ? Math.max(1, frames.length) : 1;

  const handleClose = () => {
    selectionService.setPrintModalOpen(false);
  };

  const handleExecuteExport = async () => {
    await commandService.executeCommand(ExportBoardFileOperation.id, {
      format,
      scope,
      orientation,
      dpiScale,
      background,
      selectedElementIds: selectedIds,
      pdfMode: scope === 'frames' ? 'frames' : 'full',
    });
    selectionService.setPrintModalOpen(false);
  };

  return (
    <div
      className="yudao-boards-modal-backdrop"
      data-testid="boards-print-export-modal"
      onClick={handleClose}
    >
      <div
        className="yudao-boards-print-dialog"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="yudao-boards-mermaid-header">
          <div className="yudao-boards-mermaid-title">
            <BoardPrintIcon />
            <span>白板打印与超高清多格式矢量导出工作台</span>
          </div>
          <button type="button" className="yudao-boards-btn-ghost" onClick={handleClose}>
            关闭
          </button>
        </header>

        <div className="yudao-boards-print-body">
          <div className="yudao-boards-print-controls">
            <div className="yudao-boards-voting-field">
              <span>导出范围</span>
              <div className="yudao-boards-print-pill-col" data-testid="print-scope-group">
                {SCOPE_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    data-testid={`print-scope-${opt.value}`}
                    className={`yudao-boards-preset-pill ${scope === opt.value ? 'is-selected' : ''}`}
                    onClick={() => setScope(opt.value)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="yudao-boards-voting-field">
              <span>纸张方向</span>
              <div className="yudao-boards-quota-pills" data-testid="print-orientation-group">
                {ORIENTATION_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    data-testid={`print-orientation-${opt.value}`}
                    className={`yudao-boards-preset-pill ${orientation === opt.value ? 'is-selected' : ''}`}
                    onClick={() => setOrientation(opt.value)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="yudao-boards-voting-field">
              <span>高清采样倍率 (DPI)</span>
              <div className="yudao-boards-quota-pills" data-testid="print-dpi-group">
                {DPI_OPTIONS.map((scaleVal) => (
                  <button
                    key={scaleVal}
                    type="button"
                    data-testid={`print-dpi-${scaleVal}x`}
                    className={`yudao-boards-preset-pill ${dpiScale === scaleVal ? 'is-selected' : ''}`}
                    onClick={() => setDpiScale(scaleVal)}
                  >
                    {scaleVal}x
                  </button>
                ))}
              </div>
            </div>

            <div className="yudao-boards-voting-field">
              <span>背景模式</span>
              <div className="yudao-boards-quota-pills" data-testid="print-background-group">
                {BG_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    data-testid={`print-bg-${opt.value}`}
                    className={`yudao-boards-preset-pill ${background === opt.value ? 'is-selected' : ''}`}
                    onClick={() => setBackground(opt.value)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="yudao-boards-voting-field">
              <span>导出与打印格式</span>
              <div className="yudao-boards-print-pill-wrap" data-testid="print-format-group">
                {FORMAT_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    data-testid={`print-format-${opt.value}`}
                    className={`yudao-boards-preset-pill ${format === opt.value ? 'is-selected' : ''}`}
                    onClick={() => setFormat(opt.value)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            <button
              type="button"
              className="yudao-boards-btn-primary"
              data-testid="print-confirm-export-btn"
              onClick={() => void handleExecuteExport()}
            >
              <BoardDownloadIcon /> 立即执行导出 / 打印 ({pageCount} 页 · {dpiScale * 96} DPI)
            </button>
          </div>

          <div className="yudao-boards-print-preview-pane" data-testid="boards-print-preview-pane">
            <div className="yudao-boards-pane-toolbar">
              <span>实时矢量排版预览 ({orientation === 'landscape' ? '横向' : '纵向'})</span>
              <span>预计输出：{pageCount} 页</span>
            </div>
            <div
              className={`yudao-boards-print-sheet is-${orientation} is-bg-${background}`}
              dangerouslySetInnerHTML={{ __html: previewSvg }}
            />
          </div>
        </div>
      </div>
    </div>
  );
};
