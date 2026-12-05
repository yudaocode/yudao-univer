import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BoardGridStyle,
  type BoardUnitModel,
  IBoardSelectionService,
  SetBoardViewportCommand,
  UpdateBoardPropsCommand,
} from '@yudaocode/univer-boards';
import React from 'react';
import { of } from 'rxjs';
import { BoardFitScreenIcon, BoardGridIcon } from '../../icons/board-icons';
import { FitBoardToScreenOperation } from '../../operations/board-ui.operation';

const ZOOM_STEPS = [0.1, 0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4];

export const BoardsStatusBar: React.FC = () => {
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

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnap || !unit) return null;

  const zoom = currentSnap.viewport.zoom;
  const totalCount = Object.keys(currentSnap.elements).length;
  const frameCount = currentSnap.frameOrder.length;

  const setZoom = (nextZoom: number) => {
    const clamped = Math.max(0.1, Math.min(4, Number(nextZoom.toFixed(2))));
    commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId: unit.getUnitId(),
      viewport: { zoom: clamped },
    });
  };

  const cycleGrid = () => {
    const order: BoardGridStyle[] = ['dots', 'lines', 'none'];
    const next = order[(order.indexOf(currentSnap.gridStyle) + 1) % order.length];
    commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: unit.getUnitId(),
      patch: { gridStyle: next },
    });
  };

  return (
    <footer className="yudao-boards-status-bar" data-testid="boards-status-bar">
      <div className="yudao-boards-status-left">
        <span>元素总数：{totalCount}</span>
        <span>演示画框：{frameCount}</span>
        {selectedIds.length > 0 && <span>已选中：{selectedIds.length}</span>}
      </div>

      <div className="yudao-boards-status-right">
        <button
          type="button"
          className="yudao-boards-status-btn"
          onClick={cycleGrid}
          title="切换画布网格样式"
        >
          <BoardGridIcon /> 网格: {currentSnap.gridStyle}
        </button>

        <button
          type="button"
          className="yudao-boards-status-btn"
          onClick={() => commandService.syncExecuteCommand(FitBoardToScreenOperation.id)}
          title="适应屏幕"
        >
          <BoardFitScreenIcon /> 适应全屏
        </button>

        <div className="yudao-boards-zoom-controls">
          <button type="button" onClick={() => setZoom(zoom - 0.15)}>
            -
          </button>
          <select
            value={String(Math.round(zoom * 100))}
            onChange={(e) => setZoom(Number(e.target.value) / 100)}
          >
            {!ZOOM_STEPS.some((z) => Math.round(z * 100) === Math.round(zoom * 100)) && (
              <option value={String(Math.round(zoom * 100))}>{Math.round(zoom * 100)}%</option>
            )}
            {ZOOM_STEPS.map((z) => (
              <option key={z} value={String(Math.round(z * 100))}>
                {Math.round(z * 100)}%
              </option>
            ))}
          </select>
          <button type="button" onClick={() => setZoom(zoom + 0.15)}>
            +
          </button>
        </div>
      </div>
    </footer>
  );
};
