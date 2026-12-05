import { ICommandService } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import { ISlideSelectionService } from '@yudaocode/univer-slides';
import React from 'react';
import {
  StartSlideShowOperation,
  ToggleSlidesGridOperation,
  ToggleSlidesSnapOperation,
  ToggleSlidesSpeakerNotesOperation,
} from '../../operations/slides-ui.operation';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

export const SlidesStatusBar: React.FC = () => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const { snapshot, selection, activeSlideIndex } = useActiveSlideUnit();

  if (!snapshot) return null;

  const totalSlides = snapshot.slideOrder.length;
  const zoomPct = Math.round(selection.zoom * 100);

  return (
    <div className="univer-slides-status-bar">
      <div className="univer-slides-status-left">
        <span className="univer-slides-status-item is-strong">
          幻灯片 {activeSlideIndex + 1} / {totalSlides}
        </span>
        <span className="univer-slides-status-divider" />
        <span className="univer-slides-status-item">
          {snapshot.slideSize.preset} ({Math.round(snapshot.slideSize.widthPt)} × {Math.round(snapshot.slideSize.heightPt)} pt)
        </span>
        <span className="univer-slides-status-divider" />
        <span className="univer-slides-status-item">{snapshot.theme.name}</span>
      </div>

      <div className="univer-slides-status-right">
        <button
          type="button"
          className={`univer-slides-status-toggle${selection.showSpeakerNotes ? ' is-active' : ''}`}
          onClick={() => commandService.executeCommand(ToggleSlidesSpeakerNotesOperation.id)}
        >
          演讲者备注
        </button>

        <button
          type="button"
          className={`univer-slides-status-toggle${selection.showGrid ? ' is-active' : ''}`}
          onClick={() => commandService.executeCommand(ToggleSlidesGridOperation.id)}
        >
          参考网格
        </button>

        <button
          type="button"
          className={`univer-slides-status-toggle${selection.snapEnabled ? ' is-active' : ''}`}
          onClick={() => commandService.executeCommand(ToggleSlidesSnapOperation.id)}
        >
          对齐辅助线
        </button>

        <button
          type="button"
          className="univer-slides-status-toggle is-highlight"
          onClick={() =>
            commandService.executeCommand(StartSlideShowOperation.id, {
              mode: 'presenter',
              fromStart: false,
            })
          }
        >
          演讲者视图
        </button>

        <div className="univer-slides-zoom-controls">
          <button
            type="button"
            className="univer-slides-zoom-btn"
            title="缩小"
            onClick={() => selectionService.setZoom(selection.zoom - 0.1)}
          >
            -
          </button>
          <input
            type="range"
            min={30}
            max={200}
            step={5}
            value={zoomPct}
            onChange={(e) => selectionService.setZoom(Number(e.target.value) / 100)}
          />
          <button
            type="button"
            className="univer-slides-zoom-btn"
            title="放大"
            onClick={() => selectionService.setZoom(selection.zoom + 0.1)}
          >
            +
          </button>
          <button
            type="button"
            className="univer-slides-zoom-pct"
            title="点击重置缩放至 85%"
            onClick={() => selectionService.setZoom(0.85)}
          >
            {zoomPct}%
          </button>
        </div>
      </div>
    </div>
  );
};
