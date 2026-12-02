import { ICommandService, IUniverInstanceService, LocaleService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import { IPdfSelectionService, type PdfUnitModel } from '@yudaocode/univer-pdfs';
import React, { useEffect, useState } from 'react';
import { of } from 'rxjs';
import { UiFormIcon, UiPenIcon } from '../../icons/pdf-icons';
import {
  AdjustPdfZoomOperation,
  SelectActivePdfPageOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfGridOperation,
  TogglePdfMarginsOperation,
  TogglePdfRulerOperation,
  TogglePdfSnapOperation,
} from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';

const ZOOM_PRESETS: Array<{ label: string; zoom: number }> = [
  { label: '50%', zoom: 0.5 },
  { label: '80%', zoom: 0.8 },
  { label: '100%', zoom: 1 },
  { label: '130%', zoom: 1.3 },
  { label: '150%', zoom: 1.5 },
  { label: '200%', zoom: 2 },
  { label: '250%', zoom: 2.5 },
  { label: '适应页宽 (95%)', zoom: 0.95 },
  { label: '适应整页 (75%)', zoom: 0.75 },
];

export const PdfStatusBar: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const localeService = useDependency(LocaleService);
  const featureService = useDependency(IPdfsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    false,
    [instanceService]
  );
  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const selState = useObservable(selectionService.state$, selectionService.getState());
  const zoom = useObservable(selectionService.zoom$, selectionService.getZoom());
  const displayUnit = useObservable(selectionService.displayUnit$, selectionService.getDisplayUnit());
  const showRuler = useObservable(selectionService.showRuler$, selectionService.getShowRuler());
  const showGrid = useObservable(selectionService.showGrid$, selectionService.getShowGrid());
  const showMargins = useObservable(selectionService.showMargins$, selectionService.getShowMargins());
  const snapEnabled = useObservable(selectionService.snapEnabled$, selectionService.getSnapEnabled());
  const interactionMode = useObservable(selectionService.interactionMode$, selectionService.getInteractionMode());

  const [zoomMenuOpen, setZoomMenuOpen] = useState(false);
  const [pageInput, setPageInput] = useState('1');

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  const pageOrder = currentSnapshot?.document.pageOrder ?? [];
  const activePageId = selState.activePageId ?? pageOrder[0];
  const pageIdx = Math.max(0, pageOrder.indexOf(activePageId));

  useEffect(() => {
    setPageInput(String(pageIdx + 1));
  }, [pageIdx]);

  if (!currentSnapshot || !unit) return null;

  const elementCount = activePageId ? unit.getPageElementsOrdered(activePageId).length : 0;

  const commitPageJump = () => {
    const num = Math.max(1, Math.min(pageOrder.length, parseInt(pageInput, 10) || 1));
    setPageInput(String(num));
    const targetId = pageOrder[num - 1];
    if (targetId) {
      void commandService.executeCommand(SelectActivePdfPageOperation.id, { pageId: targetId });
    }
  };

  return (
    <div className="univer-pdf-statusbar">
      <div className="univer-pdf-statusbar-left">
        <div className="univer-pdf-page-stepper">
          <button
            type="button"
            disabled={pageIdx <= 0}
            onClick={() =>
              void commandService.executeCommand(SelectActivePdfPageOperation.id, {
                pageId: pageOrder[pageIdx - 1],
              })
            }
          >
            ‹
          </button>
          <input
            type="text"
            className="univer-pdf-page-jump-input"
            value={pageInput}
            onChange={(e) => setPageInput(e.target.value)}
            onBlur={commitPageJump}
            onKeyDown={(e) => {
              if (e.key === 'Enter') commitPageJump();
            }}
            title="输入页码回车直接跳转"
          />
          <span>/ {pageOrder.length}</span>
          <button
            type="button"
            disabled={pageIdx >= pageOrder.length - 1}
            onClick={() =>
              void commandService.executeCommand(SelectActivePdfPageOperation.id, {
                pageId: pageOrder[pageIdx + 1],
              })
            }
          >
            ›
          </button>
        </div>

        <span className="univer-pdf-status-divider" />
        <span className="univer-pdf-status-meta">
          {localeService.t('pdfs.statusbar.elements')}: {elementCount}
          {selState.selectedElementIds.length > 0 ? ` (已选 ${selState.selectedElementIds.length})` : ''}
        </span>

        {!editorEnabled && (
          <span
            className="univer-pdf-status-pill"
            style={{ background: '#F3F5FF', color: '#2C53F1', border: '1px solid #E3E5EA' }}
          >
            只读预览
          </span>
        )}

        <span className="univer-pdf-status-divider" />
        <button
          type="button"
          className="univer-pdf-status-pill is-active"
          onClick={() =>
            void commandService.executeCommand(SwitchPdfDisplayUnitOperation.id, {
              unit: displayUnit === 'mm' ? 'pt' : 'mm',
            })
          }
        >
          单位: {displayUnit}
        </button>
        <button
          type="button"
          className={`univer-pdf-status-pill ${showRuler ? 'is-active' : ''}`}
          onClick={() => void commandService.executeCommand(TogglePdfRulerOperation.id)}
        >
          {localeService.t('pdfs.statusbar.ruler')}
        </button>
        <button
          type="button"
          className={`univer-pdf-status-pill ${showGrid ? 'is-active' : ''}`}
          onClick={() => void commandService.executeCommand(TogglePdfGridOperation.id)}
        >
          {localeService.t('pdfs.statusbar.grid')}
        </button>
        <button
          type="button"
          className={`univer-pdf-status-pill ${showMargins ? 'is-active' : ''}`}
          onClick={() => void commandService.executeCommand(TogglePdfMarginsOperation.id)}
        >
          {localeService.t('pdfs.statusbar.margins')}
        </button>
        {editorEnabled && (
          <button
            type="button"
            className={`univer-pdf-status-pill ${snapEnabled ? 'is-active' : ''}`}
            onClick={() => void commandService.executeCommand(TogglePdfSnapOperation.id)}
          >
            {localeService.t('pdfs.statusbar.snap')}
          </button>
        )}
        {editorEnabled && features.ink && (
          <button
            type="button"
            className={`univer-pdf-status-pill ${interactionMode === 'ink' ? 'is-active' : ''}`}
            style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
            onClick={() =>
              void commandService.executeCommand(SetPdfInteractionModeOperation.id, {
                mode: interactionMode === 'ink' ? 'select' : 'ink',
              })
            }
          >
            <UiPenIcon />
            <span>画笔</span>
          </button>
        )}
        {features.form && (
          <button
            type="button"
            className={`univer-pdf-status-pill ${interactionMode === 'form' ? 'is-active' : ''}`}
            style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
            onClick={() =>
              void commandService.executeCommand(SetPdfInteractionModeOperation.id, {
                mode: interactionMode === 'form' ? 'select' : 'form',
              })
            }
            title="切换交互式表单填写模式"
          >
            <UiFormIcon />
            <span>表单填写</span>
          </button>
        )}
      </div>

      <div className="univer-pdf-statusbar-right" style={{ position: 'relative' }}>
        <button
          type="button"
          onClick={() => void commandService.executeCommand(AdjustPdfZoomOperation.id, { delta: -0.1 })}
        >
          -
        </button>
        <input
          type="range"
          min={50}
          max={250}
          step={5}
          value={Math.round(zoom * 100)}
          onChange={(e) =>
            void commandService.executeCommand(AdjustPdfZoomOperation.id, {
              zoom: Number(e.target.value) / 100,
            })
          }
        />
        <button
          type="button"
          onClick={() => void commandService.executeCommand(AdjustPdfZoomOperation.id, { delta: 0.1 })}
        >
          +
        </button>
        <button
          type="button"
          className="univer-pdf-zoom-readout"
          onClick={() => setZoomMenuOpen((v) => !v)}
          title="点击展开缩放比例预设菜单"
          style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}
        >
          <span>{Math.round(zoom * 100)}%</span>
          <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" strokeWidth="1.6">
            <path d="M3 4.5L6 7.5L9 4.5" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>

        {zoomMenuOpen && (
          <div className="univer-pdf-zoom-menu" onMouseLeave={() => setZoomMenuOpen(false)}>
            {ZOOM_PRESETS.map((p) => (
              <button
                key={p.label}
                type="button"
                className={`univer-pdf-zoom-menu-item ${Math.abs(zoom - p.zoom) < 0.02 ? 'is-active' : ''}`}
                onClick={() => {
                  void commandService.executeCommand(AdjustPdfZoomOperation.id, { zoom: p.zoom });
                  setZoomMenuOpen(false);
                }}
              >
                {p.label}
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
