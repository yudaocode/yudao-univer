import {
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { connectInjector, ISidebarService } from '@univerjs/ui';
import {
  AddPdfAnnotationReplyCommand,
  AddPdfElementCommand,
  AddPdfPageCommand,
  type IPdfAnnotationElement,
  IPdfSelectionService,
  PdfElementType,
  type PdfUnitModel,
  SetPdfAnnotationReviewStatusCommand,
  SetPdfPageCropBoxCommand,
  UniverPdfsPlugin,
} from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  computePdfSplitPlanPreview,
  IPdfsUIFeatureService,
  OpenPdfSplitModalOperation,
  PdfCanvasView,
  PdfInspectorPanel,
  PdfLeftSidebar,
  PdfSplitExtractModal,
  PdfsUIFeatureService,
  PdfsUIZhCN,
  SetPdfInteractionModeOperation,
} from '../index';

function setupUiTestHarness(editorEnabled = true) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverPdfsPlugin);
  const injector = univer.__getInjector();
  injector.get(LocaleService).load({ [LocaleType.ZH_CN]: PdfsUIZhCN });

  const featureSvc = new PdfsUIFeatureService({}, editorEnabled);
  injector.add([IPdfsUIFeatureService, { useValue: featureSvc }]);
  injector.add([
    ISidebarService,
    {
      useValue: {
        visible: false,
        options: undefined,
        open: vi.fn(),
        close: vi.fn(),
      } as unknown as ISidebarService,
    },
  ]);

  const commandService = injector.get(ICommandService);
  commandService.registerCommand(OpenPdfSplitModalOperation);
  commandService.registerCommand(SetPdfInteractionModeOperation);

  const instanceService = injector.get(IUniverInstanceService);
  const selectionService = injector.get(IPdfSelectionService);

  const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
    UniverInstanceType.UNIVER_PDF,
    { id: 'ui-v16219-unit', name: 'Split Crop Stamp Replies UI Spec' }
  );
  instanceService.focusUnit(unit.getUnitId());

  return {
    univer,
    injector,
    commandService,
    selectionService,
    unit,
  };
}

describe('PDF UI Split Modal, Interactive Crop Handles, Stamp Library & Annotation Replies (v1.6.219)', () => {
  it('renders Left Sidebar 拆分提取 & 页面裁切 triggers and opens PdfSplitExtractModal with live file count preview', () => {
    const { univer, injector, commandService, selectionService } = setupUiTestHarness(true);
    for (let i = 0; i < 4; i++) {
      commandService.syncExecuteCommand(AddPdfPageCommand.id);
    }

    const rangePreview = computePdfSplitPlanPreview('range', '1-2, 3-5', 2, 5);
    expect(rangePreview.valid).toBe(true);
    expect(rangePreview.fileCount).toBe(2);
    expect(rangePreview.items.map((x) => ({ label: x.label, pageCount: x.pageCount }))).toEqual([
      { label: '1-2', pageCount: 2 },
      { label: '3-5', pageCount: 3 },
    ]);

    const everyNPreview = computePdfSplitPlanPreview('everyN', '', 2, 5);
    expect(everyNPreview.valid).toBe(true);
    expect(everyNPreview.fileCount).toBe(3);

    expect(commandService.syncExecuteCommand(OpenPdfSplitModalOperation.id, { open: true })).toBe(
      true
    );
    expect(selectionService.getSplitModalOpen()).toBe(true);

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedSidebar = connectInjector(PdfLeftSidebar, injector);
    const sidebarHtml = renderToStaticMarkup(React.createElement(ConnectedSidebar));
    expect(sidebarHtml).toContain('data-testid="pdf-sidebar-split-extract-btn"');
    expect(sidebarHtml).toContain('拆分提取');
    expect(sidebarHtml).toContain('data-testid="pdf-sidebar-crop-mode-btn"');

    const ConnectedModal = connectInjector(PdfSplitExtractModal, injector);
    const modalHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(modalHtml).toContain('data-testid="pdf-split-extract-modal"');
    expect(modalHtml).toContain('按页码区间拆分 (如 1-2, 3-5)');
    expect(modalHtml).toContain('每 N 页拆分为独立文件');
    expect(modalHtml).toContain('data-testid="pdf-split-extract-workspace-btn"');
    expect(modalHtml).toContain('data-testid="pdf-split-download-btn"');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders interactive Canvas Crop Overlay with shaded outer mask, 8 drag handles, and 应用裁切 / 重置裁切 pill', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiTestHarness(true);
    const pageId = unit.getPageOrder()[0];

    commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
      pageId,
      cropBox: { leftPt: 30, topPt: 40, widthPt: 480, heightPt: 720 },
    });

    expect(
      commandService.syncExecuteCommand(SetPdfInteractionModeOperation.id, { mode: 'crop' })
    ).toBe(true);
    expect(selectionService.getInteractionMode()).toBe('crop');

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedCanvas = connectInjector(PdfCanvasView, injector);
    const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasHtml).toContain('data-testid="pdf-canvas-crop-overlay"');
    expect(canvasHtml).toContain('data-testid="pdf-crop-box-rect"');
    for (const dir of ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']) {
      expect(canvasHtml).toContain(`data-testid="pdf-crop-handle-${dir}"`);
    }
    expect(canvasHtml).toContain('data-testid="pdf-crop-apply-btn"');
    expect(canvasHtml).toContain('应用裁切');
    expect(canvasHtml).toContain('data-testid="pdf-crop-reset-btn"');
    expect(canvasHtml).toContain('重置裁切');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders Inspector Standard Stamp Library and Threaded Annotation Replies + Review Status workflow', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiTestHarness(true);
    const pageId = unit.getPageOrder()[0];

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedInspector = connectInjector(PdfInspectorPanel, injector);

    // 1. Document Inspector renders Standard Stamp Library with all 8 presets & PPTX export
    selectionService.clearSelection();
    const docInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(docInspectorHtml).toContain('data-testid="pdf-inspector-stamp-library"');
    expect(docInspectorHtml).toContain('标准审阅图章库与动态签章');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-preset-approved"');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-preset-urgent"');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-preset-archived"');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-signer-input"');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-date-input"');
    expect(docInspectorHtml).toContain('data-testid="pdf-stamp-insert-btn"');
    expect(docInspectorHtml).toContain('data-testid="pdf-inspector-export-pptx-btn"');

    // 2. Annotation Element Inspector renders threaded replies & review status badges
    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        id: 'annot-ui-1',
        annotationType: 'stickyNote',
        author: 'Lead Reviewer',
        comment: 'Confirm invoice tax rate.',
      } as Partial<IPdfAnnotationElement>,
    });

    commandService.syncExecuteCommand(AddPdfAnnotationReplyCommand.id, {
      unitId: unit.getUnitId(),
      pageId,
      elementId: 'annot-ui-1',
      author: 'Finance',
      content: 'Confirmed at 13% VAT.',
    });

    commandService.syncExecuteCommand(SetPdfAnnotationReviewStatusCommand.id, {
      unitId: unit.getUnitId(),
      pageId,
      elementId: 'annot-ui-1',
      reviewStatus: 'accepted',
    });

    selectionService.selectElements(['annot-ui-1']);
    const annotInspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(annotInspectorHtml).toContain('data-testid="pdf-inspector-annotation-thread"');
    expect(annotInspectorHtml).toContain('批注回复线程与审阅状态流转');
    expect(annotInspectorHtml).toContain('data-testid="pdf-annot-review-status-badge"');
    expect(annotInspectorHtml).toContain('已接受');
    expect(annotInspectorHtml).toContain('Confirmed at 13% VAT.');
    expect(annotInspectorHtml).toContain('+ 添加回复');

    errSpy.mockRestore();
    univer.dispose();
  });
});
