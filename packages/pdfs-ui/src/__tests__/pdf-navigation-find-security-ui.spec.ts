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
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  createDefaultPdfUnitData,
  exportPdfUnitToBytes,
  type IPdfBookmarkItem,
  IPdfIoService,
  type IPdfLayer,
  type IPdfPage,
  IPdfSelectionService,
  PdfElementType,
  type PdfUnitModel,
  SetPdfBookmarksCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfSecurityConfigCommand,
  UniverPdfsPlugin,
  UpdatePdfLayerCommand,
} from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  appendChildBookmarkToTree,
  collectPdfFindMatches,
  countBookmarkTreeItems,
  deleteBookmarkFromTree,
  executeGuardedStagedImport,
  type IPdfModalIoErrorState,
  IPdfsUIFeatureService,
  OpenPdfPreviewOperation,
  patchBookmarkInTree,
  PdfCanvasView,
  PdfFindReplaceBar,
  PdfInspectorPanel,
  PdfLeftSidebar,
  PdfPreviewModal,
  PdfsUIFeatureService,
  PdfsUIZhCN,
  PdfUnifiedIoSection,
  reorderBookmarkInTree,
  SelectActivePdfPageOperation,
  TogglePdfFindReplaceOperation,
} from '../index';

function setupUiHarness(editorEnabled = true) {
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
  commandService.registerCommand(SelectActivePdfPageOperation);
  commandService.registerCommand(TogglePdfFindReplaceOperation);
  commandService.registerCommand(OpenPdfPreviewOperation);

  const instanceService = injector.get(IUniverInstanceService);
  const selectionService = injector.get(IPdfSelectionService);
  const ioService = injector.get(IPdfIoService);

  const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
    UniverInstanceType.UNIVER_PDF,
    { id: 'ui-nav-sec-unit', name: 'Interactive Navigation & Security Spec' }
  );
  instanceService.focusUnit(unit.getUnitId());

  return {
    univer,
    injector,
    featureSvc,
    commandService,
    instanceService,
    selectionService,
    ioService,
    unit,
  };
}

describe('PDF UI Bookmarks Tree, Layers Panel, Find/Replace Bar & Security Controls (v1.6.218)', () => {
  it('renders Left Sidebar segmented tabs (页面 | 书签 | 图层), manipulates nested bookmark trees, and navigates with topPt scroll', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiHarness(true);

    let secondPageId = '';
    commandService.syncExecuteCommand(AddPdfPageCommand.id, {
      onCreated: (p: IPdfPage) => {
        secondPageId = p.id;
      },
    });
    const firstPageId = unit.getPageOrder()[0];
    selectionService.setActivePage(firstPageId);

    // Build nested bookmark tree using pure helpers and dispatch SetPdfBookmarksCommand
    let tree: IPdfBookmarkItem[] = [
      { id: 'b1', title: '第一章 总则', pageIndex: 0, topPt: 40 },
      { id: 'b2', title: '第二章 结算条款', pageIndex: 1, topPt: 165 },
    ];
    tree = appendChildBookmarkToTree(tree, 'b1', {
      id: 'b1-1',
      title: '1.1 适用范围',
      pageIndex: 0,
      topPt: 95,
    });
    tree = patchBookmarkInTree(tree, 'b1-1', { title: '1.1 合同适用范围' });
    expect(countBookmarkTreeItems(tree)).toBe(3);

    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
      unitId: unit.getUnitId(),
      bookmarks: tree,
    });

    const reordered = reorderBookmarkInTree(tree, 'b2', -1);
    expect(reordered.map((n) => n.id)).toEqual(['b2', 'b1']);
    const afterDelete = deleteBookmarkFromTree(reordered, 'b1-1');
    expect(countBookmarkTreeItems(afterDelete)).toBe(2);

    // Navigate via SelectActivePdfPageOperation with topPt
    let latestScroll: { pageId?: string; topPt: number; seq: number } | null = null;
    const subScroll = selectionService.scrollTarget$.subscribe((t) => {
      latestScroll = t;
    });
    expect(
      commandService.syncExecuteCommand(SelectActivePdfPageOperation.id, {
        pageId: secondPageId,
        topPt: 165,
      })
    ).toBe(true);
    expect(selectionService.getActivePageId()).toBe(secondPageId);
    expect(latestScroll).toMatchObject({ pageId: secondPageId, topPt: 165 });

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedSidebar = connectInjector(PdfLeftSidebar, injector);
    const bookmarksHtml = renderToStaticMarkup(
      React.createElement(ConnectedSidebar, { initialTab: 'bookmarks' })
    );
    expect(bookmarksHtml).toContain('data-testid="pdf-sidebar-tab-pages"');
    expect(bookmarksHtml).toContain('data-testid="pdf-sidebar-tab-bookmarks"');
    expect(bookmarksHtml).toContain('data-testid="pdf-sidebar-tab-layers"');
    expect(bookmarksHtml).toContain('data-testid="pdf-sidebar-bookmarks-panel"');
    expect(bookmarksHtml).toContain('+ 新增书签');
    expect(bookmarksHtml).toContain('第一章 总则');
    expect(bookmarksHtml).toContain('1.1 合同适用范围');
    expect(bookmarksHtml).toContain('+ 子书签');

    errSpy.mockRestore();
    subScroll.unsubscribe();
    univer.dispose();
  });

  it('renders Layers tab (+ 新建图层, eye/printer/lock toggles, assign selected elements) and hides invisible-layer elements on PdfCanvasView', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiHarness(true);
    const pageId = unit.getPageOrder()[0];

    let layerId = '';
    commandService.syncExecuteCommand(AddPdfLayerCommand.id, {
      unitId: unit.getUnitId(),
      layer: { name: '套打签章层', visible: true, locked: false, printable: true },
      onCreated: (l: IPdfLayer) => {
        layerId = l.id;
      },
    });

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId,
      elementType: PdfElementType.TEXT,
      element: { id: 'el-on-layer', layerId, content: 'LAYER_CONTROLLED_TEXT_MARKER' },
    });
    selectionService.selectElements(['el-on-layer']);

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedSidebar = connectInjector(PdfLeftSidebar, injector);
    const layersHtml = renderToStaticMarkup(
      React.createElement(ConnectedSidebar, { initialTab: 'layers' })
    );
    expect(layersHtml).toContain('data-testid="pdf-sidebar-layers-panel"');
    expect(layersHtml).toContain('+ 新建图层');
    expect(layersHtml).toContain('套打签章层');
    expect(layersHtml).toContain(`data-testid="pdf-layer-toggle-visible-${layerId}"`);
    expect(layersHtml).toContain(`data-testid="pdf-layer-toggle-printable-${layerId}"`);
    expect(layersHtml).toContain(`data-testid="pdf-layer-toggle-locked-${layerId}"`);
    expect(layersHtml).toContain('将选中元素移入此图层 (1)');

    // Visible layer -> element renders on PdfCanvasView
    const ConnectedCanvas = connectInjector(PdfCanvasView, injector);
    const visibleCanvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(visibleCanvasHtml).toContain('LAYER_CONTROLLED_TEXT_MARKER');

    // Toggle layer `visible: false` -> element immediately disappears from PdfCanvasView
    commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
      unitId: unit.getUnitId(),
      layerId,
      patch: { visible: false },
    });
    const hiddenCanvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(hiddenCanvasHtml).not.toContain('LAYER_CONTROLLED_TEXT_MARKER');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('toggles PdfFindReplaceBar, collects multi-page element & nativeSpan matches, gates Replace in read-only mode, and renders canvas search highlight box', () => {
    const { univer, injector, featureSvc, commandService, selectionService, unit } = setupUiHarness(true);
    const p1 = unit.getPageOrder()[0];

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: p1,
      elementType: PdfElementType.TEXT,
      element: {
        id: 'find-el-1',
        content: 'Invoice INV-2026-8899 Approved',
        transform: { left: 48, top: 88, width: 220, height: 24 },
      },
    });
    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: unit.getUnitId(),
      nativeTextSpansByPage: {
        [p1]: [
          {
            id: 'find-span-1',
            pageId: p1,
            pageIndex: 0,
            text: 'Reference: inv-2026-8899 copy',
            left: 48,
            top: 150,
            width: 200,
            height: 16,
            fontSize: 10,
          },
        ],
      },
    });

    const caseInsensitive = collectPdfFindMatches(unit.getSnapshot(), 'INV-2026-8899', false);
    expect(caseInsensitive).toHaveLength(2);
    expect(caseInsensitive.map((m) => m.kind)).toEqual(['element', 'nativeSpan']);

    const caseSensitive = collectPdfFindMatches(unit.getSnapshot(), 'INV-2026-8899', true);
    expect(caseSensitive).toHaveLength(1);
    expect(caseSensitive[0].id).toBe('find-el-1');

    // Toggle open via TogglePdfFindReplaceOperation
    expect(selectionService.getFindReplaceOpen()).toBe(false);
    expect(commandService.syncExecuteCommand(TogglePdfFindReplaceOperation.id)).toBe(true);
    expect(selectionService.getFindReplaceOpen()).toBe(true);

    selectionService.setSearchHighlight({
      pageId: p1,
      left: 48,
      top: 88,
      width: 220,
      height: 24,
      elementId: 'find-el-1',
      query: 'INV-2026-8899',
    });

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedBar = connectInjector(PdfFindReplaceBar, injector);
    const editableBarHtml = renderToStaticMarkup(
      React.createElement(ConnectedBar, { defaultExpandReplace: true })
    );
    expect(editableBarHtml).toContain('data-testid="pdf-find-replace-bar"');
    expect(editableBarHtml).toContain('data-testid="pdf-find-input"');
    expect(editableBarHtml).toContain('data-testid="pdf-find-case-toggle"');
    expect(editableBarHtml).toContain('data-testid="pdf-replace-row"');
    expect(editableBarHtml).toContain('data-testid="pdf-replace-one"');
    expect(editableBarHtml).toContain('data-testid="pdf-replace-all"');

    // Canvas renders crisp amber/yellow search highlight box
    const ConnectedCanvas = connectInjector(PdfCanvasView, injector);
    const canvasWithHighlight = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasWithHighlight).toContain('data-testid="pdf-search-highlight-box"');

    // Read-only mode (`editorEnabled = false`) hides Replace row while keeping Find bar open
    featureSvc.setEditorEnabled(false);
    const readOnlyBarHtml = renderToStaticMarkup(
      React.createElement(ConnectedBar, { defaultExpandReplace: true })
    );
    expect(readOnlyBarHtml).toContain('data-testid="pdf-find-input"');
    expect(readOnlyBarHtml).not.toContain('data-testid="pdf-replace-row"');

    // Closing TogglePdfFindReplaceOperation clears searchHighlight
    expect(commandService.syncExecuteCommand(TogglePdfFindReplaceOperation.id, { open: false })).toBe(true);
    expect(selectionService.getSearchHighlight()).toBeNull();

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders Security & Permissions Inspector section, Preview Modal encryption badge & password unlock prompt, and interoperates with pdfjs-dist', async () => {
    const { univer, injector, commandService, selectionService, ioService, unit } = setupUiHarness(true);
    selectionService.clearSelection();

    commandService.syncExecuteCommand(SetPdfSecurityConfigCommand.id, {
      unitId: unit.getUnitId(),
      security: {
        enabled: true,
        userPassword: 'open-secret-pw',
        ownerPassword: 'owner-secret-pw',
        keyLength: 128,
        permissions: {
          print: false,
          copy: false,
          modify: false,
          annotate: true,
        },
      },
    });

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    // 1) Inspector Document Properties renders Security & Permissions controls
    const ConnectedInspector = connectInjector(PdfInspectorPanel, injector);
    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-security-section"');
    expect(inspectorHtml).toContain('文档加密与权限控制');
    expect(inspectorHtml).toContain('data-testid="pdf-security-user-password"');
    expect(inspectorHtml).toContain('data-testid="pdf-security-owner-password"');
    expect(inspectorHtml).toContain('128-bit RC4');

    // 2) Preview Modal renders Security summary badge
    commandService.syncExecuteCommand(OpenPdfPreviewOperation.id);
    const ConnectedModal = connectInjector(PdfPreviewModal, injector);
    const modalHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(modalHtml).toContain('data-testid="pdf-preview-security-badge"');
    expect(modalHtml).toContain('128-bit 加密 · 需打开密码');

    // 3) Encrypted PDF staged import prompts for password, then unlocks & succeeds with password, and opens in pdfjs-dist
    const encryptedDocUnit = createDefaultPdfUnitData({ name: 'Locked Contract' });
    const pid = encryptedDocUnit.document.pageOrder[0];
    encryptedDocUnit.editState.elementsByPage[pid]['locked-t1'] = {
      id: 'locked-t1',
      type: PdfElementType.TEXT,
      name: 'Text',
      content: 'Verified By PDFJS And Univer Importer',
      transform: { left: 48, top: 64, width: 280, height: 28, angle: 0 },
    };
    encryptedDocUnit.editState.elementOrderByPage[pid] = ['locked-t1'];

    const encryptedBytes = await exportPdfUnitToBytes(encryptedDocUnit, undefined, {
      security: {
        enabled: true,
        userPassword: 'unlock-me-2026',
        ownerPassword: 'master-2026',
      },
    });

    // Verify pdfjs-dist opens our encrypted PDF bytes cleanly
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const loadedPdfjs = await pdfjs.getDocument({
      data: encryptedBytes.slice(),
      password: 'unlock-me-2026',
      disableWorker: true,
      isEvalSupported: false,
    } as any).promise;
    expect(loadedPdfjs.numPages).toBe(1);
    const page1 = await loadedPdfjs.getPage(1);
    const textContent = await page1.getTextContent();
    expect(textContent.items.map((it: any) => it.str).join(' ')).toContain(
      'Verified By PDFJS And Univer Importer'
    );
    await loadedPdfjs.destroy();

    const encryptedFile = new File([encryptedBytes.slice().buffer as ArrayBuffer], 'locked.pdf', {
      type: 'application/pdf',
    });
    const seqRef = { current: 0 };
    let capturedErr: IPdfModalIoErrorState | null = null;
    await executeGuardedStagedImport({
      file: encryptedFile,
      unitId: unit.getUnitId(),
      target: 'browser',
      ioService,
      importReqSeqRef: seqRef,
      onSuccess: () => {},
      onError: (e) => {
        capturedErr = e;
      },
    });
    expect(capturedErr).not.toBeNull();
    expect(capturedErr!.requiresPassword).toBe(true);

    const promptHtml = renderToStaticMarkup(
      React.createElement(PdfUnifiedIoSection, {
        ioTarget: 'browser',
        browserAvailable: true,
        serverAvailable: false,
        snapSizeKb: '2.0',
        editorEnabled: true,
        importing: false,
        rendering: false,
        selectedFileName: 'locked.pdf',
        pendingImport: null,
        ioError: capturedErr,
        importPassword: 'unlock-me-2026',
        fileInputRef: { current: null },
        onSelectTarget: () => {},
        onFileInputChange: () => {},
        onPickFileClick: () => {},
        onConfirmImport: () => {},
        onCancelImport: () => {},
        onSwitchAndRetry: () => {},
        onImportPasswordChange: () => {},
        onUnlockAndRetry: () => {},
      })
    );
    expect(promptHtml).toContain('data-testid="yudao-io-password-prompt"');
    expect(promptHtml).toContain('data-testid="yudao-io-password-input"');
    expect(promptHtml).toContain('data-testid="yudao-io-password-submit"');

    // Supplying password unlocks and stages import cleanly
    let unlockedReportPages = 0;
    await executeGuardedStagedImport({
      file: encryptedFile,
      unitId: unit.getUnitId(),
      target: 'browser',
      password: 'unlock-me-2026',
      ioService,
      importReqSeqRef: seqRef,
      onSuccess: (report) => {
        unlockedReportPages = report.snapshot.document.pageOrder.length;
      },
      onError: () => {},
    });
    expect(unlockedReportPages).toBe(1);

    errSpy.mockRestore();
    univer.dispose();
  });
});
