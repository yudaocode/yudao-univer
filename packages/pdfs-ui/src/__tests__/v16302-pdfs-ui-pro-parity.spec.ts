import { ICommandService, LocaleType, toDisposable, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  BuiltInUIPart,
  ComponentManager,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
} from '@univerjs/ui';
import { IPdfSelectionService, UniverPdfsPlugin } from '@yudaocode/univer-pdfs';
import '@yudaocode/univer-pdfs/facade';
import { describe, expect, it } from 'vitest';
import {
  PDF_MOBILE_EDITOR_MENU_POSITION,
  PDF_MOBILE_VIEWER_MENU_POSITION,
  PdfSetZoomRatioOperation,
  PdfsUIController,
  PdfsUIFeatureService,
  IPdfsUIFeatureService,
  renderPdfPageToCanvas,
  UniverPdfEditorPlugin,
  UniverPdfsExchangeClientPlugin,
  UniverPdfsMobilePrintPlugin,
  UniverPdfsMobileUIPlugin,
  UniverPdfsPrintPlugin,
  UniverPdfsUIWorkerPlugin,
} from '../index';
import { UniverPdfsUIWorkerPlugin as SubpathWorkerPlugin } from '../worker';

function createHeadlessUIPartsHarness(editorEnabled: boolean) {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverPdfsPlugin);
  univer.registerPlugin(UniverPdfsPrintPlugin);

  const injector = univer.__getInjector();
  const registeredParts = new Map<string, number>();
  let menusMerged = 0;

  injector.add([
    IPdfsUIFeatureService,
    { useFactory: () => new PdfsUIFeatureService({}, editorEnabled) },
  ]);
  injector.add([
    IMenuManagerService,
    {
      useValue: {
        appendRootMenu: () => {},
        mergeMenu: () => {
          menusMerged += 1;
        },
      } as unknown as IMenuManagerService,
    },
  ]);
  injector.add([
    IUIPartsService,
    {
      useValue: {
        registerComponent: (part: string) => {
          registeredParts.set(part, (registeredParts.get(part) ?? 0) + 1);
          return toDisposable(() => {
            registeredParts.set(part, Math.max(0, (registeredParts.get(part) ?? 1) - 1));
          });
        },
      } as unknown as IUIPartsService,
    },
  ]);
  injector.add([
    ISidebarService,
    {
      useValue: {
        visible: false,
        options: {},
        open: () => toDisposable(() => {}),
        close: () => {},
      } as unknown as ISidebarService,
    },
  ]);
  injector.add([
    ComponentManager,
    { useValue: { register: () => toDisposable(() => {}) } as unknown as ComponentManager },
  ]);
  injector.add([
    IconManager,
    { useValue: { register: () => toDisposable(() => {}) } as unknown as IconManager },
  ]);

  const controller = injector.createInstance(PdfsUIController, {
    editor: { enabled: editorEnabled },
  });

  return { univer, injector, controller, registeredParts, getMenusMerged: () => menusMerged };
}

describe('v1.6.302 Univer PDFs UI Pro 1.6.3 parity suite', () => {
  it('exports PdfSetZoomRatioOperation, renderPdfPageToCanvas, mobile/print/editor/worker plugins, and gates read-only UI parts', async () => {
    expect(UniverPdfsUIWorkerPlugin).toBe(SubpathWorkerPlugin);
    expect(UniverPdfEditorPlugin.pluginName).toBe('UNIVER_PDF_EDITOR_PLUGIN');
    expect(UniverPdfsPrintPlugin.pluginName).toBe('UNIVER_PDFS_PRINT_PLUGIN');
    expect(UniverPdfsMobilePrintPlugin.pluginName).toBe('UNIVER_PDFS_MOBILE_PRINT_PLUGIN');
    expect(UniverPdfsMobileUIPlugin.pluginName).toBe('UNIVER_PDFS_MOBILE_UI_PLUGIN');
    expect(UniverPdfsExchangeClientPlugin.pluginName).toBe('UNIVER_PDFS_EXCHANGE_CLIENT_PLUGIN');
    expect(PDF_MOBILE_VIEWER_MENU_POSITION).toBe('pdf.mobile.viewer.menu');
    expect(PDF_MOBILE_EDITOR_MENU_POSITION).toBe('pdf.mobile.editor.menu');

    // 1) Read-only viewer mode (`editor: { enabled: false }`) mounts CONTENT without LEFT_SIDEBAR, FOOTER, or Ribbon
    const viewer = createHeadlessUIPartsHarness(false);
    expect(viewer.registeredParts.get(BuiltInUIPart.CONTENT)).toBe(1);
    expect(viewer.registeredParts.get(BuiltInUIPart.LEFT_SIDEBAR) ?? 0).toBe(0);
    expect(viewer.registeredParts.get(BuiltInUIPart.FOOTER) ?? 0).toBe(0);
    expect(viewer.getMenusMerged()).toBe(0);

    // 2) Full editor mode (`editor: { enabled: true }`) mounts CONTENT + LEFT_SIDEBAR + FOOTER + Ribbon
    const editor = createHeadlessUIPartsHarness(true);
    expect(editor.registeredParts.get(BuiltInUIPart.CONTENT)).toBe(1);
    expect(editor.registeredParts.get(BuiltInUIPart.LEFT_SIDEBAR)).toBe(1);
    expect(editor.registeredParts.get(BuiltInUIPart.FOOTER)).toBe(1);
    expect(editor.getMenusMerged()).toBe(1);
    editor.controller.dispose();
    editor.univer.dispose();

    // 3) `PdfSetZoomRatioOperation` updates zoom on active/targeted unit and rejects while split organizer is open
    const univerAPI = FUniver.newAPI(viewer.univer);
    const pdf = univerAPI.createPdf({ id: 'ui-zoom-unit', name: 'Read-only Viewer Spec' });
    pdf.getPageByIndex(0)!.insertTextBox({ text: 'Canvas Render Verification', fontSize: 18 });

    const commandService = viewer.injector.get(ICommandService);
    const selectionService = viewer.injector.get(IPdfSelectionService);
    expect(
      commandService.syncExecuteCommand(PdfSetZoomRatioOperation.id, {
        unitId: 'ui-zoom-unit',
        zoomRatio: 1.5,
      })
    ).toBe(true);
    expect(selectionService.getZoom()).toBe(1.5);

    expect(
      commandService.syncExecuteCommand(PdfSetZoomRatioOperation.id, {
        unitId: 'non-existent-unit',
        zoomRatio: 1.25,
      })
    ).toBe(false);

    selectionService.setSplitModalOpen(true);
    expect(
      commandService.syncExecuteCommand(PdfSetZoomRatioOperation.id, {
        zoomRatio: 2,
      })
    ).toBe(false);
    selectionService.setSplitModalOpen(false);

    // 4) Standalone `renderPdfPageToCanvas` renders a snapshot into a mock canvas cleanly
    const mockCanvas = {
      width: 0,
      height: 0,
      style: { width: '', height: '' },
      getContext: () => ({
        fillStyle: '',
        clearRect: () => {},
        fillRect: () => {},
      }),
    } as unknown as HTMLCanvasElement;

    const dims = await renderPdfPageToCanvas(mockCanvas, pdf.save(), { pageIndex: 0, scale: 1.2 });
    expect(dims.width).toBeGreaterThan(500);
    expect(dims.height).toBeGreaterThan(800);
    expect(mockCanvas.width).toBe(dims.width);

    viewer.controller.dispose();
    viewer.univer.dispose();
  });
});
