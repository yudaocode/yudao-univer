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
  AddPdfPageCommand,
  AutoDetectPdfFormFieldsCommand,
  autoFixPdfAccessibilityUnit,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToXlsxBytes,
  exportPdfBytes,
  inspectPdfAccessibility,
  IPdfSelectionService,
  PdfElementType,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  SavePdfVersionCommand,
  SetPdfNativeTextSpansCommand,
  UniverPdfsPlugin,
} from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  filterPdfComparisonDiffRows,
  IPdfsUIFeatureService,
  jumpPdfDiffItemToCanvas,
  OpenPdfCompareModalOperation,
  OpenPdfSplitModalOperation,
  parseUploadedCompareSource,
  PdfCompareModal,
  PdfInspectorPanel,
  PdfsUIFeatureService,
  PdfsUIZhCN,
  summarizePdfComparisonResult,
} from '../index';

function setupWave1CUiHarness(editorEnabled = true) {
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
  commandService.registerCommand(OpenPdfCompareModalOperation);
  commandService.registerCommand(OpenPdfSplitModalOperation);

  const instanceService = injector.get(IUniverInstanceService);
  const selectionService = injector.get(IPdfSelectionService);

  const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
    UniverInstanceType.UNIVER_PDF,
    { id: 'ui-v16220-unit', name: 'Enterprise Contract V2' }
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

describe('Wave 1C PDF UI: PdfCompareModal, AutoDetect Form Fields, Accessibility & DOCX/XLSX Export (v1.6.220)', () => {
  it('opens PdfCompareModal via OpenPdfCompareModalOperation, compares versions & .pdf/.json uploads, filters tabs, and jumps selection to diff region', async () => {
    const { univer, injector, commandService, selectionService, unit } = setupWave1CUiHarness(true);

    commandService.syncExecuteCommand(AddPdfPageCommand.id);
    const [page1Id, page2Id] = unit.getPageOrder();

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: page1Id,
      elementType: PdfElementType.TEXT,
      element: {
        id: 'clause-1',
        name: 'Payment Terms',
        content: 'Net 30 Days',
        transform: { left: 48, top: 100, width: 200, height: 24 },
      },
    });
    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: page1Id,
      elementType: PdfElementType.TEXT,
      element: {
        id: 'legacy-note',
        name: 'Legacy Note',
        content: 'Obsolete clause to remove',
        transform: { left: 48, top: 150, width: 220, height: 24 },
      },
    });

    // Save V1 baseline snapshot
    expect(
      commandService.syncExecuteCommand(SavePdfVersionCommand.id, {
        unitId: unit.getUnitId(),
        label: 'V1 初稿基线',
      })
    ).toBe(true);
    const v1Snapshot = selectionService.listVersionSnapshots(unit.getUnitId())[0].snapshot;

    // Modify clause-1 on page 1, delete legacy-note on page 1, and add new element on page 2
    const nextSnap = unit.save();
    (nextSnap.editState.elementsByPage[page1Id]['clause-1'] as any).content = 'Net 60 Days';
    delete nextSnap.editState.elementsByPage[page1Id]['legacy-note'];
    nextSnap.editState.elementOrderByPage[page1Id] = ['clause-1'];
    nextSnap.editState.elementsByPage[page2Id]['added-p2-clause'] = {
      id: 'added-p2-clause',
      type: PdfElementType.TEXT,
      name: 'Appendix Clause',
      content: 'Newly Added SLA Guarantee',
      transform: { left: 60, top: 240, width: 260, height: 28 },
    };
    nextSnap.editState.elementOrderByPage[page2Id] = ['added-p2-clause'];
    commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
      unitId: unit.getUnitId(),
      snapshot: nextSnap,
    });

    // Open PdfCompareModal via operation
    expect(
      commandService.syncExecuteCommand(OpenPdfCompareModalOperation.id, { open: true })
    ).toBe(true);
    expect(selectionService.getCompareModalOpen()).toBe(true);

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    const ConnectedCompareModal = connectInjector(PdfCompareModal, injector);
    const modalHtml = renderToStaticMarkup(<ConnectedCompareModal />);

    expect(modalHtml).toContain('data-testid="pdf-compare-modal"');
    expect(modalHtml).toContain('data-testid="pdf-compare-summary-added"');
    expect(modalHtml).toContain('新增');
    expect(modalHtml).toContain('data-testid="pdf-compare-summary-removed"');
    expect(modalHtml).toContain('删除');
    expect(modalHtml).toContain('data-testid="pdf-compare-summary-modified"');
    expect(modalHtml).toContain('修改');
    expect(modalHtml).toContain('data-testid="pdf-compare-tab-all"');
    expect(modalHtml).toContain('全部');
    expect(modalHtml).toContain('data-testid="pdf-compare-tab-text"');
    expect(modalHtml).toContain('文本差异');
    expect(modalHtml).toContain('data-testid="pdf-compare-tab-element"');
    expect(modalHtml).toContain('布局元素差异');
    expect(modalHtml).toContain('data-testid="pdf-compare-diff-item-0"');

    // Verify JSON & PDF binary upload comparison helper + filter tabs + page jump & highlight
    const jsonBytes = new TextEncoder().encode(JSON.stringify(v1Snapshot));
    const jsonParsed = await parseUploadedCompareSource('v1-baseline.json', jsonBytes, unit.save());
    const counts = summarizePdfComparisonResult(jsonParsed.result);
    expect(counts.added).toBeGreaterThanOrEqual(1);
    expect(counts.removed).toBeGreaterThanOrEqual(1);
    expect(counts.modified).toBeGreaterThanOrEqual(1);

    const textOnlyRows = filterPdfComparisonDiffRows(jsonParsed.result, 'text');
    const elementOnlyRows = filterPdfComparisonDiffRows(jsonParsed.result, 'element');
    expect(textOnlyRows.every((r) => r.kind === 'text')).toBe(true);
    expect(elementOnlyRows.every((r) => r.kind === 'element')).toBe(true);

    // Clickable diff item jumps selectionService to Page 2 and highlights the added element
    const page2AddedRow = elementOnlyRows.find((r) => r.elementId === 'added-p2-clause')!;
    expect(page2AddedRow).toBeTruthy();
    const highlight = jumpPdfDiffItemToCanvas(
      selectionService,
      unit.save(),
      page2AddedRow,
      jsonParsed.comparedUnit
    );
    expect(selectionService.getActivePageId()).toBe(page2Id);
    expect(selectionService.getSelectedElementIds()).toEqual(['added-p2-clause']);
    expect(highlight).toMatchObject({
      pageId: page2Id,
      left: 60,
      top: 240,
      width: 260,
      height: 28,
      elementId: 'added-p2-clause',
    });
    expect(selectionService.getSearchHighlight()).toEqual(highlight);

    // Also verify .pdf binary upload comparison via comparePdfBytes
    const v1PdfBytes = await exportPdfBytes(v1Snapshot);
    const pdfParsed = await parseUploadedCompareSource('v1-baseline.pdf', v1PdfBytes, unit.save());
    expect(pdfParsed.result.identical).toBe(false);
    expect(pdfParsed.result.textDiffs.length).toBeGreaterThan(0);

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders Inspector triggers for Version Compare, Auto-Detect Form Fields, Accessibility Check/Fix, Sanitize, and DOCX/XLSX Export', () => {
    const { univer, injector, commandService, selectionService, unit } = setupWave1CUiHarness(true);
    const pageId = unit.getPageOrder()[0];

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    selectionService.clearSelection();
    const ConnectedInspector = connectInjector(PdfInspectorPanel, injector);
    const inspectorHtml = renderToStaticMarkup(<ConnectedInspector />);

    // 1. Version Compare trigger
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-open-compare-btn"');
    expect(inspectorHtml).toContain('文档版本比对');

    // 2. Smart Form Field Auto-Detection trigger
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-auto-detect-forms-btn"');
    expect(inspectorHtml).toContain('智能识别可填表单域');

    // 3. Accessibility Check & Auto-Fix section
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-accessibility-section"');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-tagged-pdf-checkbox"');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-check-accessibility-btn"');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-autofix-accessibility-btn"');

    // 4. Privacy & Metadata Sanitize trigger
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-sanitize-section"');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-sanitize-btn"');

    // 5. DOCX & XLSX export triggers alongside PPTX
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-export-docx-btn"');
    expect(inspectorHtml).toContain('导出 Word (.docx)');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-export-xlsx-btn"');
    expect(inspectorHtml).toContain('导出 Excel (.xlsx)');
    expect(inspectorHtml).toContain('data-testid="pdf-inspector-export-pptx-btn"');

    // Verify end-to-end execution of the underlying commands/converters wired to those UI buttons
    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: unit.getUnitId(),
      nativeTextSpansByPage: {
        [pageId]: [
          {
            id: 'ui-sp-1',
            pageId,
            pageIndex: 0,
            text: '联系电话：',
            left: 40,
            top: 80,
            width: 64,
            height: 16,
            fontSize: 12,
          },
        ],
      },
    });
    expect(
      commandService.syncExecuteCommand(AutoDetectPdfFormFieldsCommand.id, {
        unitId: unit.getUnitId(),
        scope: 'all',
      })
    ).toBe(true);
    expect(unit.getPageElementsOrdered(pageId)).toHaveLength(1);

    const fixedSnap = autoFixPdfAccessibilityUnit(unit.save());
    expect(inspectPdfAccessibility(fixedSnap).compliant).toBe(true);

    const docxBytes = convertPdfUnitToDocxBytes(unit.save());
    const xlsxBytes = convertPdfUnitToXlsxBytes(unit.save());
    expect(docxBytes[0]).toBe(0x50);
    expect(xlsxBytes[0]).toBe(0x50);

    errSpy.mockRestore();
    univer.dispose();
  });
});
