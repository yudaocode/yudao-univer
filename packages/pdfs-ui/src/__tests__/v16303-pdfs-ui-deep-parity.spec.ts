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
  buildPdfTableThemePatch,
  formatPdfListItemRows,
  type IPdfListElement,
  IPdfSelectionService,
  type IPdfTableElement,
  PDF_LIST_PRESET_SPECS,
  PDF_TABLE_THEME_PRESETS,
  PdfElementType,
  PdfListPresetId,
  type PdfUnitModel,
  UniverPdfsPlugin,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  IPdfsUIFeatureService,
  OpenPdfCompareModalOperation,
  OpenPdfSplitModalOperation,
  PdfCanvasView,
  PdfInspectorPanel,
  PdfsUIEnUS,
  PdfsUIFeatureService,
  PdfsUIZhCN,
} from '../index';

function collectNestedKeyPaths(obj: Record<string, unknown>, prefix = ''): string[] {
  const keys: string[] = [];
  for (const [k, v] of Object.entries(obj)) {
    const path = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      keys.push(...collectNestedKeyPaths(v as Record<string, unknown>, path));
    } else {
      keys.push(path);
    }
  }
  return keys.sort();
}

function setupUiDeepParityHarness() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverPdfsPlugin);
  const injector = univer.__getInjector();
  injector.get(LocaleService).load({
    [LocaleType.ZH_CN]: PdfsUIZhCN,
    [LocaleType.EN_US]: PdfsUIEnUS,
  });

  const featureSvc = new PdfsUIFeatureService({}, true);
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
    { id: 'ui-v16303-unit', name: 'v1.6.303 UI Deep Parity' }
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

describe('v1.6.303 Univer PDFs-UI deep alignment parity suite', () => {
  it('1. maintains 100% key symmetry between zh-CN and en-US locales including new inspector keys', () => {
    const zhPaths = collectNestedKeyPaths(PdfsUIZhCN as unknown as Record<string, unknown>);
    const enPaths = collectNestedKeyPaths(PdfsUIEnUS as unknown as Record<string, unknown>);
    expect(zhPaths).toEqual(enPaths);
    expect(PdfsUIZhCN.pdfs.inspector.tableThemeStyle).toBe('表格主题样式');
    expect(PdfsUIEnUS.pdfs.inspector.tableThemeStyle).toBe('Table Theme Style');
    expect(PdfsUIZhCN.pdfs.inspector.listPresetStyle).toBe('列表编号/符号样式');
    expect(PdfsUIEnUS.pdfs.inspector.listPresetStyle).toBe('List Marker Preset');
  });

  it('2. renders 64+ univer* table theme picker + 6 themeOptions in PdfInspectorPanel and reflects live styling on PdfCanvasView', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiDeepParityHarness();
    const pageId = unit.getPageOrder()[0];

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId,
      elementType: PdfElementType.TABLE,
      element: {
        id: 'tbl-ui-1',
        rows: [
          ['East', '100', '200'],
          ['West', '150', '300'],
          ['Summary', '250', '500'],
        ],
        transform: { left: 40, top: 60, width: 460, height: 130 },
      },
    });
    selectionService.selectElements(['tbl-ui-1']);

    const ConnectedInspector = connectInjector(PdfInspectorPanel, injector);
    const ConnectedCanvas = connectInjector(PdfCanvasView, injector);

    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="pdf-table-theme-section"');
    expect(inspectorHtml).toContain('data-testid="pdf-table-theme-select"');
    expect(inspectorHtml).toContain('data-testid="pdf-table-theme-swatches"');
    expect(inspectorHtml).toContain('data-testid="pdf-table-theme-options"');

    // All 64 univer* presets appear in the grouped theme selector
    const univerPresets = PDF_TABLE_THEME_PRESETS.filter((p) => p.id.startsWith('univer'));
    expect(univerPresets).toHaveLength(64);
    for (const preset of univerPresets) {
      expect(inspectorHtml).toContain(`value="${preset.id}"`);
    }

    // All 6 themeOption toggles appear
    for (const optKey of [
      'firstRow',
      'lastRow',
      'bandedRows',
      'bandedColumns',
      'firstColumn',
      'lastColumn',
    ]) {
      expect(inspectorHtml).toContain(`data-testid="pdf-table-theme-opt-${optKey}"`);
    }

    // Apply `univerNeutralHorizontalLines` + all 6 themeOptions via command and verify live canvas rendering
    const currentTbl = unit.getElement(pageId, 'tbl-ui-1') as IPdfTableElement;
    const patch = buildPdfTableThemePatch(currentTbl, 'univerNeutralHorizontalLines', {
      firstRow: true,
      lastRow: true,
      bandedRows: true,
      bandedColumns: true,
      firstColumn: true,
      lastColumn: true,
    });
    expect(
      commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
        updates: [{ id: 'tbl-ui-1', patch }],
      })
    ).toBe(true);

    const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));
    expect(canvasHtml).toContain('data-testid="pdf-canvas-table-tbl-ui-1"');
    expect(canvasHtml).toContain('data-table-theme="univerNeutralHorizontalLines"');
    expect(canvasHtml).toContain('data-horizontal-lines-only="true"');
    expect(canvasHtml).toContain('data-testid="pdf-canvas-table-cell-0-0"');
    expect(canvasHtml).toContain('data-testid="pdf-canvas-table-cell-2-2"');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('3. renders 12 PdfListPresetId selector, startNumber, and indent controls in PdfInspectorPanel and renders all 12 markers 1:1 on PdfCanvasView', () => {
    const { univer, injector, commandService, selectionService, unit } = setupUiDeepParityHarness();
    const pageId = unit.getPageOrder()[0];

    const origErr = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect')) return;
      origErr(...args);
    });

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId,
      elementType: PdfElementType.LIST,
      element: {
        id: 'lst-ui-1',
        listType: 'ordered',
        listPreset: PdfListPresetId.numberedDecimal,
        presetId: PdfListPresetId.numberedDecimal,
        startNumber: 4,
        itemLevels: [0, 1, 2],
        items: ['Top item', 'Indented child', 'Deep child'],
        transform: { left: 40, top: 80, width: 320, height: 100 },
      } as Partial<IPdfListElement>,
    });
    selectionService.selectElements(['lst-ui-1']);

    const ConnectedInspector = connectInjector(PdfInspectorPanel, injector);
    const ConnectedCanvas = connectInjector(PdfCanvasView, injector);

    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="pdf-list-inspector-section"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-preset-select"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-start-number-input"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-default-indent-select"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-item-indent-controls"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-item-indent-0"');
    expect(inspectorHtml).toContain('data-testid="pdf-list-item-outdent-1"');

    // All 12 preset IDs are selectable in PdfInspectorPanel
    for (const spec of PDF_LIST_PRESET_SPECS) {
      expect(inspectorHtml).toContain(`value="${spec.id}"`);
    }

    // Verify all 12 presets render exact 1:1 markers and indentation on PdfCanvasView
    for (const spec of PDF_LIST_PRESET_SPECS) {
      commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
        updates: [
          {
            id: 'lst-ui-1',
            patch: {
              listType: spec.category,
              listPreset: spec.id,
              presetId: spec.id,
              startNumber: 4,
              itemLevels: [0, 1, 2],
            } as Partial<IPdfListElement>,
          },
        ],
      });

      const updatedEl = unit.getElement(pageId, 'lst-ui-1') as IPdfListElement;
      const expectedRows = formatPdfListItemRows(updatedEl);
      const canvasHtml = renderToStaticMarkup(React.createElement(ConnectedCanvas));

      expect(canvasHtml).toContain(`data-list-preset="${spec.id}"`);
      expect(canvasHtml).toContain(`data-list-marker="${expectedRows[0].marker}"`);
      expect(canvasHtml).toContain('data-list-level="0"');
      expect(canvasHtml).toContain('data-list-level="1"');
      expect(canvasHtml).toContain('data-list-level="2"');
    }

    errSpy.mockRestore();
    univer.dispose();
  });
});
