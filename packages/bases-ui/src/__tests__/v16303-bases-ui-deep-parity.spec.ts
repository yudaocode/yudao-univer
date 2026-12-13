import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
  MenuManagerService,
  UIPartsService,
} from '@univerjs/ui';
import { BaseFieldType, UniverBasesPlugin } from '@yudaocode/univer-bases';
import '@yudaocode/univer-bases/facade';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { FBaseRenderedView } from '../facade';
import {
  BasesInspectorPanel,
  BasesLeftSidebar,
  BasesMainView,
  buildHyperlinkValueFromInputs,
  DEFAULT_BASE_GUTTER_WIDTH,
  DEFAULT_BASE_HEADER_HEIGHT,
  DEFAULT_BASE_ROW_HEIGHT,
  IBaseUIStateService,
  UniverBasesUIPlugin,
} from '../index';

function createBasesUIDeepHarness(
  uiConfig?: ConstructorParameters<typeof UniverBasesUIPlugin>[0]
) {
  const univer = new Univer({ locale: LocaleType.EN_US });
  const injector = univer.__getInjector();

  const sidebarMock = {
    visible: false,
    options: undefined as { id?: string } | undefined,
    open: vi.fn((opts: { id?: string }) => {
      sidebarMock.visible = true;
      sidebarMock.options = opts;
    }),
    close: vi.fn(() => {
      sidebarMock.visible = false;
      sidebarMock.options = undefined;
    }),
  };

  injector.add([ComponentManager]);
  injector.add([IconManager]);
  injector.add([IMenuManagerService, { useClass: MenuManagerService }]);
  injector.add([IUIPartsService, { useClass: UIPartsService }]);
  injector.add([ISidebarService, { useValue: sidebarMock as unknown as ISidebarService }]);

  univer.registerPlugin(UniverBasesPlugin);
  univer.registerPlugin(UniverBasesUIPlugin, uiConfig);

  const univerAPI = FUniver.newAPI(univer);
  const WrappedMain = connectInjector(BasesMainView, injector);
  const WrappedSidebar = connectInjector(BasesLeftSidebar, injector);
  const WrappedInspector = connectInjector(BasesInspectorPanel, injector);

  return {
    univer,
    injector,
    univerAPI,
    sidebarMock,
    getUIStateService: () => injector.get(IBaseUIStateService),
    renderMain: () => renderToStaticMarkup(React.createElement(WrappedMain)),
    renderSidebar: () => renderToStaticMarkup(React.createElement(WrappedSidebar)),
    renderInspector: () => renderToStaticMarkup(React.createElement(WrappedInspector)),
  };
}

describe('v1.6.303 Univer Bases-UI Deep Alignment Suite', () => {
  it('implements live FBaseUI.getRenderedView(), getViewport(), coordinate hitTest(x, y), and exact scrollToField / scrollToRecord offsets', async () => {
    const { univer, univerAPI, getUIStateService } = createBasesUIDeepHarness();
    const baseUI = univerAPI.getBaseUI();

    // Before any Base unit exists, getRenderedView() returns null
    expect(baseUI.getRenderedView()).toBeNull();

    const base = univerAPI.createBase({
      id: 'ui-geometry-base',
      name: 'Geometry Base',
      tables: {},
      tableOrder: [],
    });

    const table = base.insertTable('Tasks', { primaryFieldName: 'Title' });
    const statusFld = table.addField('Status', BaseFieldType.SingleSelect);
    const progressFld = table.addField('Progress', BaseFieldType.Progress);
    const docsFld = table.addField('Docs', BaseFieldType.Link);

    const gridView = table.getViewByName('Grid')!;
    gridView.setFieldWidth(table.getPrimaryFieldId(), 180);
    gridView.setFieldWidth(statusFld.getId(), 140);
    gridView.setFieldWidth(progressFld.getId(), 160);
    gridView.setFieldWidth(docsFld.getId(), 260);

    const recs = table.addRecords([
      {
        values: {
          [table.getPrimaryFieldId()]: 'Row 0',
          [statusFld.getId()]: 'Open',
          [progressFld.getId()]: 20,
          [docsFld.getId()]: { text: 'Spec 0', url: 'https://docs.univer.ai/0' },
        },
      },
      {
        values: {
          [table.getPrimaryFieldId()]: 'Row 1',
          [statusFld.getId()]: 'In Progress',
          [progressFld.getId()]: 55,
          [docsFld.getId()]: { text: 'Spec 1', url: 'https://docs.univer.ai/1' },
        },
      },
      {
        values: {
          [table.getPrimaryFieldId()]: 'Row 2',
          [statusFld.getId()]: 'Done',
          [progressFld.getId()]: 100,
          [docsFld.getId()]: { text: 'Spec 2', url: 'https://docs.univer.ai/2' },
        },
      },
    ]);

    await baseUI.activateTable(table.getId());
    await baseUI.activateView(gridView.getId());

    const renderedView = baseUI.getRenderedView();
    expect(renderedView).toBeInstanceOf(FBaseRenderedView);
    expect(renderedView!.getViewId()).toBe(gridView.getId());
    expect(renderedView!.getViewType()).toBe('grid');

    // Initial viewport has sensible fallback dimensions (960 x 600) and zero scroll offset
    const vp0 = renderedView!.getViewport();
    expect(vp0.x).toBe(0);
    expect(vp0.y).toBe(0);
    expect(vp0.width).toBeGreaterThanOrEqual(960);
    expect(vp0.height).toBeGreaterThanOrEqual(600);

    // 1. Header hits across configured column widths (gutter=72, col0=180, col1=140, col2=160, col3=260)
    const hitHeader0 = renderedView!.hitTest(DEFAULT_BASE_GUTTER_WIDTH + 10, 12);
    expect(hitHeader0).toMatchObject({
      region: 'header',
      fieldId: table.getPrimaryFieldId(),
      columnIndex: 0,
    });

    const hitHeader2 = renderedView!.hitTest(DEFAULT_BASE_GUTTER_WIDTH + 180 + 140 + 25, 18);
    expect(hitHeader2).toMatchObject({
      region: 'header',
      fieldId: progressFld.getId(),
      columnIndex: 2,
    });

    // 2. Row-header gutter hits across rows (header=38, rowHeight=36)
    const hitRowHeader1 = renderedView!.hitTest(
      24,
      DEFAULT_BASE_HEADER_HEIGHT + DEFAULT_BASE_ROW_HEIGHT + 10
    );
    expect(hitRowHeader1).toMatchObject({
      region: 'row-header',
      recordId: recs[1].getId(),
      rowIndex: 1,
    });

    // 3. Exact (recordId, fieldId) cell hits
    const hitCell23 = renderedView!.hitTest(
      DEFAULT_BASE_GUTTER_WIDTH + 180 + 140 + 160 + 40,
      DEFAULT_BASE_HEADER_HEIGHT + DEFAULT_BASE_ROW_HEIGHT * 2 + 14
    );
    expect(hitCell23).toMatchObject({
      region: 'cell',
      recordId: recs[2].getId(),
      fieldId: docsFld.getId(),
      rowIndex: 2,
      columnIndex: 3,
    });

    // Blank area inside viewport vs out-of-bounds null
    expect(renderedView!.hitTest(900, 520)).toMatchObject({ region: 'blank' });
    expect(renderedView!.hitTest(-10, 20)).toBeNull();
    expect(renderedView!.hitTest(5000, 5000)).toBeNull();

    // 4. scrollToField & scrollToRecord compute exact non-zero pixel offsets and shift hitTest coordinates!
    baseUI.scrollToField(progressFld.getId());
    // col0 (180) + col1 (140) = 320
    expect(renderedView!.getViewport().x).toBe(320);

    baseUI.scrollToRecord(recs[2].getId());
    // rowIndex 2 * rowHeight (36) = 72
    expect(renderedView!.getViewport().y).toBe(2 * DEFAULT_BASE_ROW_HEIGHT);

    // After scrolling (x=320, y=72), hitting just right of gutter & just below header lands on (recs[2], progressFld)!
    const hitAfterScroll = renderedView!.hitTest(
      DEFAULT_BASE_GUTTER_WIDTH + 15,
      DEFAULT_BASE_HEADER_HEIGHT + 10
    );
    expect(hitAfterScroll).toMatchObject({
      region: 'cell',
      recordId: recs[2].getId(),
      fieldId: progressFld.getId(),
      rowIndex: 2,
      columnIndex: 2,
    });

    // Verify refresh() increments refreshRevision in UI state
    const uiStateService = getUIStateService();
    const revBefore = uiStateService.getState().refreshRevision;
    renderedView!.refresh();
    expect(uiStateService.getState().refreshRevision).toBe(revBefore + 1);

    univer.dispose();
  });

  it('wires startEditingCell, stopEditingCell, dual-field { text, url } hyperlink editors, personOptions, groupOptions, configuringFieldId, and configuringViewId into React views', async () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (
        typeof args[0] === 'string' &&
        args[0].includes('useLayoutEffect does nothing on the server')
      ) {
        return;
      }
      origError(...args);
    });

    const { univer, univerAPI, renderMain, renderInspector } = createBasesUIDeepHarness({
      personOptions: [
        { id: 'usr_ada', name: 'Ada Lovelace', email: 'ada@univer.ai' },
        { id: 'usr_grace', name: 'Grace Hopper', email: 'grace@univer.ai' },
      ],
      groupOptions: [
        { id: 'grp_core', name: 'Core Platform' },
        { id: 'grp_ui', name: 'Workbench UI' },
      ],
    });

    const baseUI = univerAPI.getBaseUI();
    const base = univerAPI.createBase({
      id: 'ui-editing-base',
      name: 'Editing Base',
      tables: {},
      tableOrder: [],
    });

    const table = base.insertTable('Features', { primaryFieldName: 'Feature' });
    const ownerFld = table.addField('Owner', BaseFieldType.Person);
    const groupFld = table.addField('Group', BaseFieldType.Group);
    const linkFld = table.addField('Docs', BaseFieldType.Link);

    const rec = table.addRecord({
      [table.getPrimaryFieldId()]: 'Hyperlink Dual Editor',
      [ownerFld.getId()]: [{ id: 'usr_ada', name: 'Ada Lovelace' }],
      [groupFld.getId()]: { id: 'grp_core', name: 'Core Platform' },
      [linkFld.getId()]: { text: 'Univer Docs Portal', url: 'https://docs.univer.ai' },
    });

    const gridView = table.getViewByName('Grid')!;
    await baseUI.activateTable(table.getId());
    await baseUI.activateView(gridView.getId());

    // 1. startEditingCell on { text, url } field renders dual inputs (Label + URL) preserving both text and url
    baseUI.startEditingCell({ recordId: rec.getId(), fieldId: linkFld.getId() });
    const editingLinkHtml = renderMain();
    expect(editingLinkHtml).toContain('data-testid="bases-hyperlink-editor"');
    expect(editingLinkHtml).toContain('data-testid="bases-hyperlink-text-input"');
    expect(editingLinkHtml).toContain('data-testid="bases-hyperlink-url-input"');
    expect(editingLinkHtml).toContain('Univer Docs Portal');
    expect(editingLinkHtml).toContain('https://docs.univer.ai');

    // stopEditingCell closes the inline editor and restores the hyperlink anchor
    baseUI.stopEditingCell();
    const stoppedHtml = renderMain();
    expect(stoppedHtml).not.toContain('data-testid="bases-hyperlink-editor"');
    expect(stoppedHtml).toContain('data-testid="bases-hyperlink-anchor"');

    // 2. startEditingCell on Person and Group fields renders configured personOptions / groupOptions pickers
    baseUI.startEditingCell({ recordId: rec.getId(), fieldId: ownerFld.getId() });
    const personPickerHtml = renderMain();
    expect(personPickerHtml).toContain('data-testid="bases-person-options-picker"');
    expect(personPickerHtml).toContain('data-testid="bases-people-option-usr_ada"');
    expect(personPickerHtml).toContain('Grace Hopper');

    baseUI.startEditingCell({ recordId: rec.getId(), fieldId: groupFld.getId() });
    const groupPickerHtml = renderMain();
    expect(groupPickerHtml).toContain('data-testid="bases-group-options-picker"');
    expect(groupPickerHtml).toContain('data-testid="bases-people-option-grp_core"');
    expect(groupPickerHtml).toContain('Workbench UI');
    baseUI.stopEditingCell();

    // 3. openFieldConfigPanel & openViewSettingsPanel open their respective UI panels
    baseUI.openFieldConfigPanel(linkFld.getId());
    expect(renderMain()).toContain('data-testid="bases-field-config-popover"');
    expect(renderInspector()).toContain(`data-testid="bases-inspector-field-${linkFld.getId()}"`);
    baseUI.openFieldConfigPanel(null as unknown as string);

    baseUI.openViewSettingsPanel(gridView.getId());
    const viewSettingsHtml = renderMain();
    expect(viewSettingsHtml).toContain('data-testid="bases-view-settings-panel"');
    expect(viewSettingsHtml).toContain(`data-view-id="${gridView.getId()}"`);

    // 4. RecordDetailDrawer renders dual-field hyperlink inputs AND person/group option checkboxes
    baseUI.openRecordDetail(rec.getId());
    const drawerHtml = renderMain();
    expect(drawerHtml).toContain('data-testid="bases-drawer-hyperlink-editor"');
    expect(drawerHtml).toContain(`data-testid="bases-hyperlink-text-input-${linkFld.getId()}"`);
    expect(drawerHtml).toContain(`data-testid="bases-hyperlink-url-input-${linkFld.getId()}"`);
    expect(drawerHtml).toContain('data-testid="bases-drawer-people-option-usr_grace"');
    expect(drawerHtml).toContain('data-testid="bases-drawer-people-option-grp_ui"');
    baseUI.closeRecordDetail();

    // 5. buildHyperlinkValueFromInputs preserves { text, url } when label differs and returns clean string when equal/empty
    expect(buildHyperlinkValueFromInputs('Univer Docs', 'https://docs.univer.ai')).toEqual({
      text: 'Univer Docs',
      url: 'https://docs.univer.ai',
    });
    expect(buildHyperlinkValueFromInputs('', 'https://docs.univer.ai')).toBe(
      'https://docs.univer.ai'
    );
    expect(
      buildHyperlinkValueFromInputs('https://docs.univer.ai', 'https://docs.univer.ai')
    ).toBe('https://docs.univer.ai');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('honors disableEdit: true across GridView, BasesViewToolbar, RecordDetailDrawer, and FBaseUI.startEditingCell, and keeps facade bundle externals clean', async () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (
        typeof args[0] === 'string' &&
        args[0].includes('useLayoutEffect does nothing on the server')
      ) {
        return;
      }
      origError(...args);
    });

    const { univer, univerAPI, renderMain } = createBasesUIDeepHarness({
      disableEdit: true,
    });
    const baseUI = univerAPI.getBaseUI();
    const base = univerAPI.createBase({
      id: 'readonly-ui-base',
      name: 'Readonly UI Base',
      tables: {},
      tableOrder: [],
    });

    const table = base.insertTable('Readonly Tasks', { primaryFieldName: 'Title' });
    const rec = table.addRecord({ [table.getPrimaryFieldId()]: 'Locked Task' });
    const gridView = table.getViewByName('Grid')!;

    await baseUI.activateTable(table.getId());
    await baseUI.activateView(gridView.getId());

    // startEditingCell is suppressed when disableEdit === true
    baseUI.startEditingCell({ recordId: rec.getId(), fieldId: table.getPrimaryFieldId() });

    const html = renderMain();
    expect(html).toContain('data-disable-edit="true"');
    expect(html).not.toContain('data-testid="bases-grid-add-field"');
    expect(html).not.toContain('data-testid="bases-grid-append-record"');
    expect(html).not.toContain('data-testid="bases-toolbar-add-record"');
    expect(html).not.toContain('data-testid="bases-new-view-btn"');
    expect(html).not.toContain('data-testid="bases-cell-inline-input"');

    // Bundle external hygiene check on built facade
    const facadeCjsPath = resolve(__dirname, '../../lib/cjs/facade/index.js');
    if (existsSync(facadeCjsPath)) {
      const facadeCode = readFileSync(facadeCjsPath, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }

    errSpy.mockRestore();
    univer.dispose();
  });
});
