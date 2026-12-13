import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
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
import { BaseConditionalColorOperator, BaseConditionalColorTarget, UniverBasesPlugin } from '@yudaocode/univer-bases';
import BasesEnUS from '@yudaocode/univer-bases/locale/en-US';
import '@yudaocode/univer-bases/facade';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { FBaseRenderedView } from '../facade';
import {
  BasesLeftSidebar,
  BasesMainView,
  getBaseTableNameErrorMessage,
  UniverBasesUIPlugin,
  waitForBaseCanvasImages,
} from '../index';
import BasesUIEnUS from '../locale/en-US';

function createBasesUIHarness(uiConfig?: ConstructorParameters<typeof UniverBasesUIPlugin>[0]) {
  const univer = new Univer({
    locale: LocaleType.EN_US,
    locales: {
      [LocaleType.EN_US]: mergeLocales(BasesEnUS, BasesUIEnUS),
    },
  });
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

  return {
    univer,
    injector,
    univerAPI,
    sidebarMock,
    renderMain: () => renderToStaticMarkup(React.createElement(WrappedMain)),
    renderSidebar: () => renderToStaticMarkup(React.createElement(WrappedSidebar)),
  };
}

describe('Univer Bases-UI Pro 1.6.3 Facade & View Parity Suite', () => {
  it('supports FBaseUI 24-method facade, FBaseRenderedView, and renders bases.tsx views cleanly', async () => {
    const { univer, univerAPI, sidebarMock, renderMain, renderSidebar } = createBasesUIHarness({
      personOptions: [{ id: 'u1', name: 'Ada Lovelace' }],
      groupOptions: [{ id: 'g1', name: 'Core Platform' }],
    });

    const base = univerAPI.createBase({
      id: 'ui-tour-base',
      name: 'UI Tour',
      tables: {},
      tableOrder: [],
    });

    const baseUI = univerAPI.getBaseUI();
    expect(baseUI.getPersonOptions()).toEqual([{ id: 'u1', name: 'Ada Lovelace' }]);
    expect(baseUI.getGroupOptions()).toEqual([{ id: 'g1', name: 'Core Platform' }]);

    baseUI.setPersonOptions([{ id: 'u2', name: 'Grace Hopper' }]);
    baseUI.setGroupOptions([{ id: 'g2', name: 'Bases Team' }]);
    expect(baseUI.getPersonOptions()[0].name).toBe('Grace Hopper');
    expect(baseUI.getGroupOptions()[0].name).toBe('Bases Team');

    const table = base.insertTable('Explore Bases', { primaryFieldName: 'Feature' });
    const status = table.addField('Status', univerAPI.Enum.BaseFieldType.SingleSelect, {
      field: {
        config: {
          options: [
            { id: 'explore', name: 'Explore', color: '#2563eb' },
            { id: 'done', name: 'Done', color: '#059669' },
          ],
        },
      },
    });
    const progress = table.addField('Progress', univerAPI.Enum.BaseFieldType.Progress);
    const start = table.addField('Start', univerAPI.Enum.BaseFieldType.Date);
    const finish = table.addField('Finish', univerAPI.Enum.BaseFieldType.Date);
    const planStart = table.addField('Plan Start', univerAPI.Enum.BaseFieldType.Date);
    const planFinish = table.addField('Plan Finish', univerAPI.Enum.BaseFieldType.Date);
    const docs = table.addField('Docs', univerAPI.Enum.BaseFieldType.Link);
    const cover = table.addField('Cover', univerAPI.Enum.BaseFieldType.Attachment);

    const rec = table.addRecord({
      [table.getPrimaryFieldId()]: 'Interactive Tour',
      [status.getId()]: 'explore',
      [progress.getId()]: 75,
      [start.getId()]: Date.UTC(2026, 3, 7),
      [finish.getId()]: Date.UTC(2026, 3, 9),
      [planStart.getId()]: Date.UTC(2026, 3, 6),
      [planFinish.getId()]: Date.UTC(2026, 3, 8),
      [docs.getId()]: { text: 'Univer documentation', url: 'https://docs.univer.ai' },
      [cover.getId()]: [{ id: 'att1', name: 'cover.png', source: 'https://docs.univer.ai/cover.png' }],
    });

    const gridView = table.getViewByName('Grid')!;
    gridView.setFieldWidth(docs.getId(), 260);
    gridView.addConditionalColorRule({
      fieldId: progress.getId(),
      operator: BaseConditionalColorOperator.GREATER_THAN,
      operand: 50,
      target: BaseConditionalColorTarget.CELL,
      color: '#dbeafe',
    });

    const kanbanView = table.createView('Feature board', univerAPI.Enum.BaseViewType.Kanban, {
      view: {
        config: {
          groupFieldId: status.getId(),
          card: {
            titleFieldId: table.getPrimaryFieldId(),
            fieldIds: [progress.getId(), docs.getId()],
          },
        },
      },
    });
    const calView = table.createView('Tour calendar', univerAPI.Enum.BaseViewType.Calendar, {
      view: {
        config: {
          startDateFieldId: start.getId(),
          endDateFieldId: finish.getId(),
          titleFieldId: table.getPrimaryFieldId(),
        },
      },
    });
    const ganttView = table.createView('Tour timeline', univerAPI.Enum.BaseViewType.Gantt, {
      view: {
        config: {
          startDateFieldId: start.getId(),
          endDateFieldId: finish.getId(),
          progressFieldId: progress.getId(),
          scale: 'week',
          showPlanComparison: true,
          planStartDateFieldId: planStart.getId(),
          planEndDateFieldId: planFinish.getId(),
        },
      },
    });
    const galleryView = table.createView('Feature gallery', univerAPI.Enum.BaseViewType.Gallery, {
      view: {
        config: {
          coverFieldId: cover.getId(),
          cardSize: 'large',
          card: {
            titleFieldId: table.getPrimaryFieldId(),
            fieldIds: [progress.getId(), docs.getId()],
          },
        },
      },
    });

    // 1. Grid SSR render with Progress bar + { text, url } hyperlink + conditional cell background
    await baseUI.activateTable(table.getId());
    await baseUI.activateView(gridView.getId());
    expect(baseUI.getActiveTableId()).toBe(table.getId());
    expect(baseUI.getActiveViewId()).toBe(gridView.getId());

    const gridHtml = renderMain();
    expect(gridHtml).toContain('data-testid="bases-progress-bar"');
    expect(gridHtml).toContain('data-testid="bases-hyperlink-anchor"');
    expect(gridHtml).toContain('https://docs.univer.ai');
    expect(gridHtml).toContain('Univer documentation');
    expect(gridHtml).toContain('width:260px');

    // 2. Kanban SSR render
    await baseUI.activateView(kanbanView.getId());
    const kanbanHtml = renderMain();
    expect(kanbanHtml).toContain('data-testid="bases-kanban-view"');
    expect(kanbanHtml).toContain('Interactive Tour');
    expect(kanbanHtml).toContain('data-testid="bases-progress-bar"');

    // 3. Calendar SSR render with numeric UTC epoch ms dates
    await baseUI.activateView(calView.getId());
    const calHtml = renderMain();
    expect(calHtml).toContain('data-testid="bases-calendar-day-2026-04-07"');
    expect(calHtml).toContain('Interactive Tour');

    // 4. Gantt SSR render with planned vs actual baseline comparison bar
    await baseUI.activateView(ganttView.getId());
    const ganttHtml = renderMain();
    expect(ganttHtml).toContain(`data-testid="bases-gantt-plan-bar-${rec.getId()}"`);

    // 5. Gallery SSR render with attachment cover image & cardSize="large"
    await baseUI.activateView(galleryView.getId());
    const galleryHtml = renderMain();
    expect(galleryHtml).toContain('data-card-size="large"');
    expect(galleryHtml).toContain('https://docs.univer.ai/cover.png');

    // 6. Left/Right sidebars, Record detail, Draft record detail, Selection & Cell editing
    expect(renderSidebar()).toContain('data-testid="bases-left-sidebar"');
    baseUI.closeLeftSidebar();
    expect(renderSidebar()).toBe('');
    baseUI.openLeftSidebar();
    expect(renderSidebar()).toContain('data-testid="bases-left-sidebar"');

    baseUI.openRightSidebar();
    expect(sidebarMock.open).toHaveBeenCalledTimes(1);
    baseUI.closeRightSidebar();
    expect(sidebarMock.close).toHaveBeenCalledTimes(1);

    baseUI.openDraftRecordDetail({ [table.getPrimaryFieldId()]: 'Draft Feature' });
    expect(renderMain()).toContain('Draft Feature');
    baseUI.closeRecordDetail();

    baseUI.openRecordDetail(rec.getId());
    expect(renderMain()).toContain('data-testid="bases-record-detail-drawer"');
    baseUI.closeRecordDetail();

    baseUI.openFieldConfigPanel(progress.getId());
    baseUI.openViewSettingsPanel(gridView.getId());
    baseUI.scrollToField(progress.getId(), { x: 120, y: 0 });
    baseUI.scrollToRecord(rec.getId(), { x: 0, y: 240 });

    baseUI.startEditingCell({ recordId: rec.getId(), fieldId: docs.getId() });
    expect(baseUI.getSelection()?.recordId).toBe(rec.getId());
    baseUI.stopEditingCell();
    baseUI.setSelection(null);
    expect(baseUI.getSelection()).toBeNull();
    const liveRenderedView = baseUI.getRenderedView();
    expect(liveRenderedView).toBeInstanceOf(FBaseRenderedView);
    expect(liveRenderedView?.getViewId()).toBe(galleryView.getId());
    expect(liveRenderedView?.getViewType()).toBe('gallery');

    // FBaseRenderedView API contract
    const renderedView = new FBaseRenderedView(gridView.getId(), 'grid');
    expect(renderedView.getViewId()).toBe(gridView.getId());
    expect(renderedView.getViewType()).toBe('grid');
    expect(renderedView.getViewport()).toEqual({ x: 0, y: 0, width: 0, height: 0 });
    expect(renderedView.hitTest(10, 10)).toBeNull();
    renderedView.refresh();

    univer.dispose();
  });

  it('validates table name error messages and canvas image waiting helper', async () => {
    expect(getBaseTableNameErrorMessage('Valid Name', ['Other'])).toBeNull();
    expect(getBaseTableNameErrorMessage('')).toContain('empty');
    expect(getBaseTableNameErrorMessage('A'.repeat(32))).toContain('31');
    expect(getBaseTableNameErrorMessage("'Quoted'")).toContain('apostrophe');
    expect(getBaseTableNameErrorMessage('Bad/Name')).toContain(': \\ / ? * [ ]');
    expect(getBaseTableNameErrorMessage('Orders', ['orders'])).toContain('already exists');

    await expect(waitForBaseCanvasImages(null, 50)).resolves.toBeUndefined();
  });
});
