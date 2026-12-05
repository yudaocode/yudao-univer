import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import {
  BuiltInUIPart,
  ComponentManager,
  connectInjector,
  IconManager,
  IMenuManagerService,
  ISidebarService,
  IUIPartsService,
  MenuManagerService,
  UIPartsService,
} from '@univerjs/ui';
import {
  type BaseUnitModel,
  createSampleProjectBaseData,
  IBaseSelectionService,
  type IBaseUnitData,
  SetActiveBaseViewCommand,
  SetBaseWorkspaceModeCommand,
  UniverBasesPlugin,
} from '@yudaocode/univer-bases';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  BASE_INSPECTOR_SIDEBAR_ID,
  BasesInspectorPanel,
  BasesLeftSidebar,
  BasesMainView,
  BasesModalsHost,
  BasesStatusBar,
  LoadBasePresetOperation,
  OpenBaseModalOperation,
  SwitchBaseViewTypeOperation,
  ToggleBaseInspectorOperation,
  UniverBasesUIPlugin,
} from '../index';
import enUS from '../locale/en-US';
import zhCN from '../locale/zh-CN';

function collectSourceFiles(dir: string): string[] {
  const results: string[] = [];
  for (const entry of readdirSync(dir)) {
    if (entry === 'node_modules' || entry === 'lib' || entry === '__tests__') continue;
    const full = join(dir, entry);
    const st = statSync(full);
    if (st.isDirectory()) {
      results.push(...collectSourceFiles(full));
    } else if (/\.(ts|tsx|css|md)$/.test(entry)) {
      results.push(...[full]);
    }
  }
  return results;
}

function createHeadlessBasesUIHarness() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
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
  univer.registerPlugin(UniverBasesUIPlugin);

  const instanceService = injector.get(IUniverInstanceService);
  const unit = instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
    UniverInstanceType.UNIVER_BASE,
    createSampleProjectBaseData({ id: 'ui-base-1' })
  );

  return {
    univer,
    injector,
    unit,
    sidebarMock,
    commandService: injector.get(ICommandService),
    uiPartsService: injector.get(IUIPartsService),
    selectionService: injector.get(IBaseSelectionService),
    localeService: injector.get(LocaleService),
  };
}

describe('@yudaocode/univer-bases-ui workbench integration, SSR rendering across all views & hygiene', () => {
  it('registers UniverBasesUIPlugin workbench parts, inspector sidebar, locales, and Ribbon menus on UNIVER_BASE creation', () => {
    const { univer, uiPartsService, commandService, sidebarMock, localeService } =
      createHeadlessBasesUIHarness();

    expect(UniverBasesUIPlugin.type).toBe(UniverInstanceType.UNIVER_BASE);
    expect(uiPartsService.getComponents(BuiltInUIPart.LEFT_SIDEBAR).size).toBe(1);
    expect(uiPartsService.getComponents(BuiltInUIPart.CONTENT).size).toBe(1);
    expect(uiPartsService.getComponents(BuiltInUIPart.FOOTER).size).toBe(1);
    expect(uiPartsService.getComponents(BuiltInUIPart.GLOBAL).size).toBe(1);
    expect(localeService.t('bases.ribbon.ganttView')).toBe('甘特图');

    expect(commandService.syncExecuteCommand(ToggleBaseInspectorOperation.id)).toBe(true);
    expect(sidebarMock.open).toHaveBeenCalledTimes(1);
    expect(sidebarMock.options?.id).toBe(BASE_INSPECTOR_SIDEBAR_ID);

    expect(commandService.syncExecuteCommand(ToggleBaseInspectorOperation.id)).toBe(true);
    expect(sidebarMock.close).toHaveBeenCalledTimes(1);

    univer.dispose();
  });

  it('renders LeftSidebar, StatusBar, InspectorPanel, and Grid View (with sticky columns, barcode SVG & summary row) via SSR', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const { univer, injector } = createHeadlessBasesUIHarness();

    const ConnectedSidebar = connectInjector(BasesLeftSidebar, injector);
    const ConnectedMain = connectInjector(BasesMainView, injector);
    const ConnectedStatusBar = connectInjector(BasesStatusBar, injector);
    const ConnectedInspector = connectInjector(BasesInspectorPanel, injector);

    const sidebarHtml = renderToStaticMarkup(React.createElement(ConnectedSidebar));
    expect(sidebarHtml).toContain('data-testid="bases-left-sidebar"');
    expect(sidebarHtml).toContain('研发项目与里程碑管理');
    expect(sidebarHtml).toContain('冲刺任务明细');

    const statusHtml = renderToStaticMarkup(React.createElement(ConnectedStatusBar));
    expect(statusHtml).toContain('data-testid="bases-status-bar"');
    expect(statusHtml).toContain('共 5 条记录');

    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="bases-inspector-panel"');

    const gridHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(gridHtml).toContain('data-testid="bases-grid-view"');
    expect(gridHtml).toContain('data-testid="bases-grid-summary-row"');
    expect(gridHtml).toContain('双向关联字段与汇总透视内核');
    expect(gridHtml).toContain('TSK-2026-101');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders Kanban, Calendar, Gallery, Gantt (verifying SVG orthogonal dependency paths & milestones), Timeline, Form & Dashboard views via SSR', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const { univer, injector, unit, commandService, selectionService } =
      createHeadlessBasesUIHarness();

    const ConnectedMain = connectInjector(BasesMainView, injector);
    const ConnectedModals = connectInjector(BasesModalsHost, injector);

    // Kanban View
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_kanban',
      })
    ).toBe(true);
    const kanbanHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(kanbanHtml).toContain('data-testid="bases-kanban-view"');
    expect(kanbanHtml).toContain('添加卡片');

    // Calendar View
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_calendar',
      })
    ).toBe(true);
    const calendarHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(calendarHtml).toContain('data-testid="bases-calendar-view"');
    expect(calendarHtml).toContain('2026年 03月');

    // Gallery View
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_gallery',
      })
    ).toBe(true);
    const galleryHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(galleryHtml).toContain('data-testid="bases-gallery-view"');
    expect(galleryHtml).toContain('新增画廊卡片');

    // Gantt View (verifying SVG dependency arrows & milestone diamond)
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_gantt',
      })
    ).toBe(true);
    const ganttHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(ganttHtml).toContain('data-testid="bases-gantt-view"');
    expect(ganttHtml).toContain('data-testid="bases-gantt-deps-svg"');
    expect(ganttHtml).toContain('data-testid="bases-gantt-dep-path"');
    expect(ganttHtml).toMatch(/d="M \d+ \d+ L \d+ \d+/);
    expect(ganttHtml).toContain('data-testid="bases-gantt-milestone-rec_task_3"');

    // Timeline View
    expect(
      commandService.syncExecuteCommand(SwitchBaseViewTypeOperation.id, {
        viewType: 'timeline',
      })
    ).toBe(true);
    const timelineHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(timelineHtml).toContain('data-testid="bases-timeline-view"');

    // Form View
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
      })
    ).toBe(true);
    const formHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(formHtml).toContain('data-testid="bases-form-view"');
    expect(formHtml).toContain('研发冲刺需求与缺陷提报单');
    expect(formHtml).toContain('data-testid="bases-form-submit-btn"');

    // Dashboard View
    expect(
      commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
        unitId: 'ui-base-1',
        mode: 'dashboard',
      })
    ).toBe(true);
    const dashHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(dashHtml).toContain('data-testid="bases-dashboard-view"');
    expect(dashHtml).toContain('立项总预算规模');
    expect(dashHtml).toContain('<svg');

    // Record Detail Drawer & Modals Host
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_grid',
      })
    ).toBe(true);
    selectionService.openRecordDrawer('rec_task_1');
    expect(renderToStaticMarkup(React.createElement(ConnectedMain))).toContain(
      'data-testid="bases-record-detail-drawer"'
    );

    expect(
      commandService.syncExecuteCommand(OpenBaseModalOperation.id, { modal: 'import' })
    ).toBe(true);
    expect(renderToStaticMarkup(React.createElement(ConnectedModals))).toContain(
      'data-testid="bases-import-modal"'
    );

    expect(
      commandService.syncExecuteCommand(OpenBaseModalOperation.id, { modal: 'export' })
    ).toBe(true);
    expect(renderToStaticMarkup(React.createElement(ConnectedModals))).toContain(
      'data-testid="bases-export-modal"'
    );

    selectionService.openLinkPicker({
      tableId: 'tbl_tasks',
      recordId: 'rec_task_1',
      fieldId: 'fld_task_project',
      linkedTableId: 'tbl_projects',
      allowMultiple: false,
    });
    expect(renderToStaticMarkup(React.createElement(ConnectedModals))).toContain(
      'data-testid="bases-link-picker-modal"'
    );

    expect(
      commandService.syncExecuteCommand(LoadBasePresetOperation.id, { preset: 'crm' })
    ).toBe(true);
    expect(unit.getName()).toContain('政企客户');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('enforces locale parity and inline SVG icon hygiene (zero @univerjs/icons and zero raw emojis)', () => {
    expect(Object.keys(zhCN.bases)).toEqual(Object.keys(enUS.bases));
    expect(Object.keys(zhCN.bases.ribbon)).toEqual(Object.keys(enUS.bases.ribbon));
    expect(Object.keys(zhCN.bases.views)).toEqual(Object.keys(enUS.bases.views));

    const uiFiles = [
      ...collectSourceFiles(resolve(__dirname, '..')),
      resolve(__dirname, '../../README.md'),
    ];
    const emojiRegex = /\p{Extended_Pictographic}/u;

    for (const file of uiFiles) {
      const content = readFileSync(file, 'utf8');
      expect(content).not.toContain('@univerjs/icons');
      if (file.endsWith('.ts') || file.endsWith('.tsx')) {
        expect(emojiRegex.test(content)).toBe(false);
      }
    }
  });
});
