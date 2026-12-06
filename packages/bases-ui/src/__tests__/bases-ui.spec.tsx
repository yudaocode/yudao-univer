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
  AddBaseDashboardWidgetCommand,
  AddBaseRecordCommentCommand,
  type BaseUnitModel,
  createSampleProjectBaseData,
  IBaseSelectionService,
  type IBaseRecordComment,
  type IBaseUnitData,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  SetActiveBaseViewCommand,
  SetBaseWorkspaceModeCommand,
  UniverBasesPlugin,
  UpdateBaseDashboardWidgetCommand,
  UpdateBaseDetailLayoutCommand,
  UpdateBaseViewCommand,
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

  it('renders 8th Hierarchical List View, Visual Automation Builder Modal, Conditional Form Fields & 2-Column Sectioned Record Detail Drawer via SSR', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const { univer, injector, commandService, selectionService } =
      createHeadlessBasesUIHarness();

    const ConnectedMain = connectInjector(BasesMainView, injector);
    const ConnectedModals = connectInjector(BasesModalsHost, injector);
    const ConnectedInspector = connectInjector(BasesInspectorPanel, injector);

    // 1. Hierarchical List View ('list')
    expect(
      commandService.syncExecuteCommand(SwitchBaseViewTypeOperation.id, {
        viewType: 'list',
      })
    ).toBe(true);
    const listHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(listHtml).toContain('data-testid="bases-list-view"');
    expect(listHtml).toContain('data-testid="bases-view-tab-list"');
    expect(listHtml).toContain('data-testid="bases-list-row-rec_task_1"');
    expect(listHtml).toContain('data-depth="1"');
    expect(listHtml).toContain('data-depth="2"');
    expect(listHtml).toContain('data-testid="bases-list-add-child-rec_task_1"');

    // 2. Visual Automation Builder Modal & Inspector Controls
    const inspectorHtml = renderToStaticMarkup(React.createElement(ConnectedInspector));
    expect(inspectorHtml).toContain('data-testid="bases-new-automation-btn"');
    expect(inspectorHtml).toContain('新建自动化流程');
    expect(inspectorHtml).toContain('立即试运行');
    expect(inspectorHtml).toContain('data-testid="bases-inspector-logs"');

    selectionService.openAutomationBuilder(null);
    const autoModalHtml = renderToStaticMarkup(React.createElement(ConnectedModals));
    expect(autoModalHtml).toContain('data-testid="bases-automation-builder-modal"');
    expect(autoModalHtml).toContain('data-testid="bases-auto-trigger-select"');
    expect(autoModalHtml).toContain('If/Else 分支');
    expect(autoModalHtml).toContain('新建关联记录');
    expect(autoModalHtml).toContain('发送 Webhook');
    selectionService.openModal(null);

    // 3. Conditional Form Field Visibility in FormView
    expect(
      commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
        patch: {
          formConfig: {
            title: '条件显隐测试表单',
            fields: [
              { fieldId: 'fld_task_title', visible: true, required: true, label: '任务标题' },
              { fieldId: 'fld_task_status', visible: true, required: true, label: '任务状态' },
              {
                fieldId: 'fld_task_email',
                visible: true,
                required: false,
                conditionalRequired: true,
                label: '代码评审通知邮箱',
                visibleWhen: [
                  {
                    id: 'cond_rev',
                    fieldId: 'fld_task_status',
                    operator: 'is',
                    value: '代码评审',
                  },
                ],
              },
            ],
          },
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_form',
      })
    ).toBe(true);
    const condFormHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(condFormHtml).toContain('data-testid="bases-form-field-fld_task_title"');
    // Hidden initially because fld_task_status is empty (not '代码评审')
    expect(condFormHtml).not.toContain('data-testid="bases-form-field-fld_task_email"');

    // 4. Custom 2-Column Multi-Section Record Detail Drawer
    expect(
      commandService.syncExecuteCommand(UpdateBaseDetailLayoutCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        detailLayout: {
          columns: 2,
          sections: [
            {
              id: 'sec_core',
              title: '基础任务信息分组',
              fieldIds: ['fld_task_title', 'fld_task_status'],
            },
            {
              id: 'sec_time',
              title: '排期与核算分组',
              fieldIds: ['fld_task_start', 'fld_task_end', 'fld_task_hours'],
            },
          ],
        },
      })
    ).toBe(true);
    selectionService.openRecordDrawer('rec_task_1');
    const twoColDrawerHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(twoColDrawerHtml).toContain('data-columns="2"');
    expect(twoColDrawerHtml).toContain('is-two-columns');
    expect(twoColDrawerHtml).toContain('基础任务信息分组');
    expect(twoColDrawerHtml).toContain('排期与核算分组');
    expect(twoColDrawerHtml).toContain('data-testid="bases-detail-add-section-btn"');

    errSpy.mockRestore();
    univer.dispose();
  });

  it('renders 9th Pivot View, 12-Column Dashboard 2.0 (with interactive tableFilter, formulaShape & pivotChart), Record Thread Comments & Print/PDF Toolbar via SSR', () => {
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    const { univer, injector, commandService, selectionService } =
      createHeadlessBasesUIHarness();

    const ConnectedMain = connectInjector(BasesMainView, injector);
    const ConnectedModals = connectInjector(BasesModalsHost, injector);

    // 1. Verify Print & Export PDF toolbar buttons + Grid comment count badge on rec_task_1
    const initialGridHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(initialGridHtml).toContain('data-testid="bases-print-btn"');
    expect(initialGridHtml).toContain('data-testid="bases-export-pdf-btn"');
    expect(initialGridHtml).toContain('data-testid="bases-record-comment-badge-rec_task_1"');

    // 2. Switch to 9th View Type: Pivot View ('pivot')
    expect(
      commandService.syncExecuteCommand(SwitchBaseViewTypeOperation.id, {
        viewType: 'pivot',
      })
    ).toBe(true);
    const pivotHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(pivotHtml).toContain('data-testid="bases-pivot-view"');
    expect(pivotHtml).toContain('data-testid="bases-pivot-chart-container"');
    expect(pivotHtml).toContain('data-testid="bases-pivot-matrix-table"');
    expect(pivotHtml).toContain('data-testid="bases-pivot-grand-total-row"');
    expect(pivotHtml).toContain('图表+表格');
    expect(pivotHtml).toContain('136');

    // 3. 12-Column Dashboard 2.0 with global tableFilter, formulaShape, pivotChart & text cards
    let filterWid = '';
    expect(
      commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
        unitId: 'ui-base-1',
        widget: {
          title: '状态联动筛选器',
          type: 'tableFilter',
          tableId: 'tbl_tasks',
          filterFieldId: 'fld_task_status',
          selectedFilterValue: '',
          layout: { column: 0, row: 0, columnSpan: 12, rowSpan: 2 },
        },
        onCreated: (wid: string) => {
          filterWid = wid;
        },
      })
    ).toBe(true);

    let formulaWid = '';
    expect(
      commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
        unitId: 'ui-base-1',
        widget: {
          title: '已完成任务数公式卡',
          type: 'formulaShape',
          tableId: 'tbl_tasks',
          formulaExpression: 'COUNTIF({任务状态}, "已完成")',
          layout: { column: 0, row: 2, columnSpan: 4, rowSpan: 3 },
        },
        onCreated: (wid: string) => {
          formulaWid = wid;
        },
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
        unitId: 'ui-base-1',
        widget: {
          title: '看板透视图组件',
          type: 'pivotChart',
          tableId: 'tbl_tasks',
          layout: { column: 4, row: 2, columnSpan: 8, rowSpan: 4 },
        },
      })
    ).toBe(true);

    const dashBeforeHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(dashBeforeHtml).toContain('data-testid="bases-dashboard-grid-12"');
    expect(dashBeforeHtml).toContain(`data-testid="bases-widget-filter-${filterWid}"`);
    expect(dashBeforeHtml).toContain(`data-testid="bases-widget-formula-${formulaWid}"`);
    expect(dashBeforeHtml).toContain('data-col-span="12"');
    expect(dashBeforeHtml).toContain('data-col-span="4"');

    // Apply interactive global filter -> selectedFilterValue = "进行中" -> COUNTIF({任务状态}, "已完成") becomes 0!
    expect(
      commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
        unitId: 'ui-base-1',
        widgetId: filterWid,
        patch: { selectedFilterValue: '进行中' },
      })
    ).toBe(true);
    const dashAfterHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(dashAfterHtml).toContain('样本 2 条');

    // 4. Record-Anchored Thread Comments inside RecordDetailDrawer + Kanban badge
    expect(
      commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        viewId: 'vw_task_kanban',
      })
    ).toBe(true);
    let newCmtId = '';
    expect(
      commandService.syncExecuteCommand(AddBaseRecordCommentCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        author: '陈嘉树',
        text: '@林知远 看板拖拽回归验证完成',
        onCreated: (c: IBaseRecordComment) => {
          newCmtId = c.id;
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(ReplyBaseRecordCommentCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        commentId: newCmtId,
        author: '林知远',
        text: '收到，感谢推进',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(ResolveBaseRecordCommentCommand.id, {
        unitId: 'ui-base-1',
        tableId: 'tbl_tasks',
        recordId: 'rec_task_2',
        commentId: newCmtId,
        resolved: true,
      })
    ).toBe(true);

    selectionService.openRecordDrawer('rec_task_2');
    const drawerWithCommentsHtml = renderToStaticMarkup(React.createElement(ConnectedMain));
    expect(drawerWithCommentsHtml).toContain('data-testid="bases-kanban-comment-badge-rec_task_2"');
    expect(drawerWithCommentsHtml).toContain('data-testid="bases-record-comments-panel"');
    expect(drawerWithCommentsHtml).toContain('data-testid="bases-comment-mentions-bar"');
    expect(drawerWithCommentsHtml).toContain(`data-testid="bases-comment-item-${newCmtId}"`);
    expect(drawerWithCommentsHtml).toContain(`data-testid="bases-comment-resolved-badge-${newCmtId}"`);
    expect(drawerWithCommentsHtml).toContain('收到，感谢推进');

    // 5. Export Modal includes PDF & Print HTML cards
    selectionService.openModal('export');
    const exportModalHtml = renderToStaticMarkup(React.createElement(ConnectedModals));
    expect(exportModalHtml).toContain('data-testid="bases-export-modal-pdf"');
    expect(exportModalHtml).toContain('data-testid="bases-export-modal-html"');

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
