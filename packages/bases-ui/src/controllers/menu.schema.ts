import type { IAccessor } from '@univerjs/core';
import {
  type IMenuButtonItem,
  MenuItemType,
  type MenuSchemaType,
  RibbonInsertGroup,
  RibbonStartGroup,
  RibbonViewGroup,
} from '@univerjs/ui';
import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseTableCommand,
} from '@yudaocode/univer-bases';
import {
  OpenBaseModalOperation,
  SwitchBaseViewTypeOperation,
  ToggleBaseInspectorOperation,
} from '../operations/base-ui.operation';

function createMenuButton(config: {
  id: string;
  commandId?: string;
  title: string;
  label?: string;
  icon: string;
  params?: Record<string, unknown>;
}): (_accessor: IAccessor) => IMenuButtonItem {
  return () => ({
    id: config.id,
    commandId: config.commandId ?? config.id,
    type: MenuItemType.BUTTON,
    title: config.title,
    label: config.label,
    tooltip: config.title,
    icon: config.icon,
    params: config.params,
  });
}

export const basesMenuSchema: MenuSchemaType = {
  [RibbonStartGroup.FORMAT]: {
    ['bases-ui.menu.add-record']: {
      order: 1,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.add-record',
        commandId: AddBaseRecordCommand.id,
        title: 'bases.ribbon.addRecord',
        label: 'bases.ribbon.addRecord',
        icon: 'BasePlusIcon',
      }),
    },
    ['bases-ui.menu.add-field']: {
      order: 2,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.add-field',
        commandId: AddBaseFieldCommand.id,
        title: 'bases.ribbon.addField',
        label: 'bases.ribbon.addField',
        icon: 'BaseTableIcon',
        params: { name: '新增字段', type: 'text' },
      }),
    },
    ['bases-ui.menu.add-table']: {
      order: 3,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.add-table',
        commandId: AddBaseTableCommand.id,
        title: 'bases.ribbon.addTable',
        label: 'bases.ribbon.addTable',
        icon: 'BaseTableIcon',
      }),
    },
  },
  [RibbonStartGroup.OTHERS]: {
    ['bases-ui.menu.import']: {
      order: 1,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.import',
        commandId: OpenBaseModalOperation.id,
        title: 'bases.ribbon.importData',
        label: 'bases.ribbon.importData',
        icon: 'BaseUploadIcon',
        params: { modal: 'import' },
      }),
    },
    ['bases-ui.menu.export']: {
      order: 2,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.export',
        commandId: OpenBaseModalOperation.id,
        title: 'bases.ribbon.exportData',
        label: 'bases.ribbon.exportData',
        icon: 'BaseDownloadIcon',
        params: { modal: 'export' },
      }),
    },
    [ToggleBaseInspectorOperation.id]: {
      order: 3,
      menuItemFactory: createMenuButton({
        id: ToggleBaseInspectorOperation.id,
        title: 'bases.ribbon.inspector',
        label: 'bases.ribbon.inspector',
        icon: 'BaseInspectorIcon',
      }),
    },
  },
  [RibbonInsertGroup.EDIT]: {
    ['bases-ui.menu.insert-record']: {
      order: 1,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.insert-record',
        commandId: AddBaseRecordCommand.id,
        title: 'bases.ribbon.addRecord',
        label: 'bases.ribbon.addRecord',
        icon: 'BasePlusIcon',
      }),
    },
    ['bases-ui.menu.insert-table']: {
      order: 2,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.insert-table',
        commandId: AddBaseTableCommand.id,
        title: 'bases.ribbon.addTable',
        label: 'bases.ribbon.addTable',
        icon: 'BaseTableIcon',
      }),
    },
  },
  [RibbonViewGroup.DISPLAY]: {
    ['bases-ui.menu.view-grid']: {
      order: 1,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-grid',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.gridView',
        icon: 'BaseGridIcon',
        params: { viewType: 'grid' },
      }),
    },
    ['bases-ui.menu.view-list']: {
      order: 1.5,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-list',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.listView',
        icon: 'BaseListIcon',
        params: { viewType: 'list' },
      }),
    },
    ['bases-ui.menu.view-kanban']: {
      order: 2,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-kanban',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.kanbanView',
        icon: 'BaseKanbanIcon',
        params: { viewType: 'kanban' },
      }),
    },
    ['bases-ui.menu.view-calendar']: {
      order: 3,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-calendar',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.calendarView',
        icon: 'BaseCalendarIcon',
        params: { viewType: 'calendar' },
      }),
    },
    ['bases-ui.menu.view-gallery']: {
      order: 4,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-gallery',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.galleryView',
        icon: 'BaseGalleryIcon',
        params: { viewType: 'gallery' },
      }),
    },
    ['bases-ui.menu.view-gantt']: {
      order: 5,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-gantt',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.ganttView',
        icon: 'BaseGanttIcon',
        params: { viewType: 'gantt' },
      }),
    },
    ['bases-ui.menu.view-timeline']: {
      order: 6,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-timeline',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.timelineView',
        icon: 'BaseTimelineIcon',
        params: { viewType: 'timeline' },
      }),
    },
    ['bases-ui.menu.view-form']: {
      order: 7,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-form',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.formView',
        icon: 'BaseFormIcon',
        params: { viewType: 'form' },
      }),
    },
    ['bases-ui.menu.view-pivot']: {
      order: 7.5,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-pivot',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.pivotView',
        icon: 'BasePivotIcon',
        params: { viewType: 'pivot' },
      }),
    },
    ['bases-ui.menu.view-dashboard']: {
      order: 8,
      menuItemFactory: createMenuButton({
        id: 'bases-ui.menu.view-dashboard',
        commandId: SwitchBaseViewTypeOperation.id,
        title: 'bases.ribbon.dashboardView',
        icon: 'BaseDashboardIcon',
        params: { viewType: 'dashboard' },
      }),
    },
  },
};
