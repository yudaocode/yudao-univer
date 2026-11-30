import type { IAccessor } from '@univerjs/core';
import {
  type IMenuButtonItem,
  MenuItemType,
  type MenuSchemaType,
  RibbonPosition,
  RibbonStartGroup,
} from '@univerjs/ui';
import { map } from 'rxjs';
import {
  FillSheetSampleDatasetOperation,
  ImportSheetFileOperation,
  OpenSheetModalOperation,
  ToggleSheetInspectorOperation,
} from '../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../services/sheets-ui-feature.service';

const MENU_IMPORT_SHEET = 'yudao-sheets-ui.menu.import';
const MENU_EXPORT_SHEET = 'yudao-sheets-ui.menu.export';
const MENU_FILL_DATASET = 'yudao-sheets-ui.menu.fill-dataset';
const MENU_PRINT_PREVIEW = 'yudao-sheets-ui.menu.print-preview';
const MENU_TOGGLE_INSPECTOR = 'yudao-sheets-ui.menu.inspector';

function hideWhenDatasetDisabled(accessor: IAccessor) {
  return accessor.get(ISheetsUIFeatureService).features$.pipe(map((f) => !f.datasetBinding));
}

function hideWhenPrintDisabled(accessor: IAccessor) {
  return accessor.get(ISheetsUIFeatureService).features$.pipe(map((f) => !f.printTemplate));
}

function hideWhenAllFeaturesDisabled(accessor: IAccessor) {
  return accessor
    .get(ISheetsUIFeatureService)
    .features$.pipe(map((f) => !f.datasetBinding && !f.printTemplate));
}

export const yudaoSheetsMenuSchema: MenuSchemaType = {
  [RibbonPosition.START]: {
    [RibbonStartGroup.OTHERS]: {
      [MENU_IMPORT_SHEET]: {
        order: 10,
        gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true },
        menuItemFactory: (): IMenuButtonItem => ({
          id: MENU_IMPORT_SHEET,
          commandId: ImportSheetFileOperation.id,
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-import',
          title: 'yudaoSheets.ribbon.importXlsx',
          tooltip: '导入本地 .xlsx / .csv / .json 表格',
        }),
      },
      [MENU_EXPORT_SHEET]: {
        order: 11,
        gridLayout: { row: 1, column: 3, rowSpan: 2, showLabel: true },
        menuItemFactory: (): IMenuButtonItem => ({
          id: MENU_EXPORT_SHEET,
          commandId: OpenSheetModalOperation.id,
          params: { tab: 'export' },
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-export',
          title: 'yudaoSheets.ribbon.exportXlsx',
          tooltip: '动态列表展开预览与导出标准 Excel (.xlsx) / CSV',
        }),
      },
      [MENU_FILL_DATASET]: {
        order: 12,
        gridLayout: { row: 1, column: 4, rowSpan: 2, showLabel: true },
        menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
          id: MENU_FILL_DATASET,
          commandId: FillSheetSampleDatasetOperation.id,
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-fill',
          title: 'yudaoSheets.ribbon.fillDataset',
          tooltip: '将业务数据集纵向展开并填充至当前工作表（支持 Ctrl+Z 撤销）',
          hidden$: hideWhenDatasetDisabled(accessor),
        }),
      },
      [MENU_PRINT_PREVIEW]: {
        order: 13,
        gridLayout: { row: 1, column: 5, rowSpan: 2, showLabel: true },
        menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
          id: MENU_PRINT_PREVIEW,
          commandId: OpenSheetModalOperation.id,
          params: { tab: 'print' },
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-print',
          title: 'yudaoSheets.ribbon.printPreview',
          tooltip: '打开 A4 纵横向分页与重复表头打印预览',
          hidden$: hideWhenPrintDisabled(accessor),
        }),
      },
      [MENU_TOGGLE_INSPECTOR]: {
        order: 14,
        gridLayout: { row: 1, column: 6, rowSpan: 2, showLabel: true },
        menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
          id: MENU_TOGGLE_INSPECTOR,
          commandId: ToggleSheetInspectorOperation.id,
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-inspector',
          title: 'yudaoSheets.ribbon.inspector',
          tooltip: '打开或收起右侧报表绑定与打印配置检查器',
          hidden$: hideWhenAllFeaturesDisabled(accessor),
        }),
      },
    },
  },
};
