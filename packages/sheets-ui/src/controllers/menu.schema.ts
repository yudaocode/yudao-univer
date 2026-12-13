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
  OpenSheetDataCleanOperation,
  OpenSheetModalOperation,
  ToggleSheetInspectorOperation,
} from '../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../services/sheets-ui-feature.service';

const MENU_IMPORT_SHEET = 'yudao-sheets-ui.menu.import';
const MENU_EXPORT_SHEET = 'yudao-sheets-ui.menu.export';
const MENU_FILL_DATASET = 'yudao-sheets-ui.menu.fill-dataset';
const MENU_PRINT_PREVIEW = 'yudao-sheets-ui.menu.print-preview';
const MENU_TOGGLE_INSPECTOR = 'yudao-sheets-ui.menu.inspector';
const MENU_DATA_CLEAN = 'yudao-sheets-ui.menu.data-clean';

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
          tooltip: 'yudaoSheets.ribbon.importXlsxTooltip',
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
          tooltip: 'yudaoSheets.ribbon.exportXlsxTooltip',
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
          tooltip: 'yudaoSheets.ribbon.fillDatasetTooltip',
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
          tooltip: 'yudaoSheets.ribbon.printPreviewTooltip',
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
          tooltip: 'yudaoSheets.ribbon.inspectorTooltip',
          hidden$: hideWhenAllFeaturesDisabled(accessor),
        }),
      },
      [MENU_DATA_CLEAN]: {
        order: 15,
        gridLayout: { row: 1, column: 7, rowSpan: 2, showLabel: true },
        menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
          id: MENU_DATA_CLEAN,
          commandId: OpenSheetDataCleanOperation.id,
          type: MenuItemType.BUTTON,
          icon: 'yudao-sheet-icon-clean',
          title: 'yudaoSheets.ribbon.dataClean',
          tooltip: 'yudaoSheets.ribbon.dataCleanTooltip',
          hidden$: hideWhenAllFeaturesDisabled(accessor),
        }),
      },
    },
  },
};
