import type { IAccessor } from '@univerjs/core';
import {
  type IMenuButtonItem,
  MenuItemType,
  type MenuSchemaType,
  RibbonInsertGroup,
  RibbonStartGroup,
} from '@univerjs/ui';
import { InsertDocTableOfAuthoritiesCommand } from '@yudaocode/univer-docs';
import { map } from 'rxjs';
import {
  FillDocSampleDatasetOperation,
  ImportDocFileOperation,
  OpenDocModalOperation,
  PrintDocOperation,
  QuickInsertDocSdtOperation,
  ToggleDocInspectorOperation,
} from '../operations/docs-ui.operation';
import { IDocsUIFeatureService } from '../services/docs-ui-feature.service';

const MENU_IMPORT_DOC = 'yudao-docs-ui.menu.import';
const MENU_PREVIEW_EXPORT = 'yudao-docs-ui.menu.preview-export';
const MENU_PRINT_DOC = 'yudao-docs-ui.menu.print-doc';
const MENU_FORM_CHECK = 'yudao-docs-ui.menu.form-check';
const MENU_FILL_SAMPLE = 'yudao-docs-ui.menu.fill-sample';
const MENU_TOGGLE_INSPECTOR = 'yudao-docs-ui.menu.inspector';

const MENU_SDT_TEXT = 'yudao-docs-ui.menu.sdt-text';
const MENU_SDT_DATE = 'yudao-docs-ui.menu.sdt-date';
const MENU_SDT_SELECT = 'yudao-docs-ui.menu.sdt-select';
const MENU_SDT_CHECKBOX = 'yudao-docs-ui.menu.sdt-checkbox';
const MENU_INSERT_TOA = 'yudao-docs-ui.menu.insert-toa';

function hideWhenSdtDisabled(accessor: IAccessor) {
  return accessor.get(IDocsUIFeatureService).features$.pipe(map((f) => !f.sdtControls));
}

function hideWhenDatasetDisabled(accessor: IAccessor) {
  return accessor.get(IDocsUIFeatureService).features$.pipe(map((f) => !f.datasetBinding));
}

export const yudaoDocsMenuSchema: MenuSchemaType = {
  [RibbonStartGroup.OTHERS]: {
    [MENU_IMPORT_DOC]: {
      order: 50,
      menuItemFactory: (): IMenuButtonItem => ({
        id: MENU_IMPORT_DOC,
        commandId: ImportDocFileOperation.id,
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-import',
        title: 'yudaoDocs.ribbon.importDocx',
        tooltip: 'yudaoDocs.ribbon.importDocxTip',
      }),
    },
    [MENU_PREVIEW_EXPORT]: {
      order: 51,
      menuItemFactory: (): IMenuButtonItem => ({
        id: MENU_PREVIEW_EXPORT,
        commandId: OpenDocModalOperation.id,
        params: { tab: 'preview' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-export',
        title: 'yudaoDocs.ribbon.previewExport',
        tooltip: 'yudaoDocs.ribbon.previewExportTip',
      }),
    },
    [MENU_PRINT_DOC]: {
      order: 51.5,
      menuItemFactory: (): IMenuButtonItem => ({
        id: MENU_PRINT_DOC,
        commandId: PrintDocOperation.id,
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-print',
        title: 'yudaoDocs.ribbon.printDoc',
        tooltip: 'yudaoDocs.ribbon.printDocTip',
      }),
    },
    [MENU_FILL_SAMPLE]: {
      order: 52,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_FILL_SAMPLE,
        commandId: FillDocSampleDatasetOperation.id,
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-fill',
        title: 'yudaoDocs.ribbon.fillSample',
        tooltip: 'yudaoDocs.ribbon.fillSampleTip',
        hidden$: hideWhenDatasetDisabled(accessor),
      }),
    },
    [MENU_FORM_CHECK]: {
      order: 53,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_FORM_CHECK,
        commandId: OpenDocModalOperation.id,
        params: { tab: 'form' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-form-check',
        title: 'yudaoDocs.ribbon.formCheck',
        tooltip: 'yudaoDocs.ribbon.formCheckTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
    [MENU_TOGGLE_INSPECTOR]: {
      order: 54,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_TOGGLE_INSPECTOR,
        commandId: ToggleDocInspectorOperation.id,
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-inspector',
        title: 'yudaoDocs.ribbon.inspector',
        tooltip: 'yudaoDocs.ribbon.inspectorTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
  },
  [RibbonInsertGroup.OTHERS]: {
    [MENU_SDT_TEXT]: {
      order: 40,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_SDT_TEXT,
        commandId: QuickInsertDocSdtOperation.id,
        params: { kind: 'text' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-sdt-text',
        title: 'yudaoDocs.ribbon.sdtText',
        tooltip: 'yudaoDocs.ribbon.sdtTextTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
    [MENU_SDT_DATE]: {
      order: 41,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_SDT_DATE,
        commandId: QuickInsertDocSdtOperation.id,
        params: { kind: 'date' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-sdt-date',
        title: 'yudaoDocs.ribbon.sdtDate',
        tooltip: 'yudaoDocs.ribbon.sdtDateTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
    [MENU_SDT_SELECT]: {
      order: 42,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_SDT_SELECT,
        commandId: QuickInsertDocSdtOperation.id,
        params: { kind: 'dropDownList' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-sdt-select',
        title: 'yudaoDocs.ribbon.sdtSelect',
        tooltip: 'yudaoDocs.ribbon.sdtSelectTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
    [MENU_SDT_CHECKBOX]: {
      order: 43,
      menuItemFactory: (accessor: IAccessor): IMenuButtonItem => ({
        id: MENU_SDT_CHECKBOX,
        commandId: QuickInsertDocSdtOperation.id,
        params: { kind: 'checkbox' },
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-sdt-checkbox',
        title: 'yudaoDocs.ribbon.sdtCheckbox',
        tooltip: 'yudaoDocs.ribbon.sdtCheckboxTip',
        hidden$: hideWhenSdtDisabled(accessor),
      }),
    },
    [MENU_INSERT_TOA]: {
      order: 44,
      menuItemFactory: (): IMenuButtonItem => ({
        id: MENU_INSERT_TOA,
        commandId: InsertDocTableOfAuthoritiesCommand.id,
        type: MenuItemType.BUTTON,
        icon: 'yudao-doc-icon-form-check',
        title: 'yudaoDocs.ribbon.insertToa',
        tooltip: 'yudaoDocs.ribbon.insertToaTip',
      }),
    },
  },
};
