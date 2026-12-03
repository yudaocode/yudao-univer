import {
  CommandType,
  type IAccessor,
  ICommandService,
  type IOperation,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { ISidebarService } from '@univerjs/ui';
import {
  ApplyImportedWorkbookDataCommand,
  FillSheetDatasetCommand,
  ISheetIoService,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type SheetIoTarget,
} from '@yudaocode/univer-sheets';
import {
  type IResolvedSheetsUIFeatures,
  ISheetsUIFeatureService,
  type IUniverSheetsUIFeatures,
  type SheetModalTabMode,
} from '../services/sheets-ui-feature.service';

export type { SheetModalTabMode };

export const SHEET_INSPECTOR_SIDEBAR_ID = 'yudao.sheets.inspector.sidebar';
export const SHEET_INSPECTOR_COMPONENT_KEY = 'yudao.sheets.inspector.component';

export function openSheetInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: SHEET_INSPECTOR_SIDEBAR_ID,
    header: { title: 'yudaoSheets.sidebar.inspectorTitle' },
    children: { label: SHEET_INSPECTOR_COMPONENT_KEY },
    width: 316,
  });
}

export const ToggleSheetInspectorOperation: IOperation = {
  id: 'yudao-sheets-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === SHEET_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(SHEET_INSPECTOR_SIDEBAR_ID);
    } else {
      openSheetInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export const OpenSheetModalOperation: IOperation<{ tab?: SheetModalTabMode }> = {
  id: 'yudao-sheets-ui.operation.open-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    accessor.get(ISheetsUIFeatureService).openModal(params?.tab ?? 'export');
    return true;
  },
};

/**
 * Workbook import replaces every sheet: keep the current host metadata, but floating charts
 * come only from the imported file so the previous workbook's charts never leak into it.
 */
export function mergeImportedTemplateMetadata(
  prevMeta: ISheetTemplateMetadata,
  importedMeta: Partial<ISheetTemplateMetadata>
): ISheetTemplateMetadata {
  const next: ISheetTemplateMetadata = { ...prevMeta, ...importedMeta };
  if (!importedMeta.charts) delete next.charts;
  return next;
}

export const ImportSheetFileOperation: IOperation<{ target?: SheetIoTarget }> = {
  id: 'yudao-sheets-ui.operation.import-file',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    if (typeof document === 'undefined') return false;
    const commandService = accessor.get(ICommandService);
    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(ISheetIoService);
    const templateService = accessor.get(ISheetTemplateService);

    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx,.xls,.xml,.csv,.json';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
      if (!workbook) return;

      const unitId = workbook.getUnitId();
      const imported = (await ioService.importSheet(file, unitId, {
        target: params?.target,
      })) as Record<string, any>;
      const prevMeta = templateService.getTemplateMetadata(unitId);
      const xmlMeta = (imported.__templateMetadata ?? {}) as Partial<ISheetTemplateMetadata>;
      commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
        unitId,
        workbookData: imported,
        metadata: mergeImportedTemplateMetadata(prevMeta, xmlMeta),
      });
    };
    input.click();
    return true;
  },
};

export const FillSheetSampleDatasetOperation: IOperation = {
  id: 'yudao-sheets-ui.operation.fill-sample-dataset',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const commandService = accessor.get(ICommandService);
    const templateService = accessor.get(ISheetTemplateService);
    const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
    if (!workbook) return false;

    const meta = templateService.getTemplateMetadata(workbook.getUnitId());
    if (!meta.sampleData) {
      accessor.get(ISheetsUIFeatureService).openModal('export');
      return true;
    }

    return commandService.syncExecuteCommand(FillSheetDatasetCommand.id, {
      unitId: workbook.getUnitId(),
      data: meta.sampleData,
    });
  },
};

export const UpdateSheetsUIFeaturesOperation: IOperation<{
  features?: IUniverSheetsUIFeatures;
  patch?: Partial<IResolvedSheetsUIFeatures>;
}> = {
  id: 'yudao-sheets-ui.operation.update-features',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(ISheetsUIFeatureService);
    const templateService = accessor.get(ISheetTemplateService);
    if (params?.features) {
      featureService.setFeatures(params.features);
    } else if (params?.patch) {
      featureService.patchFeatures(params.patch);
    }
    templateService.setDatasetMarkersEnabled(featureService.getFeatures().datasetBinding);
    return true;
  },
};
