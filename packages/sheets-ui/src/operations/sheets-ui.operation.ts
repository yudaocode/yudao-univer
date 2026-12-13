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
  type IOpenSheetModalOptions,
  type IResolvedSheetsUIFeatures,
  ISheetsUIFeatureService,
  type IUniverSheetsUIFeatures,
  type SheetModalTabMode,
} from '../services/sheets-ui-feature.service';

export type { IOpenSheetModalOptions, SheetModalTabMode };

export type IOpenSheetModalOperationParams = IOpenSheetModalOptions;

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

export const OpenSheetDataCleanOperation: IOperation = {
  id: 'yudao-sheets-ui.operation.open-data-clean',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    openSheetInspectorSidebar(sidebarService);
    return true;
  },
};

function handleOpenModalOperation(
  accessor: IAccessor,
  params?: IOpenSheetModalOperationParams
): boolean {
  accessor.get(ISheetsUIFeatureService).openModal(params);
  return true;
}

export const OpenSheetModalOperation: IOperation<IOpenSheetModalOperationParams> = {
  id: 'yudao-sheets-ui.operation.open-modal',
  type: CommandType.OPERATION,
  handler: handleOpenModalOperation,
};

export const OpenSheetIoModalOperation: IOperation<IOpenSheetModalOperationParams> = {
  id: 'yudao-sheets-ui.operation.open-io-modal',
  type: CommandType.OPERATION,
  handler: handleOpenModalOperation,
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
  if (!importedMeta.shapes) delete next.shapes;
  if (!importedMeta.outlines) delete next.outlines;
  if (!importedMeta.pivots) delete next.pivots;
  if (!importedMeta.sparklines) delete next.sparklines;
  if (!importedMeta.filterViews) delete next.filterViews;
  if (!importedMeta.activeFilterViewBySheet) delete next.activeFilterViewBySheet;
  return next;
}

export const ImportSheetFileOperation: IOperation<{
  file?: File;
  target?: SheetIoTarget;
  signal?: AbortSignal;
}> = {
  id: 'yudao-sheets-ui.operation.import-file',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const commandService = accessor.get(ICommandService);
    if (!params?.file) {
      if (commandService.hasCommand(OpenSheetModalOperation.id)) {
        return commandService.syncExecuteCommand(OpenSheetModalOperation.id, { tab: 'import' });
      }
      accessor.get(ISheetsUIFeatureService).openModal('import');
      return true;
    }

    const file = params.file;
    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(ISheetIoService);
    const templateService = accessor.get(ISheetTemplateService);
    const workbook = instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET);
    if (!workbook) return false;

    const unitId = workbook.getUnitId();
    return ioService
      .importSheetWithReport(file, {
        unitId,
        target: params.target,
        signal: params.signal,
      })
      .then((outcome) => {
        if (params.signal?.aborted) {
          const err =
            typeof DOMException !== 'undefined'
              ? new DOMException('The operation was aborted.', 'AbortError')
              : Object.assign(new Error('The operation was aborted.'), { name: 'AbortError' });
          throw err;
        }
        const imported = (outcome.snapshot ?? outcome.workbookData) as Record<string, any>;
        const prevMeta = templateService.getTemplateMetadata(unitId);
        const xmlMeta = (imported.__templateMetadata ?? {}) as Partial<ISheetTemplateMetadata>;
        const mergedBase = mergeImportedTemplateMetadata(prevMeta, xmlMeta);
        const nextMeta: ISheetTemplateMetadata = {
          ...mergedBase,
          ...(imported.definedNames ? { definedNames: imported.definedNames } : {}),
          ...(typeof imported.workbookStructureLocked === 'boolean'
            ? { workbookStructureLocked: imported.workbookStructureLocked }
            : {}),
          ...(imported.conditionalRules ? { conditionalRules: imported.conditionalRules } : {}),
          ...(imported.cellNotes ? { cellNotes: imported.cellNotes } : {}),
        };
        return commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
          unitId,
          workbookData: imported,
          metadata: nextMeta,
        });
      }) as unknown as boolean;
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
