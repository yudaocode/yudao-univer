import {
  CommandType,
  generateRandomId,
  type IAccessor,
  ICommandService,
  type IOperation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { ISidebarService } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  ImportPdfSourceCommand,
  type IPdfImportOutcome,
  IPdfIoService,
  IPdfSelectionService,
  type PdfDisplayUnit,
  PdfElementType,
  type PdfInteractionMode,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
} from '@yudao/univer-pdfs';
import {
  IPdfsUIFeatureService,
  type IResolvedPdfsUIFeatures,
  type IUniverPdfsUIFeatures,
  type PdfModalTabMode,
} from '../services/pdfs-ui-feature.service';
import { inspectSourcePdfPages } from '../views/canvas/pdf-bg-renderer';

export type { PdfModalTabMode };

export const PDF_INSPECTOR_SIDEBAR_ID = 'univer.pdfs.inspector.sidebar';
export const PDF_INSPECTOR_COMPONENT_KEY = 'univer.pdfs.inspector.component';

export function openPdfInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: PDF_INSPECTOR_SIDEBAR_ID,
    header: { title: 'pdfs.sidebar.inspectorTitle' },
    children: { label: PDF_INSPECTOR_COMPONENT_KEY },
    width: 336,
  });
}

export const TogglePdfInspectorOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === PDF_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(PDF_INSPECTOR_SIDEBAR_ID);
    } else {
      openPdfInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export const OpenPdfPreviewOperation: IOperation<{ tab?: PdfModalTabMode }> = {
  id: 'pdfs-ui.operation.open-preview',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selectionService = accessor.get(IPdfSelectionService);
    accessor.get(IPdfsUIFeatureService).setModalTab(params?.tab ?? 'preview');
    selectionService.setPreviewOpen(true);
    return true;
  },
};

async function readBrowserFileAsOverlayOutcome(file: File): Promise<IPdfImportOutcome> {
  const dataUri = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(reader.error ?? new Error('Failed to read PDF file'));
    reader.readAsDataURL(file);
  });

  try {
    const pageSizes = await inspectSourcePdfPages(dataUri);
    return {
      mode: 'overlay',
      sourceDocumentRef: {
        id: `src-${generateRandomId(6)}`,
        fileName: file.name,
        mimeType: 'application/pdf',
        dataUri,
        pageCount: pageSizes.length,
      },
      pageSizes,
    };
  } catch {
    return {
      mode: 'overlay',
      sourceDocumentRef: {
        id: `src-${generateRandomId(6)}`,
        fileName: file.name,
        mimeType: 'application/pdf',
        dataUri,
        pageCount: 1,
      },
      pageSizes: [{ width: 595.28, height: 841.89, preset: 'A4' }],
    };
  }
}

export const UploadBasePdfOperation: IOperation = {
  id: 'pdfs-ui.operation.upload-base-pdf',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    if (typeof document === 'undefined') return false;
    const commandService = accessor.get(ICommandService);
    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(IPdfIoService);

    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'application/pdf';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      const unit = instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
      if (!unit) return;

      const outcome = await ioService.importPdf(file, {
        unitId: unit.getUnitId(),
        snapshot: unit.save(),
        defaultImport: readBrowserFileAsOverlayOutcome,
      });

      if (outcome.mode === 'snapshot') {
        commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
          unitId: unit.getUnitId(),
          snapshot: outcome.snapshot,
        });
      } else {
        commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
          unitId: unit.getUnitId(),
          sourceDocumentRef: outcome.sourceDocumentRef,
          pageSizes: outcome.pageSizes,
        });
      }
    };
    input.click();
    return true;
  },
};

export const SavePdfToHostOperation: IOperation = {
  id: 'pdfs-ui.operation.save-to-host',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(IPdfIoService);
    const unit = instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
    if (!unit) return false;
    void ioService.saveToHost({
      unitId: unit.getUnitId(),
      snapshot: unit.save(),
    });
    return true;
  },
};

export const SetPdfInteractionModeOperation: IOperation<{ mode: PdfInteractionMode }> = {
  id: 'pdfs-ui.operation.set-interaction-mode',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const sel = accessor.get(IPdfSelectionService);
    const targetMode = params?.mode ?? 'select';
    sel.setInteractionMode(sel.getInteractionMode() === targetMode && targetMode !== 'select' ? 'select' : targetMode);
    return true;
  },
};

export const InsertPdfPresetElementOperation: IOperation<{
  preset: 'paragraph' | 'divider' | 'highlight' | 'underline-mark' | 'strike-mark';
}> = {
  id: 'pdfs-ui.operation.insert-preset',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const commandService = accessor.get(ICommandService);
    const sel = accessor.get(IPdfSelectionService);
    sel.setInteractionMode('select');

    switch (params?.preset) {
      case 'paragraph':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.TEXT,
          element: {
            name: '多行段落',
            content:
              '段落说明：本出库单所列货物所有权在买方付清全部货款前仍归卖方所有。收货方签字或加盖收货专用章即视为货物数量及外观验收合格。',
            transform: { left: 48, top: 500, width: 490, height: 48 },
            style: { fontSize: 10.5, color: '#334155', lineHeight: 1.6, verticalAlign: 'top', padding: 6 },
          } as any,
        });
      case 'divider':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.SHAPE,
          element: {
            name: '水平分割线',
            shapeType: 'line',
            strokeColor: '#94a3b8',
            strokeWidth: 1.2,
            transform: { left: 36, top: 495, width: 523, height: 8 },
          } as any,
        });
      case 'highlight':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.SHAPE,
          element: {
            name: '荧光高亮批注',
            shapeType: 'highlight',
            fillColor: '#fde047',
            opacity: 0.42,
            strokeWidth: 0,
            transform: { left: 44, top: 120, width: 220, height: 24 },
          } as any,
        });
      case 'underline-mark':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.SHAPE,
          element: {
            name: '下划线批注',
            shapeType: 'line',
            strokeColor: '#ef4444',
            strokeWidth: 2,
            transform: { left: 48, top: 72, width: 185, height: 6 },
          } as any,
        });
      case 'strike-mark':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.SHAPE,
          element: {
            name: '删除线批注',
            shapeType: 'line',
            strokeColor: '#dc2626',
            strokeWidth: 2,
            transform: { left: 310, top: 158, width: 140, height: 6 },
          } as any,
        });
      default:
        return false;
    }
  },
};

export const TogglePdfRulerOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-ruler',
  type: CommandType.OPERATION,
  handler: (accessor) => {
    const sel = accessor.get(IPdfSelectionService);
    sel.setShowRuler(!sel.getShowRuler());
    return true;
  },
};

export const TogglePdfGridOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-grid',
  type: CommandType.OPERATION,
  handler: (accessor) => {
    const sel = accessor.get(IPdfSelectionService);
    sel.setShowGrid(!sel.getShowGrid());
    return true;
  },
};

export const TogglePdfCalibrationGridOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-calibration-grid',
  type: CommandType.OPERATION,
  handler: (accessor) => {
    const sel = accessor.get(IPdfSelectionService);
    sel.setShowCalibrationGrid(!sel.getShowCalibrationGrid());
    return true;
  },
};

export const TogglePdfMarginsOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-margins',
  type: CommandType.OPERATION,
  handler: (accessor) => {
    const sel = accessor.get(IPdfSelectionService);
    sel.setShowMargins(!sel.getShowMargins());
    return true;
  },
};

export const TogglePdfSnapOperation: IOperation = {
  id: 'pdfs-ui.operation.toggle-snap',
  type: CommandType.OPERATION,
  handler: (accessor) => {
    const sel = accessor.get(IPdfSelectionService);
    sel.setSnapEnabled(!sel.getSnapEnabled());
    return true;
  },
};

export const SwitchPdfDisplayUnitOperation: IOperation<{ unit?: PdfDisplayUnit }> = {
  id: 'pdfs-ui.operation.switch-unit',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const sel = accessor.get(IPdfSelectionService);
    const next = params?.unit ?? (sel.getDisplayUnit() === 'mm' ? 'pt' : 'mm');
    sel.setDisplayUnit(next);
    return true;
  },
};

export const AdjustPdfZoomOperation: IOperation<{ delta?: number; zoom?: number }> = {
  id: 'pdfs-ui.operation.adjust-zoom',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const sel = accessor.get(IPdfSelectionService);
    if (typeof params?.zoom === 'number') {
      sel.setZoom(params.zoom);
    } else if (typeof params?.delta === 'number') {
      sel.setZoom(sel.getZoom() + params.delta);
    }
    return true;
  },
};

export const UpdatePdfUIFeaturesOperation: IOperation<{
  features?: IUniverPdfsUIFeatures;
  patch?: Partial<IResolvedPdfsUIFeatures>;
}> = {
  id: 'pdfs-ui.operation.update-features',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (params?.features) {
      featureService.setFeatures(params.features);
    } else if (params?.patch) {
      featureService.patchFeatures(params.patch);
    }
    return true;
  },
};
