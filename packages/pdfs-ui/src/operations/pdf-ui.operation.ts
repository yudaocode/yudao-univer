import {
  CommandType,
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
  importPdfSource,
  type IPdfExportOptions,
  type IPdfImportOutcome,
  IPdfIoService,
  IPdfSelectionService,
  type PdfDisplayUnit,
  PdfElementType,
  type PdfInteractionMode,
  type PdfIoTarget,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
} from '@yudaocode/univer-pdfs';
import {
  clampPdfModalTab,
  type IPdfIoModalConfig,
  IPdfsUIFeatureService,
  type IResolvedPdfsUIFeatures,
  type IUniverPdfsUIFeatures,
  type PdfModalTabMode,
} from '../services/pdfs-ui-feature.service';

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
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (!featureService.isEditorEnabled()) return false;
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === PDF_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(PDF_INSPECTOR_SIDEBAR_ID);
    } else {
      openPdfInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export interface IOpenPdfSplitModalOperationParams {
  open?: boolean;
}

export const OpenPdfSplitModalOperation: IOperation<IOpenPdfSplitModalOperationParams> = {
  id: 'pdfs-ui.operation.open-split-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
    selectionService.setEditingElement(null);
    const nextOpen = typeof params?.open === 'boolean' ? params.open : true;
    selectionService.setSplitModalOpen(nextOpen);
    return true;
  },
};

export interface IOpenPdfCompareModalOperationParams {
  open?: boolean;
}

export const OpenPdfCompareModalOperation: IOperation<IOpenPdfCompareModalOperationParams> = {
  id: 'pdfs-ui.operation.open-compare-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
    selectionService.setEditingElement(null);
    const nextOpen = typeof params?.open === 'boolean' ? params.open : true;
    selectionService.setCompareModalOpen(nextOpen);
    return true;
  },
};

export interface IOpenPdfPreviewOperationParams {
  tab?: PdfModalTabMode;
  ioModal?: IPdfIoModalConfig;
}

export const OpenPdfPreviewOperation: IOperation<IOpenPdfPreviewOperationParams> = {
  id: 'pdfs-ui.operation.open-preview',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
    selectionService.setEditingElement(null);
    const featureService = accessor.get(IPdfsUIFeatureService);
    const effectiveIoModal = featureService.applyModalOpenConfig(params?.ioModal);
    featureService.setModalTab(clampPdfModalTab(params?.tab, effectiveIoModal));
    selectionService.setPreviewOpen(true);
    return true;
  },
};

export async function readBrowserFileAsOverlayOutcome(
  file: File,
  options?: { password?: string; signal?: AbortSignal }
): Promise<IPdfImportOutcome> {
  const validated = await importPdfSource(file, {
    fileName: file.name,
    password: options?.password,
    signal: options?.signal,
  });
  return {
    mode: 'overlay',
    sourceDocumentRef: validated.sourceDocumentRef,
    pageSizes: validated.pageSizes,
    ...(validated.warnings?.length ? { warnings: validated.warnings } : {}),
  };
}

export interface IUploadBasePdfOperationParams {
  file?: File;
  password?: string;
  target?: PdfIoTarget;
  unitId?: string;
  signal?: AbortSignal;
  ioModal?: IPdfIoModalConfig;
}

export const UploadBasePdfOperation: IOperation<
  IUploadBasePdfOperationParams,
  boolean | Promise<boolean>
> = {
  id: 'pdfs-ui.operation.upload-base-pdf',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (!featureService.isEditorEnabled()) return false;

    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
    selectionService.setEditingElement(null);

    if (!params?.file) {
      const effectiveIoModal = featureService.applyModalOpenConfig(params?.ioModal);
      featureService.setModalTab(clampPdfModalTab('import', effectiveIoModal));
      selectionService.setPreviewOpen(true);
      return true;
    }

    const commandService = accessor.get(ICommandService);
    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(IPdfIoService);
    const unit = params.unitId
      ? instanceService.getUnit<PdfUnitModel>(params.unitId, UniverInstanceType.UNIVER_PDF)
      : instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
    if (!unit) return false;

    return ioService
      .importPdf(params.file, {
        unitId: unit.getUnitId(),
        snapshot: unit.save(),
        target: params.target,
        password: params.password,
        signal: params.signal,
      })
      .then((outcome) => {
        if (params.signal?.aborted) {
          return false;
        }
        if (outcome.mode === 'snapshot') {
          return commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
            unitId: unit.getUnitId(),
            snapshot: outcome.snapshot,
          });
        }
        return commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
          unitId: unit.getUnitId(),
          sourceDocumentRef: outcome.sourceDocumentRef,
          pageSizes: outcome.pageSizes,
        });
      });
  },
};

export const SavePdfToHostOperation: IOperation = {
  id: 'pdfs-ui.operation.save-to-host',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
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

export interface IPrintPdfOperationParams {
  unitId?: string;
  pdfBytes?: Uint8Array;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
}

/**
 * Commits active inline edits, compiles PDF bytes if not pre-supplied, and triggers native browser printing
 * via a hidden Blob `<iframe>`.
 */
export const PrintPdfOperation: IOperation<IPrintPdfOperationParams, Promise<boolean>> = {
  id: 'pdf.operation.browser-print',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params?: IPrintPdfOperationParams) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (!featureService.getFeatures().print) return false;

    const selectionService = accessor.get(IPdfSelectionService);
    selectionService.commitActiveEditing();
    selectionService.setEditingElement(null);
    if (typeof document !== 'undefined' && document.activeElement instanceof HTMLElement) {
      document.activeElement.blur();
    }

    const instanceService = accessor.get(IUniverInstanceService);
    const ioService = accessor.get(IPdfIoService);
    const unit = params?.unitId
      ? instanceService.getUnit<PdfUnitModel>(params.unitId, UniverInstanceType.UNIVER_PDF)
      : instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);

    if (unit) {
      const cancelled = ioService.runBeforePrintHooks({
        unitId: unit.getUnitId(),
        snapshot: unit.save(),
        mode: 'browser',
        options: params?.options,
        cancel: false,
      });
      if (cancelled) {
        return false;
      }
    }

    let bytes = params?.pdfBytes;
    if (!bytes) {
      if (!unit) return false;
      const snap = unit.save();
      bytes = await ioService.exportPdf({
        unitId: unit.getUnitId(),
        snapshot: snap,
        data: params?.data ?? snap.metadata?.sampleData,
        options: params?.options,
      });
    }

    if (typeof document === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
      return Boolean(bytes && bytes.byteLength > 0);
    }

    const blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
    const blobUrl = URL.createObjectURL(blob);
    const iframe = document.createElement('iframe');
    iframe.style.position = 'fixed';
    iframe.style.right = '0';
    iframe.style.bottom = '0';
    iframe.style.width = '0';
    iframe.style.height = '0';
    iframe.style.border = '0';
    iframe.style.visibility = 'hidden';
    iframe.setAttribute('aria-hidden', 'true');

    const cleanup = () => {
      try {
        iframe.remove();
      } catch {
        // Ignore DOM detach errors
      }
      URL.revokeObjectURL(blobUrl);
    };

    iframe.onload = () => {
      try {
        iframe.contentWindow?.focus();
        iframe.contentWindow?.print();
      } catch {
        // Fallback if sandbox blocks iframe print
      }
      setTimeout(cleanup, 60_000);
    };

    iframe.src = blobUrl;
    document.body.appendChild(iframe);
    return true;
  },
};

export const SetPdfInteractionModeOperation: IOperation<{ mode: PdfInteractionMode }> = {
  id: 'pdfs-ui.operation.set-interaction-mode',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    const sel = accessor.get(IPdfSelectionService);
    const targetMode = params?.mode ?? 'select';
    if (!featureService.isEditorEnabled() && (targetMode === 'ink' || targetMode === 'crop')) {
      return false;
    }
    if (targetMode === 'crop' && !featureService.getFeatures().cropBox) {
      return false;
    }
    sel.setInteractionMode(
      sel.getInteractionMode() === targetMode && targetMode !== 'select' ? 'select' : targetMode
    );
    return true;
  },
};

export interface ISelectActivePdfPageOperationParams {
  pageId: string;
  topPt?: number;
}

export const SelectActivePdfPageOperation: IOperation<ISelectActivePdfPageOperationParams> = {
  id: 'pdfs-ui.operation.set-active-page',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    if (!params?.pageId) return false;
    const sel = accessor.get(IPdfSelectionService);
    sel.setActivePage(params.pageId);
    if (typeof params.topPt === 'number' && Number.isFinite(params.topPt)) {
      sel.requestScrollToTopPt(params.topPt, params.pageId);
    }
    return true;
  },
};

export interface ITogglePdfFindReplaceOperationParams {
  open?: boolean;
}

export const TogglePdfFindReplaceOperation: IOperation<ITogglePdfFindReplaceOperationParams> = {
  id: 'pdfs-ui.operation.toggle-find-replace',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (!featureService.getFeatures().findReplace) return false;
    const sel = accessor.get(IPdfSelectionService);
    const nextOpen = typeof params?.open === 'boolean' ? params.open : !sel.getFindReplaceOpen();
    sel.setFindReplaceOpen(nextOpen);
    return true;
  },
};

export const SetPdfInkColorOperation: IOperation<{ color: string }> = {
  id: 'pdfs-ui.operation.set-ink-color',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    if (!params?.color) return false;
    accessor.get(IPdfSelectionService).setInkColor(params.color);
    return true;
  },
};

export const InsertPdfPresetElementOperation: IOperation<{
  preset: 'paragraph' | 'divider' | 'highlight' | 'underline-mark' | 'strike-mark';
}> = {
  id: 'pdfs-ui.operation.insert-preset',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(IPdfsUIFeatureService);
    if (!featureService.isEditorEnabled()) return false;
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
            style: { fontSize: 10.5, color: '#31363F', lineHeight: 1.6, verticalAlign: 'top', padding: 6 },
          } as any,
        });
      case 'divider':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.LINE,
          element: {
            name: '水平分割线',
            strokeColor: '#7D8698',
            strokeWidth: 1.2,
            transform: { left: 36, top: 495, width: 523, height: 8 },
          } as any,
        });
      case 'highlight':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.ANNOTATION,
          element: {
            name: '荧光高亮批注',
            annotationType: 'highlight',
            color: '#FACC15',
            opacity: 0.38,
            status: 'open',
            transform: { left: 44, top: 120, width: 220, height: 24 },
          } as any,
        });
      case 'underline-mark':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.ANNOTATION,
          element: {
            name: '下划线批注',
            annotationType: 'underline',
            color: '#EF4444',
            opacity: 0.95,
            status: 'open',
            transform: { left: 48, top: 72, width: 185, height: 14 },
          } as any,
        });
      case 'strike-mark':
        return commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.ANNOTATION,
          element: {
            name: '删除线批注',
            annotationType: 'strikeout',
            color: '#DC2626',
            opacity: 0.95,
            status: 'open',
            transform: { left: 310, top: 158, width: 140, height: 14 },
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

export interface IPdfSetZoomRatioOperationParams {
  unitId?: string;
  zoomRatio: number;
}

export const PdfSetZoomRatioOperation: IOperation<IPdfSetZoomRatioOperationParams> = {
  id: 'pdfs-ui.operation.set-zoom-ratio',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    if (
      !params ||
      typeof params.zoomRatio !== 'number' ||
      !Number.isFinite(params.zoomRatio) ||
      params.zoomRatio <= 0
    ) {
      return false;
    }
    const sel = accessor.get(IPdfSelectionService);
    if (sel.getSplitModalOpen()) {
      return false;
    }
    if (accessor.has(IUniverInstanceService)) {
      const instanceService = accessor.get(IUniverInstanceService);
      const unit = params.unitId
        ? instanceService.getUnit<PdfUnitModel>(params.unitId, UniverInstanceType.UNIVER_PDF)
        : instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
      if (!unit) {
        return false;
      }
    }
    sel.setZoom(params.zoomRatio);
    return true;
  },
};

export const UpdatePdfUIFeaturesOperation: IOperation<{
  features?: IUniverPdfsUIFeatures;
  patch?: Partial<IResolvedPdfsUIFeatures>;
  editorEnabled?: boolean;
  ioModal?: IPdfIoModalConfig;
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
    if (typeof params?.editorEnabled === 'boolean') {
      featureService.setEditorEnabled(params.editorEnabled);
    }
    if (params?.ioModal !== undefined) {
      featureService.setIoModalConfig(params.ioModal);
    }
    return true;
  },
};
