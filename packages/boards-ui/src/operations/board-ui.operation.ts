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
  AddBoardElementsCommand,
  type BoardActiveTool,
  type BoardPrintBackgroundMode,
  type BoardPrintDpiScale,
  type BoardPrintOrientation,
  type BoardPrintScope,
  type BoardUnitModel,
  computeBoardBounds,
  createBoardContainerElement,
  createBoardSwimlaneElement,
  IBoardIoService,
  IBoardSelectionService,
  SetBoardViewportCommand,
} from '@yudaocode/univer-boards';

export const BOARD_INSPECTOR_SIDEBAR_ID = 'univer.boards.inspector.sidebar';
export const BOARD_INSPECTOR_COMPONENT_KEY = 'univer.boards.inspector.component';

export function openBoardInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: BOARD_INSPECTOR_SIDEBAR_ID,
    header: { title: 'boards.sidebar.inspectorTitle' },
    children: { label: BOARD_INSPECTOR_COMPONENT_KEY },
    width: 328,
  });
}

export const ToggleBoardInspectorOperation: IOperation = {
  id: 'boards-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === BOARD_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(BOARD_INSPECTOR_SIDEBAR_ID);
    } else {
      openBoardInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export const OpenBoardMermaidModalOperation: IOperation<{ open?: boolean }> = {
  id: 'boards-ui.operation.open-mermaid-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selService = accessor.get(IBoardSelectionService);
    selService.setMermaidModalOpen(params?.open ?? true);
    return true;
  },
};

export const OpenBoardVotingModalOperation: IOperation<{ open?: boolean }> = {
  id: 'boards-ui.operation.open-voting-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selService = accessor.get(IBoardSelectionService);
    selService.setVotingModalOpen(params?.open ?? true);
    return true;
  },
};

export const OpenBoardDocImportModalOperation: IOperation<{ open?: boolean }> = {
  id: 'boards-ui.operation.open-doc-import-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selService = accessor.get(IBoardSelectionService);
    selService.setDocImportModalOpen(params?.open ?? true);
    return true;
  },
};

export const OpenBoardResourceModalOperation: IOperation<{ open?: boolean }> = {
  id: 'boards-ui.operation.open-resource-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selService = accessor.get(IBoardSelectionService);
    selService.setResourceModalOpen(params?.open ?? true);
    return true;
  },
};

export const OpenBoardPrintModalOperation: IOperation<{ open?: boolean }> = {
  id: 'boards-ui.operation.open-print-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const selService = accessor.get(IBoardSelectionService);
    selService.setPrintModalOpen(params?.open ?? true);
    return true;
  },
};

export const SetBoardToolOperation: IOperation<{ tool: BoardActiveTool }> = {
  id: 'boards-ui.operation.set-tool',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.tool) return false;
    accessor.get(IBoardSelectionService).setActiveTool(params.tool);
    return true;
  },
};

export const InsertBoardContainerOperation: IOperation<{
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  title?: string;
}> = {
  id: 'boards-ui.operation.insert-container',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const unit = accessor
      .get(IUniverInstanceService)
      .getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD);
    if (!unit) return false;
    const vp = unit.getViewport();
    const left = params?.left ?? Math.round((240 - vp.panX) / vp.zoom);
    const top = params?.top ?? Math.round((160 - vp.panY) / vp.zoom);
    const container = createBoardContainerElement({
      left,
      top,
      width: params?.width ?? 640,
      height: params?.height ?? 360,
      title: params?.title ?? '分组容器',
    });
    return accessor.get(ICommandService).syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: unit.getUnitId(),
      elements: [container],
      placement: 'back',
    });
  },
};

export const InsertBoardSwimlaneOperation: IOperation<{
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  title?: string;
  orientation?: 'vertical' | 'horizontal';
}> = {
  id: 'boards-ui.operation.insert-swimlane',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const unit = accessor
      .get(IUniverInstanceService)
      .getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD);
    if (!unit) return false;
    const vp = unit.getViewport();
    const left = params?.left ?? Math.round((220 - vp.panX) / vp.zoom);
    const top = params?.top ?? Math.round((140 - vp.panY) / vp.zoom);
    const swimlane = createBoardSwimlaneElement({
      left,
      top,
      width: params?.width ?? 720,
      height: params?.height ?? 360,
      title: params?.title ?? '跨职能流程泳道',
      orientation: params?.orientation ?? 'vertical',
      headerSize: 40,
      lanes: [
        { id: `lane-${generateRandomId(4)}`, title: '泳道 1', size: 240, color: '#F8FAFC' },
        { id: `lane-${generateRandomId(4)}`, title: '泳道 2', size: 240, color: '#FFFFFF' },
        { id: `lane-${generateRandomId(4)}`, title: '泳道 3', size: 240, color: '#F8FAFC' },
      ],
    });
    return accessor.get(ICommandService).syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: unit.getUnitId(),
      elements: [swimlane],
      placement: 'back',
    });
  },
};

export const StartBoardPresentationOperation: IOperation<{ active?: boolean; frameIndex?: number }> = {
  id: 'boards-ui.operation.toggle-presentation',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(IBoardSelectionService);
    const current = sel.getPresentationState();
    const nextActive = params?.active ?? !current.active;
    const nextIndex = params?.frameIndex ?? 0;
    sel.setPresentationState({
      active: nextActive,
      frameIndex: nextIndex,
      laserActive: nextActive ? current.laserActive : false,
    });

    if (nextActive) {
      const instanceService = accessor.get(IUniverInstanceService);
      const unit = instanceService.getCurrentUnitOfType<BoardUnitModel>(
        UniverInstanceType.UNIVER_BOARD
      );
      const frames = unit?.getFramesOrdered() ?? [];
      const targetFrame = frames[nextIndex];
      if (unit && targetFrame) {
        const stageW = 1080;
        const stageH = 680;
        const zoom = Math.max(
          0.25,
          Math.min(2, Math.min((stageW - 96) / targetFrame.width, (stageH - 96) / targetFrame.height))
        );
        const panX = Math.round((stageW - targetFrame.width * zoom) / 2 - targetFrame.x * zoom);
        const panY = Math.round((stageH - targetFrame.height * zoom) / 2 - targetFrame.y * zoom);
        accessor.get(ICommandService).syncExecuteCommand(SetBoardViewportCommand.id, {
          unitId: unit.getUnitId(),
          viewport: { panX, panY, zoom: Number(zoom.toFixed(2)) },
        });
      }
    }
    return true;
  },
};

export const FitBoardToScreenOperation: IOperation<{ stageWidth?: number; stageHeight?: number }> = {
  id: 'boards-ui.operation.fit-screen',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getCurrentUnitOfType<BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD
    );
    if (!unit) return false;
    const snap = unit.getSnapshot();
    const bounds = computeBoardBounds(snap, undefined, 48);
    const stageW = params?.stageWidth ?? 1120;
    const stageH = params?.stageHeight ?? 700;
    const zoom = Math.max(
      0.15,
      Math.min(1.5, Math.min(stageW / bounds.width, stageH / bounds.height))
    );
    const panX = Math.round((stageW - bounds.width * zoom) / 2 - bounds.x * zoom);
    const panY = Math.round((stageH - bounds.height * zoom) / 2 - bounds.y * zoom);

    return accessor.get(ICommandService).syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId: unit.getUnitId(),
      viewport: { panX, panY, zoom: Number(zoom.toFixed(2)) },
    });
  },
};

export function triggerBrowserDownload(
  content: Uint8Array | string,
  fileName: string,
  mimeType: string
): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined') return;
  const blobPart =
    typeof content === 'string'
      ? content
      : (content.slice().buffer as ArrayBuffer);
  const blob = new Blob([blobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export interface IExportBoardFileOperationParams {
  format: 'svg' | 'png' | 'jpeg' | 'pdf' | 'pptx' | 'csv' | 'print';
  pdfMode?: 'full' | 'frames';
  scope?: BoardPrintScope;
  orientation?: BoardPrintOrientation;
  dpiScale?: BoardPrintDpiScale;
  background?: BoardPrintBackgroundMode;
  selectedElementIds?: string[];
}

export const ExportBoardFileOperation: IOperation<
  IExportBoardFileOperationParams,
  Promise<boolean>
> = {
  id: 'boards-ui.operation.export-file',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    const format = params?.format ?? 'svg';
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getCurrentUnitOfType<BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD
    );
    if (!unit) return false;

    const ioService = accessor.get(IBoardIoService);
    const snap = unit.save();
    const safeBaseName = (snap.name || 'univer-board').replace(/[\\/:*?"<>|]/g, '_');

    const selIds =
      params?.selectedElementIds ??
      (accessor.has(IBoardSelectionService)
        ? accessor.get(IBoardSelectionService).getSelectedIds()
        : []);

    const bgMode = params?.background;
    const svgBgOpts =
      bgMode === 'transparent'
        ? { includeBackground: false, includeGrid: false }
        : bgMode === 'white'
          ? { includeBackground: true, includeGrid: false, backgroundColorOverride: '#FFFFFF' }
          : {};

    const scopedIds =
      params?.scope === 'selection' && selIds.length > 0 ? selIds : undefined;

    if (format === 'print') {
      const printHtml = ioService.exportPrintHtml(snap, {
        scope: params?.scope ?? 'board',
        selectedElementIds: selIds,
        orientation: params?.orientation ?? 'landscape',
        dpiScale: params?.dpiScale ?? 2,
        background: params?.background ?? 'white',
      });
      triggerBrowserDownload(printHtml, `${safeBaseName}-print.html`, 'text/html;charset=utf-8');
      return true;
    }
    if (format === 'svg') {
      const svg = ioService.exportSvg(snap, {
        ...(scopedIds ? { elementIds: scopedIds } : {}),
        ...svgBgOpts,
      });
      triggerBrowserDownload(svg, `${safeBaseName}.svg`, 'image/svg+xml;charset=utf-8');
      return true;
    }
    if (format === 'csv') {
      const csv = ioService.exportCsv(snap);
      triggerBrowserDownload(csv, `${safeBaseName}.csv`, 'text/csv;charset=utf-8');
      return true;
    }
    if (format === 'pptx') {
      const pptx = ioService.exportPptx(snap);
      triggerBrowserDownload(
        pptx,
        `${safeBaseName}.pptx`,
        'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      );
      return true;
    }
    if (format === 'pdf') {
      const effectiveMode =
        params?.pdfMode ??
        (params?.scope === 'frames'
          ? 'frames'
          : params?.scope === 'board' || params?.scope === 'selection'
            ? 'full'
            : snap.frameOrder.length > 0
              ? 'frames'
              : 'full');
      const pdfBytes = await ioService.exportPdf(snap, {
        mode: effectiveMode,
        ...(scopedIds ? { elementIds: scopedIds } : {}),
        orientation: params?.orientation,
      });
      triggerBrowserDownload(pdfBytes, `${safeBaseName}.pdf`, 'application/pdf');
      return true;
    }
    if (format === 'png' || format === 'jpeg') {
      const scale = params?.dpiScale ?? 2;
      const dataUrl = await ioService.exportRasterDataUrl(snap, format, scale, {
        ...(scopedIds ? { elementIds: scopedIds } : {}),
        ...svgBgOpts,
      });
      if (typeof document !== 'undefined') {
        const anchor = document.createElement('a');
        anchor.href = dataUrl;
        anchor.download = `${safeBaseName}.${format === 'jpeg' ? 'jpg' : 'png'}`;
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
      }
      return true;
    }
    return false;
  },
};

export interface IPrintBoardOperationParams {
  immediate?: boolean;
  scope?: BoardPrintScope;
  orientation?: BoardPrintOrientation;
  dpiScale?: BoardPrintDpiScale;
  background?: BoardPrintBackgroundMode;
}

export const PrintBoardOperation: IOperation<IPrintBoardOperationParams, Promise<boolean>> = {
  id: 'boards-ui.operation.print-board',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    if (params?.immediate) {
      return await accessor.get(ICommandService).executeCommand(ExportBoardFileOperation.id, {
        format: 'print',
        scope: params.scope,
        orientation: params.orientation,
        dpiScale: params.dpiScale,
        background: params.background,
      });
    }
    if (accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).setPrintModalOpen(true);
      return true;
    }
    return false;
  },
};

export interface IExportBoardImageOperationParams {
  format?: 'png' | 'jpeg' | 'svg';
  dpiScale?: BoardPrintDpiScale;
  scope?: BoardPrintScope;
  background?: BoardPrintBackgroundMode;
}

export const ExportBoardImageOperation: IOperation<
  IExportBoardImageOperationParams,
  Promise<boolean>
> = {
  id: 'boards-ui.operation.export-board-image',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    return await accessor.get(ICommandService).executeCommand(ExportBoardFileOperation.id, {
      format: params?.format ?? 'png',
      dpiScale: params?.dpiScale ?? 2,
      scope: params?.scope,
      background: params?.background,
    });
  },
};
