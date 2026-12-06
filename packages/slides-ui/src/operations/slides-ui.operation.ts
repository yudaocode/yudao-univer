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
  exportAllSlidesToImages,
  exportSlidePageToDataUrl,
  type ISlideImageExportOptions,
  ISlideIoService,
  ISlideSelectionService,
  ReplaceSlideSnapshotCommand,
  type SlidePresenterMode,
  type SlideUnitModel,
} from '@yudaocode/univer-slides';

export const SLIDES_INSPECTOR_SIDEBAR_ID = 'univer.slides.inspector.sidebar';
export const SLIDES_INSPECTOR_COMPONENT_KEY = 'univer.slides.inspector.component';

export function openSlidesInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: SLIDES_INSPECTOR_SIDEBAR_ID,
    header: { title: 'slides.sidebar.inspectorTitle' },
    children: { label: SLIDES_INSPECTOR_COMPONENT_KEY },
    width: 344,
  });
}

export const ToggleSlidesInspectorOperation: IOperation = {
  id: 'slides-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === SLIDES_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(SLIDES_INSPECTOR_SIDEBAR_ID);
    } else {
      openSlidesInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export const ToggleSlidesFindReplaceOperation: IOperation = {
  id: 'slides-ui.operation.toggle-find-replace',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sel = accessor.get(ISlideSelectionService);
    sel.setFindReplaceOpen(!sel.getState().findReplaceOpen);
    return true;
  },
};

export interface IStartSlidePresentationOperationParams {
  unitId?: string;
  fromBeginning?: boolean;
  startSlideId?: string;
  mode?: SlidePresenterMode;
}

function resolvePresentationVisibleOrder(
  accessor: IAccessor,
  unitId?: string
): { unit: SlideUnitModel | null; visibleOrder: string[] } {
  const instanceService = accessor.get(IUniverInstanceService);
  const unit = unitId
    ? instanceService.getUnit<SlideUnitModel>(unitId, UniverInstanceType.UNIVER_SLIDE)
    : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
  const visibleOrder = unit
    ? unit
        .getSlidesOrdered()
        .filter((s) => !s.hidden)
        .map((s) => s.id)
    : [];
  return { unit: unit ?? null, visibleOrder };
}

export const StartSlidePresentationOperation: IOperation<IStartSlidePresentationOperationParams> = {
  id: 'slide.operation.presentation.start',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    const { unit, visibleOrder } = resolvePresentationVisibleOrder(accessor, params?.unitId);
    if (!unit || visibleOrder.length === 0) return false;

    let startIdx = 0;
    if (params?.startSlideId) {
      const idx = visibleOrder.indexOf(params.startSlideId);
      if (idx >= 0) startIdx = idx;
    } else if (params?.fromBeginning === false) {
      const curId = sel.getActiveSlideId() ?? unit.getActiveSlideId();
      const idx = visibleOrder.indexOf(curId);
      if (idx >= 0) startIdx = idx;
    }

    sel.openPresenter(params?.mode ?? 'fullscreen', startIdx);
    return true;
  },
};

export const NextSlidePresentationOperation: IOperation<{ unitId?: string }> = {
  id: 'slide.operation.presentation.next',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    const state = sel.getState();
    if (!state.presenterOpen) return false;
    const { unit, visibleOrder } = resolvePresentationVisibleOrder(
      accessor,
      params?.unitId ?? state.unitId ?? undefined
    );
    if (visibleOrder.length === 0) {
      sel.closePresenter();
      return true;
    }
    const nextIdx = state.presenterSlideIndex + 1;
    if (nextIdx < visibleOrder.length) {
      sel.setPresenterSlideIndex(nextIdx);
      return true;
    }
    if (unit?.save().slideshowSettings?.loopContinuously) {
      sel.setPresenterSlideIndex(0);
      return true;
    }
    sel.closePresenter();
    return true;
  },
};

export const PreviousSlidePresentationOperation: IOperation<{ unitId?: string }> = {
  id: 'slide.operation.presentation.previous',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    const state = sel.getState();
    if (!state.presenterOpen) return false;
    const { unit, visibleOrder } = resolvePresentationVisibleOrder(
      accessor,
      params?.unitId ?? state.unitId ?? undefined
    );
    if (state.presenterSlideIndex > 0) {
      sel.setPresenterSlideIndex(state.presenterSlideIndex - 1);
      return true;
    }
    if (unit?.save().slideshowSettings?.loopContinuously && visibleOrder.length > 0) {
      sel.setPresenterSlideIndex(visibleOrder.length - 1);
      return true;
    }
    return false;
  },
};

export const GoToSlidePresentationOperation: IOperation<{ slideId: string; unitId?: string }> = {
  id: 'slide.operation.presentation.go-to-slide',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.slideId) return false;
    const sel = accessor.get(ISlideSelectionService);
    const state = sel.getState();
    const { visibleOrder } = resolvePresentationVisibleOrder(
      accessor,
      params?.unitId ?? state.unitId ?? undefined
    );
    const foundIdx = visibleOrder.indexOf(params.slideId);
    if (foundIdx < 0) return false;
    if (!state.presenterOpen) {
      sel.openPresenter('fullscreen', foundIdx);
    } else {
      sel.setPresenterSlideIndex(foundIdx);
    }
    return true;
  },
};

export const StopSlidePresentationOperation: IOperation = {
  id: 'slide.operation.presentation.stop',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sel = accessor.get(ISlideSelectionService);
    sel.closePresenter();
    return true;
  },
};

export const OpenSlidesPrintDialogOperation: IOperation<{ unitId?: string; options?: Record<string, unknown> }> = {
  id: 'slides-ui.operation.open-print-dialog',
  type: CommandType.OPERATION,
  handler: () => {
    return true;
  },
};

export interface IStartSlideShowOperationParams {
  mode?: SlidePresenterMode;
  fromStart?: boolean;
}

export const StartSlideShowOperation: IOperation<IStartSlideShowOperationParams> = {
  id: 'slides-ui.operation.start-slideshow',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getCurrentUnitOfType<SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE
    );
    const visibleOrder = unit
      ? unit
          .getSlidesOrdered()
          .filter((s) => !s.hidden)
          .map((s) => s.id)
      : [];
    let startIdx = 0;
    if (!params?.fromStart && unit) {
      const curId = sel.getActiveSlideId() ?? unit.getActiveSlideId();
      const found = visibleOrder.indexOf(curId);
      if (found >= 0) startIdx = found;
    }
    sel.openPresenter(params?.mode ?? 'presenter', startIdx);
    return true;
  },
};

export interface IAdjustSlidesZoomOperationParams {
  zoom?: number;
  delta?: number;
}

export const AdjustSlidesZoomOperation: IOperation<IAdjustSlidesZoomOperationParams> = {
  id: 'slides-ui.operation.adjust-zoom',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    if (typeof params?.zoom === 'number') {
      sel.setZoom(params.zoom);
    } else if (typeof params?.delta === 'number') {
      sel.setZoom(sel.getState().zoom + params.delta);
    } else {
      sel.setZoom(0.85);
    }
    return true;
  },
};

export const ToggleSlidesGridOperation: IOperation = {
  id: 'slides-ui.operation.toggle-grid',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sel = accessor.get(ISlideSelectionService);
    sel.setShowGrid(!sel.getState().showGrid);
    return true;
  },
};

export const ToggleSlidesSnapOperation: IOperation = {
  id: 'slides-ui.operation.toggle-snap',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sel = accessor.get(ISlideSelectionService);
    sel.setSnapEnabled(!sel.getState().snapEnabled);
    return true;
  },
};

export const ToggleSlidesSpeakerNotesOperation: IOperation = {
  id: 'slides-ui.operation.toggle-speaker-notes',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sel = accessor.get(ISlideSelectionService);
    sel.setShowSpeakerNotes(!sel.getState().showSpeakerNotes);
    return true;
  },
};

export const ToggleSlideMasterViewOperation: IOperation<{ open?: boolean }> = {
  id: 'slides-ui.operation.toggle-master-view',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const sel = accessor.get(ISlideSelectionService);
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getCurrentUnitOfType<SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE
    );
    const nextOpen = params?.open ?? !sel.getState().masterViewOpen;
    const defaultMasterId = unit?.getMasters()[0]?.id ?? 'master-default';
    sel.setMasterViewOpen(nextOpen, {
      masterId: sel.getState().activeMasterId ?? defaultMasterId,
      layoutId: null,
    });
    return true;
  },
};

export function triggerDataUrlDownload(dataUrl: string, fileName: string): void {
  if (typeof document === 'undefined') return;
  const a = document.createElement('a');
  a.href = dataUrl;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

export function triggerBrowserDownload(bytes: Uint8Array, fileName: string, mimeType: string): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
    return;
  }
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy.buffer], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export const ExportSlidesPptxOperation: IOperation<
  { unitId?: string; password?: string },
  Promise<boolean>
> = {
  id: 'slides-ui.operation.export-pptx',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const io = accessor.get(ISlideIoService);
    const unit = params?.unitId
      ? instanceService.getUnit<SlideUnitModel>(params.unitId, UniverInstanceType.UNIVER_SLIDE)
      : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
    if (!unit) return false;
    const bytes = await io.exportPptx(
      unit.save(),
      params?.password ? { password: params.password } : undefined
    );
    const safeName = (unit.getName() || 'presentation').replace(/[\\/:*?"<>|]/g, '_');
    triggerBrowserDownload(
      bytes,
      `${safeName}.pptx`,
      'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    );
    return true;
  },
};

export const ExportSlidesPdfOperation: IOperation<
  {
    unitId?: string;
    handoutNotesMode?: boolean;
    includeHiddenSlides?: boolean;
  },
  Promise<boolean>
> = {
  id: 'slides-ui.operation.export-pdf',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const io = accessor.get(ISlideIoService);
    const unit = params?.unitId
      ? instanceService.getUnit<SlideUnitModel>(params.unitId, UniverInstanceType.UNIVER_SLIDE)
      : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
    if (!unit) return false;
    const bytes = await io.exportPdf(unit.save(), {
      handoutNotesMode: params?.handoutNotesMode,
      includeHiddenSlides: params?.includeHiddenSlides,
    });
    const safeName = (unit.getName() || 'presentation').replace(/[\\/:*?"<>|]/g, '_');
    const suffix = params?.handoutNotesMode ? '-讲义备注版' : '';
    triggerBrowserDownload(bytes, `${safeName}${suffix}.pdf`, 'application/pdf');
    return true;
  },
};

export const ExportSlidesImagesOperation: IOperation<
  {
    unitId?: string;
    slideId?: string;
    allSlides?: boolean;
    format?: ISlideImageExportOptions['format'];
    scale?: number;
    quality?: number;
  },
  Promise<boolean>
> = {
  id: 'slides-ui.operation.export-images',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const sel = accessor.get(ISlideSelectionService);
    const unit = params?.unitId
      ? instanceService.getUnit<SlideUnitModel>(params.unitId, UniverInstanceType.UNIVER_SLIDE)
      : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
    if (!unit) return false;

    const snapshot = unit.save();
    const format = params?.format ?? 'png';
    const scale = params?.scale ?? 2;
    const safeName = (unit.getName() || 'presentation').replace(/[\\/:*?"<>|]/g, '_');

    if (params?.allSlides) {
      const items = await exportAllSlidesToImages(snapshot, {
        format,
        scale,
        quality: params?.quality,
      });
      items.forEach((item, idx) => {
        const ext = item.format === 'jpeg' ? 'jpg' : item.format;
        triggerDataUrlDownload(item.dataUrl, `${safeName}-slide-${idx + 1}.${ext}`);
      });
      return items.length > 0;
    }

    const targetSlideId =
      params?.slideId ?? sel.getActiveSlideId() ?? snapshot.activeSlideId ?? snapshot.slideOrder[0];
    if (!targetSlideId || !snapshot.slides[targetSlideId]) return false;

    const dataUrl = await exportSlidePageToDataUrl(snapshot, targetSlideId, {
      format,
      scale,
      quality: params?.quality,
    });
    const ext = dataUrl.startsWith('data:image/svg')
      ? 'svg'
      : format === 'jpeg'
        ? 'jpg'
        : format;
    const idx = Math.max(0, snapshot.slideOrder.indexOf(targetSlideId)) + 1;
    triggerDataUrlDownload(dataUrl, `${safeName}-slide-${idx}.${ext}`);
    return true;
  },
};

export const ImportSlidesPptxOperation: IOperation<
  { file?: File; bytes?: Uint8Array; unitId?: string; password?: string },
  Promise<boolean>
> = {
  id: 'slides-ui.operation.import-pptx',
  type: CommandType.OPERATION,
  handler: async (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const commandService = accessor.get(ICommandService);
    const io = accessor.get(ISlideIoService);
    const unit = params?.unitId
      ? instanceService.getUnit<SlideUnitModel>(params.unitId, UniverInstanceType.UNIVER_SLIDE)
      : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
    if (!unit) return false;

    if (params?.bytes || params?.file) {
      const source = params.bytes ?? params.file!;
      const fileName = params.file ? params.file.name.replace(/\.pptx$/i, '') : undefined;
      const imported = await io.importPptx(source, {
        unitId: unit.getUnitId(),
        name: fileName,
        ...(params.password ? { password: params.password } : {}),
      });
      return Boolean(
        commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
          unitId: unit.getUnitId(),
          snapshot: imported,
        })
      );
    }

    if (typeof document !== 'undefined') {
      const input = document.createElement('input');
      input.type = 'file';
      input.accept = '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation';
      input.onchange = async () => {
        const picked = input.files?.[0];
        if (!picked) return;
        const imported = await io.importPptx(picked, {
          unitId: unit.getUnitId(),
          name: picked.name.replace(/\.pptx$/i, ''),
        });
        commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
          unitId: unit.getUnitId(),
          snapshot: imported,
        });
      };
      input.click();
      return true;
    }

    return false;
  },
};
