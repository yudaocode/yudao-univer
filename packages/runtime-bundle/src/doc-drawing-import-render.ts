import {
  ICommandService,
  type IDisposable,
  type Injector,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSkeletonManagerService } from '@univerjs/docs';
import { IDocDrawingService } from '@univerjs/docs-drawing';
import { IDrawingManagerService } from '@univerjs/drawing';
import { IRenderManagerService } from '@univerjs/engine-render';
import {
  FillDocDatasetCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocQrOrBarcodeBlockCommand,
  ReplaceDocUnitSnapshotCommand,
  syncDocDrawingsToUniverServices,
  UpdateDocSdtValueCommand,
} from '@yudaocode/univer-docs';

const DOC_DRAWING_SYNC_COMMAND_IDS = new Set<string>([
  ReplaceDocUnitSnapshotCommand.id,
  FillDocDatasetCommand.id,
  InsertDocQrOrBarcodeBlockCommand.id,
  InsertDocMedicalFormulaCommand.id,
  UpdateDocSdtValueCommand.id,
]);

/**
 * Ensures Univer's `IDocDrawingService` + `IDrawingManagerService` + `DocumentSkeleton`
 * always paint and position body inline/floating images AND header/footer (`isMultiTransform`)
 * images across:
 * 1. Initial `mountDocument` / `mountWorkbench` / `mountDoc` (even when `LifecycleStages.Rendered`
 *    fired before `DocSkeletonManagerService` materialized the skeleton), and
 * 2. In-place snapshot updates (`ReplaceDocUnitSnapshotCommand`, `FillDocDatasetCommand`, etc.).
 */
export function bindDocDrawingImportRender(injector: Injector): IDisposable {
  const instanceService = injector.get(IUniverInstanceService);
  const commandService = injector.get(ICommandService);

  const getRenderManager = (): IRenderManagerService | null =>
    injector.has(IRenderManagerService) ? injector.get(IRenderManagerService) : null;
  const getDrawingManager = (): IDrawingManagerService | null =>
    injector.has(IDrawingManagerService) ? injector.get(IDrawingManagerService) : null;
  const getDocDrawingService = (): IDocDrawingService | null =>
    injector.has(IDocDrawingService) ? injector.get(IDocDrawingService) : null;

  let disposed = false;
  let renderManagerBound = false;
  const subs: Array<{ dispose?: () => void; unsubscribe?: () => void }> = [];
  const boundRenderUnits = new Set<string>();
  const initializedSkeletonUnits = new Set<string>();
  const timers = new Set<ReturnType<typeof setTimeout>>();

  const scheduleTimer = (fn: () => void, ms: number) => {
    if (disposed) return;
    const id = setTimeout(() => {
      timers.delete(id);
      if (!disposed) fn();
    }, ms);
    timers.add(id);
  };

  const triggerDocDrawingTransformRefresh = (unitId: string, zoomRatio: number, scene: any) => {
    try {
      commandService.syncExecuteCommand('doc.operation.set-zoom-ratio', {
        unitId,
        zoomRatio,
      });
    } catch {
      // Operation may not be registered in headless unit tests.
    }
    scene?.makeDirty?.(true);
  };

  const flushUnitDrawingsToScene = (
    unitId: string,
    resyncFromSnapshot = false,
    attempt = 0
  ) => {
    if (disposed) return;
    const docModel: any = instanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC);
    if (!docModel) return;
    const snap = docModel.getSnapshot?.();
    const drawingIds = Object.keys(snap?.drawings ?? {});

    const drawingManager = getDrawingManager();
    const docDrawingService = getDocDrawingService();
    if (!drawingManager || !docDrawingService) return;

    const registeredUnitDrawings = drawingManager.getDrawingData(unitId, unitId) ?? {};
    const hasUnregisteredDrawings = drawingIds.some((id) => !registeredUnitDrawings[id]);

    if ((resyncFromSnapshot || hasUnregisteredDrawings) && snap) {
      if (resyncFromSnapshot) {
        docDrawingService.removeDrawingDataForUnit(unitId);
        drawingManager.removeDrawingDataForUnit(unitId);
      }
      syncDocDrawingsToUniverServices(injector, unitId, snap);
    }

    if (drawingIds.length === 0) return;

    const renderManager = getRenderManager();
    const renderUnit = renderManager?.getRenderUnitById(unitId);
    if (!renderUnit) return;

    let skeletonMgr: DocSkeletonManagerService | null = null;
    try {
      skeletonMgr = renderUnit.with(DocSkeletonManagerService);
    } catch {
      skeletonMgr = null;
    }
    const skeleton = skeletonMgr?.getSkeleton?.();
    const mainComp = renderUnit.mainComponent as { left?: number; top?: number } | null | undefined;
    const waitingForPagePosition =
      typeof mainComp?.left === 'number' &&
      typeof mainComp?.top === 'number' &&
      (mainComp.left <= -1e4 || mainComp.top <= -1e4);

    if ((!skeleton || waitingForPagePosition) && attempt < 15) {
      scheduleTimer(() => flushUnitDrawingsToScene(unitId, false, attempt + 1), 30);
      return;
    }
    if (!skeleton) return;

    const zoomRatio = snap?.documentStyle?.zoomRatio ?? 1;
    drawingManager.initializeNotification(unitId);
    skeleton.calculate();
    triggerDocDrawingTransformRefresh(unitId, zoomRatio, renderUnit.scene);

    // ImageUpdateController buffers add$ by 33ms before inserting Image shapes into scene.
    // Run one post-buffer refresh so inline & multi-transform header/footer shapes are visible and painted.
    scheduleTimer(() => {
      if (disposed) return;
      const latestDoc: any = instanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC);
      if (!latestDoc) return;
      const latestZoom = latestDoc.getSnapshot?.()?.documentStyle?.zoomRatio ?? 1;
      const latestRender = getRenderManager()?.getRenderUnitById(unitId);
      if (!latestRender) return;
      triggerDocDrawingTransformRefresh(unitId, latestZoom, latestRender.scene);
    }, 60);
  };

  const bindRenderUnit = (unitId: string) => {
    if (disposed || boundRenderUnits.has(unitId)) return;
    const docModel = instanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC);
    if (!docModel) return;
    const renderManager = getRenderManager();
    const renderUnit = renderManager?.getRenderUnitById(unitId);
    if (!renderUnit) return;
    let skeletonMgr: DocSkeletonManagerService | null = null;
    try {
      skeletonMgr = renderUnit.with(DocSkeletonManagerService);
    } catch {
      return;
    }
    if (!skeletonMgr) return;
    boundRenderUnits.add(unitId);
    const activeSkeletonMgr = skeletonMgr;
    const sub = activeSkeletonMgr.currentSkeleton$.subscribe((skeleton) => {
      if (!skeleton || initializedSkeletonUnits.has(unitId)) return;
      initializedSkeletonUnits.add(unitId);
      queueMicrotask(() => flushUnitDrawingsToScene(unitId, false));
    });
    subs.push(sub);
    if (activeSkeletonMgr.getSkeleton()) {
      initializedSkeletonUnits.add(unitId);
      queueMicrotask(() => flushUnitDrawingsToScene(unitId, false));
    }
  };

  const ensureRenderManagerSubscriptions = () => {
    if (disposed || renderManagerBound) return;
    const renderManager = getRenderManager();
    if (!renderManager) return;
    renderManagerBound = true;
    for (const [unitId] of renderManager.getRenderAll()) {
      bindRenderUnit(unitId);
    }
    subs.push(
      renderManager.created$.subscribe((renderUnit) => {
        if (renderUnit?.unitId) {
          bindRenderUnit(renderUnit.unitId);
        }
      })
    );
  };

  ensureRenderManagerSubscriptions();
  subs.push(
    instanceService.getTypeOfUnitAdded$(UniverInstanceType.UNIVER_DOC).subscribe((evt: any) => {
      ensureRenderManagerSubscriptions();
      const unitModel = evt?.unit ?? evt;
      const uid: string | undefined = unitModel?.getUnitId?.();
      if (!uid) return;
      queueMicrotask(() => {
        ensureRenderManagerSubscriptions();
        bindRenderUnit(uid);
        flushUnitDrawingsToScene(uid, false);
      });
    })
  );

  subs.push(
    commandService.onCommandExecuted((info) => {
      if (!DOC_DRAWING_SYNC_COMMAND_IDS.has(info.id)) return;
      ensureRenderManagerSubscriptions();
      const explicitUnitId = (info.params as { unitId?: string } | undefined)?.unitId;
      const targetUnitId =
        explicitUnitId ||
        instanceService.getCurrentUnitOfType(UniverInstanceType.UNIVER_DOC)?.getUnitId();
      if (!targetUnitId) return;
      queueMicrotask(() => flushUnitDrawingsToScene(targetUnitId, true));
    })
  );

  return {
    dispose() {
      disposed = true;
      for (const timer of timers) {
        clearTimeout(timer);
      }
      timers.clear();
      for (const s of subs) {
        s.dispose?.();
        s.unsubscribe?.();
      }
      subs.length = 0;
      boundRenderUnits.clear();
      initializedSkeletonUnits.clear();
    },
  };
}
