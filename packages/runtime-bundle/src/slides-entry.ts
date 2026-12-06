import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import '@univerjs/ui/facade';
import {
  compileSlidesWithDataset,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  importPptxBytes,
  type ISlideIoAdapter,
  ISlideIoService,
  type ISlideUnitData,
  ReplaceSlideSnapshotCommand,
  UNIVER_SLIDE_SCHEMA,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import '@yudaocode/univer-slides/facade';
import {
  type IUniverSlidesUIConfig,
  ToggleSlidesInspectorOperation,
  UniverSlidesUIPlugin,
} from '@yudaocode/univer-slides-ui';
import '@yudaocode/univer-slides-ui/facade';
import SlidesUIEnUS from '@yudaocode/univer-slides-ui/locale/en-US';
import SlidesUIZhCN from '@yudaocode/univer-slides-ui/locale/zh-CN';
import {
  BrowserSnapshotLoadError,
  createCommandDirtyTracker,
  createIdempotentDispose,
  throwIfBrowserAborted,
} from '../browser-src/shared-hooks';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import { attachEmbedFacade, getSharedEmbedRegistry } from './embed-manager';
import { deepCloneSnapshot } from './history-compare';
import { attachMountOverlays, readSourceBytes, readSourceText } from './mount-overlays';
import { installSharedRuntimeFacade } from './runtime-facade';
import type {
  DesignerMode,
  IDesignerHandle,
  IMountSlidesOptions,
} from './types';

installSharedRuntimeFacade();

export {
  compileSlidesWithDataset as compileSlideTemplate,
  compileSlidesWithDataset,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  defaultTheme,
  exportPptxBytes as encodePptx,
  exportSlidesToPdfBytes as encodeSlidePdf,
  greenTheme,
  importPptxBytes as decodePptx,
  UNIVER_SLIDE_SCHEMA,
};

export function assertValidSlideSnapshot(snapshot: unknown): asserts snapshot is ISlideUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Slides 演示文稿快照无效：必须是非空对象');
  }
  const candidate = snapshot as Partial<ISlideUnitData>;
  if (
    !candidate.slides ||
    typeof candidate.slides !== 'object' ||
    Array.isArray(candidate.slides) ||
    Object.keys(candidate.slides).length === 0 ||
    !Array.isArray(candidate.slideOrder) ||
    candidate.slideOrder.length === 0
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Slides 演示文稿快照结构无效：缺少合法的 slides 或 slideOrder'
    );
  }
}

function buildSlideIoAdapterFromOptions(options: IMountSlidesOptions): ISlideIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    onSave: options.onSave
      ? async (snapshot) => {
          await options.onSave!(snapshot);
        }
      : undefined,
  };
}

export function mountSlides(
  container: HTMLElement,
  options: IMountSlidesOptions = {}
): IDesignerHandle<ISlideUnitData> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const isReadOnly = mode === 'view' || options.readOnly === true;
  const registerUiPlugin = mode !== 'canvas';
  const showInspector = options.defaultOpenInspector ?? (mode === 'workbench' && !isReadOnly);

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, SlidesUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, SlidesUIEnUS),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverSlidesPlugin, {
    io: buildSlideIoAdapterFromOptions(options),
    ...(options.defaultZoom !== undefined ? { defaultZoom: options.defaultZoom } : {}),
  });

  if (registerUiPlugin) {
    const uiConfig: Partial<IUniverSlidesUIConfig> = {
      defaultOpenInspector: showInspector,
    };
    univer.registerPlugin(UniverSlidesUIPlugin, uiConfig);
  }

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );

  const initialData = deepCloneSnapshot(options.snapshot ?? {});
  const deck = univerAPI.createSlideDeck(initialData);
  const unitId = deck.getId();
  const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });

  const applySlideSnapshotAtomic = (nextSnapshot: ISlideUnitData) => {
    assertValidSlideSnapshot(nextSnapshot);
    const prev = deepCloneSnapshot(deck.save());
    const cloned = deepCloneSnapshot(nextSnapshot);
    cloned.id = unitId;
    const ok = dirtyTracker.runIgnored(() =>
      univerAPI.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
        unitId,
        snapshot: cloned,
      })
    );
    if (!ok) {
      dirtyTracker.runIgnored(() => {
        univerAPI.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
          unitId,
          snapshot: prev,
        });
      });
      throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Slides 演示文稿快照载入失败');
    }
    dirtyTracker.markDirty();
  };

  const handle: IDesignerHandle<ISlideUnitData> = {
    type: 'slides',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => deck.save(),
    getSnapshotWithSaveToken: () => ({
      snapshot: deck.save(),
      saveToken: dirtyTracker.captureSaveToken(),
    }),
    captureSaveToken: () => dirtyTracker.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      applySlideSnapshotAtomic(nextSnapshot);
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      applySlideSnapshotAtomic(importedSnapshot);
    },
    isDirty: () => dirtyTracker.isDirty(),
    markSaved: (token, saveOpts) => dirtyTracker.markSaved(token, saveOpts),
    onDirtyChange: (cb) => dirtyTracker.onDirtyChange(cb),
    getIoCapabilities: () => ({
      formats: {
        import: ['pptx', 'json'],
        export: ['pptx', 'pdf'],
      },
    }),
    stageImport: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = impOpts?.target ?? options.defaultIoTarget ?? 'auto';
      if (options.onImport && target === 'server') {
        const hostRes = await options.onImport(file, 'server', { signal: impOpts?.signal });
        throwIfBrowserAborted(impOpts?.signal);
        const snap =
          hostRes && typeof hostRes === 'object' && 'snapshot' in hostRes
            ? (hostRes as { snapshot: ISlideUnitData }).snapshot
            : (hostRes as ISlideUnitData);
        return {
          snapshot: snap,
          warnings: [],
          executedBy: 'server',
          fileName: file.name,
        };
      }

      if (file.name?.toLowerCase().endsWith('.json')) {
        const text = await readSourceText(file);
        throwIfBrowserAborted(impOpts?.signal);
        const parsed = createDefaultSlideUnitData(JSON.parse(text) as Partial<ISlideUnitData>);
        return {
          snapshot: parsed,
          warnings: [],
          executedBy: 'browser',
          fileName: file.name,
        };
      }

      const bytes = await readSourceBytes(file);
      throwIfBrowserAborted(impOpts?.signal);
      const ioService = univer.__getInjector().get(ISlideIoService);
      const snapshot = await ioService.importPptx(bytes, {
        unitId,
        name: file.name ? file.name.replace(/\.pptx$/i, '') : undefined,
      });
      return {
        snapshot,
        warnings: [],
        executedBy: 'browser',
        fileName: file.name,
      };
    },
    setMode: async (nextMode) => {
      dirtyTracker.runIgnored(() => {
        try {
          if (nextMode === 'workbench') {
            univerAPI.syncExecuteCommand(ToggleSlidesInspectorOperation.id, { open: true });
          } else if (nextMode === 'view' || nextMode === 'canvas') {
            univerAPI.syncExecuteCommand(ToggleSlidesInspectorOperation.id, { open: false });
          }
        } catch {
          // Optional UI operation guard in headless environments
        }
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const fmt = (expOpts?.format ?? 'pptx').toLowerCase().replace(/^\./, '');
      const target = expOpts?.target ?? options.defaultIoTarget ?? 'auto';
      const ioService = univer.__getInjector().get(ISlideIoService);
      const effectiveData = expOpts?.data ?? options.data;
      const baseSnap = deck.save();
      const readySnap = effectiveData
        ? ioService.compileTemplate(baseSnap, effectiveData)
        : baseSnap;

      if (options.onExport && target === 'server') {
        const res = await options.onExport({
          format: fmt,
          snapshot: readySnap,
          data: effectiveData,
          target: 'server',
          signal: expOpts?.signal,
        });
        throwIfBrowserAborted(expOpts?.signal);
        if (typeof res === 'string' || res instanceof Uint8Array) return res;
        if (res instanceof ArrayBuffer) return new Uint8Array(res);
        if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
      }

      if (fmt === 'pdf') {
        return await ioService.exportPdf(readySnap);
      }
      return await ioService.exportPptx(readySnap);
    },
    importFile: async (file, impOpts) => {
      const staged = await handle.stageImport!(file, impOpts);
      throwIfBrowserAborted(impOpts?.signal);
      applySlideSnapshotAtomic(staged.snapshot);
      return deck.save();
    },
    save: async () => {
      const ioService = univer.__getInjector().get(ISlideIoService);
      await ioService.saveToHost(deck.save());
    },
    dispose: createIdempotentDispose(() => {
      dirtyTracker.dispose();
      for (const emb of embedRegistry.listEmbeds(unitId)) {
        embedRegistry.removeEmbed(emb.id);
      }
      univer.dispose();
    }),
  };

  return attachMountOverlays(container, handle, options);
}
