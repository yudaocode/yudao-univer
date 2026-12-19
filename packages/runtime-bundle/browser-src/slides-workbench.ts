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
  createDefaultSlideUnitData,
  ISlideIoService,
  type ISlideUnitData,
  ReplaceSlideSnapshotCommand,
  UNIVER_SLIDE_SCHEMA,
  UniverSlidesPlugin,
} from '@yudaocode/univer-slides';
import '@yudaocode/univer-slides/facade';
import { UniverSlidesUIPlugin } from '@yudaocode/univer-slides-ui';
import '@yudaocode/univer-slides-ui/facade';
import SlidesUIEnUS from '@yudaocode/univer-slides-ui/locale/en-US';
import SlidesUIZhCN from '@yudaocode/univer-slides-ui/locale/zh-CN';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  BROWSER_RUNTIME_VERSION,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  buildHiddenMenuConfig,
  cloneSnapshot,
  createCommandDirtyTracker,
  createIdempotentDispose,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
  readBrowserSourceBytes as readSourceBytes,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';
import {
  assertValidBrowserSlideSnapshot,
  createEmptySnapshot,
  type IBrowserSlidesMountOptions,
  io,
} from './slides';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-slides-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'slides-workbench',
});

export {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  createEmptySnapshot,
  type IMarkSavedOptions,
  io,
  type ISnapshotWithSaveToken,
  UNIVER_SLIDE_SCHEMA,
};

export interface IBrowserSlidesWorkbenchOptions extends Omit<IBrowserSlidesMountOptions, 'mode'> {
  mode?: 'workbench';
  defaultOpenInspector?: boolean;
}

function normalizeSlidesWorkbenchArgs(
  snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesWorkbenchOptions | null,
  maybeOptions?: IBrowserSlidesWorkbenchOptions
): { snapshot: Partial<ISlideUnitData> | null; options: IBrowserSlidesWorkbenchOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('slides' in snapshotOrOptions) &&
    !('slideOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserSlidesWorkbenchOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot:
      (snapshotOrOptions as Partial<ISlideUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbench(
  containerOrOptions: HTMLElement | (IBrowserSlidesWorkbenchOptions & { container: HTMLElement }),
  snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesWorkbenchOptions | null,
  maybeOptions?: IBrowserSlidesWorkbenchOptions
) {
  const isObjArg =
    containerOrOptions &&
    typeof containerOrOptions === 'object' &&
    !(containerOrOptions instanceof HTMLElement) &&
    'container' in containerOrOptions;
  const container: HTMLElement = isObjArg
    ? (containerOrOptions as { container: HTMLElement }).container
    : (containerOrOptions as HTMLElement);
  const { snapshot: rawSnapshot, options } = normalizeSlidesWorkbenchArgs(
    isObjArg ? (containerOrOptions as IBrowserSlidesWorkbenchOptions) : snapshotOrOptions,
    maybeOptions
  );

  const univer = new Univer({
    theme: resolveUniverTheme((options as any).theme) ?? defaultTheme,
    locale: options.locale ? resolveUniverLocale(options.locale) : LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, SlidesUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, SlidesUIEnUS),
    },
  });

  try {
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverUIPlugin, {
      container,
      header: true,
      toolbar: true,
      footer: true,
      contextMenu: true,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(UniverSlidesPlugin, {
      defaultZoom: options.defaultZoom,
      io:
        options.ioAdapter ??
        (options.onSave
          ? {
              onSave: (snap) => options.onSave!(snap),
            }
          : undefined),
    });
    univer.registerPlugin(UniverSlidesUIPlugin, {
      defaultOpenInspector: options.defaultOpenInspector ?? true,
    });

    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let deckUnit: any = null;
    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => deckUnit?.save(),
    });

    const initialData = cloneSnapshot(
      rawSnapshot ? createDefaultSlideUnitData(rawSnapshot) : createEmptySnapshot()
    );
    deckUnit = univerAPI.createSlideDeck(initialData);
    const unitId: string = deckUnit.getId();
    const dirtyTracker = createCommandDirtyTracker(univer, unitId);
    const ioService = univer.__getInjector().get(ISlideIoService);

    const getSnapshot = (): ISlideUnitData => cloneSnapshot(deckUnit.save());

    const loadSnapshot = async (nextSnap: Partial<ISlideUnitData>): Promise<ISlideUnitData> => {
      assertValidBrowserSlideSnapshot(nextSnap);
      const prev = getSnapshot();
      const cloned = cloneSnapshot(nextSnap as ISlideUnitData);
      cloned.id = unitId;
      const ok = dirtyTracker.runIgnored(() =>
        univerAPI.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
          unitId,
          snapshot: cloned,
        })
      );
      if (!ok) {
        dirtyTracker.runIgnored(() =>
          univerAPI.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
            unitId,
            snapshot: prev,
          })
        );
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Slides 演示文稿快照载入失败');
      }
      dirtyTracker.markDirty();
      return getSnapshot();
    };

    return {
      type: 'slides' as const,
      mode: 'workbench' as const,
      univerAPI,
      unitId,
      deck: deckUnit,
      getSnapshot,
      getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<ISlideUnitData> => ({
        snapshot: getSnapshot(),
        saveToken: dirtyTracker.captureSaveToken(),
      }),
      captureSaveToken: () => dirtyTracker.captureSaveToken(),
      save: () => getSnapshot(),
      loadSnapshot,
      isDirty: () => dirtyTracker.isDirty(),
      markSaved: (token?: BrowserSaveToken, saveOpts?: IMarkSavedOptions) =>
        dirtyTracker.markSaved(token, saveOpts),
      onDirtyChange: (cb: (dirty: boolean) => void) => dirtyTracker.onDirtyChange(cb),
      exportFile: async (expOpts?: {
        format?: 'pptx' | 'pdf';
        data?: Record<string, unknown>;
        signal?: AbortSignal;
      }): Promise<Uint8Array> => {
        throwIfBrowserAborted(expOpts?.signal);
        const fmt = (expOpts?.format ?? 'pptx').toLowerCase().replace(/^\./, '');
        const effectiveData = expOpts?.data ?? options.data;
        const baseSnap = getSnapshot();
        const readySnap = effectiveData
          ? ioService.compileTemplate(baseSnap, effectiveData)
          : baseSnap;
        if (fmt === 'pdf') {
          return await ioService.exportPdf(readySnap);
        }
        return await ioService.exportPptx(readySnap);
      },
      importFile: async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        impOpts?: { fileName?: string; signal?: AbortSignal }
      ): Promise<ISlideUnitData> => {
        throwIfBrowserAborted(impOpts?.signal);
        const bytes = await readSourceBytes(file);
        throwIfBrowserAborted(impOpts?.signal);
        const imported = await ioService.importPptx(bytes, { unitId });
        return await loadSnapshot(imported);
      },
      getBlocked: guard.getBlocked,
      dispose: createIdempotentDispose(() => {
        guard.disposable.dispose();
        dirtyTracker.dispose();
        univer.dispose();
      }),
    };
  } catch (err) {
    univer.dispose();
    throw err;
  }
}

export const mountSlides = mountWorkbench;
