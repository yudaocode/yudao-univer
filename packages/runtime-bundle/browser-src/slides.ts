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
  checkSlideDeckSpellingAndTerms,
  compileSlidesWithDataset,
  computeMorphInterpolatedSlide,
  createDefaultSlideUnitData,
  decryptPptxBytes,
  encryptPptxBytes,
  evaluateMotionPathPoint,
  exportAllSlidesToImages,
  exportPptxBytes,
  exportSlidePageToDataUrl,
  exportSlidesToPdfBytes,
  findSlideDeckText,
  type ICompileSlideTemplateOptions,
  importPptxBytes,
  type IPptxExportOptions,
  type IPptxImportOptions,
  isEncryptedPptxBytes,
  type ISlideImageExportOptions,
  type ISlideIoAdapter,
  ISlideIoService,
  type ISlidePage,
  type ISlidePdfExportOptions,
  type ISlideUnitData,
  matchMorphSlidePairs,
  mergeSlideShapes,
  renderSlidePageToSvg,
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
  type ICommandGuardOptions,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
  readBrowserSourceBytes as readSourceBytes,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-slides-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'slides',
});

export {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
  UNIVER_SLIDE_SCHEMA,
};

export function createEmptySnapshot(overrides?: Partial<ISlideUnitData>): ISlideUnitData {
  return createDefaultSlideUnitData(overrides);
}

export function assertValidBrowserSlideSnapshot(
  snapshot: unknown
): asserts snapshot is ISlideUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Slides 演示文稿快照无效：必须是非空对象');
  }
  const s = snapshot as Partial<ISlideUnitData>;
  if (
    !s.slides ||
    typeof s.slides !== 'object' ||
    Array.isArray(s.slides) ||
    Object.keys(s.slides).length === 0 ||
    !Array.isArray(s.slideOrder) ||
    s.slideOrder.length === 0
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Slides 演示文稿快照结构无效：缺少合法的 slides 或 slideOrder'
    );
  }
}

export const io = {
  decodePptx: (
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions
  ): Promise<ISlideUnitData> => importPptxBytes(source, options),
  encodePptx: (
    snapshot: ISlideUnitData,
    options?: IPptxExportOptions
  ): Promise<Uint8Array> => exportPptxBytes(snapshot, options),
  encodePdf: (
    snapshot: ISlideUnitData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array> => exportSlidesToPdfBytes(snapshot, options),
  compileTemplate: (
    snapshot: ISlideUnitData,
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions
  ): ISlideUnitData => compileSlidesWithDataset(snapshot, datasets, options),
  encodeSlideImage: (
    snapshot: ISlideUnitData,
    slideId: string,
    options?: ISlideImageExportOptions
  ) => exportSlidePageToDataUrl(snapshot, slideId, options),
  encodeAllSlideImages: (
    snapshot: ISlideUnitData,
    options?: ISlideImageExportOptions
  ) => exportAllSlidesToImages(snapshot, options),
  matchMorphPairs: (fromSlide: ISlidePage, toSlide: ISlidePage) =>
    matchMorphSlidePairs(fromSlide, toSlide),
  computeMorphSlide: (fromSlide: ISlidePage, toSlide: ISlidePage, progress: number) =>
    computeMorphInterpolatedSlide(fromSlide, toSlide, progress),
  mergeSlideShapes,
  findSlideDeckText,
  renderSlidePageToSvg,
  encryptPptxBytes,
  decryptPptxBytes,
  isEncryptedPptxBytes,
  evaluateMotionPathPoint,
  checkSlideDeckSpellingAndTerms,
};

export interface IBrowserSlidesMountOptions extends ICommandGuardOptions {
  mode?: 'edit' | 'view';
  snapshot?: Partial<ISlideUnitData> | null;
  data?: Record<string, unknown>;
  locale?: 'zh-CN' | 'en-US';
  defaultZoom?: number;
  ioAdapter?: ISlideIoAdapter;
  hiddenMenus?: string[];
  onSave?: (snapshot: ISlideUnitData) => void | Promise<void>;
}

function normalizeSlidesArgs(
  snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesMountOptions | null,
  maybeOptions?: IBrowserSlidesMountOptions
): { snapshot: Partial<ISlideUnitData> | null; options: IBrowserSlidesMountOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('slides' in snapshotOrOptions) &&
    !('slideOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserSlidesMountOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot:
      (snapshotOrOptions as Partial<ISlideUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountSlides(
  container: HTMLElement,
  snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesMountOptions | null,
  maybeOptions?: IBrowserSlidesMountOptions
) {
  const { snapshot: rawSnapshot, options } = normalizeSlidesArgs(snapshotOrOptions, maybeOptions);
  const mode: 'edit' | 'view' = options.mode === 'view' ? 'view' : 'edit';
  const isReadOnly = mode === 'view';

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
      header: !isReadOnly,
      toolbar: !isReadOnly,
      footer: true,
      contextMenu: !isReadOnly,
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
      defaultOpenInspector: false,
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
    const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });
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
      mode,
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
