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
  type BaseIoFormat,
  createDefaultBaseUnitData,
  IBaseIoService,
  type IBaseUnitData,
  ReplaceBaseSnapshotCommand,
  UNIVER_BASE_SCHEMA,
  UniverBasesPlugin,
} from '@yudaocode/univer-bases';
import '@yudaocode/univer-bases/facade';
import { UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import '@yudaocode/univer-bases-ui/facade';
import BasesUIEnUS from '@yudaocode/univer-bases-ui/locale/en-US';
import BasesUIZhCN from '@yudaocode/univer-bases-ui/locale/zh-CN';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidBrowserBaseSnapshot,
  createEmptySnapshot,
  type IBrowserBasesMountOptions,
  io,
} from './bases';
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
  readBrowserSourceText as readSourceText,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-bases-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'bases-workbench',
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
  UNIVER_BASE_SCHEMA,
};

export interface IBrowserBasesWorkbenchOptions extends Omit<IBrowserBasesMountOptions, 'mode'> {
  mode?: 'workbench';
  defaultOpenInspector?: boolean;
}

function normalizeBasesWorkbenchArgs(
  snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesWorkbenchOptions | null,
  maybeOptions?: IBrowserBasesWorkbenchOptions
): { snapshot: Partial<IBaseUnitData> | null; options: IBrowserBasesWorkbenchOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('tables' in snapshotOrOptions) &&
    !('tableOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserBasesWorkbenchOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IBaseUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbench(
  containerOrOptions: HTMLElement | (IBrowserBasesWorkbenchOptions & { container: HTMLElement }),
  snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesWorkbenchOptions | null,
  maybeOptions?: IBrowserBasesWorkbenchOptions
) {
  const isObjArg =
    containerOrOptions &&
    typeof containerOrOptions === 'object' &&
    !(containerOrOptions instanceof HTMLElement) &&
    'container' in containerOrOptions;
  const container: HTMLElement = isObjArg
    ? (containerOrOptions as { container: HTMLElement }).container
    : (containerOrOptions as HTMLElement);
  const { snapshot: rawSnapshot, options } = normalizeBasesWorkbenchArgs(
    isObjArg ? (containerOrOptions as IBrowserBasesWorkbenchOptions) : snapshotOrOptions,
    maybeOptions
  );

  const univer = new Univer({
    theme: resolveUniverTheme((options as any).theme) ?? defaultTheme,
    locale: options.locale ? resolveUniverLocale(options.locale) : LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BasesUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, BasesUIEnUS),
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
    univer.registerPlugin(UniverBasesPlugin, {
      io:
        options.ioAdapter ??
        (options.onSave
          ? {
              name: 'browser-bases-workbench-io',
              onSave: (snap) => options.onSave!(snap),
            }
          : undefined),
    });
    univer.registerPlugin(UniverBasesUIPlugin, {
      defaultOpenInspector: options.defaultOpenInspector ?? true,
    });

    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let baseUnit: any = null;
    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => baseUnit?.getSnapshot(),
    });

    const initialData = cloneSnapshot(
      rawSnapshot ? createDefaultBaseUnitData(rawSnapshot) : createEmptySnapshot()
    );
    baseUnit = univerAPI.createBase(initialData);
    const unitId: string = baseUnit.getId();
    const dirtyTracker = createCommandDirtyTracker(univer, unitId);
    const ioService = univer.__getInjector().get(IBaseIoService);

    const getSnapshot = (): IBaseUnitData => cloneSnapshot(baseUnit.getSnapshot());

    const loadSnapshot = async (nextSnap: Partial<IBaseUnitData>): Promise<IBaseUnitData> => {
      assertValidBrowserBaseSnapshot(nextSnap);
      const prev = getSnapshot();
      const cloned = cloneSnapshot(nextSnap as IBaseUnitData);
      cloned.id = unitId;
      const ok = dirtyTracker.runIgnored(() =>
        univerAPI.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
          unitId,
          snapshot: cloned,
        })
      );
      if (!ok) {
        dirtyTracker.runIgnored(() => baseUnit.loadSnapshot(prev));
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Bases 多维表快照载入失败');
      }
      dirtyTracker.markDirty();
      return getSnapshot();
    };

    return {
      type: 'bases' as const,
      mode: 'workbench' as const,
      univerAPI,
      unitId,
      base: baseUnit,
      getSnapshot,
      getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IBaseUnitData> => ({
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
        format?: BaseIoFormat;
        tableId?: string;
        signal?: AbortSignal;
      }): Promise<Uint8Array | string> => {
        throwIfBrowserAborted(expOpts?.signal);
        const fmt = (expOpts?.format ?? 'xlsx').toLowerCase().replace(/^\./, '') as BaseIoFormat;
        return await ioService.exportBase(getSnapshot(), fmt, { tableId: expOpts?.tableId });
      },
      importFile: async (
        file: File | Blob | Uint8Array | ArrayBuffer | string,
        impOpts?: { format?: BaseIoFormat; fileName?: string; signal?: AbortSignal }
      ): Promise<IBaseUnitData> => {
        throwIfBrowserAborted(impOpts?.signal);
        const name = impOpts?.fileName ?? (file as any)?.name ?? '';
        const fmt: BaseIoFormat =
          impOpts?.format ??
          (name.toLowerCase().endsWith('.csv')
            ? 'csv'
            : name.toLowerCase().endsWith('.tsv')
              ? 'tsv'
              : name.toLowerCase().endsWith('.json')
                ? 'json'
                : 'xlsx');
        const src = fmt === 'xlsx' ? await readSourceBytes(file) : await readSourceText(file);
        throwIfBrowserAborted(impOpts?.signal);
        const imported = await ioService.importBase(src, fmt, { id: unitId });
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

export const mountBase = mountWorkbench;
