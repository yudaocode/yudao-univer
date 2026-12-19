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
  type BoardExportFormat,
  createDefaultBoardUnitData,
  IBoardIoService,
  type IBoardUnitData,
  importCsvToBoardStickies,
  parseMermaidToBoardElements,
  ReplaceBoardSnapshotCommand,
  UniverBoardsPlugin,
} from '@yudaocode/univer-boards';
import '@yudaocode/univer-boards/facade';
import { UniverBoardsUIPlugin } from '@yudaocode/univer-boards-ui';
import '@yudaocode/univer-boards-ui/facade';
import BoardsUIEnUS from '@yudaocode/univer-boards-ui/locale/en-US';
import BoardsUIZhCN from '@yudaocode/univer-boards-ui/locale/zh-CN';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidBrowserBoardSnapshot,
  createEmptySnapshot,
  type IBrowserBoardsMountOptions,
  io,
  mergeImportedBoardElements,
} from './boards';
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
  readBrowserSourceText as readSourceText,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-boards-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'boards-workbench',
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
};

export interface IBrowserBoardsWorkbenchOptions extends Omit<IBrowserBoardsMountOptions, 'mode'> {
  mode?: 'workbench';
  defaultOpenInspector?: boolean;
}

function normalizeBoardsWorkbenchArgs(
  snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsWorkbenchOptions | null,
  maybeOptions?: IBrowserBoardsWorkbenchOptions
): { snapshot: Partial<IBoardUnitData> | null; options: IBrowserBoardsWorkbenchOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('elements' in snapshotOrOptions) &&
    !('elementOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserBoardsWorkbenchOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot:
      (snapshotOrOptions as Partial<IBoardUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbench(
  containerOrOptions: HTMLElement | (IBrowserBoardsWorkbenchOptions & { container: HTMLElement }),
  snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsWorkbenchOptions | null,
  maybeOptions?: IBrowserBoardsWorkbenchOptions
) {
  const isObjArg =
    containerOrOptions &&
    typeof containerOrOptions === 'object' &&
    !(containerOrOptions instanceof HTMLElement) &&
    'container' in containerOrOptions;
  const container: HTMLElement = isObjArg
    ? (containerOrOptions as { container: HTMLElement }).container
    : (containerOrOptions as HTMLElement);
  const { snapshot: rawSnapshot, options } = normalizeBoardsWorkbenchArgs(
    isObjArg ? (containerOrOptions as IBrowserBoardsWorkbenchOptions) : snapshotOrOptions,
    maybeOptions
  );

  const univer = new Univer({
    theme: resolveUniverTheme((options as any).theme) ?? defaultTheme,
    locale: options.locale ? resolveUniverLocale(options.locale) : LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BoardsUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, BoardsUIEnUS),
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
    univer.registerPlugin(UniverBoardsPlugin, {
      io:
        options.ioAdapter ??
        (options.onSave
          ? {
              name: 'browser-boards-workbench-io',
              onSave: (snap) => options.onSave!(snap),
            }
          : undefined),
    });
    univer.registerPlugin(UniverBoardsUIPlugin, {
      defaultOpenInspector: options.defaultOpenInspector ?? true,
    });

    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let boardUnit: any = null;
    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => boardUnit?.save(),
    });

    const initialData = cloneSnapshot(
      rawSnapshot ? createDefaultBoardUnitData(rawSnapshot) : createEmptySnapshot()
    );
    boardUnit = univerAPI.createBoard(initialData);
    const unitId: string = boardUnit.getId();
    const dirtyTracker = createCommandDirtyTracker(univer, unitId);
    const ioService = univer.__getInjector().get(IBoardIoService);

    const getSnapshot = (): IBoardUnitData => cloneSnapshot(boardUnit.save());

    const loadSnapshot = async (nextSnap: Partial<IBoardUnitData>): Promise<IBoardUnitData> => {
      assertValidBrowserBoardSnapshot(nextSnap);
      const prev = getSnapshot();
      const cloned = cloneSnapshot(nextSnap as IBoardUnitData);
      cloned.id = unitId;
      const ok = dirtyTracker.runIgnored(() =>
        univerAPI.syncExecuteCommand(ReplaceBoardSnapshotCommand.id, {
          unitId,
          snapshot: cloned,
        })
      );
      if (!ok) {
        dirtyTracker.runIgnored(() => boardUnit.replaceSnapshot(prev));
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Boards 白板快照载入失败');
      }
      dirtyTracker.markDirty();
      return getSnapshot();
    };

    return {
      type: 'boards' as const,
      mode: 'workbench' as const,
      univerAPI,
      unitId,
      board: boardUnit,
      getSnapshot,
      getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IBoardUnitData> => ({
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
        format?: BoardExportFormat;
        signal?: AbortSignal;
      }): Promise<Uint8Array | string> => {
        throwIfBrowserAborted(expOpts?.signal);
        const fmt = (expOpts?.format ?? 'svg').toLowerCase().replace(/^\./, '');
        const snap = getSnapshot();
        if (fmt === 'pdf') return await ioService.exportPdf(snap);
        if (fmt === 'pptx') return ioService.exportPptx(snap);
        if (fmt === 'csv') return ioService.exportCsv(snap);
        if (fmt === 'mermaid' || fmt === 'mmd') return ioService.exportMermaid(snap);
        return ioService.exportSvg(snap);
      },
      importFile: async (
        file: File | Blob | Uint8Array | ArrayBuffer | string,
        impOpts?: { fileName?: string; signal?: AbortSignal }
      ): Promise<IBoardUnitData> => {
        throwIfBrowserAborted(impOpts?.signal);
        const text = await readSourceText(file);
        throwIfBrowserAborted(impOpts?.signal);
        const name = (impOpts?.fileName ?? (file as any)?.name ?? '').toLowerCase();
        const cur = getSnapshot();
        if (name.endsWith('.json')) {
          return await loadSnapshot(JSON.parse(text) as Partial<IBoardUnitData>);
        }
        if (name.endsWith('.csv')) {
          const stickies = importCsvToBoardStickies(text);
          return await loadSnapshot(mergeImportedBoardElements(cur, stickies));
        }
        const els = parseMermaidToBoardElements(text);
        return await loadSnapshot(mergeImportedBoardElements(cur, els));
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

export const mountBoard = mountWorkbench;
export {
  buildInkCustomShapePayload,
  convertBrushModelToPenModel,
  cycleInkPenAnchorPointType,
  deleteInkPenAnchor,
  findClosestInkPenHandle,
  findClosestInkPenSegment,
  getInkModelBounds,
  insertInkPenAnchorAt,
  moveInkPenAnchorPoint,
  setInkPenAnchorPointType,
} from '@yudaocode/univer-boards';
export {
  registerServerScript,
  setServerScriptRemoteExecutor,
} from '../src/collab-and-automation';
export { sanitizeResourceSvg } from '../src/resource-catalog';
export {
  mountResourcePickerModal,
  ResourcePicker,
  ResourcePickerService,
  ResourcePreviewCacheService,
} from '../src/resource-picker-ui';
