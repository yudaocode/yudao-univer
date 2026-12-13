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
  BOARD_RESOURCE_STENCIL_PACKS,
  BOARD_SCENE_TEMPLATES,
  type BoardExportFormat,
  createBoardFromTemplate,
  createDefaultBoardUnitData,
  exportBoardPrintHtml,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToSvg,
  type IBoardElement,
  type IBoardIoAdapter,
  IBoardIoService,
  type IBoardUnitData,
  type IExportBoardMermaidOptions,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardSvgOptions,
  importCsvToBoardStickies,
  type IImportDocTilerOptions,
  importDeckOrPdfToBoardFrames,
  importPdfBytesToBoardElements,
  importPptxBytesToBoardElements,
  type IParseMermaidOptions,
  isElementConcealedByFrame,
  parseMermaidToBoardElements,
  renderBoardLatexDataUri,
  renderBoardLatexSvg,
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
  entry: 'boards',
});

export {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
};

export function mergeImportedBoardElements(
  baseSnapshot: IBoardUnitData,
  importedElements: IBoardElement[]
): IBoardUnitData {
  const next = cloneSnapshot(baseSnapshot);
  for (const el of importedElements) {
    next.elements[el.id] = cloneSnapshot(el);
    if (!next.elementOrder.includes(el.id)) {
      next.elementOrder.push(el.id);
    }
    if (el.type === 'frame' && !next.frameOrder.includes(el.id)) {
      next.frameOrder.push(el.id);
    }
  }
  return next;
}

export function createEmptySnapshot(overrides?: Partial<IBoardUnitData>): IBoardUnitData {
  return createDefaultBoardUnitData(overrides);
}

export function assertValidBrowserBoardSnapshot(
  snapshot: unknown
): asserts snapshot is IBoardUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Boards 白板快照无效：必须是非空对象');
  }
  const b = snapshot as Partial<IBoardUnitData>;
  if (
    !b.elements ||
    typeof b.elements !== 'object' ||
    Array.isArray(b.elements) ||
    !Array.isArray(b.elementOrder)
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Boards 白板快照结构无效：缺少合法的 elements 或 elementOrder'
    );
  }
}

export const io = {
  parseMermaid: (
    mermaidCode: string,
    options?: IParseMermaidOptions
  ): IBoardElement[] => parseMermaidToBoardElements(mermaidCode, options),
  encodeMermaid: (
    snapshot: IBoardUnitData,
    options?: IExportBoardMermaidOptions
  ): string => exportBoardToMermaid(snapshot, options),
  encodeSvg: (
    snapshot: IBoardUnitData,
    options?: IExportBoardSvgOptions
  ): string => exportBoardToSvg(snapshot, options),
  encodePdf: (
    snapshot: IBoardUnitData,
    options?: IExportBoardPdfOptions
  ): Promise<Uint8Array> => exportBoardToPdfBytes(snapshot, options),
  encodePptx: (
    snapshot: IBoardUnitData,
    options?: IExportBoardPptxOptions
  ): Uint8Array => exportBoardToPptxBytes(snapshot, options),
  encodeCsv: (snapshot: IBoardUnitData): string => exportBoardToCsv(snapshot),
  importPdfPages: (
    pdfBytes: Uint8Array,
    options?: IImportDocTilerOptions
  ) => importPdfBytesToBoardElements(pdfBytes, options),
  importPptxPages: (
    pptxBytes: Uint8Array,
    options?: IImportDocTilerOptions
  ) => importPptxBytesToBoardElements(pptxBytes, options),
  importDeckOrPdfFrames: importDeckOrPdfToBoardFrames,
  renderBoardLatexSvg,
  renderBoardLatexDataUri,
  exportBoardPrintHtml,
  createBoardFromTemplate,
  isElementConcealedByFrame,
  BOARD_RESOURCE_STENCIL_PACKS,
  BOARD_SCENE_TEMPLATES,
};

export interface IBrowserBoardsMountOptions extends ICommandGuardOptions {
  mode?: 'edit' | 'view';
  snapshot?: Partial<IBoardUnitData> | null;
  locale?: 'zh-CN' | 'en-US';
  ioAdapter?: IBoardIoAdapter;
  hiddenMenus?: string[];
  onSave?: (snapshot: IBoardUnitData) => void | Promise<void>;
}

function normalizeBoardsArgs(
  snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsMountOptions | null,
  maybeOptions?: IBrowserBoardsMountOptions
): { snapshot: Partial<IBoardUnitData> | null; options: IBrowserBoardsMountOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('elements' in snapshotOrOptions) &&
    !('elementOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserBoardsMountOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot:
      (snapshotOrOptions as Partial<IBoardUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountBoard(
  container: HTMLElement,
  snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsMountOptions | null,
  maybeOptions?: IBrowserBoardsMountOptions
) {
  const { snapshot: rawSnapshot, options } = normalizeBoardsArgs(snapshotOrOptions, maybeOptions);
  const mode: 'edit' | 'view' = options.mode === 'view' ? 'view' : 'edit';
  const isReadOnly = mode === 'view';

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
      header: !isReadOnly,
      toolbar: !isReadOnly,
      footer: true,
      contextMenu: !isReadOnly,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(UniverBoardsPlugin, {
      io:
        options.ioAdapter ??
        (options.onSave
          ? {
              name: 'browser-boards-io',
              onSave: (snap) => options.onSave!(snap),
            }
          : undefined),
    });
    univer.registerPlugin(UniverBoardsUIPlugin, {
      defaultOpenInspector: false,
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
    const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });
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
      mode,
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
