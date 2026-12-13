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
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToSvg,
  type IBoardElement,
  type IBoardIoAdapter,
  IBoardIoService,
  type IBoardUnitData,
  importCsvToBoardStickies,
  parseMermaidToBoardElements,
  ReplaceBoardSnapshotCommand,
  UniverBoardsPlugin,
} from '@yudaocode/univer-boards';
import '@yudaocode/univer-boards/facade';
import {
  type IUniverBoardsUIConfig,
  ToggleBoardInspectorOperation,
  UniverBoardsUIPlugin,
} from '@yudaocode/univer-boards-ui';
import '@yudaocode/univer-boards-ui/facade';
import BoardsUIEnUS from '@yudaocode/univer-boards-ui/locale/en-US';
import BoardsUIZhCN from '@yudaocode/univer-boards-ui/locale/zh-CN';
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
import { attachMountOverlays, readSourceText } from './mount-overlays';
import { installSharedRuntimeFacade } from './runtime-facade';
import type {
  DesignerMode,
  IDesignerHandle,
  IMountBoardsOptions,
} from './types';

installSharedRuntimeFacade();

export {
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  defaultTheme,
  exportBoardToCsv as encodeBoardCsv,
  exportBoardToMermaid as encodeMermaid,
  exportBoardToPdfBytes as encodeBoardPdf,
  exportBoardToPptxBytes as encodeBoardPptx,
  exportBoardToSvg as encodeSvg,
  greenTheme,
  importCsvToBoardStickies,
  parseMermaidToBoardElements as parseMermaid,
};

export function assertValidBoardSnapshot(snapshot: unknown): asserts snapshot is IBoardUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Boards 白板快照无效：必须是非空对象');
  }
  const candidate = snapshot as Partial<IBoardUnitData>;
  if (
    !candidate.elements ||
    typeof candidate.elements !== 'object' ||
    Array.isArray(candidate.elements) ||
    !Array.isArray(candidate.elementOrder)
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Boards 白板快照结构无效：缺少合法的 elements 或 elementOrder'
    );
  }
}

function buildBoardIoAdapterFromOptions(options: IMountBoardsOptions): IBoardIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-boards-io' : 'pure-ts-default',
    onSave: options.onSave
      ? async (snapshot) => {
          await options.onSave!(snapshot);
        }
      : undefined,
  };
}

export function buildBoardSnapshotFromElements(
  baseSnapshot: IBoardUnitData,
  importedElements: IBoardElement[],
  replaceExisting = false
): IBoardUnitData {
  const next = replaceExisting
    ? createDefaultBoardUnitData({
        id: baseSnapshot.id,
        name: baseSnapshot.name,
        gridStyle: baseSnapshot.gridStyle,
        backgroundColor: baseSnapshot.backgroundColor,
        viewport: baseSnapshot.viewport,
      })
    : deepCloneSnapshot(baseSnapshot);

  for (const el of importedElements) {
    next.elements[el.id] = deepCloneSnapshot(el);
    if (!next.elementOrder.includes(el.id)) {
      next.elementOrder.push(el.id);
    }
    if (el.type === 'frame' && !next.frameOrder.includes(el.id)) {
      next.frameOrder.push(el.id);
    }
  }
  return next;
}

export function mountBoards(
  container: HTMLElement,
  options: IMountBoardsOptions = {}
): IDesignerHandle<IBoardUnitData> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const isReadOnly = mode === 'view' || options.readOnly === true;
  const registerUiPlugin = mode !== 'canvas';
  const showInspector = options.defaultOpenInspector ?? (mode === 'workbench' && !isReadOnly);

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BoardsUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, BoardsUIEnUS),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverBoardsPlugin, {
    io: buildBoardIoAdapterFromOptions(options),
  });

  if (registerUiPlugin) {
    const uiConfig: Partial<IUniverBoardsUIConfig> = {
      defaultOpenInspector: showInspector,
    };
    univer.registerPlugin(UniverBoardsUIPlugin, uiConfig);
  }

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );

  const initialData = deepCloneSnapshot(options.snapshot ?? {});
  const board = univerAPI.createBoard(initialData);
  const unitId = board.getId();
  const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });

  const applyBoardSnapshotAtomic = (nextSnapshot: IBoardUnitData) => {
    assertValidBoardSnapshot(nextSnapshot);
    const prev = deepCloneSnapshot(board.save());
    const cloned = deepCloneSnapshot(nextSnapshot);
    cloned.id = unitId;
    const ok = dirtyTracker.runIgnored(() =>
      univerAPI.syncExecuteCommand(ReplaceBoardSnapshotCommand.id, {
        unitId,
        snapshot: cloned,
      })
    );
    if (!ok) {
      dirtyTracker.runIgnored(() => {
        board.replaceSnapshot(prev);
      });
      throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Boards 白板快照载入失败');
    }
    dirtyTracker.markDirty();
  };

  const handle: IDesignerHandle<IBoardUnitData> = {
    type: 'boards',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => board.save(),
    getSnapshotWithSaveToken: () => ({
      snapshot: board.save(),
      saveToken: dirtyTracker.captureSaveToken(),
    }),
    captureSaveToken: () => dirtyTracker.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      applyBoardSnapshotAtomic(nextSnapshot);
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      applyBoardSnapshotAtomic(importedSnapshot);
    },
    isDirty: () => dirtyTracker.isDirty(),
    markSaved: (token, saveOpts) => dirtyTracker.markSaved(token, saveOpts),
    onDirtyChange: (cb) => dirtyTracker.onDirtyChange(cb),
    getIoCapabilities: () => ({
      formats: {
        import: ['mmd', 'mermaid', 'csv', 'json'],
        export: ['svg', 'pdf', 'pptx', 'csv', 'mermaid'],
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
            ? (hostRes as { snapshot: IBoardUnitData }).snapshot
            : (hostRes as IBoardUnitData);
        return {
          snapshot: snap,
          warnings: [],
          executedBy: 'server',
          fileName: file.name,
        };
      }

      const rawText = await readSourceText(file);
      throwIfBrowserAborted(impOpts?.signal);
      const lowerName = (file.name ?? '').toLowerCase();
      const baseSnap = board.save();

      if (lowerName.endsWith('.json')) {
        const parsed = createDefaultBoardUnitData({
          ...(JSON.parse(rawText) as Partial<IBoardUnitData>),
          id: unitId,
        });
        return {
          snapshot: parsed,
          warnings: [],
          executedBy: 'browser',
          fileName: file.name,
        };
      }

      if (lowerName.endsWith('.csv')) {
        const stickies = importCsvToBoardStickies(rawText);
        return {
          snapshot: buildBoardSnapshotFromElements(baseSnap, stickies, false),
          warnings: [],
          executedBy: 'browser',
          fileName: file.name,
        };
      }

      const mermaidEls = parseMermaidToBoardElements(rawText);
      return {
        snapshot: buildBoardSnapshotFromElements(baseSnap, mermaidEls, false),
        warnings: [],
        executedBy: 'browser',
        fileName: file.name,
      };
    },
    setMode: async (nextMode) => {
      dirtyTracker.runIgnored(() => {
        try {
          if (nextMode === 'workbench') {
            univerAPI.syncExecuteCommand(ToggleBoardInspectorOperation.id, { open: true });
          } else if (nextMode === 'view' || nextMode === 'canvas') {
            univerAPI.syncExecuteCommand(ToggleBoardInspectorOperation.id, { open: false });
          }
        } catch {
          // Optional UI operation guard in headless environments
        }
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const fmt = (expOpts?.format ?? 'svg').toLowerCase().replace(/^\./, '');
      const target = expOpts?.target ?? options.defaultIoTarget ?? 'auto';
      const snap = board.save();

      if (options.onExport && target === 'server') {
        const res = await options.onExport({
          format: fmt,
          snapshot: snap,
          data: expOpts?.data,
          target: 'server',
          signal: expOpts?.signal,
        });
        throwIfBrowserAborted(expOpts?.signal);
        if (typeof res === 'string' || res instanceof Uint8Array) return res;
        if (res instanceof ArrayBuffer) return new Uint8Array(res);
        if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
      }

      const ioService = univer.__getInjector().get(IBoardIoService);
      if (fmt === 'pdf') {
        return await ioService.exportPdf(snap);
      }
      if (fmt === 'pptx') {
        return ioService.exportPptx(snap);
      }
      if (fmt === 'csv') {
        return ioService.exportCsv(snap);
      }
      if (fmt === 'mermaid' || fmt === 'mmd') {
        return ioService.exportMermaid(snap);
      }
      return ioService.exportSvg(snap);
    },
    importFile: async (file, impOpts) => {
      const staged = await handle.stageImport!(file, impOpts);
      throwIfBrowserAborted(impOpts?.signal);
      applyBoardSnapshotAtomic(staged.snapshot);
      return board.save();
    },
    save: async () => {
      const ioService = univer.__getInjector().get(IBoardIoService);
      await ioService.getAdapter().onSave?.(board.save());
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
