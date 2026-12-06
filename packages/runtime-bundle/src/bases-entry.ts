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
  createSampleProjectBaseData,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  type IBaseIoAdapter,
  IBaseIoService,
  type IBaseUnitData,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  ReplaceBaseSnapshotCommand,
  UNIVER_BASE_SCHEMA,
  UniverBasesPlugin,
} from '@yudaocode/univer-bases';
import '@yudaocode/univer-bases/facade';
import {
  type IUniverBasesUIConfig,
  ToggleBaseInspectorOperation,
  UniverBasesUIPlugin,
} from '@yudaocode/univer-bases-ui';
import '@yudaocode/univer-bases-ui/facade';
import BasesUIEnUS from '@yudaocode/univer-bases-ui/locale/en-US';
import BasesUIZhCN from '@yudaocode/univer-bases-ui/locale/zh-CN';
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
  IMountBasesOptions,
} from './types';

installSharedRuntimeFacade();

export {
  createDefaultBaseUnitData,
  createSampleProjectBaseData,
  defaultTheme,
  exportBaseTableToCsv as encodeCsv,
  exportBaseToXlsxBytes as encodeXlsx,
  greenTheme,
  importCsvToBaseTable as decodeCsv,
  importXlsxBytesToBase as decodeXlsx,
  UNIVER_BASE_SCHEMA,
};

export function assertValidBaseSnapshot(snapshot: unknown): asserts snapshot is IBaseUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Bases 多维表快照无效：必须是非空对象');
  }
  const candidate = snapshot as Partial<IBaseUnitData>;
  if (
    !candidate.tables ||
    typeof candidate.tables !== 'object' ||
    Array.isArray(candidate.tables) ||
    Object.keys(candidate.tables).length === 0 ||
    !Array.isArray(candidate.tableOrder) ||
    candidate.tableOrder.length === 0
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Bases 多维表快照结构无效：缺少合法的 tables 或 tableOrder'
    );
  }
}

function inferBaseImportFormat(fileName?: string): BaseIoFormat {
  const lower = (fileName ?? '').toLowerCase();
  if (lower.endsWith('.csv')) return 'csv';
  if (lower.endsWith('.tsv')) return 'tsv';
  if (lower.endsWith('.json')) return 'json';
  return 'xlsx';
}

function buildBaseIoAdapterFromOptions(options: IMountBasesOptions): IBaseIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-bases-io' : 'builtin-pure-ts',
    onSave: options.onSave
      ? async (snapshot) => {
          await options.onSave!(snapshot);
        }
      : undefined,
  };
}

export function mountBases(
  container: HTMLElement,
  options: IMountBasesOptions = {}
): IDesignerHandle<IBaseUnitData> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const isReadOnly = mode === 'view' || options.readOnly === true;
  const registerUiPlugin = mode !== 'canvas';
  const showInspector = options.defaultOpenInspector ?? (mode === 'workbench' && !isReadOnly);

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, BasesUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, BasesUIEnUS),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverBasesPlugin, {
    io: buildBaseIoAdapterFromOptions(options),
  });

  if (registerUiPlugin) {
    const uiConfig: Partial<IUniverBasesUIConfig> = {
      defaultOpenInspector: showInspector,
    };
    univer.registerPlugin(UniverBasesUIPlugin, uiConfig);
  }

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );

  const initialData = deepCloneSnapshot(options.snapshot ?? {});
  const base = univerAPI.createBase(initialData);
  const unitId = base.getId();
  const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });

  const applyBaseSnapshotAtomic = (nextSnapshot: IBaseUnitData) => {
    assertValidBaseSnapshot(nextSnapshot);
    const prev = deepCloneSnapshot(base.getSnapshot());
    const cloned = deepCloneSnapshot(nextSnapshot);
    cloned.id = unitId;
    const ok = dirtyTracker.runIgnored(() =>
      univerAPI.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
        unitId,
        snapshot: cloned,
      })
    );
    if (!ok) {
      dirtyTracker.runIgnored(() => {
        base.loadSnapshot(prev);
      });
      throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Bases 多维表快照载入失败');
    }
    dirtyTracker.markDirty();
  };

  const handle: IDesignerHandle<IBaseUnitData> = {
    type: 'bases',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => base.getSnapshot(),
    getSnapshotWithSaveToken: () => ({
      snapshot: base.getSnapshot(),
      saveToken: dirtyTracker.captureSaveToken(),
    }),
    captureSaveToken: () => dirtyTracker.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      applyBaseSnapshotAtomic(nextSnapshot);
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      applyBaseSnapshotAtomic(importedSnapshot);
    },
    isDirty: () => dirtyTracker.isDirty(),
    markSaved: (token, saveOpts) => dirtyTracker.markSaved(token, saveOpts),
    onDirtyChange: (cb) => dirtyTracker.onDirtyChange(cb),
    getIoCapabilities: () => ({
      formats: {
        import: ['xlsx', 'csv', 'tsv', 'json'],
        export: ['xlsx', 'csv', 'tsv', 'json'],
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
            ? (hostRes as { snapshot: IBaseUnitData }).snapshot
            : (hostRes as IBaseUnitData);
        return {
          snapshot: snap,
          warnings: [],
          executedBy: 'server',
          fileName: file.name,
        };
      }

      const ioService = univer.__getInjector().get(IBaseIoService);
      const fmt = inferBaseImportFormat(file.name);
      const source =
        fmt === 'xlsx' ? await readSourceBytes(file) : await readSourceText(file);
      throwIfBrowserAborted(impOpts?.signal);
      const snapshot = await ioService.importBase(source, fmt, {
        id: unitId,
        name: file.name ? file.name.replace(/\.[^.]+$/, '') : undefined,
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
            univerAPI.syncExecuteCommand(ToggleBaseInspectorOperation.id, { open: true });
          } else if (nextMode === 'view' || nextMode === 'canvas') {
            univerAPI.syncExecuteCommand(ToggleBaseInspectorOperation.id, { open: false });
          }
        } catch {
          // Optional UI operation guard in headless environments
        }
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const rawFmt = (expOpts?.format ?? 'xlsx').toLowerCase().replace(/^\./, '');
      const fmt: BaseIoFormat =
        rawFmt === 'csv' || rawFmt === 'tsv' || rawFmt === 'json' ? rawFmt : 'xlsx';
      const target = expOpts?.target ?? options.defaultIoTarget ?? 'auto';
      const snap = base.getSnapshot();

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

      const ioService = univer.__getInjector().get(IBaseIoService);
      return await ioService.exportBase(snap, fmt);
    },
    importFile: async (file, impOpts) => {
      const staged = await handle.stageImport!(file, impOpts);
      throwIfBrowserAborted(impOpts?.signal);
      applyBaseSnapshotAtomic(staged.snapshot);
      return base.getSnapshot();
    },
    save: async () => {
      const ioService = univer.__getInjector().get(IBaseIoService);
      await ioService.saveBase(base.getSnapshot());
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
