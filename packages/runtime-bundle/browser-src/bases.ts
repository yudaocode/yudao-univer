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
  applyBaseRowReadScope,
  computeBaseDashboard,
  computeBaseGanttTasks,
  computeBasePivotView,
  createBaseSharedViewLink,
  createDefaultBaseUnitData,
  executeBaseAutomations,
  exportBasePrintHtml,
  exportBaseTableToCsv,
  exportBaseToPdfBytes,
  exportBaseToXlsxBytes,
  type IBaseAutomationExecutionOptions,
  type IBaseAutomationTriggerEvent,
  type IBaseIoAdapter,
  IBaseIoService,
  type IBaseRowScopeContext,
  type IBaseUnitData,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  ReplaceBaseSnapshotCommand,
  syncBaseTables,
  UNIVER_BASE_SCHEMA,
  UniverBasesPlugin,
  verifyAndExtractSharedBaseView,
} from '@yudaocode/univer-bases';
import '@yudaocode/univer-bases/facade';
import { UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import '@yudaocode/univer-bases-ui/facade';
import BasesUIEnUS from '@yudaocode/univer-bases-ui/locale/en-US';
import BasesUIZhCN from '@yudaocode/univer-bases-ui/locale/zh-CN';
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
  entry: 'bases',
});

export {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
  UNIVER_BASE_SCHEMA,
};

export function createEmptySnapshot(overrides?: Partial<IBaseUnitData>): IBaseUnitData {
  return createDefaultBaseUnitData(overrides);
}

export function assertValidBrowserBaseSnapshot(
  snapshot: unknown
): asserts snapshot is IBaseUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Bases 多维表快照无效：必须是非空对象');
  }
  const b = snapshot as Partial<IBaseUnitData>;
  if (
    !b.tables ||
    typeof b.tables !== 'object' ||
    Array.isArray(b.tables) ||
    Object.keys(b.tables).length === 0 ||
    !Array.isArray(b.tableOrder) ||
    b.tableOrder.length === 0
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Bases 多维表快照结构无效：缺少合法的 tables 或 tableOrder'
    );
  }
}

export const io = {
  encodeXlsx: async (
    snapshot: IBaseUnitData,
    options?: { tableIds?: string[] }
  ): Promise<Uint8Array> => exportBaseToXlsxBytes(snapshot, options),
  decodeXlsx: async (
    bytes: Uint8Array | ArrayBuffer,
    options?: { id?: string; name?: string }
  ): Promise<IBaseUnitData> => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    return importXlsxBytesToBase(u8, options);
  },
  encodeCsv: (
    snapshot: IBaseUnitData,
    tableId?: string,
    options?: { delimiter?: ',' | '\t'; viewId?: string; includeBom?: boolean }
  ): string => exportBaseTableToCsv(snapshot, tableId, options),
  decodeCsv: (
    csvText: string,
    options?: { id?: string; name?: string; tableId?: string; tableName?: string; delimiter?: ',' | '\t' }
  ): IBaseUnitData => {
    const table = importCsvToBaseTable(csvText, {
      tableId: options?.tableId,
      tableName: options?.tableName ?? options?.name,
      delimiter: options?.delimiter,
    });
    return createDefaultBaseUnitData({
      ...(options?.id ? { id: options.id } : {}),
      name: options?.name ?? table.name,
      activeTableId: table.id,
      activeViewId: table.activeViewId,
      tableOrder: [table.id],
      tables: { [table.id]: table },
    });
  },
  executeAutomations: (
    snapshot: IBaseUnitData,
    event: IBaseAutomationTriggerEvent,
    options?: IBaseAutomationExecutionOptions
  ) => executeBaseAutomations(snapshot, event, options),
  applyRowReadScope: (snapshot: IBaseUnitData, context: IBaseRowScopeContext) =>
    applyBaseRowReadScope(snapshot, context),
  syncTables: syncBaseTables,
  exportBaseToPdfBytes,
  exportBasePrintHtml,
  computeBasePivotView,
  computeBaseDashboard,
  computeBaseGanttTasks,
  createBaseSharedViewLink,
  verifyAndExtractSharedBaseView,
};

export interface IBrowserBasesMountOptions extends ICommandGuardOptions {
  mode?: 'edit' | 'view';
  snapshot?: Partial<IBaseUnitData> | null;
  locale?: 'zh-CN' | 'en-US';
  ioAdapter?: IBaseIoAdapter;
  hiddenMenus?: string[];
  onSave?: (snapshot: IBaseUnitData) => void | Promise<void>;
}

function normalizeBasesArgs(
  snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesMountOptions | null,
  maybeOptions?: IBrowserBasesMountOptions
): { snapshot: Partial<IBaseUnitData> | null; options: IBrowserBasesMountOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('tables' in snapshotOrOptions) &&
    !('tableOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserBasesMountOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IBaseUnitData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountBase(
  container: HTMLElement,
  snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesMountOptions | null,
  maybeOptions?: IBrowserBasesMountOptions
) {
  const { snapshot: rawSnapshot, options } = normalizeBasesArgs(snapshotOrOptions, maybeOptions);
  const mode: 'edit' | 'view' = options.mode === 'view' ? 'view' : 'edit';
  const isReadOnly = mode === 'view';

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
      header: !isReadOnly,
      toolbar: !isReadOnly,
      footer: true,
      contextMenu: !isReadOnly,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(UniverBasesPlugin, {
      io:
        options.ioAdapter ??
        (options.onSave
          ? {
              name: 'browser-bases-io',
              onSave: (snap) => options.onSave!(snap),
            }
          : undefined),
    });
    univer.registerPlugin(UniverBasesUIPlugin, {
      defaultOpenInspector: false,
    });

    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let baseUnit: any = null;
    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => baseUnit?.getSnapshot(),
    });

    const initialData = cloneSnapshot(rawSnapshot ? createDefaultBaseUnitData(rawSnapshot) : createEmptySnapshot());
    baseUnit = univerAPI.createBase(initialData);
    const unitId: string = baseUnit.getId();
    const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });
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
      mode,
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
