import {
  CommandType,
  CustomCommandExecutionError,
  ICommandService,
  type IDisposable,
  IUndoRedoService,
  RedoCommandId,
  UndoCommandId,
  type Univer,
} from '@univerjs/core';
import type { IDocDatasetField, IDocDatasetGroup } from '@yudaocode/univer-docs';
import type { IPdfDatasetField, IPdfDatasetSchema } from '@yudaocode/univer-pdfs';
import type { ISheetDatasetField, ISheetDatasetGroup } from '@yudaocode/univer-sheets';

declare const __YUDAO_RUNTIME_VERSION__: string;

export const BROWSER_RUNTIME_VERSION: string =
  typeof __YUDAO_RUNTIME_VERSION__ !== 'undefined' ? __YUDAO_RUNTIME_VERSION__ : '1.6.216';

export const UNIVER_BASE_VERSION = '1.6.2';

export const EXTRA_CHINESE_FONTS = [
  '微软雅黑',
  '宋体',
  '黑体',
  '楷体',
  '仿宋',
  '新宋体',
  '华文新魏',
  '华文行楷',
  '华文隶书',
];

export type BrowserSnapshotLoadErrorCode = 'INVALID_SNAPSHOT' | 'LOAD_FAILED';

export class BrowserSnapshotLoadError extends Error {
  readonly code: BrowserSnapshotLoadErrorCode;
  readonly cause?: unknown;

  constructor(code: BrowserSnapshotLoadErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'BrowserSnapshotLoadError';
    this.code = code;
    if (cause !== undefined) {
      this.cause = cause;
    }
  }
}

export function createBrowserAbortError(message = 'The IO operation was aborted.'): Error {
  if (typeof DOMException !== 'undefined') {
    return new DOMException(message, 'AbortError');
  }
  const err = new Error(message);
  err.name = 'AbortError';
  return err;
}

export function throwIfBrowserAborted(signal?: AbortSignal, message?: string): void {
  if (signal?.aborted) {
    throw createBrowserAbortError(message);
  }
}

export function assertValidWorkbookSnapshot(snapshot: unknown): void {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Excel 工作簿快照无效：必须是非空对象');
  }
  const wb = snapshot as Record<string, unknown>;
  if (!wb.sheets || typeof wb.sheets !== 'object' || Array.isArray(wb.sheets)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Excel 工作簿快照结构无效：缺少 sheets 对象');
  }
  const sheetsMap = wb.sheets as Record<string, unknown>;
  if (Object.keys(sheetsMap).length === 0) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Excel 工作簿快照结构无效：sheets 不能为空');
  }
  if (wb.sheetOrder !== undefined) {
    if (
      !Array.isArray(wb.sheetOrder) ||
      wb.sheetOrder.length === 0 ||
      !wb.sheetOrder.some((sid) => Boolean(typeof sid === 'string' && sid && sheetsMap[sid]))
    ) {
      throw new BrowserSnapshotLoadError(
        'INVALID_SNAPSHOT',
        'Excel 工作簿快照结构无效：sheetOrder 未指向任何有效工作表'
      );
    }
  }
}

export function assertValidDocSnapshot(snapshot: unknown): void {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Word 文档快照无效：必须是非空对象');
  }
  const body = (snapshot as { body?: { dataStream?: unknown } }).body;
  if (
    !body ||
    typeof body !== 'object' ||
    typeof body.dataStream !== 'string' ||
    body.dataStream.length < 2 ||
    !body.dataStream.endsWith('\r\n')
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Word 文档快照结构无效：缺少以 \\r\\n 结尾的 body.dataStream'
    );
  }
}

export function createIdempotentDispose<TResult extends void | Promise<void>>(
  fn: () => TResult
): () => void | Promise<void> {
  let called = false;
  let memoResult: void | Promise<void>;
  return () => {
    if (called) return memoResult;
    called = true;
    memoResult = fn();
    return memoResult;
  };
}

export interface IBrowserDirtyStateMethods {
  /** Returns `true` when unsaved edits or an unpersisted `loadSnapshot` exist since mount or last `markSaved()`. */
  isDirty(): boolean;
  /** Resets the current document/workbook state as the clean saved baseline (`isDirty() -> false`). */
  markSaved(): void;
  /** Subscribes to dirty state transitions (`false -> true` or `true -> false`); returns an unsubscribe function. */
  onDirtyChange(listener: (dirty: boolean) => void): () => void;
}

export interface ICommandDirtyTracker extends IBrowserDirtyStateMethods {
  markDirty(): void;
  runIgnored<T>(fn: () => T): T;
  runIgnoredAsync<T>(fn: () => Promise<T>): Promise<T>;
  dispose(): void;
}

const IGNORED_FORMULA_AND_VIEW_MUTATIONS = new Set<string>([
  'sheet.mutation.set-formula-calculation-result',
  'sheet.mutation.set-formula-calculation-notification',
  'sheet.mutation.set-formula-calculation-stop',
  'sheet.mutation.set-formula-calculation-start',
  'sheet.mutation.set-scroll',
  'sheet.mutation.set-zoom-ratio',
  'doc.mutation.set-zoom-ratio',
]);

function readUnitUndoSnapshot(
  undoRedoService: IUndoRedoService | null,
  unitId: string
): { count: number; topRef: unknown } {
  if (!undoRedoService) {
    return { count: 0, topRef: null };
  }
  const stacks: Map<string, unknown[]> | undefined = (undoRedoService as any)._undoStacks;
  if (stacks && typeof stacks.get === 'function') {
    const list = stacks.get(unitId);
    const count = Array.isArray(list) ? list.length : 0;
    const topRef = count > 0 ? list![count - 1] : null;
    return { count, topRef };
  }
  const status = undoRedoService.getUndoRedoStatus?.(unitId) ?? { undos: 0, redos: 0 };
  const topRef = status.undos > 0 ? (undoRedoService.pitchTopUndoElement?.() ?? null) : null;
  return { count: status.undos, topRef };
}

/**
 * Tracks unsaved edit state (`isDirty`, `markSaved`, `onDirtyChange`) from Univer's command & undo-redo stream
 * in O(1) time without serializing multi-MB snapshots:
 * - Ignores `CommandType.OPERATION` (selection, scroll, zoom, sidebar, view mode) and `runIgnored` calls (`setDatasets`).
 * - Supports undo-back-to-clean: undoing back to the mount or `markSaved()` undo stack element resets `isDirty()` to `false`.
 * - Non-undoable document replacements (`loadSnapshot`) explicitly call `markDirty()` so imported content stays `true` until `markSaved()`.
 */
export function createCommandDirtyTracker(
  univer: Univer,
  unitId: string,
  options?: { readOnly?: boolean; initialDirty?: boolean }
): ICommandDirtyTracker {
  if (options?.readOnly) {
    return {
      isDirty: () => false,
      markSaved: () => {},
      onDirtyChange: () => () => {},
      markDirty: () => {},
      runIgnored: (fn) => fn(),
      runIgnoredAsync: (fn) => fn(),
      dispose: () => {},
    };
  }

  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  let undoRedoService: IUndoRedoService | null = null;
  try {
    undoRedoService = injector.get(IUndoRedoService);
  } catch {
    undoRedoService = null;
  }

  const listeners = new Set<(dirty: boolean) => void>();
  let ignoreDepth = 0;
  let inUndoRedoDepth = 0;

  const initialUndo = readUnitUndoSnapshot(undoRedoService, unitId);
  let savedUndoCount = initialUndo.count;
  let savedUndoTopRef = initialUndo.topRef;
  let nonUndoDirty = Boolean(options?.initialDirty);
  let lastEmittedDirty = Boolean(options?.initialDirty);

  const computeDirty = (): boolean => {
    if (nonUndoDirty) return true;
    const current = readUnitUndoSnapshot(undoRedoService, unitId);
    if (current.count !== savedUndoCount) return true;
    return current.topRef !== savedUndoTopRef;
  };

  const notifyIfChanged = () => {
    const next = computeDirty();
    if (next === lastEmittedDirty) return;
    lastEmittedDirty = next;
    for (const cb of Array.from(listeners)) {
      try {
        cb(next);
      } catch (err) {
        console.warn('[yudao-univer/browser] onDirtyChange listener error:', err);
      }
    }
  };

  const beforeSub = commandService.beforeCommandExecuted((info) => {
    if (info.id === UndoCommandId || info.id === RedoCommandId) {
      inUndoRedoDepth++;
    }
  });

  const afterSub = commandService.onCommandExecuted((info, execOptions) => {
    if (info.id === UndoCommandId || info.id === RedoCommandId) {
      inUndoRedoDepth = Math.max(0, inUndoRedoDepth - 1);
      if (ignoreDepth === 0) {
        notifyIfChanged();
      }
      return;
    }

    if (ignoreDepth > 0 || inUndoRedoDepth > 0) {
      return;
    }

    if (IGNORED_FORMULA_AND_VIEW_MUTATIONS.has(info.id)) {
      return;
    }
    if (execOptions?.onlyLocal) {
      return;
    }

    const paramsUnitId = (info.params as Record<string, unknown> | undefined)?.unitId;
    if (typeof paramsUnitId === 'string' && paramsUnitId && paramsUnitId !== unitId) {
      return;
    }

    // Undoable COMMAND completions update the undo stack; non-undoable MUTATIONs mark nonUndoDirty
    if (info.type === CommandType.MUTATION) {
      const curUndo = readUnitUndoSnapshot(undoRedoService, unitId);
      if (curUndo.count === savedUndoCount && curUndo.topRef === savedUndoTopRef) {
        // Defer microtask check in case outer COMMAND pushes to undoRedoService right after its inner MUTATIONs!
        queueMicrotask(() => {
          if (ignoreDepth > 0) return;
          const afterCommandUndo = readUnitUndoSnapshot(undoRedoService, unitId);
          if (afterCommandUndo.count === savedUndoCount && afterCommandUndo.topRef === savedUndoTopRef) {
            nonUndoDirty = true;
          }
          notifyIfChanged();
        });
        return;
      }
      notifyIfChanged();
      return;
    }

    if (info.type === CommandType.COMMAND || info.type === undefined) {
      notifyIfChanged();
    }
  });

  return {
    isDirty: () => computeDirty(),
    markSaved: () => {
      const current = readUnitUndoSnapshot(undoRedoService, unitId);
      savedUndoCount = current.count;
      savedUndoTopRef = current.topRef;
      nonUndoDirty = false;
      notifyIfChanged();
    },
    markDirty: () => {
      nonUndoDirty = true;
      notifyIfChanged();
    },
    onDirtyChange: (listener: (dirty: boolean) => void) => {
      if (typeof listener !== 'function') return () => {};
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    runIgnored: <T>(fn: () => T): T => {
      ignoreDepth++;
      try {
        return fn();
      } finally {
        ignoreDepth--;
      }
    },
    runIgnoredAsync: async <T>(fn: () => Promise<T>): Promise<T> => {
      ignoreDepth++;
      try {
        return await fn();
      } finally {
        ignoreDepth--;
      }
    },
    dispose: () => {
      beforeSub.dispose();
      afterSub.dispose();
      listeners.clear();
    },
  };
}

export interface IBlockedCommandRecord {
  commandId: string;
  reason: string;
  at: string;
}

export interface ICommandGuardOptions {
  blockedCommands?: Record<string, string>;
  commandGuard?: (
    commandInfo: { id: string; params?: unknown },
    context: { getSnapshot: () => unknown }
  ) => string | null | undefined;
  onBlocked?: (payload: { commandId: string; reason: string }) => void;
  getSnapshot?: () => unknown;
  isInternal?: () => boolean;
}

export function cloneSnapshot<T>(value: T): T {
  return value == null ? value : (JSON.parse(JSON.stringify(value)) as T);
}

/**
 * Writes the live template charts into a saved snapshot (`__templateMetadata.charts`).
 * Snapshots that never carried template metadata keep their shape while no chart exists.
 */
export function syncSavedTemplateCharts<T extends object>(saved: T, liveCharts: unknown[] | undefined): T {
  const snap = saved as Record<string, any>;
  const meta = snap.__templateMetadata;
  const hasMeta = Boolean(meta) && typeof meta === 'object';
  const charts = Array.isArray(liveCharts) ? liveCharts : [];
  if (hasMeta || charts.length > 0) {
    snap.__templateMetadata = { ...(hasMeta ? meta : {}), charts: cloneSnapshot(charts) };
  }
  return saved;
}

export function buildHiddenMenuConfig(
  hiddenMenus?: string[]
): Record<string, { hidden: true }> | undefined {
  if (!hiddenMenus || hiddenMenus.length === 0) return undefined;
  const out: Record<string, { hidden: true }> = {};
  for (const id of hiddenMenus) {
    if (id) out[id] = { hidden: true };
  }
  return out;
}

export function installCommandGuard(
  univer: Univer,
  options: ICommandGuardOptions
): {
  disposable: IDisposable;
  getBlocked: () => IBlockedCommandRecord[];
  recordBlocked: (commandId: string, reason: string) => void;
} {
  const blocked: IBlockedCommandRecord[] = [];
  const recordBlocked = (commandId: string, reason: string) => {
    blocked.push({ commandId, reason, at: new Date().toISOString() });
    try {
      options.onBlocked?.({ commandId, reason });
    } catch (err) {
      console.warn('[yudao-univer/browser] onBlocked callback error:', err);
    }
  };

  if (!options.blockedCommands && !options.commandGuard) {
    return {
      disposable: { dispose: () => {} },
      getBlocked: () => blocked.slice(),
      recordBlocked,
    };
  }

  const commandService = univer.__getInjector().get(ICommandService);
  const disposable = commandService.beforeCommandExecuted((info) => {
    if (options.isInternal?.()) return;
    const staticReason = options.blockedCommands?.[info.id];
    const dynamicReason =
      staticReason ??
      options.commandGuard?.(
        { id: info.id, params: info.params },
        { getSnapshot: () => options.getSnapshot?.() }
      );
    if (!dynamicReason) return;
    recordBlocked(info.id, dynamicReason);
    throw new CustomCommandExecutionError(dynamicReason);
  });

  return {
    disposable,
    getBlocked: () => blocked.slice(),
    recordBlocked,
  };
}

export function registerExtraChineseFonts(
  univerAPI: { addFonts?: (fonts: Array<{ value: string; label: string }>) => void } | null | undefined
): void {
  if (!univerAPI?.addFonts) return;
  for (const name of EXTRA_CHINESE_FONTS) {
    try {
      univerAPI.addFonts([{ value: name, label: name }]);
    } catch {
      // Ignore already-registered font names
    }
  }
}

export type HostDatasetInput = {
  id?: string;
  code?: string;
  name?: string;
  isList?: boolean;
  unavailable?: boolean;
  qualifyFieldKeys?: boolean;
  fields?: Array<
    | string
    | {
        key?: string;
        name?: string;
        label?: string;
        isListField?: boolean;
        kind?: string;
        type?: string;
        sampleValue?: unknown;
        options?: Array<{ displayText: string; value: string }>;
        columns?: Array<{ key: string; label: string; widthWeight?: number; align?: 'left' | 'center' | 'right' }>;
      }
  >;
};

/**
 * Normalizes either native `ISheetDatasetGroup[]` or host shorthand `{ code, name, fields: string[] }[]`
 * into `ISheetDatasetGroup[]`.
 */
export function normalizeHostDatasetsForSheets(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean; defaultIsList?: boolean }
): ISheetDatasetGroup[] {
  if (!datasets || datasets.length === 0) return [];
  const defaultIsList = options?.defaultIsList ?? true;
  return datasets.map((group, idx) => {
    const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
    const baseName =
      group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
    const displayName = group.unavailable
      ? `${baseName}（已停用或不可选）`
      : baseName;
    const isList = group.isList ?? defaultIsList;
    const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? Boolean(group.code && !group.id);
    const fields: ISheetDatasetField[] = group.unavailable
      ? []
      : (group.fields ?? [])
          .map((f) => {
            if (typeof f === 'string') {
              const trimmed = f.trim();
              if (!trimmed) return null;
              return {
                key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
                label: trimmed,
                isListField: isList,
              } as ISheetDatasetField;
            }
            const rawKey = String(f.key ?? f.name ?? '').trim();
            if (!rawKey) return null;
            return {
              key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
              label: String(f.label ?? rawKey),
              isListField: f.isListField ?? isList,
              ...(f.sampleValue !== undefined ? { sampleValue: f.sampleValue as string | number } : {}),
            } as ISheetDatasetField;
          })
          .filter((item): item is ISheetDatasetField => item !== null);
    return {
      id: code,
      name: displayName,
      isList,
      fields,
    };
  });
}

/**
 * Normalizes either native `IDocDatasetGroup[]` or host shorthand `{ code, name, fields }[]`.
 */
export function normalizeHostDatasetsForDocs(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean }
): IDocDatasetGroup[] {
  if (!datasets || datasets.length === 0) return [];
  return datasets.map((group, idx) => {
    const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
    const displayName =
      group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
    const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? Boolean(group.code && !group.id);
    const fields: IDocDatasetField[] = (group.fields ?? [])
      .map((f) => {
        if (typeof f === 'string') {
          const trimmed = f.trim();
          if (!trimmed) return null;
          return {
            key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
            label: trimmed,
            kind: 'text',
          } as IDocDatasetField;
        }
        const rawKey = String(f.key ?? f.name ?? '').trim();
        if (!rawKey) return null;
        return {
          key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
          label: String(f.label ?? rawKey),
          kind: (f.kind as IDocDatasetField['kind']) ?? 'text',
          ...(f.sampleValue !== undefined ? { sampleValue: String(f.sampleValue) } : {}),
          ...(f.options ? { options: cloneSnapshot(f.options) } : {}),
        } as IDocDatasetField;
      })
      .filter((item): item is IDocDatasetField => item !== null);
    return {
      id: code,
      name: displayName,
      isList: Boolean(group.isList),
      fields,
    };
  });
}

/**
 * Normalizes either native `IPdfDatasetSchema[]` or host shorthand `{ code, name, fields }[]`.
 */
export function normalizeHostDatasetsForPdf(
  datasets: HostDatasetInput[] | undefined,
  options?: { qualifyWithCode?: boolean }
): IPdfDatasetSchema[] {
  if (!datasets || datasets.length === 0) return [];
  return datasets
    .map((group, idx) => {
      const code = String(group.code ?? group.id ?? `ds_${idx + 1}`).trim();
      if (!code) return null;
      const displayName =
        group.name && group.name !== code ? `${group.name}（${code}）` : group.name || code;
      const qualify = group.qualifyFieldKeys ?? options?.qualifyWithCode ?? true;
      const fields: IPdfDatasetField[] = (group.fields ?? [])
        .map((f) => {
          if (typeof f === 'string') {
            const trimmed = f.trim();
            if (!trimmed) return null;
            return {
              key: qualify && !trimmed.includes('.') ? `${code}.${trimmed}` : trimmed,
              label: trimmed,
              type: 'text',
            } as IPdfDatasetField;
          }
          const rawKey = String(f.key ?? f.name ?? '').trim();
          if (!rawKey) return null;
          return {
            key: qualify && !rawKey.includes('.') ? `${code}.${rawKey}` : rawKey,
            label: String(f.label ?? rawKey),
            type: (f.type as IPdfDatasetField['type']) ?? (f.columns?.length ? 'table' : 'text'),
            ...(f.sampleValue !== undefined ? { sampleValue: f.sampleValue } : {}),
            ...(f.columns ? { columns: cloneSnapshot(f.columns) } : {}),
          } as IPdfDatasetField;
        })
        .filter((item): item is IPdfDatasetField => item !== null);
      return {
        code,
        name: displayName,
        fields,
      } as IPdfDatasetSchema;
    })
    .filter((item): item is IPdfDatasetSchema => item !== null);
}
