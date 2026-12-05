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
  typeof __YUDAO_RUNTIME_VERSION__ !== 'undefined' ? __YUDAO_RUNTIME_VERSION__ : '1.6.218';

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

export async function readBrowserSourceBytes(
  file: File | Blob | Uint8Array | ArrayBuffer | string
): Promise<Uint8Array> {
  if (file instanceof Uint8Array) return file;
  if (file instanceof ArrayBuffer) return new Uint8Array(file);
  if (typeof file === 'string') return new TextEncoder().encode(file);
  if (file && typeof (file as Blob).arrayBuffer === 'function') {
    return new Uint8Array(await (file as Blob).arrayBuffer());
  }
  throw new Error('Unsupported import source payload.');
}

export async function readBrowserSourceText(
  file: File | Blob | Uint8Array | ArrayBuffer | string
): Promise<string> {
  if (typeof file === 'string') return file;
  if (file && typeof (file as Blob).text === 'function') {
    return await (file as Blob).text();
  }
  const bytes = await readBrowserSourceBytes(file);
  return new TextDecoder('utf-8').decode(bytes);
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

declare const __browserSaveTokenBrand: unique symbol;

/**
 * Opaque baseline token binding a specific editor handle instance to an exact content generation.
 * Obtained via `getSnapshotWithSaveToken()` or `captureSaveToken()`, and passed back to `markSaved(token)`
 * only after the host confirms that snapshot persisted.
 */
export type BrowserSaveToken = string & {
  readonly [__browserSaveTokenBrand]?: 'BrowserSaveToken';
};

export type BrowserSaveTokenErrorCode = 'INVALID_SAVE_TOKEN' | 'FOREIGN_SAVE_TOKEN';

export class BrowserSaveTokenError extends Error {
  readonly code: BrowserSaveTokenErrorCode;

  constructor(code: BrowserSaveTokenErrorCode, message: string) {
    super(message);
    this.name = 'BrowserSaveTokenError';
    this.code = code;
  }
}

export interface IMarkSavedOptions {
  /**
   * Optional monotonic persistence revision determined by the host (e.g. server version or optimistic-lock sequence).
   * - When supplied, any confirmation with `persistedVersion <= latestConfirmedVersion` is ignored (`returns false`)
   *   so out-of-order responses never overwrite a newer persisted baseline; a higher `persistedVersion` updates
   *   the baseline to `token`.
   * - When omitted, out-of-order protection uses the token's monotonic capture sequence (`token.seq`),
   *   preventing an earlier token from overwriting an already-confirmed newer token.
   */
  persistedVersion?: number;
  /**
   * When `true`, passing a token minted by another editor instance returns `false` without mutating state
   * instead of throwing `BrowserSaveTokenError('FOREIGN_SAVE_TOKEN')`. Defaults to `false`.
   */
  ignoreForeignToken?: boolean;
}

export interface ISnapshotWithSaveToken<TSnapshot> {
  snapshot: TSnapshot;
  saveToken: BrowserSaveToken;
}

export interface IBrowserDirtyStateMethods {
  /** Returns `true` when unsaved edits or an unpersisted `loadSnapshot` exist relative to the confirmed saved baseline. */
  isDirty(): boolean;
  /** Captures an opaque baseline token representing the handle's current content generation without changing `isDirty()`. */
  captureSaveToken(): BrowserSaveToken;
  /**
   * Advances the saved baseline after the host confirms persistence:
   * - `markSaved(token, options)`: binds the baseline to `token` (edits made after `token` remain dirty; undoing back
   *   to `token` becomes clean; stale out-of-order tokens return `false` without overwriting a newer baseline).
   * - `markSaved()` (zero-argument): marks the live state at call-time as clean for backward compatibility.
   */
  markSaved(token?: BrowserSaveToken, options?: IMarkSavedOptions): boolean;
  /** Subscribes to dirty state transitions (`false -> true` or `true -> false`); returns an unsubscribe function. */
  onDirtyChange(listener: (dirty: boolean) => void): () => void;
}

interface IDirtyBaselinePoint {
  epoch: number;
  undoCount: number;
  undoTopRef: unknown;
}

interface IDirtySavedCheckpoint extends IDirtyBaselinePoint {
  seq: number;
}

export interface IDirtyBaselineScope extends IBrowserDirtyStateMethods {
  readonly scopeId: string;
  attachUnitReader(
    reader: () => { count: number; topRef: unknown },
    opts?: { preserveDetachedIdentity?: boolean }
  ): void;
  detachUnitReader(): void;
  bumpEpoch(): void;
  notifyIfChanged(): void;
  clearListeners(): void;
}

export interface ICommandDirtyTracker extends IBrowserDirtyStateMethods {
  readonly scope: IDirtyBaselineScope;
  markDirty(): void;
  runIgnored<T>(fn: () => T): T;
  runIgnoredAsync<T>(fn: () => Promise<T>): Promise<T>;
  dispose(): void;
}

const SAVE_TOKEN_PREFIX = 'yudao-save-v1:';
let nextBaselineScopeSeq = 0;

export function createDirtyBaselineScope(options?: {
  readOnly?: boolean;
  initialDirty?: boolean;
}): IDirtyBaselineScope {
  const readOnly = Boolean(options?.readOnly);
  const scopeId = `bs_${++nextBaselineScopeSeq}_${Math.random().toString(36).slice(2, 10)}`;
  const listeners = new Set<(dirty: boolean) => void>();
  const checkpoints = new Map<string, IDirtySavedCheckpoint>();

  let epoch = !readOnly && options?.initialDirty ? 1 : 0;
  let savedBaseline: IDirtyBaselinePoint = { epoch: 0, undoCount: 0, undoTopRef: null };
  let detachedPoint: IDirtyBaselinePoint = { epoch, undoCount: 0, undoTopRef: null };
  let preservedRootIdentity: IDirtyBaselinePoint | null = null;
  let activeReader: (() => { count: number; topRef: unknown }) | null = null;
  let nextSeq = 0;
  let confirmedSeq = 0;
  let confirmedPersistedVersion: number | undefined;
  let hasAttachedInitialUnit = false;
  let lastEmittedDirty = !readOnly && Boolean(options?.initialDirty);

  const getCurrentPoint = (): IDirtyBaselinePoint => {
    if (activeReader) {
      const u = activeReader();
      if (u.count === 0 && u.topRef === null && preservedRootIdentity) {
        return preservedRootIdentity;
      }
      return { epoch, undoCount: u.count, undoTopRef: u.topRef };
    }
    return { ...detachedPoint };
  };

  const computeDirty = (): boolean => {
    if (readOnly) return false;
    const cur = getCurrentPoint();
    return (
      cur.epoch !== savedBaseline.epoch ||
      cur.undoCount !== savedBaseline.undoCount ||
      cur.undoTopRef !== savedBaseline.undoTopRef
    );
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

  return {
    scopeId,
    isDirty: () => computeDirty(),
    captureSaveToken: (): BrowserSaveToken => {
      const seq = ++nextSeq;
      const cur = getCurrentPoint();
      const nonce = Math.random().toString(36).slice(2, 10);
      const token = `${SAVE_TOKEN_PREFIX}${scopeId}:${seq}:${nonce}` as BrowserSaveToken;
      checkpoints.set(token, {
        seq,
        epoch: cur.epoch,
        undoCount: cur.undoCount,
        undoTopRef: cur.undoTopRef,
      });
      return token;
    },
    markSaved: (token?: BrowserSaveToken, saveOpts?: IMarkSavedOptions): boolean => {
      if (token === undefined) {
        const seq = ++nextSeq;
        confirmedSeq = seq;
        if (
          saveOpts?.persistedVersion !== undefined &&
          Number.isFinite(saveOpts.persistedVersion)
        ) {
          confirmedPersistedVersion = saveOpts.persistedVersion;
        }
        if (!readOnly) {
          savedBaseline = getCurrentPoint();
          notifyIfChanged();
        }
        return true;
      }

      if (typeof token !== 'string' || !token.startsWith(SAVE_TOKEN_PREFIX)) {
        throw new BrowserSaveTokenError(
          'INVALID_SAVE_TOKEN',
          '无效的保存基线令牌（saveToken 格式非法）'
        );
      }

      const rest = token.slice(SAVE_TOKEN_PREFIX.length);
      const colonIdx = rest.indexOf(':');
      const tokenScopeId = colonIdx > 0 ? rest.slice(0, colonIdx) : '';
      if (!tokenScopeId) {
        throw new BrowserSaveTokenError(
          'INVALID_SAVE_TOKEN',
          '无效的保存基线令牌（缺少实例作用域标识）'
        );
      }
      if (tokenScopeId !== scopeId) {
        if (saveOpts?.ignoreForeignToken) {
          return false;
        }
        throw new BrowserSaveTokenError(
          'FOREIGN_SAVE_TOKEN',
          `保存基线令牌属于其他编辑器实例（当前实例=${scopeId}，令牌实例=${tokenScopeId}）`
        );
      }

      const cp = checkpoints.get(token);
      if (!cp) {
        throw new BrowserSaveTokenError(
          'INVALID_SAVE_TOKEN',
          '无效或未知的保存基线令牌（未在当前实例登记）'
        );
      }

      const hasExplicitPersistedVer =
        saveOpts?.persistedVersion !== undefined && Number.isFinite(saveOpts.persistedVersion);

      if (hasExplicitPersistedVer) {
        const incomingVer = saveOpts!.persistedVersion!;
        if (confirmedPersistedVersion !== undefined && incomingVer <= confirmedPersistedVersion) {
          return false;
        }
        confirmedPersistedVersion = incomingVer;
        confirmedSeq = Math.max(confirmedSeq, cp.seq);
      } else {
        if (cp.seq < confirmedSeq) {
          return false;
        }
        confirmedSeq = cp.seq;
      }

      if (!readOnly) {
        savedBaseline = {
          epoch: cp.epoch,
          undoCount: cp.undoCount,
          undoTopRef: cp.undoTopRef,
        };
        notifyIfChanged();
      }
      return true;
    },
    onDirtyChange: (listener: (dirty: boolean) => void) => {
      if (typeof listener !== 'function') return () => {};
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    attachUnitReader: (reader, opts) => {
      if (opts?.preserveDetachedIdentity && hasAttachedInitialUnit) {
        preservedRootIdentity = { ...detachedPoint };
      } else {
        preservedRootIdentity = null;
        if (!hasAttachedInitialUnit) {
          hasAttachedInitialUnit = true;
          if (!options?.initialDirty) {
            const initial = reader();
            savedBaseline = { epoch, undoCount: initial.count, undoTopRef: initial.topRef };
          }
        }
      }
      activeReader = reader;
      notifyIfChanged();
    },
    detachUnitReader: () => {
      detachedPoint = getCurrentPoint();
      activeReader = null;
    },
    bumpEpoch: () => {
      if (readOnly) return;
      epoch += 1;
      preservedRootIdentity = null;
      if (!activeReader) {
        detachedPoint = { ...detachedPoint, epoch };
      }
      notifyIfChanged();
    },
    notifyIfChanged,
    clearListeners: () => {
      listeners.clear();
    },
  };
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
 * Tracks unsaved edit state (`isDirty`, `captureSaveToken`, `markSaved`, `onDirtyChange`) from Univer's
 * command & undo-redo stream in O(1) time without serializing multi-MB snapshots:
 * - Ignores `CommandType.OPERATION` (selection, scroll, zoom, sidebar, view mode) and `runIgnored` calls (`setDatasets`).
 * - Supports snapshot-bound `markSaved(token)` so edits performed during an async save stay dirty, while undoing
 *   back to `token` becomes clean (`false`), and out-of-order stale save confirmations never overwrite a newer baseline.
 * - Detects non-undoable mutations and `loadSnapshot()` via monotonic `epoch` increments so irreversible changes
 *   occurring after `token` capture keep `isDirty() === true`.
 */
export function createCommandDirtyTracker(
  univer: Univer,
  unitId: string,
  options?: {
    readOnly?: boolean;
    initialDirty?: boolean;
    scope?: IDirtyBaselineScope;
    preserveDetachedIdentity?: boolean;
  }
): ICommandDirtyTracker {
  const ownsScope = !options?.scope;
  const scope =
    options?.scope ??
    createDirtyBaselineScope({
      readOnly: options?.readOnly,
      initialDirty: options?.initialDirty,
    });

  if (options?.readOnly) {
    return {
      scope,
      isDirty: () => scope.isDirty(),
      captureSaveToken: () => scope.captureSaveToken(),
      markSaved: (token, opts) => scope.markSaved(token, opts),
      onDirtyChange: (cb) => scope.onDirtyChange(cb),
      markDirty: () => {},
      runIgnored: (fn) => fn(),
      runIgnoredAsync: (fn) => fn(),
      dispose: () => {
        if (ownsScope) scope.clearListeners();
      },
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

  const readUndo = () => readUnitUndoSnapshot(undoRedoService, unitId);
  scope.attachUnitReader(readUndo, {
    preserveDetachedIdentity: options?.preserveDetachedIdentity,
  });

  let ignoreDepth = 0;
  let lastObservedUndo = readUndo();
  let pendingMutationsInCommand = 0;

  const isUndoRedoOnStack = (): boolean => {
    const stack: Array<{ id?: string }> | undefined = (commandService as any)?._commandExecutionStack;
    if (!Array.isArray(stack)) return false;
    return stack.some((item) => item?.id === UndoCommandId || item?.id === RedoCommandId);
  };

  const hasEnclosingCommandOnStack = (): boolean => {
    const stack: Array<{ id?: string; type?: CommandType }> | undefined = (
      commandService as any
    )?._commandExecutionStack;
    if (!Array.isArray(stack) || stack.length <= 1) return false;
    for (let i = 0; i < stack.length - 1; i++) {
      if (stack[i]?.type !== CommandType.MUTATION) return true;
    }
    return false;
  };

  const afterSub = commandService.onCommandExecuted((info, execOptions) => {
    if (info.id === UndoCommandId || info.id === RedoCommandId) {
      pendingMutationsInCommand = 0;
      lastObservedUndo = readUndo();
      if (ignoreDepth === 0) {
        scope.notifyIfChanged();
      }
      return;
    }

    if (ignoreDepth > 0 || isUndoRedoOnStack()) {
      lastObservedUndo = readUndo();
      return;
    }

    if (info.type === CommandType.OPERATION) {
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

    if (info.type === CommandType.MUTATION) {
      if (hasEnclosingCommandOnStack()) {
        pendingMutationsInCommand += 1;
        return;
      }
      const curUndo = readUndo();
      if (
        curUndo.count === lastObservedUndo.count &&
        curUndo.topRef === lastObservedUndo.topRef
      ) {
        scope.bumpEpoch();
      } else {
        lastObservedUndo = curUndo;
        scope.notifyIfChanged();
      }
      return;
    }

    if (info.type === CommandType.COMMAND || info.type === undefined) {
      const curUndo = readUndo();
      const undoChanged =
        curUndo.count !== lastObservedUndo.count || curUndo.topRef !== lastObservedUndo.topRef;
      lastObservedUndo = curUndo;
      if (!undoChanged && pendingMutationsInCommand > 0) {
        pendingMutationsInCommand = 0;
        scope.bumpEpoch();
        return;
      }
      pendingMutationsInCommand = 0;
      scope.notifyIfChanged();
    }
  });

  return {
    scope,
    isDirty: () => scope.isDirty(),
    captureSaveToken: () => scope.captureSaveToken(),
    markSaved: (token, opts) => scope.markSaved(token, opts),
    markDirty: () => {
      lastObservedUndo = readUndo();
      scope.bumpEpoch();
    },
    onDirtyChange: (listener: (dirty: boolean) => void) => scope.onDirtyChange(listener),
    runIgnored: <T>(fn: () => T): T => {
      ignoreDepth++;
      try {
        return fn();
      } finally {
        ignoreDepth--;
        lastObservedUndo = readUndo();
      }
    },
    runIgnoredAsync: async <T>(fn: () => Promise<T>): Promise<T> => {
      ignoreDepth++;
      try {
        return await fn();
      } finally {
        ignoreDepth--;
        lastObservedUndo = readUndo();
      }
    },
    dispose: () => {
      afterSub.dispose();
      scope.detachUnitReader();
      if (ownsScope) {
        scope.clearListeners();
      }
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
