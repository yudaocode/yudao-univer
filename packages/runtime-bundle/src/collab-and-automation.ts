import { LocaleType, type Univer } from '@univerjs/core';
import { deepCloneSnapshot } from './history-compare';
import type { UniverSupportedLocale, UniverThemePreset } from './types';

export type UniverRuntimeTheme = NonNullable<
  NonNullable<ConstructorParameters<typeof Univer>[0]>['theme']
>;

export const defaultTheme: UniverRuntimeTheme = {
  primary: {
    50: '#F3F5FF',
    100: '#E9EDFF',
    200: '#D2DAFA',
    300: '#BAC6F8',
    400: '#6280F9',
    500: '#466AF7',
    600: '#2C53F1',
    700: '#143EE3',
    800: '#083AD1',
    900: '#1033BF',
  },
  gray: {
    0: '#FFFFFF',
    50: '#F9FAFB',
    100: '#EEEFF1',
    200: '#E3E5EA',
    300: '#A8B0BD',
    400: '#7D8698',
    500: '#4E5565',
    600: '#31363F',
    700: '#272A2F',
    800: '#1F2124',
    900: '#1B1C1F',
    1000: '#000000',
  },
  blue: {
    50: '#EBF5FF',
    100: '#E1EFFE',
    200: '#C3DDFD',
    300: '#A4CAFE',
    400: '#76A9FA',
    500: '#3F83F8',
    600: '#1C64F2',
    700: '#1A56DB',
    800: '#1E429F',
    900: '#233876',
  },
  red: {
    50: '#FDF2F2',
    100: '#FDE8E8',
    200: '#FBD5D5',
    300: '#F8B4B4',
    400: '#F98080',
    500: '#F05252',
    600: '#E02424',
    700: '#C81E1E',
    800: '#9B1C1C',
    900: '#771D1D',
  },
  orange: {
    50: '#FFF8F1',
    100: '#FEECDC',
    200: '#FCD9BD',
    300: '#FDBA8C',
    400: '#FF8A4C',
    500: '#FF5A1F',
    600: '#D03801',
    700: '#B43403',
    800: '#8A2C0D',
    900: '#771D1D',
  },
  yellow: {
    50: '#FDFCEA',
    100: '#FFF4B9',
    200: '#FCDC6A',
    300: '#FAC815',
    400: '#F1B312',
    500: '#D49D0F',
    600: '#AB7F0E',
    700: '#9A6D15',
    800: '#725213',
    900: '#634312',
  },
  green: {
    50: '#F3FAF7',
    100: '#DEF7EC',
    200: '#BCF0DA',
    300: '#84E1BC',
    400: '#31C48D',
    500: '#0DA471',
    600: '#057A55',
    700: '#046C4E',
    800: '#03543F',
    900: '#014737',
  },
  jiqing: {
    50: '#EDFAFA',
    100: '#D5F5F6',
    200: '#AFECEF',
    300: '#7EDCE2',
    400: '#16BDCA',
    500: '#0694A2',
    600: '#047481',
    700: '#036672',
    800: '#05505C',
    900: '#014451',
  },
  indigo: {
    50: '#F3F5FF',
    100: '#E9EDFF',
    200: '#D2DAFA',
    300: '#BAC6F8',
    400: '#6280F9',
    500: '#466AF7',
    600: '#2C53F1',
    700: '#143EE3',
    800: '#083AD1',
    900: '#1033BF',
  },
  purple: {
    50: '#F6F5FF',
    100: '#EDEBFE',
    200: '#DCD7FE',
    300: '#CABFFD',
    400: '#AC94FA',
    500: '#9061F9',
    600: '#7E3AF2',
    700: '#6C2BD9',
    800: '#5521B5',
    900: '#4A1D96',
  },
  pink: {
    50: '#FDF2F8',
    100: '#FCE8F3',
    200: '#FAD1E8',
    300: '#F8B4D9',
    400: '#F17EB8',
    500: '#E74694',
    600: '#D61F69',
    700: '#BF125D',
    800: '#99154B',
    900: '#751A3D',
  },
  'loop-color': {
    1: 'purple.400',
    2: 'green.500',
    3: 'blue.500',
    4: 'yellow.400',
    5: 'pink.300',
    6: 'jiqing.600',
    7: 'orange.400',
    8: 'gray.800',
    9: 'indigo.500',
    10: 'red.300',
    11: 'green.600',
    12: 'yellow.700',
  },
  highlight: {
    background: {
      1: { color: 'purple.500', alpha: 0.3 },
      2: { color: 'red.500', alpha: 0.3 },
      3: { color: 'orange.400', alpha: 0.3 },
      4: { color: 'green.400', alpha: 0.3 },
      5: { color: 'blue.500', alpha: 0.3 },
      6: { color: 'primary.500', alpha: 0.3 },
      7: { color: 'pink.500', alpha: 0.3 },
      8: { color: 'gray.400', alpha: 0.3 },
      9: { color: 'purple.500', alpha: 0.15 },
      10: { color: 'red.500', alpha: 0.15 },
      11: { color: 'orange.400', alpha: 0.15 },
      12: { color: 'green.400', alpha: 0.15 },
      13: { color: 'blue.500', alpha: 0.15 },
      14: { color: 'primary.500', alpha: 0.15 },
      15: { color: 'pink.500', alpha: 0.15 },
      16: { color: 'gray.400', alpha: 0.15 },
    },
  },
};

export const greenTheme: UniverRuntimeTheme = {
  primary: {
    50: '#ECFDF5',
    100: '#D1FAE5',
    200: '#A7F3D0',
    300: '#6EE7B7',
    400: '#34D399',
    500: '#0C875E',
    600: '#047857',
    700: '#065F46',
    800: '#064E3B',
    900: '#022C22',
  },
  gray: {
    0: '#FFFFFF',
    50: '#F8FAF9',
    100: '#EEF4F1',
    200: '#DDE8E2',
    300: '#B7C7BF',
    400: '#82968C',
    500: '#60736A',
    600: '#46584F',
    700: '#33443B',
    800: '#25332D',
    900: '#1A2621',
    1000: '#000000',
  },
  blue: {
    50: '#F0F9FF',
    100: '#E0F2FE',
    200: '#BAE6FD',
    300: '#7DD3FC',
    400: '#38BDF8',
    500: '#0EA5E9',
    600: '#0284C7',
    700: '#0369A1',
    800: '#075985',
    900: '#0C4A6E',
  },
  red: {
    50: '#FFF1F2',
    100: '#FFE4E6',
    200: '#FECDD3',
    300: '#FDA4AF',
    400: '#FB7185',
    500: '#F43F5E',
    600: '#E11D48',
    700: '#BE123C',
    800: '#9F1239',
    900: '#881337',
  },
  orange: {
    50: '#FFF7ED',
    100: '#FFEDD5',
    200: '#FED7AA',
    300: '#FDBA74',
    400: '#FB923C',
    500: '#F97316',
    600: '#EA580C',
    700: '#C2410C',
    800: '#9A3412',
    900: '#7C2D12',
  },
  yellow: {
    50: '#FEFCE8',
    100: '#FEF9C3',
    200: '#FEF08A',
    300: '#FDE047',
    400: '#FACC15',
    500: '#EAB308',
    600: '#CA8A04',
    700: '#A16207',
    800: '#854D0E',
    900: '#713F12',
  },
  green: {
    50: '#F0FDF4',
    100: '#DCFCE7',
    200: '#BBF7D0',
    300: '#86EFAC',
    400: '#4ADE80',
    500: '#22C55E',
    600: '#16A34A',
    700: '#15803D',
    800: '#166534',
    900: '#14532D',
  },
  jiqing: {
    50: '#ECFEFF',
    100: '#CFFAFE',
    200: '#A5F3FC',
    300: '#67E8F9',
    400: '#22D3EE',
    500: '#06B6D4',
    600: '#0891B2',
    700: '#0E7490',
    800: '#155E75',
    900: '#164E63',
  },
  indigo: {
    50: '#F0FDF9',
    100: '#CCFBF1',
    200: '#99F6E4',
    300: '#5EEAD4',
    400: '#2DD4BF',
    500: '#14B8A6',
    600: '#0D9488',
    700: '#0F766E',
    800: '#115E59',
    900: '#134E4A',
  },
  purple: {
    50: '#F5F3FF',
    100: '#EDE9FE',
    200: '#DDD6FE',
    300: '#C4B5FD',
    400: '#A78BFA',
    500: '#8B5CF6',
    600: '#7C3AED',
    700: '#6D28D9',
    800: '#5B21B6',
    900: '#4C1D95',
  },
  pink: {
    50: '#FDF2F8',
    100: '#FCE7F3',
    200: '#FBCFE8',
    300: '#F9A8D4',
    400: '#F472B6',
    500: '#EC4899',
    600: '#DB2777',
    700: '#BE185D',
    800: '#9D174D',
    900: '#831843',
  },
  'loop-color': {
    1: 'primary.400',
    2: 'jiqing.500',
    3: 'green.500',
    4: 'yellow.400',
    5: 'blue.500',
    6: 'orange.400',
    7: 'purple.400',
    8: 'gray.700',
    9: 'pink.400',
    10: 'red.400',
    11: 'indigo.600',
    12: 'yellow.700',
  },
  highlight: {
    background: {
      1: { color: 'green.500', alpha: 0.28 },
      2: { color: 'jiqing.500', alpha: 0.28 },
      3: { color: 'blue.400', alpha: 0.28 },
      4: { color: 'yellow.400', alpha: 0.28 },
      5: { color: 'orange.400', alpha: 0.28 },
      6: { color: 'purple.400', alpha: 0.28 },
      7: { color: 'pink.400', alpha: 0.28 },
      8: { color: 'gray.400', alpha: 0.3 },
      9: { color: 'green.500', alpha: 0.14 },
      10: { color: 'jiqing.500', alpha: 0.14 },
      11: { color: 'blue.400', alpha: 0.14 },
      12: { color: 'yellow.400', alpha: 0.14 },
      13: { color: 'orange.400', alpha: 0.14 },
      14: { color: 'purple.400', alpha: 0.14 },
      15: { color: 'pink.400', alpha: 0.14 },
      16: { color: 'gray.400', alpha: 0.15 },
    },
  },
};

export function resolveUniverTheme(preset?: UniverThemePreset): UniverRuntimeTheme {
  return preset === 'green' ? greenTheme : defaultTheme;
}

export function resolveUniverLocale(locale?: UniverSupportedLocale): LocaleType {
  return locale === 'en-US' ? LocaleType.EN_US : LocaleType.ZH_CN;
}

// ============================================================================
// Offline Collaboration Sync Queue & Collaborator Presence
// ============================================================================

export interface ICollabChangesetInput<TPayload = unknown> {
  id?: string;
  sessionId?: string;
  reqId?: string;
  unitId: string;
  author?: string;
  baseRevision?: number;
  payload: TPayload;
  timestamp?: number;
}

export interface ICollabQueuedChangeset<TPayload = unknown> {
  id: string;
  sessionId?: string;
  reqId?: string;
  localSeq: number;
  unitId: string;
  author: string;
  baseRevision?: number;
  payload: TPayload;
  timestamp: number;
  status: 'queued' | 'synced';
  syncedAt?: number;
}

export interface ICollaboratorCursor {
  sheetId?: string;
  row?: number;
  col?: number;
  offset?: number;
  pageId?: string;
  elementId?: string;
}

export interface ICollaboratorPresenceInput {
  userId: string;
  userName?: string;
  color?: string;
  unitId?: string;
  role?: string;
  cursor?: ICollaboratorCursor;
  active?: boolean;
  updatedAt?: number;
}

export interface ICollaboratorPresence {
  userId: string;
  userName: string;
  color: string;
  unitId?: string;
  role?: string;
  cursor?: ICollaboratorCursor;
  active: boolean;
  updatedAt: number;
}

export interface ICollabTransportAdapter {
  sendChangeset?: (changeset: ICollabQueuedChangeset) => Promise<unknown> | unknown;
  onPresenceUpdate?: (presence: ICollaboratorPresence) => void;
}

export type CollabTransport =
  | ((changeset: ICollabQueuedChangeset) => Promise<unknown> | unknown)
  | ICollabTransportAdapter;

export interface ICollabFlushResult {
  flushedCount: number;
  remainingCount: number;
  flushedItems: ICollabQueuedChangeset[];
}

export interface ICollabPresenceChangeEvent {
  type: 'init' | 'update' | 'remove';
  userId?: string;
  presence?: ICollaboratorPresence;
}

export type CollabPresenceListener = (
  collaborators: ICollaboratorPresence[],
  event: ICollabPresenceChangeEvent
) => void;

export interface IOfflineCollabClient {
  isOnline(): boolean;
  setOnline(online: boolean): Promise<ICollabFlushResult>;
  submitChangeset<TPayload = unknown>(
    input: ICollabChangesetInput<TPayload>
  ): Promise<ICollabQueuedChangeset<TPayload>>;
  enqueueChangeset<TPayload = unknown>(
    input: ICollabChangesetInput<TPayload>
  ): Promise<ICollabQueuedChangeset<TPayload>>;
  flush(): Promise<ICollabFlushResult>;
  getPendingQueue(): ICollabQueuedChangeset[];
  getSyncedChangesets(): ICollabQueuedChangeset[];
  updatePresence(presence: ICollaboratorPresenceInput): ICollaboratorPresence;
  removePresence(userId: string): boolean;
  subscribePresence(
    listener: CollabPresenceListener,
    options?: { unitId?: string; emitInitial?: boolean }
  ): { dispose(): void };
  getActiveCollaborators(options?: {
    unitId?: string;
    ttlMs?: number;
    now?: number;
  }): ICollaboratorPresence[];
}

const COLLABORATOR_PALETTE = [
  '#2563EB',
  '#059669',
  '#D97706',
  '#7C3AED',
  '#DB2777',
  '#0891B2',
];

function isThenable(val: unknown): val is PromiseLike<unknown> {
  return Boolean(val && typeof (val as { then?: unknown }).then === 'function');
}

function computeChangesetDedupKey(
  sessionId: string | undefined,
  reqId: string | undefined,
  explicitId: string | undefined,
  defaultSessionId: string
): string | null {
  if (reqId !== undefined && reqId !== '') {
    return `session:${sessionId ?? defaultSessionId}:req:${reqId}`;
  }
  if (explicitId !== undefined && explicitId !== '') {
    return `id:${explicitId}`;
  }
  return null;
}

export function createOfflineCollabClient(
  transport?: CollabTransport,
  options?: { initialOnline?: boolean; defaultSessionId?: string }
): IOfflineCollabClient {
  let online = options?.initialOnline ?? true;
  const defaultSessionId = options?.defaultSessionId ?? 'default-session';
  let nextSeq = 1;
  const pendingQueue: ICollabQueuedChangeset[] = [];
  const syncedHistory: ICollabQueuedChangeset[] = [];
  const seenByDedupKey = new Map<string, ICollabQueuedChangeset>();
  const dispatchedDedupKeys = new Set<string>();
  const itemDedupKeyMap = new WeakMap<ICollabQueuedChangeset, string>();
  let inFlightFlush: Promise<ICollabFlushResult> | null = null;
  const presenceMap = new Map<string, ICollaboratorPresence>();
  const presenceSubscribers = new Set<{
    listener: CollabPresenceListener;
    unitId?: string;
  }>();

  const invokeSend = (item: ICollabQueuedChangeset): Promise<unknown> | unknown => {
    if (!transport) return undefined;
    if (typeof transport === 'function') {
      return transport(deepCloneSnapshot(item));
    }
    return transport.sendChangeset?.(deepCloneSnapshot(item));
  };

  const computeActiveCollaborators = (filterOpts?: {
    unitId?: string;
    ttlMs?: number;
    now?: number;
  }): ICollaboratorPresence[] => {
    const now = filterOpts?.now ?? Date.now();
    const ttlMs = filterOpts?.ttlMs;
    const result: ICollaboratorPresence[] = [];
    for (const p of presenceMap.values()) {
      if (!p.active) continue;
      if (filterOpts?.unitId && p.unitId && p.unitId !== filterOpts.unitId) continue;
      if (ttlMs !== undefined && now - p.updatedAt > ttlMs) continue;
      result.push(deepCloneSnapshot(p));
    }
    return result;
  };

  const emitPresenceEvent = (event: ICollabPresenceChangeEvent) => {
    if (event.presence && transport && typeof transport === 'object') {
      transport.onPresenceUpdate?.(deepCloneSnapshot(event.presence));
    }
    for (const sub of Array.from(presenceSubscribers)) {
      const collaborators = computeActiveCollaborators(
        sub.unitId ? { unitId: sub.unitId } : undefined
      );
      sub.listener(collaborators, deepCloneSnapshot(event));
    }
  };

  function flushSyncOrAsync(): Promise<ICollabFlushResult> {
    if (inFlightFlush) {
      return inFlightFlush;
    }

    const flushedItems: ICollabQueuedChangeset[] = [];

    if (!online || pendingQueue.length === 0) {
      return Promise.resolve({
        flushedCount: 0,
        remainingCount: pendingQueue.length,
        flushedItems: [],
      });
    }

    const markFrontSynced = (item: ICollabQueuedChangeset, dKey: string | undefined) => {
      pendingQueue.shift();
      item.status = 'synced';
      item.syncedAt = Date.now();
      if (dKey) {
        dispatchedDedupKeys.add(dKey);
        seenByDedupKey.set(dKey, item);
      }
      const snapshot = deepCloneSnapshot(item);
      syncedHistory.push(snapshot);
      flushedItems.push(snapshot);
    };

    const continueAsync = async (): Promise<ICollabFlushResult> => {
      try {
        while (online && pendingQueue.length > 0) {
          const head = pendingQueue[0];
          const dKey = itemDedupKeyMap.get(head);
          if (dKey && dispatchedDedupKeys.has(dKey)) {
            pendingQueue.shift();
            continue;
          }
          await invokeSend(head);
          markFrontSynced(head, dKey);
        }
        return {
          flushedCount: flushedItems.length,
          remainingCount: pendingQueue.length,
          flushedItems,
        };
      } finally {
        inFlightFlush = null;
      }
    };

    // Synchronously drain whenever transport is synchronous so non-awaited callers observe immediate flush
    while (online && pendingQueue.length > 0) {
      const head = pendingQueue[0];
      const dKey = itemDedupKeyMap.get(head);
      if (dKey && dispatchedDedupKeys.has(dKey)) {
        pendingQueue.shift();
        continue;
      }
      const sendRes = invokeSend(head);
      if (isThenable(sendRes)) {
        const asyncPromise = Promise.resolve(sendRes)
          .then(() => {
            markFrontSynced(head, dKey);
            return continueAsync();
          })
          .catch((err) => {
            inFlightFlush = null;
            throw err;
          });
        inFlightFlush = asyncPromise;
        return asyncPromise;
      }
      markFrontSynced(head, dKey);
    }

    return Promise.resolve({
      flushedCount: flushedItems.length,
      remainingCount: pendingQueue.length,
      flushedItems,
    });
  }

  function submitChangeset<TPayload = unknown>(
    input: ICollabChangesetInput<TPayload>
  ): Promise<ICollabQueuedChangeset<TPayload>> {
    const dedupKey = computeChangesetDedupKey(
      input.sessionId,
      input.reqId,
      input.id,
      defaultSessionId
    );

    if (dedupKey) {
      const existing = seenByDedupKey.get(dedupKey);
      if (existing) {
        if (online && existing.status === 'queued') {
          return flushSyncOrAsync().then(
            () => deepCloneSnapshot(existing) as ICollabQueuedChangeset<TPayload>
          );
        }
        return Promise.resolve(deepCloneSnapshot(existing) as ICollabQueuedChangeset<TPayload>);
      }
    }

    const seq = nextSeq++;
    const item: ICollabQueuedChangeset<TPayload> = {
      id: input.id ?? `cs-${input.unitId}-${seq}`,
      ...(input.sessionId !== undefined ? { sessionId: input.sessionId } : {}),
      ...(input.reqId !== undefined ? { reqId: input.reqId } : {}),
      localSeq: seq,
      unitId: input.unitId,
      author: input.author ?? 'anonymous',
      baseRevision: input.baseRevision,
      payload: deepCloneSnapshot(input.payload),
      timestamp: input.timestamp ?? Date.now(),
      status: 'queued',
    };

    const internalRef = item as ICollabQueuedChangeset;
    if (dedupKey) {
      seenByDedupKey.set(dedupKey, internalRef);
      itemDedupKeyMap.set(internalRef, dedupKey);
    }
    pendingQueue.push(internalRef);

    if (!online) {
      return Promise.resolve(deepCloneSnapshot(item));
    }

    return flushSyncOrAsync().then(() => deepCloneSnapshot(item));
  }

  return {
    isOnline: () => online,

    setOnline(nextOnline: boolean): Promise<ICollabFlushResult> {
      online = nextOnline;
      if (online) {
        return flushSyncOrAsync();
      }
      return Promise.resolve({
        flushedCount: 0,
        remainingCount: pendingQueue.length,
        flushedItems: [],
      });
    },

    submitChangeset,
    enqueueChangeset: submitChangeset,

    flush: () => flushSyncOrAsync(),

    getPendingQueue: () => pendingQueue.map((item) => deepCloneSnapshot(item)),

    getSyncedChangesets: () => syncedHistory.map((item) => deepCloneSnapshot(item)),

    updatePresence(input: ICollaboratorPresenceInput): ICollaboratorPresence {
      const existing = presenceMap.get(input.userId);
      const colorIndex = presenceMap.size % COLLABORATOR_PALETTE.length;
      const record: ICollaboratorPresence = {
        userId: input.userId,
        userName: input.userName ?? existing?.userName ?? input.userId,
        color: input.color ?? existing?.color ?? COLLABORATOR_PALETTE[colorIndex],
        unitId: input.unitId ?? existing?.unitId,
        role: input.role ?? existing?.role,
        cursor: input.cursor ? deepCloneSnapshot(input.cursor) : existing?.cursor,
        active: input.active ?? true,
        updatedAt: input.updatedAt ?? Date.now(),
      };
      presenceMap.set(input.userId, record);
      emitPresenceEvent({ type: 'update', userId: record.userId, presence: record });
      return deepCloneSnapshot(record);
    },

    removePresence(userId: string): boolean {
      const prev = presenceMap.get(userId);
      const deleted = presenceMap.delete(userId);
      if (deleted) {
        emitPresenceEvent({ type: 'remove', userId, presence: prev });
      }
      return deleted;
    },

    subscribePresence(listener, subOptions) {
      const entry = {
        listener,
        unitId: subOptions?.unitId,
      };
      presenceSubscribers.add(entry);
      if (subOptions?.emitInitial) {
        const initial = computeActiveCollaborators(
          subOptions.unitId ? { unitId: subOptions.unitId } : undefined
        );
        listener(initial, { type: 'init' });
      }
      return {
        dispose() {
          presenceSubscribers.delete(entry);
        },
      };
    },

    getActiveCollaborators(filterOpts): ICollaboratorPresence[] {
      return computeActiveCollaborators(filterOpts);
    },
  };
}

// ============================================================================
// Action Macro Recorder & Command Replay Engine
// ============================================================================

export interface IRecordedAction {
  commandId: string;
  params?: Record<string, unknown>;
  timestamp: number;
}

export interface IActionMacroScript {
  version: 1;
  name: string;
  description?: string;
  createdAt: string;
  actions: IRecordedAction[];
}

export interface ICommandExecutionTarget {
  executeCommand: (id: string, params?: Record<string, unknown>) => Promise<unknown> | unknown;
}

export interface ICommandListenTarget {
  onCommandExecuted: (
    listener: (commandInfo: { id: string; params?: unknown }) => void
  ) => { dispose: () => void };
}

export interface IActionReplayResult {
  executedCount: number;
  results: unknown[];
}

export interface IActionRecorder {
  isRecording(): boolean;
  startRecording(): void;
  stopRecording(): void;
  record(
    commandIdOrAction:
      | string
      | { commandId: string; params?: Record<string, unknown>; timestamp?: number },
    params?: Record<string, unknown>,
    timestamp?: number
  ): IRecordedAction | null;
  recordCommand(
    commandId: string,
    params?: Record<string, unknown>,
    timestamp?: number
  ): IRecordedAction | null;
  attach(target: ICommandListenTarget, filter?: (commandId: string) => boolean): () => void;
  getActions(): IRecordedAction[];
  clear(): void;
  exportMacroJson(meta?: { name?: string; description?: string }): string;
  importMacroJson(scriptJson: string | IActionMacroScript): IActionMacroScript;
  replay(
    target: ICommandExecutionTarget,
    scriptOrJson?: string | IActionMacroScript | IRecordedAction[]
  ): Promise<IActionReplayResult>;
}

export function createActionRecorder(options?: { autoStart?: boolean }): IActionRecorder {
  let recording = options?.autoStart ?? true;
  const actions: IRecordedAction[] = [];

  function record(
    commandIdOrAction:
      | string
      | { commandId: string; params?: Record<string, unknown>; timestamp?: number },
    params?: Record<string, unknown>,
    timestamp?: number
  ): IRecordedAction | null {
    if (!recording) return null;
    const entry: IRecordedAction =
      typeof commandIdOrAction === 'string'
        ? {
            commandId: commandIdOrAction,
            params: params ? deepCloneSnapshot(params) : undefined,
            timestamp: timestamp ?? Date.now(),
          }
        : {
            commandId: commandIdOrAction.commandId,
            params: commandIdOrAction.params
              ? deepCloneSnapshot(commandIdOrAction.params)
              : undefined,
            timestamp: commandIdOrAction.timestamp ?? Date.now(),
          };

    actions.push(entry);
    return deepCloneSnapshot(entry);
  }

  function parseScriptInput(
    scriptOrJson?: string | IActionMacroScript | IRecordedAction[]
  ): IRecordedAction[] {
    if (!scriptOrJson) {
      return actions.map((a) => deepCloneSnapshot(a));
    }
    if (Array.isArray(scriptOrJson)) {
      return scriptOrJson.map((a) => deepCloneSnapshot(a));
    }
    const parsed: IActionMacroScript =
      typeof scriptOrJson === 'string'
        ? (JSON.parse(scriptOrJson) as IActionMacroScript)
        : scriptOrJson;
    if (!parsed || !Array.isArray(parsed.actions)) {
      throw new Error('Invalid macro script JSON: expected an "actions" array.');
    }
    return parsed.actions.map((a) => deepCloneSnapshot(a));
  }

  return {
    isRecording: () => recording,

    startRecording() {
      recording = true;
    },

    stopRecording() {
      recording = false;
    },

    record,

    recordCommand(commandId, params, timestamp) {
      return record(commandId, params, timestamp);
    },

    attach(target, filter) {
      const disposable = target.onCommandExecuted((cmd) => {
        if (!recording) return;
        if (filter && !filter(cmd.id)) return;
        record(cmd.id, cmd.params as Record<string, unknown> | undefined);
      });
      return () => disposable.dispose();
    },

    getActions: () => actions.map((a) => deepCloneSnapshot(a)),

    clear() {
      actions.length = 0;
    },

    exportMacroJson(meta) {
      const payload: IActionMacroScript = {
        version: 1,
        name: meta?.name ?? 'Recorded Macro',
        description: meta?.description,
        createdAt: new Date().toISOString(),
        actions: actions.map((a) => deepCloneSnapshot(a)),
      };
      return JSON.stringify(payload, null, 2);
    },

    importMacroJson(scriptJson) {
      const parsed: IActionMacroScript =
        typeof scriptJson === 'string'
          ? (JSON.parse(scriptJson) as IActionMacroScript)
          : deepCloneSnapshot(scriptJson);
      if (!parsed || !Array.isArray(parsed.actions)) {
        throw new Error('Invalid macro script: missing "actions" array.');
      }
      actions.length = 0;
      for (const act of parsed.actions) {
        actions.push(deepCloneSnapshot(act));
      }
      return deepCloneSnapshot(parsed);
    },

    async replay(target, scriptOrJson) {
      const steps = parseScriptInput(scriptOrJson);
      const results: unknown[] = [];
      for (const step of steps) {
        const res = await target.executeCommand(step.commandId, step.params);
        results.push(res);
      }
      return {
        executedCount: steps.length,
        results,
      };
    },
  };
}

// ============================================================================
// Warm Unit Runtime Instance Pool (`createUnitRuntimePool`)
// ============================================================================

export interface IUnitRuntimePoolOptions<T = unknown> {
  /** Maximum number of idle instances retained in warm cache (default: `8`) */
  maxIdle?: number;
  /** Idle time-to-live in milliseconds before automatic eviction (default: `300_000` = 5 min) */
  ttlMs?: number;
  /** Custom disposal hook; falls back to calling `(instance as { dispose?: () => void }).dispose?.()` */
  onDispose?: (instance: T, key: string) => void;
  /** Injectable clock for deterministic TTL testing */
  now?: () => number;
}

export interface IUnitRuntimePoolStats {
  total: number;
  active: number;
  idle: number;
}

export interface IUnitRuntimePool<T> {
  acquire(key: string, factory: () => Promise<T>): Promise<T>;
  acquire(key: string, factory: () => T): T;
  release(key: string): boolean;
  invalidate(key: string): boolean;
  size(): number;
  stats(): IUnitRuntimePoolStats;
  pruneExpired(): number;
  disposeAll(): void;
}

interface IPooledUnitEntry<T> {
  key: string;
  instance: T;
  refCount: number;
  lastAccessedAt: number;
  releasedAt: number;
}

export function createUnitRuntimePool<T>(
  options: IUnitRuntimePoolOptions<T> = {}
): IUnitRuntimePool<T> {
  const maxIdle = Math.max(0, Math.floor(options.maxIdle ?? 8));
  const ttlMs = options.ttlMs ?? 5 * 60_000;
  const getNow = options.now ?? (() => Date.now());
  const entries = new Map<string, IPooledUnitEntry<T>>();
  const idleOrder: string[] = [];

  const removeFromIdleOrder = (key: string) => {
    const idx = idleOrder.indexOf(key);
    if (idx >= 0) {
      idleOrder.splice(idx, 1);
    }
  };

  const disposeEntryInstance = (entry: IPooledUnitEntry<T>) => {
    if (options.onDispose) {
      options.onDispose(entry.instance, entry.key);
      return;
    }
    const candidate = entry.instance as unknown as { dispose?: () => void } | null | undefined;
    if (candidate && typeof candidate.dispose === 'function') {
      candidate.dispose();
    }
  };

  const pruneExpired = (): number => {
    if (ttlMs <= 0 || idleOrder.length === 0) return 0;
    const now = getNow();
    let evicted = 0;
    for (const key of [...idleOrder]) {
      const entry = entries.get(key);
      if (!entry) {
        removeFromIdleOrder(key);
        continue;
      }
      if (entry.refCount === 0 && now - entry.releasedAt > ttlMs) {
        removeFromIdleOrder(key);
        entries.delete(key);
        disposeEntryInstance(entry);
        evicted++;
      }
    }
    return evicted;
  };

  const evictOverflowIdle = () => {
    while (idleOrder.length > maxIdle) {
      const oldestKey = idleOrder.shift();
      if (!oldestKey) break;
      const entry = entries.get(oldestKey);
      if (entry && entry.refCount === 0) {
        entries.delete(oldestKey);
        disposeEntryInstance(entry);
      }
    }
  };

  function acquire(key: string, factory: () => Promise<T>): Promise<T>;
  function acquire(key: string, factory: () => T): T;
  function acquire(key: string, factory: () => T | Promise<T>): T | Promise<T> {
    pruneExpired();
    const existing = entries.get(key);
    if (existing) {
      existing.refCount += 1;
      existing.lastAccessedAt = getNow();
      removeFromIdleOrder(key);
      return existing.instance;
    }

    const created = factory();
    if (isThenable(created)) {
      return Promise.resolve(created).then((resolved) => {
        const raced = entries.get(key);
        if (raced) {
          raced.refCount += 1;
          raced.lastAccessedAt = getNow();
          removeFromIdleOrder(key);
          disposeEntryInstance({
            key,
            instance: resolved,
            refCount: 0,
            lastAccessedAt: 0,
            releasedAt: 0,
          });
          return raced.instance;
        }
        const now = getNow();
        entries.set(key, {
          key,
          instance: resolved,
          refCount: 1,
          lastAccessedAt: now,
          releasedAt: 0,
        });
        return resolved;
      });
    }

    const now = getNow();
    entries.set(key, {
      key,
      instance: created,
      refCount: 1,
      lastAccessedAt: now,
      releasedAt: 0,
    });
    return created;
  }

  return {
    acquire,

    release(key: string): boolean {
      const entry = entries.get(key);
      if (!entry) return false;
      entry.refCount = Math.max(0, entry.refCount - 1);
      if (entry.refCount === 0) {
        entry.releasedAt = getNow();
        removeFromIdleOrder(key);
        if (maxIdle === 0) {
          entries.delete(key);
          disposeEntryInstance(entry);
        } else {
          idleOrder.push(key);
          evictOverflowIdle();
        }
      }
      return true;
    },

    invalidate(key: string): boolean {
      const entry = entries.get(key);
      if (!entry) return false;
      removeFromIdleOrder(key);
      entries.delete(key);
      disposeEntryInstance(entry);
      return true;
    },

    size(): number {
      pruneExpired();
      return entries.size;
    },

    stats(): IUnitRuntimePoolStats {
      pruneExpired();
      let active = 0;
      let idle = 0;
      for (const entry of entries.values()) {
        if (entry.refCount > 0) active++;
        else idle++;
      }
      return {
        total: entries.size,
        active,
        idle,
      };
    },

    pruneExpired,

    disposeAll(): void {
      idleOrder.length = 0;
      const all = Array.from(entries.values());
      entries.clear();
      for (const entry of all) {
        disposeEntryInstance(entry);
      }
    },
  };
}

// ============================================================================
// Agent Collaboration `pull() / execute({ mode }) / commit()` State Machine
// ============================================================================

export type AgentExecutionMode = 'read' | 'write';

export type AgentCommitStatus =
  | 'confirmed'
  | 'nothing-to-commit'
  | 'pull-required'
  | 'retry'
  | 'conflict';

export class AgentReadOnlyGuardError extends Error {
  readonly code = 'AGENT_READ_ONLY_GUARD' as const;

  constructor(
    message = 'State mutation is forbidden inside execute({ mode: "read" }); use execute({ mode: "write" }) instead.'
  ) {
    super(message);
    this.name = 'AgentReadOnlyGuardError';
  }
}

export interface IAwaitingAgentChangeset<TState = unknown, TMutation = unknown> {
  sessionId: string;
  reqId: string;
  unitId: string;
  baseRevision: number;
  mutations: TMutation[];
  snapshot: TState;
  createdAt: number;
  attempts: number;
}

export interface IAgentExecutionContext<TState = unknown, TMutation = unknown> {
  readonly mode: AgentExecutionMode;
  readonly baseRevision: number;
  readonly knownHeadRevision: number;
  readonly state: TState;
  getSnapshot(): TState;
  recordMutation(mutation: TMutation): void;
  mutate(recipe: (draft: TState) => void, mutationMeta?: TMutation): TState;
  setState(nextState: TState, mutationMeta?: TMutation): void;
}

export interface IAgentPullPayload<TState = unknown> {
  revision: number;
  snapshot: TState;
}

export interface IAgentCommitTransportRequest<TState = unknown, TMutation = unknown> {
  sessionId: string;
  reqId: string;
  unitId: string;
  baseRevision: number;
  mutations: TMutation[];
  snapshot: TState;
  attempt: number;
}

export interface IAgentCommitTransportResponse<TState = unknown> {
  status: Exclude<AgentCommitStatus, 'nothing-to-commit'>;
  revision?: number;
  headRevision?: number;
  snapshot?: TState;
  reason?: string;
}

export interface IAgentCommitResult<TState = unknown> {
  status: AgentCommitStatus;
  sessionId: string;
  reqId?: string;
  baseRevision: number;
  knownHeadRevision: number;
  confirmedRevision?: number;
  snapshot: TState;
  reason?: string;
}

export interface IAgentCollabRuntimeState<TState = unknown, TMutation = unknown> {
  sessionId: string;
  unitId: string;
  baseRevision: number;
  knownHeadRevision: number;
  pendingMutationCount: number;
  awaitingChangeset: IAwaitingAgentChangeset<TState, TMutation> | null;
  snapshot: TState;
}

export interface IAgentCollabRuntimeOptions<TState = unknown, TMutation = unknown> {
  unitId?: string;
  sessionId?: string;
  initialState: TState;
  initialRevision?: number;
  initialKnownHeadRevision?: number;
  fetchHead?: () => Promise<IAgentPullPayload<TState>> | IAgentPullPayload<TState>;
  submitCommit?: (
    request: IAgentCommitTransportRequest<TState, TMutation>
  ) =>
    | Promise<IAgentCommitTransportResponse<TState> | AgentCommitStatus>
    | IAgentCommitTransportResponse<TState>
    | AgentCommitStatus;
  reqIdFactory?: (seq: number, sessionId: string) => string;
}

export interface IAgentCollabRuntime<TState = unknown, TMutation = unknown> {
  readonly sessionId: string;
  readonly unitId: string;
  readonly baseRevision: number;
  readonly knownHeadRevision: number;
  readonly pendingMutationCount: number;
  readonly awaitingChangeset: IAwaitingAgentChangeset<TState, TMutation> | null;
  getSnapshot(): TState;
  getState(): IAgentCollabRuntimeState<TState, TMutation>;
  notifyHeadRevision(headRevision: number): void;
  pull(): Promise<IAgentPullPayload<TState>>;
  execute<TResult>(
    options: { mode: AgentExecutionMode },
    fn: (ctx: IAgentExecutionContext<TState, TMutation>) => Promise<TResult>
  ): Promise<TResult>;
  execute<TResult>(
    options: { mode: AgentExecutionMode },
    fn: (ctx: IAgentExecutionContext<TState, TMutation>) => TResult
  ): TResult;
  commit(): Promise<IAgentCommitResult<TState>>;
}

const ARRAY_MUTATOR_METHODS = new Set<PropertyKey>([
  'push',
  'pop',
  'shift',
  'unshift',
  'splice',
  'sort',
  'reverse',
  'fill',
  'copyWithin',
]);

function createDeepReadOnlyProxy<T>(target: T, cache = new WeakMap<object, unknown>()): T {
  if (target === null || typeof target !== 'object') {
    return target;
  }
  const existing = cache.get(target as object);
  if (existing) {
    return existing as T;
  }

  const proxy = new Proxy(target as object, {
    get(obj, prop, receiver) {
      if (Array.isArray(obj) && ARRAY_MUTATOR_METHODS.has(prop)) {
        return () => {
          throw new AgentReadOnlyGuardError(
            `Array.${String(prop)}() is forbidden inside execute({ mode: "read" }).`
          );
        };
      }
      const value = Reflect.get(obj, prop, receiver);
      if (value !== null && typeof value === 'object') {
        return createDeepReadOnlyProxy(value, cache);
      }
      return typeof value === 'function' ? value.bind(obj) : value;
    },
    set(_obj, prop) {
      throw new AgentReadOnlyGuardError(
        `Cannot assign property "${String(prop)}" inside execute({ mode: "read" }).`
      );
    },
    deleteProperty(_obj, prop) {
      throw new AgentReadOnlyGuardError(
        `Cannot delete property "${String(prop)}" inside execute({ mode: "read" }).`
      );
    },
    defineProperty(_obj, prop) {
      throw new AgentReadOnlyGuardError(
        `Cannot define property "${String(prop)}" inside execute({ mode: "read" }).`
      );
    },
    setPrototypeOf() {
      throw new AgentReadOnlyGuardError(
        'Cannot mutate prototype inside execute({ mode: "read" }).'
      );
    },
  });

  cache.set(target as object, proxy);
  return proxy as T;
}

export function createAgentCollabRuntime<TState = Record<string, unknown>, TMutation = unknown>(
  options: IAgentCollabRuntimeOptions<TState, TMutation>
): IAgentCollabRuntime<TState, TMutation> {
  const unitId = options.unitId ?? 'default-unit';
  const sessionId =
    options.sessionId ?? `agent-sess-${Math.random().toString(36).slice(2, 10)}`;
  let currentState: TState = deepCloneSnapshot(options.initialState);
  let baseRevision = options.initialRevision ?? 0;
  let knownHeadRevision = Math.max(
    baseRevision,
    options.initialKnownHeadRevision ?? baseRevision
  );
  const pendingMutations: TMutation[] = [];
  let awaitingChangeset: IAwaitingAgentChangeset<TState, TMutation> | null = null;
  let reqSeq = 0;

  // Built-in idempotent commit ledger used when custom `submitCommit` is omitted
  const defaultServerConfirmedByKey = new Map<string, number>();

  const generateReqId = (): string => {
    reqSeq += 1;
    if (options.reqIdFactory) {
      return options.reqIdFactory(reqSeq, sessionId);
    }
    return `${sessionId}-req-${reqSeq}`;
  };

  function execute<TResult>(
    execOpts: { mode: AgentExecutionMode },
    fn: (ctx: IAgentExecutionContext<TState, TMutation>) => Promise<TResult>
  ): Promise<TResult>;
  function execute<TResult>(
    execOpts: { mode: AgentExecutionMode },
    fn: (ctx: IAgentExecutionContext<TState, TMutation>) => TResult
  ): TResult;
  function execute<TResult>(
    execOpts: { mode: AgentExecutionMode },
    fn: (ctx: IAgentExecutionContext<TState, TMutation>) => TResult | Promise<TResult>
  ): TResult | Promise<TResult> {
    const mode = execOpts?.mode;
    if (mode !== 'read' && mode !== 'write') {
      throw new Error(`Invalid execution mode "${String(mode)}"; expected "read" or "write".`);
    }

    if (mode === 'read') {
      const readSnapshotClone = deepCloneSnapshot(currentState);
      const beforeJson = JSON.stringify(currentState);
      const guardedState = createDeepReadOnlyProxy(readSnapshotClone);

      const readCtx: IAgentExecutionContext<TState, TMutation> = {
        mode: 'read',
        baseRevision,
        knownHeadRevision,
        state: guardedState,
        getSnapshot: () => createDeepReadOnlyProxy(deepCloneSnapshot(currentState)),
        recordMutation() {
          throw new AgentReadOnlyGuardError(
            'recordMutation() is forbidden inside execute({ mode: "read" }).'
          );
        },
        mutate() {
          throw new AgentReadOnlyGuardError(
            'mutate() is forbidden inside execute({ mode: "read" }).'
          );
        },
        setState() {
          throw new AgentReadOnlyGuardError(
            'setState() is forbidden inside execute({ mode: "read" }).'
          );
        },
      };

      const verifyUnchangedAfterRead = () => {
        if (JSON.stringify(currentState) !== beforeJson) {
          currentState = readSnapshotClone;
          throw new AgentReadOnlyGuardError(
            'External state mutation detected during execute({ mode: "read" }); state was rolled back.'
          );
        }
      };

      const out = fn(readCtx);
      if (isThenable(out)) {
        return Promise.resolve(out).then((resolved) => {
          verifyUnchangedAfterRead();
          return resolved;
        });
      }
      verifyUnchangedAfterRead();
      return out;
    }

    // mode === 'write'
    if (awaitingChangeset !== null) {
      throw new Error(
        `Cannot execute new write mutations while changeset "${awaitingChangeset.reqId}" is awaiting retry; finish commit() or pull() first.`
      );
    }

    const rollbackSnapshot = deepCloneSnapshot(currentState);
    const beforeWriteJson = JSON.stringify(currentState);
    const prevMutationCount = pendingMutations.length;
    let recordedExplicitly = false;

    const writeCtx: IAgentExecutionContext<TState, TMutation> = {
      mode: 'write',
      baseRevision,
      knownHeadRevision,
      get state() {
        return currentState;
      },
      getSnapshot: () => deepCloneSnapshot(currentState),
      recordMutation(mutation: TMutation) {
        recordedExplicitly = true;
        pendingMutations.push(deepCloneSnapshot(mutation));
      },
      mutate(recipe: (draft: TState) => void, mutationMeta?: TMutation): TState {
        recipe(currentState);
        recordedExplicitly = true;
        pendingMutations.push(
          deepCloneSnapshot(
            (mutationMeta ?? {
              kind: 'mutate',
              timestamp: Date.now(),
            }) as TMutation
          )
        );
        return currentState;
      },
      setState(nextState: TState, mutationMeta?: TMutation) {
        currentState = deepCloneSnapshot(nextState);
        recordedExplicitly = true;
        pendingMutations.push(
          deepCloneSnapshot(
            (mutationMeta ?? {
              kind: 'set-state',
              timestamp: Date.now(),
            }) as TMutation
          )
        );
      },
    };

    const finalizeWriteSuccess = () => {
      if (!recordedExplicitly && JSON.stringify(currentState) !== beforeWriteJson) {
        pendingMutations.push(
          deepCloneSnapshot({
            kind: 'in-place-write',
            timestamp: Date.now(),
          } as unknown as TMutation)
        );
      }
    };

    const rollbackWriteOnError = (err: unknown): never => {
      currentState = rollbackSnapshot;
      pendingMutations.length = prevMutationCount;
      throw err;
    };

    try {
      const out = fn(writeCtx);
      if (isThenable(out)) {
        return Promise.resolve(out).then(
          (resolved) => {
            finalizeWriteSuccess();
            return resolved;
          },
          (err) => rollbackWriteOnError(err)
        );
      }
      finalizeWriteSuccess();
      return out;
    } catch (err) {
      return rollbackWriteOnError(err);
    }
  }

  return {
    get sessionId() {
      return sessionId;
    },
    get unitId() {
      return unitId;
    },
    get baseRevision() {
      return baseRevision;
    },
    get knownHeadRevision() {
      return knownHeadRevision;
    },
    get pendingMutationCount() {
      return awaitingChangeset ? awaitingChangeset.mutations.length : pendingMutations.length;
    },
    get awaitingChangeset() {
      return awaitingChangeset ? deepCloneSnapshot(awaitingChangeset) : null;
    },

    getSnapshot() {
      return deepCloneSnapshot(currentState);
    },

    getState() {
      return {
        sessionId,
        unitId,
        baseRevision,
        knownHeadRevision,
        pendingMutationCount: awaitingChangeset
          ? awaitingChangeset.mutations.length
          : pendingMutations.length,
        awaitingChangeset: awaitingChangeset ? deepCloneSnapshot(awaitingChangeset) : null,
        snapshot: deepCloneSnapshot(currentState),
      };
    },

    notifyHeadRevision(headRevision: number) {
      if (Number.isFinite(headRevision) && headRevision > knownHeadRevision) {
        knownHeadRevision = headRevision;
      }
    },

    async pull(): Promise<IAgentPullPayload<TState>> {
      if (options.fetchHead) {
        const remote = await options.fetchHead();
        currentState = deepCloneSnapshot(remote.snapshot);
        baseRevision = remote.revision;
        knownHeadRevision = Math.max(knownHeadRevision, remote.revision);
      } else {
        baseRevision = knownHeadRevision;
      }
      pendingMutations.length = 0;
      awaitingChangeset = null;
      return {
        revision: baseRevision,
        snapshot: deepCloneSnapshot(currentState),
      };
    },

    execute,

    async commit(): Promise<IAgentCommitResult<TState>> {
      if (awaitingChangeset === null && pendingMutations.length === 0) {
        return {
          status: 'nothing-to-commit',
          sessionId,
          baseRevision,
          knownHeadRevision,
          snapshot: deepCloneSnapshot(currentState),
        };
      }

      if (awaitingChangeset === null && knownHeadRevision > baseRevision) {
        return {
          status: 'pull-required',
          sessionId,
          baseRevision,
          knownHeadRevision,
          snapshot: deepCloneSnapshot(currentState),
          reason: `Local baseRevision (${baseRevision}) is behind knownHeadRevision (${knownHeadRevision}); pull() required before commit.`,
        };
      }

      if (awaitingChangeset === null) {
        awaitingChangeset = {
          sessionId,
          reqId: generateReqId(),
          unitId,
          baseRevision,
          mutations: deepCloneSnapshot(pendingMutations),
          snapshot: deepCloneSnapshot(currentState),
          createdAt: Date.now(),
          attempts: 0,
        };
      }

      awaitingChangeset.attempts += 1;
      const activeCs = awaitingChangeset;

      let normalizedResp: IAgentCommitTransportResponse<TState>;
      if (options.submitCommit) {
        try {
          const rawResp = await options.submitCommit({
            sessionId: activeCs.sessionId,
            reqId: activeCs.reqId,
            unitId: activeCs.unitId,
            baseRevision: activeCs.baseRevision,
            mutations: deepCloneSnapshot(activeCs.mutations),
            snapshot: deepCloneSnapshot(activeCs.snapshot),
            attempt: activeCs.attempts,
          });
          normalizedResp =
            typeof rawResp === 'string'
              ? { status: rawResp as Exclude<AgentCommitStatus, 'nothing-to-commit'> }
              : rawResp;
        } catch (err) {
          normalizedResp = {
            status: 'retry',
            reason: err instanceof Error ? err.message : String(err),
          };
        }
      } else {
        const dedupKey = `${activeCs.sessionId}:${activeCs.reqId}`;
        const prevRev = defaultServerConfirmedByKey.get(dedupKey);
        const nextRev = prevRev ?? Math.max(knownHeadRevision, baseRevision) + 1;
        defaultServerConfirmedByKey.set(dedupKey, nextRev);
        normalizedResp = {
          status: 'confirmed',
          revision: nextRev,
        };
      }

      if (normalizedResp.status === 'confirmed') {
        const confirmedRev =
          normalizedResp.revision ?? Math.max(knownHeadRevision, activeCs.baseRevision + 1);
        if (normalizedResp.snapshot !== undefined) {
          currentState = deepCloneSnapshot(normalizedResp.snapshot);
        }
        baseRevision = confirmedRev;
        knownHeadRevision = Math.max(knownHeadRevision, confirmedRev);
        pendingMutations.length = 0;
        awaitingChangeset = null;
        return {
          status: 'confirmed',
          sessionId,
          reqId: activeCs.reqId,
          baseRevision,
          knownHeadRevision,
          confirmedRevision: confirmedRev,
          snapshot: deepCloneSnapshot(currentState),
        };
      }

      if (normalizedResp.status === 'retry') {
        if (
          normalizedResp.headRevision !== undefined &&
          normalizedResp.headRevision > knownHeadRevision
        ) {
          knownHeadRevision = normalizedResp.headRevision;
        }
        // Preserve `awaitingChangeset` (including identical `(sessionId, reqId)` & `mutations`) across retry!
        return {
          status: 'retry',
          sessionId,
          reqId: activeCs.reqId,
          baseRevision,
          knownHeadRevision,
          snapshot: deepCloneSnapshot(currentState),
          reason: normalizedResp.reason,
        };
      }

      if (normalizedResp.status === 'pull-required') {
        knownHeadRevision = Math.max(
          knownHeadRevision,
          normalizedResp.headRevision ?? activeCs.baseRevision + 1
        );
        awaitingChangeset = null;
        return {
          status: 'pull-required',
          sessionId,
          reqId: activeCs.reqId,
          baseRevision,
          knownHeadRevision,
          snapshot: deepCloneSnapshot(currentState),
          reason: normalizedResp.reason,
        };
      }

      // normalizedResp.status === 'conflict'
      knownHeadRevision = Math.max(
        knownHeadRevision,
        normalizedResp.headRevision ?? activeCs.baseRevision + 1
      );
      awaitingChangeset = null;
      return {
        status: 'conflict',
        sessionId,
        reqId: activeCs.reqId,
        baseRevision,
        knownHeadRevision,
        snapshot: deepCloneSnapshot(currentState),
        reason: normalizedResp.reason,
      };
    },
  };
}
