import { type IDisposable, UniverInstanceType } from '@univerjs/core';
import { deepCloneSnapshot } from './history-compare';
import type { DesignerType } from './types';
import { createWorktreeManager } from './worktree-manager';

const DEFAULT_AVATAR_COLORS = [
  '#2563eb',
  '#059669',
  '#d97706',
  '#7c3aed',
  '#db2777',
  '#0891b2',
];

export interface IWebSocketLike {
  readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
  addEventListener?(type: string, listener: (event: any) => void): void;
  removeEventListener?(type: string, listener: (event: any) => void): void;
  onopen?: ((event: any) => void) | null;
  onmessage?: ((event: { data: any }) => void) | null;
  onclose?: ((event: any) => void) | null;
  onerror?: ((event: any) => void) | null;
}

export interface IRealtimeCursorLocation {
  label: string;
  unitPart?: string;
  x?: number;
  y?: number;
}

export interface IRealtimeUserIdentity {
  userId: string;
  userName: string;
  color?: string;
  role?: string;
}

export interface IRealtimeCollaborator {
  clientId: string;
  userId: string;
  userName: string;
  color: string;
  role?: string;
  unitId: string;
  cursor?: IRealtimeCursorLocation;
  isSelf?: boolean;
  updatedAt: number;
}

export type RealtimeCollabConflictStrategy = 'last-write-wins' | 'three-way-merge';
export type RealtimeCollabSyncStatus = 'connected' | 'offline' | 'resynced';

export interface IRemoteSnapshotEvent<TSnapshot = unknown> {
  unitId: string;
  snapshot: TSnapshot;
  revision: number;
  authorId: string;
  authorName: string;
  summary?: string;
  conflictResolved?: boolean;
}

export interface IRealtimeCollabStatusState {
  status: RealtimeCollabSyncStatus;
  offline: boolean;
  pendingCount: number;
  revision: number;
}

export interface IRealtimeCollabClientOptions<TSnapshot = unknown> {
  unitId: string;
  unitType?: DesignerType;
  user?: IRealtimeUserIdentity;
  userId?: string;
  userName?: string;
  color?: string;
  initialSnapshot?: TSnapshot;
  initialRevision?: number;
  wsUrl?: string;
  webSocketFactory?: (url: string) => IWebSocketLike;
  channelName?: string;
  hub?: IInMemoryCollabHub;
  conflictStrategy?: RealtimeCollabConflictStrategy;
  initialOffline?: boolean;
}

export interface IRealtimeCollabClient<TSnapshot = unknown> {
  readonly unitId: string;
  readonly clientId: string;
  readonly user: IRealtimeUserIdentity & { color: string };
  getRevision(): number;
  getSnapshot(): TSnapshot | undefined;
  isOffline(): boolean;
  getStatus(): RealtimeCollabSyncStatus;
  getPendingCount(): number;
  setOffline(offline: boolean): Promise<{ flushedCount: number; revision: number }>;
  getOnlineCollaborators(): IRealtimeCollaborator[];
  updateLocalCursor(cursor: IRealtimeCursorLocation): void;
  onPresenceChange(listener: (collaborators: IRealtimeCollaborator[]) => void): () => void;
  publishLocalSnapshot(
    snapshot: TSnapshot,
    summary?: string
  ): Promise<{ revision: number; queued: boolean; snapshot: TSnapshot }>;
  onRemoteSnapshot(listener: (event: IRemoteSnapshotEvent<TSnapshot>) => void): () => void;
  onStatusChange(listener: (state: IRealtimeCollabStatusState) => void): () => void;
  dispose(): void;
}

type CollabWireMessage =
  | {
      type: 'hello';
      unitId: string;
      clientId: string;
      collaborator: IRealtimeCollaborator;
      knownRevision: number;
      initialSnapshot?: unknown;
    }
  | {
      type: 'welcome';
      unitId: string;
      revision: number;
      snapshot?: unknown;
      collaborators: IRealtimeCollaborator[];
    }
  | {
      type: 'presence-sync';
      unitId: string;
      collaborators: IRealtimeCollaborator[];
    }
  | {
      type: 'cursor';
      unitId: string;
      clientId: string;
      collaborator: IRealtimeCollaborator;
    }
  | {
      type: 'leave';
      unitId: string;
      clientId: string;
      userId: string;
    }
  | {
      type: 'sync-request';
      unitId: string;
      clientId: string;
      knownRevision: number;
    }
  | {
      type: 'sync-state';
      unitId: string;
      revision: number;
      snapshot?: unknown;
      collaborators?: IRealtimeCollaborator[];
    }
  | {
      type: 'snapshot';
      unitId: string;
      clientId: string;
      authorId: string;
      authorName: string;
      baseRevision: number;
      revision: number;
      snapshot: unknown;
      summary?: string;
    };

export interface IInMemoryCollabHub {
  createWebSocketFactory(): (url: string) => IWebSocketLike;
  connectSocket(url?: string): IWebSocketLike;
  getUnitState<TSnapshot = unknown>(
    unitId: string
  ): { revision: number; snapshot: TSnapshot | undefined; collaborators: IRealtimeCollaborator[] } | undefined;
  getConnectedSocketCount(): number;
  dispose(): void;
}

interface IHubRoomState {
  unitId: string;
  revision: number;
  snapshot: unknown;
  collaborators: Map<string, IRealtimeCollaborator>;
  sockets: Set<InMemoryHubSocket>;
}

class InMemoryHubSocket implements IWebSocketLike {
  readyState = 0; // CONNECTING -> 1 OPEN -> 3 CLOSED
  onopen: ((event: any) => void) | null = null;
  onmessage: ((event: { data: any }) => void) | null = null;
  onclose: ((event: any) => void) | null = null;
  onerror: ((event: any) => void) | null = null;
  boundUnitId: string | null = null;
  boundClientId: string | null = null;

  private readonly _listeners = new Map<string, Set<(event: any) => void>>();

  constructor(
    public readonly url: string,
    private readonly _onSendToHub: (socket: InMemoryHubSocket, raw: string) => void,
    private readonly _onCloseFromHub: (socket: InMemoryHubSocket) => void
  ) {
    // Open synchronously on next microtask OR allow immediate send once open;
    // setting readyState = 1 immediately and firing open listeners synchronously on next microtask
    // ensures deterministic synchronous unit testing AND standard addEventListener('open') compatibility!
    this.readyState = 1;
    queueMicrotask(() => {
      if (this.readyState === 1) {
        this._emit('open', { type: 'open' });
      }
    });
  }

  addEventListener(type: string, listener: (event: any) => void): void {
    let set = this._listeners.get(type);
    if (!set) {
      set = new Set();
      this._listeners.set(type, set);
    }
    set.add(listener);
  }

  removeEventListener(type: string, listener: (event: any) => void): void {
    this._listeners.get(type)?.delete(listener);
  }

  send(data: string): void {
    if (this.readyState !== 1) {
      throw new Error('WebSocket is not open.');
    }
    this._onSendToHub(this, data);
  }

  close(code = 1000, reason = 'Normal closure'): void {
    if (this.readyState === 3) return;
    this.readyState = 3;
    this._onCloseFromHub(this);
    this._emit('close', { type: 'close', code, reason });
  }

  deliverFromHub(payload: CollabWireMessage): void {
    if (this.readyState !== 1) return;
    const raw = JSON.stringify(payload);
    this._emit('message', { type: 'message', data: raw });
  }

  private _emit(type: string, evt: any): void {
    if (type === 'open') this.onopen?.(evt);
    else if (type === 'message') this.onmessage?.(evt);
    else if (type === 'close') this.onclose?.(evt);
    else if (type === 'error') this.onerror?.(evt);
    for (const fn of Array.from(this._listeners.get(type) ?? [])) {
      fn(evt);
    }
  }
}

/**
 * Creates a deterministic in-memory WebSocket collaboration hub for multi-user
 * live sync, remote cursor presence, and offline-reconnect unit/E2E testing.
 */
export function createInMemoryCollabHub(): IInMemoryCollabHub {
  const rooms = new Map<string, IHubRoomState>();
  const allSockets = new Set<InMemoryHubSocket>();

  const getOrCreateRoom = (unitId: string): IHubRoomState => {
    let room = rooms.get(unitId);
    if (!room) {
      room = {
        unitId,
        revision: 0,
        snapshot: undefined,
        collaborators: new Map(),
        sockets: new Set(),
      };
      rooms.set(unitId, room);
    }
    return room;
  };

  const broadcastPresence = (room: IHubRoomState) => {
    const list = Array.from(room.collaborators.values()).map((c) => deepCloneSnapshot(c));
    for (const peer of Array.from(room.sockets)) {
      peer.deliverFromHub({
        type: 'presence-sync',
        unitId: room.unitId,
        collaborators: list,
      });
    }
  };

  const handleSocketSend = (socket: InMemoryHubSocket, raw: string) => {
    let msg: CollabWireMessage;
    try {
      msg = JSON.parse(raw) as CollabWireMessage;
    } catch {
      return;
    }
    if (!msg || typeof msg !== 'object' || !msg.unitId) return;

    const room = getOrCreateRoom(msg.unitId);
    socket.boundUnitId = msg.unitId;
    room.sockets.add(socket);

    if (msg.type === 'hello') {
      socket.boundClientId = msg.clientId;
      if (room.snapshot === undefined && msg.initialSnapshot !== undefined) {
        room.snapshot = deepCloneSnapshot(msg.initialSnapshot);
        room.revision = Math.max(room.revision, msg.knownRevision ?? 0);
      }
      room.collaborators.set(msg.clientId, deepCloneSnapshot(msg.collaborator));
      socket.deliverFromHub({
        type: 'welcome',
        unitId: room.unitId,
        revision: room.revision,
        snapshot: room.snapshot !== undefined ? deepCloneSnapshot(room.snapshot) : undefined,
        collaborators: Array.from(room.collaborators.values()).map((c) => deepCloneSnapshot(c)),
      });
      broadcastPresence(room);
      return;
    }

    if (msg.type === 'sync-request') {
      socket.deliverFromHub({
        type: 'sync-state',
        unitId: room.unitId,
        revision: room.revision,
        snapshot: room.snapshot !== undefined ? deepCloneSnapshot(room.snapshot) : undefined,
        collaborators: Array.from(room.collaborators.values()).map((c) => deepCloneSnapshot(c)),
      });
      return;
    }

    if (msg.type === 'cursor') {
      socket.boundClientId = msg.clientId;
      room.collaborators.set(msg.clientId, deepCloneSnapshot(msg.collaborator));
      for (const peer of Array.from(room.sockets)) {
        if (peer === socket) continue;
        peer.deliverFromHub({
          type: 'cursor',
          unitId: room.unitId,
          clientId: msg.clientId,
          collaborator: deepCloneSnapshot(msg.collaborator),
        });
      }
      return;
    }

    if (msg.type === 'leave') {
      room.collaborators.delete(msg.clientId);
      room.sockets.delete(socket);
      broadcastPresence(room);
      return;
    }

    if (msg.type === 'snapshot') {
      room.revision = Math.max(room.revision + 1, msg.revision);
      room.snapshot = deepCloneSnapshot(msg.snapshot);
      const outMsg: CollabWireMessage = {
        ...msg,
        revision: room.revision,
        snapshot: deepCloneSnapshot(room.snapshot),
      };
      // Acknowledge authoritative revision back to sender via sync-state & broadcast snapshot to peers
      socket.deliverFromHub({
        type: 'sync-state',
        unitId: room.unitId,
        revision: room.revision,
      });
      for (const peer of Array.from(room.sockets)) {
        if (peer === socket) continue;
        peer.deliverFromHub(outMsg);
      }
    }
  };

  const handleSocketClose = (socket: InMemoryHubSocket) => {
    allSockets.delete(socket);
    if (socket.boundUnitId) {
      const room = rooms.get(socket.boundUnitId);
      if (room) {
        room.sockets.delete(socket);
        if (socket.boundClientId) {
          room.collaborators.delete(socket.boundClientId);
          broadcastPresence(room);
        }
      }
    }
  };

  const connectSocket = (url = 'ws://in-memory-collab.local/hub'): IWebSocketLike => {
    const sock = new InMemoryHubSocket(url, handleSocketSend, handleSocketClose);
    allSockets.add(sock);
    return sock;
  };

  return {
    createWebSocketFactory: () => (url: string) => connectSocket(url),
    connectSocket,
    getUnitState<TSnapshot = unknown>(unitId: string) {
      const room = rooms.get(unitId);
      if (!room) return undefined;
      return {
        revision: room.revision,
        snapshot: (room.snapshot !== undefined
          ? deepCloneSnapshot(room.snapshot)
          : undefined) as TSnapshot | undefined,
        collaborators: Array.from(room.collaborators.values()).map((c) => deepCloneSnapshot(c)),
      };
    },
    getConnectedSocketCount: () => allSockets.size,
    dispose() {
      for (const s of Array.from(allSockets)) {
        s.close(1001, 'Hub disposed');
      }
      allSockets.clear();
      rooms.clear();
    },
  };
}

let nextClientSeq = 1;

function pickAvatarColor(seed: string): string {
  let hash = 0;
  for (let i = 0; i < seed.length; i++) {
    hash = (hash * 31 + seed.charCodeAt(i)) >>> 0;
  }
  return DEFAULT_AVATAR_COLORS[hash % DEFAULT_AVATAR_COLORS.length];
}

/**
 * Creates a multi-user real-time collaboration client supporting standard WebSockets,
 * `BroadcastChannel` local multi-tab transport, and `createInMemoryCollabHub()`,
 * with live cursor presence, monotonic revisions, 3-way conflict resolution, and offline edit buffering.
 */
export function createRealtimeCollabClient<TSnapshot = unknown>(
  options: IRealtimeCollabClientOptions<TSnapshot>
): IRealtimeCollabClient<TSnapshot> {
  const unitId = options.unitId;
  const clientId = `rt-client-${nextClientSeq++}-${Math.random().toString(36).slice(2, 7)}`;
  const userId = options.user?.userId ?? options.userId ?? clientId;
  const userName = options.user?.userName ?? options.userName ?? userId;
  const userColor =
    options.user?.color ?? options.color ?? pickAvatarColor(`${userId}:${userName}`);
  const userRole = options.user?.role;
  const conflictStrategy: RealtimeCollabConflictStrategy =
    options.conflictStrategy ?? (options.unitType ? 'three-way-merge' : 'last-write-wins');

  let disposed = false;
  let offline = Boolean(options.initialOffline);
  let syncStatus: RealtimeCollabSyncStatus = offline ? 'offline' : 'connected';
  let revision = options.initialRevision ?? 0;
  let currentSnapshot: TSnapshot | undefined =
    options.initialSnapshot !== undefined ? deepCloneSnapshot(options.initialSnapshot) : undefined;
  let lastSyncedSnapshot: TSnapshot | undefined =
    currentSnapshot !== undefined ? deepCloneSnapshot(currentSnapshot) : undefined;
  let lastSyncedRevision = revision;

  let localCursor: IRealtimeCursorLocation | undefined;
  const collaboratorsByClient = new Map<string, IRealtimeCollaborator>();
  const offlineQueue: Array<{ snapshot: TSnapshot; summary?: string; timestamp: number }> = [];
  let pendingRemoteHead: { revision: number; snapshot: TSnapshot } | null = null;

  const presenceListeners = new Set<(collaborators: IRealtimeCollaborator[]) => void>();
  const remoteSnapshotListeners = new Set<(event: IRemoteSnapshotEvent<TSnapshot>) => void>();
  const statusListeners = new Set<(state: IRealtimeCollabStatusState) => void>();

  let activeSocket: IWebSocketLike | null = null;
  let activeChannel: BroadcastChannel | null = null;

  const buildSelfCollaborator = (): IRealtimeCollaborator => ({
    clientId,
    userId,
    userName,
    color: userColor,
    ...(userRole ? { role: userRole } : {}),
    unitId,
    ...(localCursor ? { cursor: deepCloneSnapshot(localCursor) } : {}),
    isSelf: true,
    updatedAt: Date.now(),
  });

  collaboratorsByClient.set(clientId, buildSelfCollaborator());

  const getOnlineCollaborators = (): IRealtimeCollaborator[] => {
    collaboratorsByClient.set(clientId, buildSelfCollaborator());
    const result: IRealtimeCollaborator[] = [];
    for (const [cid, c] of collaboratorsByClient.entries()) {
      if (offline && cid !== clientId) continue;
      result.push({
        ...deepCloneSnapshot(c),
        isSelf: cid === clientId,
      });
    }
    return result;
  };

  const emitPresence = () => {
    const snapshotList = getOnlineCollaborators();
    for (const cb of Array.from(presenceListeners)) {
      cb(deepCloneSnapshot(snapshotList));
    }
  };

  const emitStatus = () => {
    const state: IRealtimeCollabStatusState = {
      status: syncStatus,
      offline,
      pendingCount: offlineQueue.length,
      revision,
    };
    for (const cb of Array.from(statusListeners)) {
      cb({ ...state });
    }
  };

  const emitRemoteSnapshot = (evt: IRemoteSnapshotEvent<TSnapshot>) => {
    for (const cb of Array.from(remoteSnapshotListeners)) {
      cb(deepCloneSnapshot(evt));
    }
  };

  const sendWireMessage = (msg: CollabWireMessage): boolean => {
    if (offline || disposed) return false;
    let sent = false;
    const raw = JSON.stringify(msg);
    if (activeSocket && activeSocket.readyState === 1) {
      activeSocket.send(raw);
      sent = true;
    }
    if (activeChannel) {
      activeChannel.postMessage(raw);
      sent = true;
    }
    return sent;
  };

  const mergeRemoteAndOfflineSnapshot = (
    baseSnap: TSnapshot | undefined,
    localDraftSnap: TSnapshot,
    remoteHeadSnap: TSnapshot
  ): { merged: TSnapshot; conflictResolved: boolean } => {
    if (conflictStrategy === 'three-way-merge' && options.unitType && baseSnap !== undefined) {
      try {
        const mgr = createWorktreeManager();
        const wt = mgr.createWorktree({
          unitId,
          unitType: options.unitType,
          baselineSnapshot: baseSnap,
          author: userId,
        });
        mgr.commit(wt.id, localDraftSnap, 'Offline buffered changes', userId);
        const res = mgr.mergeWorktree(wt.id, remoteHeadSnap, { conflictStrategy: 'ours' });
        return {
          merged: res.mergedSnapshot,
          conflictResolved: true,
        };
      } catch {
        // Fallback to LWW when snapshots are unstructured plain objects
      }
    }
    return {
      merged: deepCloneSnapshot(localDraftSnap),
      conflictResolved: false,
    };
  };

  const handleIncomingMessage = (rawOrObj: unknown) => {
    if (disposed || offline) return;
    let msg: CollabWireMessage;
    try {
      msg = (typeof rawOrObj === 'string' ? JSON.parse(rawOrObj) : rawOrObj) as CollabWireMessage;
    } catch {
      return;
    }
    if (!msg || typeof msg !== 'object' || msg.unitId !== unitId) return;

    if (msg.type === 'welcome' || msg.type === 'sync-state') {
      if (msg.collaborators) {
        collaboratorsByClient.clear();
        collaboratorsByClient.set(clientId, buildSelfCollaborator());
        for (const c of msg.collaborators) {
          if (c.clientId !== clientId) {
            collaboratorsByClient.set(c.clientId, { ...deepCloneSnapshot(c), isSelf: false });
          }
        }
        emitPresence();
      }

      if (msg.snapshot !== undefined && offlineQueue.length === 0) {
        const incomingSnap = deepCloneSnapshot(msg.snapshot) as TSnapshot;
        const isNewer = msg.revision > revision || currentSnapshot === undefined;
        revision = Math.max(revision, msg.revision);
        lastSyncedRevision = revision;
        lastSyncedSnapshot = deepCloneSnapshot(incomingSnap);
        if (isNewer) {
          currentSnapshot = deepCloneSnapshot(incomingSnap);
          if (msg.type === 'welcome' && msg.revision > 0) {
            emitRemoteSnapshot({
              unitId,
              snapshot: incomingSnap,
              revision,
              authorId: 'hub',
              authorName: '协同服务',
              summary: 'Initial state sync',
            });
          }
        }
      } else if (msg.snapshot !== undefined && offlineQueue.length > 0) {
        pendingRemoteHead = {
          revision: msg.revision,
          snapshot: deepCloneSnapshot(msg.snapshot) as TSnapshot,
        };
      } else if (msg.revision > revision) {
        revision = msg.revision;
      }
      return;
    }

    if (msg.type === 'hello') {
      if (msg.clientId === clientId) return;
      collaboratorsByClient.set(msg.clientId, {
        ...deepCloneSnapshot(msg.collaborator),
        isSelf: false,
      });
      emitPresence();
      // For BroadcastChannel peer-to-peer mode without central hub, share current state & presence
      if (activeChannel && !activeSocket) {
        sendWireMessage({
          type: 'cursor',
          unitId,
          clientId,
          collaborator: buildSelfCollaborator(),
        });
        if (currentSnapshot !== undefined && revision >= msg.knownRevision) {
          sendWireMessage({
            type: 'sync-state',
            unitId,
            revision,
            snapshot: deepCloneSnapshot(currentSnapshot),
          });
        }
      }
      return;
    }

    if (msg.type === 'presence-sync') {
      collaboratorsByClient.clear();
      collaboratorsByClient.set(clientId, buildSelfCollaborator());
      for (const c of msg.collaborators) {
        if (c.clientId !== clientId) {
          collaboratorsByClient.set(c.clientId, { ...deepCloneSnapshot(c), isSelf: false });
        }
      }
      emitPresence();
      return;
    }

    if (msg.type === 'cursor') {
      if (msg.clientId === clientId) return;
      collaboratorsByClient.set(msg.clientId, {
        ...deepCloneSnapshot(msg.collaborator),
        isSelf: false,
      });
      emitPresence();
      return;
    }

    if (msg.type === 'leave') {
      if (msg.clientId === clientId) return;
      if (collaboratorsByClient.delete(msg.clientId)) {
        emitPresence();
      }
      return;
    }

    if (msg.type === 'snapshot') {
      if (msg.clientId === clientId) return;
      const incomingSnap = deepCloneSnapshot(msg.snapshot) as TSnapshot;
      revision = Math.max(revision + 1, msg.revision);
      currentSnapshot = deepCloneSnapshot(incomingSnap);
      lastSyncedSnapshot = deepCloneSnapshot(incomingSnap);
      lastSyncedRevision = revision;
      emitRemoteSnapshot({
        unitId,
        snapshot: incomingSnap,
        revision,
        authorId: msg.authorId,
        authorName: msg.authorName,
        summary: msg.summary,
      });
      emitStatus();
    }
  };

  const teardownTransports = (sendLeave: boolean) => {
    if (sendLeave) {
      try {
        const leaveRaw = JSON.stringify({
          type: 'leave',
          unitId,
          clientId,
          userId,
        } satisfies CollabWireMessage);
        if (activeSocket && activeSocket.readyState === 1) {
          activeSocket.send(leaveRaw);
        }
        if (activeChannel) {
          activeChannel.postMessage(leaveRaw);
        }
      } catch {
        // Ignore transport close errors
      }
    }
    if (activeSocket) {
      const sock = activeSocket;
      activeSocket = null;
      sock.onopen = null;
      sock.onmessage = null;
      sock.onclose = null;
      sock.onerror = null;
      try {
        sock.close(1000, 'Client offline or disposed');
      } catch {
        // Ignore close error
      }
    }
    if (activeChannel) {
      const ch = activeChannel;
      activeChannel = null;
      ch.onmessage = null;
      try {
        ch.close();
      } catch {
        // Ignore close error
      }
    }
  };

  const connectTransports = () => {
    if (disposed || offline) return;

    const sendHello = () => {
      sendWireMessage({
        type: 'hello',
        unitId,
        clientId,
        collaborator: buildSelfCollaborator(),
        knownRevision: revision,
        ...(currentSnapshot !== undefined && offlineQueue.length === 0
          ? { initialSnapshot: deepCloneSnapshot(currentSnapshot) }
          : {}),
      });
    };

    if (options.hub) {
      const sock = options.hub.connectSocket(options.wsUrl ?? `ws://hub.local/${unitId}`);
      activeSocket = sock;
      sock.onmessage = (evt) => handleIncomingMessage(evt.data);
      sock.onclose = () => {
        if (!disposed && activeSocket === sock) {
          activeSocket = null;
          offline = true;
          syncStatus = 'offline';
          emitStatus();
          emitPresence();
        }
      };
      if (sock.readyState === 1) {
        sendHello();
      } else {
        sock.onopen = () => sendHello();
      }
    } else if (options.wsUrl || options.webSocketFactory) {
      const url = options.wsUrl ?? `ws://localhost/${unitId}`;
      const factory =
        options.webSocketFactory ??
        ((u: string) => {
          if (typeof WebSocket === 'undefined') {
            throw new Error(
              'Global WebSocket is unavailable in this environment; pass webSocketFactory or hub.'
            );
          }
          return new WebSocket(u) as unknown as IWebSocketLike;
        });
      const sock = factory(url);
      activeSocket = sock;
      const onMsg = (evt: { data: any }) => handleIncomingMessage(evt.data);
      const onClose = () => {
        if (!disposed && activeSocket === sock) {
          activeSocket = null;
          offline = true;
          syncStatus = 'offline';
          emitStatus();
          emitPresence();
        }
      };
      const onOpen = () => sendHello();

      if (typeof sock.addEventListener === 'function') {
        sock.addEventListener('message', onMsg);
        sock.addEventListener('close', onClose);
        if (sock.readyState === 1) {
          sendHello();
        } else {
          sock.addEventListener('open', onOpen);
        }
      } else {
        sock.onmessage = onMsg;
        sock.onclose = onClose;
        if (sock.readyState === 1) {
          sendHello();
        } else {
          sock.onopen = onOpen;
        }
      }
    }

    if (options.channelName && typeof BroadcastChannel !== 'undefined') {
      const ch = new BroadcastChannel(options.channelName);
      activeChannel = ch;
      ch.onmessage = (evt) => handleIncomingMessage(evt.data);
      if (!activeSocket) {
        sendHello();
      }
    }
  };

  if (!offline) {
    connectTransports();
  }

  return {
    unitId,
    clientId,
    user: {
      userId,
      userName,
      color: userColor,
      ...(userRole ? { role: userRole } : {}),
    },

    getRevision: () => revision,
    getSnapshot: () =>
      currentSnapshot !== undefined ? deepCloneSnapshot(currentSnapshot) : undefined,
    isOffline: () => offline,
    getStatus: () => syncStatus,
    getPendingCount: () => offlineQueue.length,

    async setOffline(nextOffline: boolean): Promise<{ flushedCount: number; revision: number }> {
      if (disposed) {
        return { flushedCount: 0, revision };
      }
      if (nextOffline) {
        if (!offline) {
          offline = true;
          syncStatus = 'offline';
          teardownTransports(true);
          // Keep only self while offline
          for (const key of Array.from(collaboratorsByClient.keys())) {
            if (key !== clientId) collaboratorsByClient.delete(key);
          }
          emitStatus();
          emitPresence();
        }
        return { flushedCount: 0, revision };
      }

      // Reconnecting from offline -> online!
      const wasOffline = offline;
      offline = false;

      // Snapshot any remote state currently on the hub before flushing local buffered edits
      let remoteBeforeFlush: { revision: number; snapshot: TSnapshot | undefined } | undefined;
      if (options.hub) {
        const hs = options.hub.getUnitState<TSnapshot>(unitId);
        if (hs) {
          remoteBeforeFlush = { revision: hs.revision, snapshot: hs.snapshot };
        }
      }

      if (wasOffline || (!activeSocket && !activeChannel)) {
        connectTransports();
      }

      if (!remoteBeforeFlush && pendingRemoteHead) {
        remoteBeforeFlush = pendingRemoteHead;
      }
      pendingRemoteHead = null;

      let flushedCount = 0;
      if (offlineQueue.length > 0) {
        const queuedItems = offlineQueue.splice(0, offlineQueue.length);
        flushedCount = queuedItems.length;
        const latestQueued = queuedItems[queuedItems.length - 1];
        let finalSnapshot = deepCloneSnapshot(latestQueued.snapshot);
        let conflictResolved = false;

        if (
          remoteBeforeFlush &&
          remoteBeforeFlush.snapshot !== undefined &&
          remoteBeforeFlush.revision > lastSyncedRevision
        ) {
          const mergedRes = mergeRemoteAndOfflineSnapshot(
            lastSyncedSnapshot,
            finalSnapshot,
            remoteBeforeFlush.snapshot
          );
          finalSnapshot = mergedRes.merged;
          conflictResolved = mergedRes.conflictResolved;
          revision = Math.max(revision, remoteBeforeFlush.revision);
        }

        const nextRev = revision + 1;
        revision = nextRev;
        currentSnapshot = deepCloneSnapshot(finalSnapshot);
        lastSyncedSnapshot = deepCloneSnapshot(finalSnapshot);
        lastSyncedRevision = revision;

        sendWireMessage({
          type: 'snapshot',
          unitId,
          clientId,
          authorId: userId,
          authorName: userName,
          baseRevision: nextRev - 1,
          revision: nextRev,
          snapshot: deepCloneSnapshot(finalSnapshot),
          summary: latestQueued.summary ?? `Flushed ${flushedCount} offline change(s)`,
        });

        if (conflictResolved) {
          emitRemoteSnapshot({
            unitId,
            snapshot: deepCloneSnapshot(finalSnapshot),
            revision,
            authorId: userId,
            authorName: userName,
            summary: 'Three-way merged offline edits with latest remote state',
            conflictResolved: true,
          });
        }
      } else if (
        remoteBeforeFlush &&
        remoteBeforeFlush.snapshot !== undefined &&
        remoteBeforeFlush.revision > lastSyncedRevision
      ) {
        // Client made no offline edits, but remote advanced while client was offline -> resync!
        revision = remoteBeforeFlush.revision;
        currentSnapshot = deepCloneSnapshot(remoteBeforeFlush.snapshot);
        lastSyncedSnapshot = deepCloneSnapshot(remoteBeforeFlush.snapshot);
        lastSyncedRevision = revision;
        emitRemoteSnapshot({
          unitId,
          snapshot: deepCloneSnapshot(remoteBeforeFlush.snapshot),
          revision,
          authorId: 'hub',
          authorName: '协同服务',
          summary: 'Resynced missed remote updates after reconnect',
        });
      }

      syncStatus = wasOffline ? 'resynced' : 'connected';
      emitStatus();
      emitPresence();
      return { flushedCount, revision };
    },

    getOnlineCollaborators,

    updateLocalCursor(cursor: IRealtimeCursorLocation): void {
      localCursor = deepCloneSnapshot(cursor);
      const selfCollab = buildSelfCollaborator();
      collaboratorsByClient.set(clientId, selfCollab);
      sendWireMessage({
        type: 'cursor',
        unitId,
        clientId,
        collaborator: selfCollab,
      });
      emitPresence();
    },

    onPresenceChange(listener) {
      presenceListeners.add(listener);
      return () => {
        presenceListeners.delete(listener);
      };
    },

    async publishLocalSnapshot(
      snapshot: TSnapshot,
      summary?: string
    ): Promise<{ revision: number; queued: boolean; snapshot: TSnapshot }> {
      const cloned = deepCloneSnapshot(snapshot);
      currentSnapshot = deepCloneSnapshot(cloned);

      if (offline) {
        offlineQueue.push({
          snapshot: cloned,
          summary,
          timestamp: Date.now(),
        });
        emitStatus();
        return {
          revision,
          queued: true,
          snapshot: deepCloneSnapshot(cloned),
        };
      }

      const baseRev = revision;
      const nextRev = revision + 1;
      revision = nextRev;
      lastSyncedSnapshot = deepCloneSnapshot(cloned);
      lastSyncedRevision = revision;

      sendWireMessage({
        type: 'snapshot',
        unitId,
        clientId,
        authorId: userId,
        authorName: userName,
        baseRevision: baseRev,
        revision: nextRev,
        snapshot: deepCloneSnapshot(cloned),
        summary,
      });

      if (syncStatus !== 'connected') {
        syncStatus = 'connected';
      }
      emitStatus();
      return {
        revision,
        queued: false,
        snapshot: deepCloneSnapshot(cloned),
      };
    },

    onRemoteSnapshot(listener) {
      remoteSnapshotListeners.add(listener);
      return () => {
        remoteSnapshotListeners.delete(listener);
      };
    },

    onStatusChange(listener) {
      statusListeners.add(listener);
      return () => {
        statusListeners.delete(listener);
      };
    },

    dispose() {
      if (disposed) return;
      disposed = true;
      teardownTransports(true);
      presenceListeners.clear();
      remoteSnapshotListeners.clear();
      statusListeners.clear();
      offlineQueue.length = 0;
    },
  };
}

// ============================================================================
// Pro 1.6.3 `FCollaboration` Facade, `CollaborationStatus` & Facade Events
// ============================================================================

export enum CollaborationStatus {
  NOT_COLLAB = 'NOT_COLLAB',
  SYNCED = 'SYNCED',
  PENDING = 'PENDING',
  AWAITING = 'AWAITING',
  AWAITING_WITH_PENDING = 'AWAITING_WITH_PENDING',
  FETCH_MISS = 'FETCH_MISS',
  CONFLICT = 'CONFLICT',
  OFFLINE = 'OFFLINE',
}

export const CollaborationEventNames = {
  CollaborationStatusChanged: 'CollaborationStatusChanged',
  CollaborationChangesetResend: 'CollaborationChangesetResend',
  CollaborationConflict: 'CollaborationConflict',
} as const;

export interface ICollaborationStatusChangedEvent {
  unitId: string;
  previousStatus: CollaborationStatus;
  status: CollaborationStatus;
  hasWritePending: boolean;
}

export interface ICollaborationChangesetResendEvent {
  unitId: string;
  reqId: string;
  attempt: number;
  baseRevision?: number;
}

export interface ICollaborationConflictEvent {
  unitId: string;
  localRevision?: number;
  serverRevision?: number;
  reason?: string;
}

export interface IServerUnitRecord<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  subUnitId?: string;
  revision: number;
  snapshot: TSnapshot;
  revisions: Map<number, TSnapshot>;
}

export type ServerUnitLoader = (params: {
  unitId: string;
  unitType: DesignerType;
  subUnitId?: string;
  revision?: number;
}) => Promise<{ snapshot: unknown; revision?: number } | unknown>;

interface ICollabUnitRuntimeEntry {
  unitId: string;
  unitType: DesignerType;
  status: CollaborationStatus;
  pendingWrites: number;
  collaborators: IRealtimeCollaborator[];
  boundClient?: IRealtimeCollabClient;
  clientCleanup?: () => void;
}

function normalizeCollabUnitType(
  rawType: UniverInstanceType | DesignerType | string | undefined
): DesignerType {
  const enumMap = UniverInstanceType as unknown as Record<string, number>;
  if (typeof rawType === 'number') {
    if (rawType === UniverInstanceType.UNIVER_SHEET) return 'excel';
    if (rawType === UniverInstanceType.UNIVER_DOC) return 'word';
    if (rawType === UniverInstanceType.UNIVER_SLIDE) return 'slides';
    if (enumMap.UNIVER_BASE !== undefined && rawType === enumMap.UNIVER_BASE) return 'bases';
    if (enumMap.UNIVER_BOARD !== undefined && rawType === enumMap.UNIVER_BOARD) return 'boards';
    if (enumMap.UNIVER_PDF !== undefined && rawType === enumMap.UNIVER_PDF) return 'pdf';
  }
  const s = String(rawType ?? 'excel').trim().toLowerCase();
  if (s === 'sheet' || s === 'sheets' || s === 'excel') return 'excel';
  if (s === 'doc' || s === 'docs' || s === 'word') return 'word';
  if (s === 'slide' || s === 'slides') return 'slides';
  if (s === 'base' || s === 'bases') return 'bases';
  if (s === 'board' || s === 'boards') return 'boards';
  if (s === 'pdf' || s === 'pdfs') return 'pdf';
  return 'excel';
}

export class FCollaboration {
  private readonly _units = new Map<string, ICollabUnitRuntimeEntry>();
  private readonly _serverUnits = new Map<string, IServerUnitRecord>();
  private readonly _collaboratorSubscribers = new Map<
    string,
    Set<(collaborators: IRealtimeCollaborator[]) => void>
  >();
  private readonly _eventListeners = new Map<string, Set<(payload: any) => void>>();
  private _defaultUnitId: string | undefined;
  private _serverLoader: ServerUnitLoader | undefined;

  constructor(
    private readonly _hostFacade?: Record<string, unknown>,
    options?: { serverLoader?: ServerUnitLoader; defaultUnitId?: string }
  ) {
    this._serverLoader = options?.serverLoader;
    this._defaultUnitId = options?.defaultUnitId;
  }

  setServerLoader(loader: ServerUnitLoader | undefined): void {
    this._serverLoader = loader;
  }

  private _resolveEffectiveUnitId(unitId?: string): string | undefined {
    if (unitId && unitId.trim()) return unitId.trim();
    if (this._defaultUnitId) return this._defaultUnitId;
    const host = this._hostFacade;
    if (host) {
      for (const getterName of [
        'getActiveWorkbook',
        'getActiveEnterpriseWorkbook',
        'getActiveDocument',
        'getActiveEnterpriseDoc',
        'getActiveSlideDeck',
        'getActiveBase',
        'getActiveBoard',
        'getActivePdf',
      ]) {
        const fn = host[getterName] as (() => { getId?: () => string } | null) | undefined;
        const active = typeof fn === 'function' ? fn.call(host) : null;
        const id = active?.getId?.();
        if (id) return id;
      }
    }
    const first = this._units.keys().next();
    return !first.done ? first.value : undefined;
  }

  private _ensureEntry(unitId: string, unitType: DesignerType = 'excel'): ICollabUnitRuntimeEntry {
    let entry = this._units.get(unitId);
    if (!entry) {
      entry = {
        unitId,
        unitType,
        status: CollaborationStatus.NOT_COLLAB,
        pendingWrites: 0,
        collaborators: [],
      };
      this._units.set(unitId, entry);
      if (!this._defaultUnitId) {
        this._defaultUnitId = unitId;
      }
    }
    return entry;
  }

  onEvent<TPayload = unknown>(
    eventName: string,
    listener: (payload: TPayload) => void
  ): IDisposable {
    const set = this._eventListeners.get(eventName) ?? new Set();
    set.add(listener);
    this._eventListeners.set(eventName, set);
    return {
      dispose: () => {
        set.delete(listener);
      },
    };
  }

  private _emitEvent(eventName: string, payload: Record<string, unknown>): void {
    const listeners = this._eventListeners.get(eventName);
    if (listeners) {
      for (const fn of Array.from(listeners)) {
        fn(payload);
      }
    }
    const hostFire = this._hostFacade?.fireEvent as
      | ((event: string, params: Record<string, unknown>) => void)
      | undefined;
    if (typeof hostFire === 'function') {
      try {
        hostFire.call(this._hostFacade, eventName, payload);
      } catch {
        // Ignore if host facade has no active listener for eventName
      }
    }
  }

  registerServerUnit<TSnapshot = unknown>(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    snapshot: TSnapshot,
    revision = 1
  ): IServerUnitRecord<TSnapshot> {
    const cleanId = unitId.trim();
    const normType = normalizeCollabUnitType(unitType);
    const cloned = deepCloneSnapshot(snapshot);
    const existing = this._serverUnits.get(cleanId);
    const revisions = existing ? existing.revisions : new Map<number, unknown>();
    revisions.set(revision, deepCloneSnapshot(cloned));
    const rec: IServerUnitRecord<TSnapshot> = {
      unitId: cleanId,
      unitType: normType,
      revision,
      snapshot: cloned,
      revisions: revisions as Map<number, TSnapshot>,
    };
    this._serverUnits.set(cleanId, rec as IServerUnitRecord);
    return rec;
  }

  registerServerRevision<TSnapshot = unknown>(
    unitId: string,
    revision: number,
    snapshot: TSnapshot,
    unitType?: UniverInstanceType | DesignerType | string
  ): void {
    const cleanId = unitId.trim();
    const existing = this._serverUnits.get(cleanId);
    if (!existing) {
      this.registerServerUnit(cleanId, unitType ?? 'excel', snapshot, revision);
      return;
    }
    existing.revisions.set(revision, deepCloneSnapshot(snapshot));
    if (revision >= existing.revision) {
      existing.revision = revision;
      existing.snapshot = deepCloneSnapshot(snapshot);
    }
  }

  bindRealtimeClient(unitId: string, client: IRealtimeCollabClient): IDisposable {
    const entry = this._ensureEntry(unitId);
    entry.clientCleanup?.();
    entry.boundClient = client;
    entry.collaborators = client.getOnlineCollaborators();

    const deriveStatus = (): CollaborationStatus => {
      if (client.isOffline()) return CollaborationStatus.OFFLINE;
      if (client.getPendingCount() > 0) return CollaborationStatus.PENDING;
      return CollaborationStatus.SYNCED;
    };

    this.setUnitStatus(unitId, deriveStatus(), {
      pendingWrites: client.getPendingCount(),
    });

    const unsubStatus = client.onStatusChange((st) => {
      const nextStatus = st.offline
        ? CollaborationStatus.OFFLINE
        : st.pendingCount > 0
          ? CollaborationStatus.PENDING
          : CollaborationStatus.SYNCED;
      this.setUnitStatus(unitId, nextStatus, { pendingWrites: st.pendingCount });
    });

    const unsubPresence = client.onPresenceChange((collabs) => {
      this.updateCollaborators(unitId, collabs);
    });

    const cleanup = () => {
      unsubStatus();
      unsubPresence();
      if (entry.boundClient === client) {
        entry.boundClient = undefined;
      }
    };
    entry.clientCleanup = cleanup;
    return { dispose: cleanup };
  }

  setUnitStatus(
    unitId: string,
    status: CollaborationStatus,
    meta?: { pendingWrites?: number; reason?: string }
  ): void {
    const entry = this._ensureEntry(unitId);
    const prev = entry.status;
    if (meta?.pendingWrites !== undefined) {
      entry.pendingWrites = Math.max(0, meta.pendingWrites);
    } else if (
      status === CollaborationStatus.PENDING ||
      status === CollaborationStatus.AWAITING ||
      status === CollaborationStatus.AWAITING_WITH_PENDING
    ) {
      entry.pendingWrites = Math.max(1, entry.pendingWrites);
    } else if (status === CollaborationStatus.SYNCED || status === CollaborationStatus.NOT_COLLAB) {
      entry.pendingWrites = 0;
    }
    entry.status = status;

    if (prev !== status) {
      this._emitEvent(CollaborationEventNames.CollaborationStatusChanged, {
        unitId,
        previousStatus: prev,
        status,
        hasWritePending: this.hasWritePending(unitId),
      } satisfies ICollaborationStatusChangedEvent);
    }

    if (status === CollaborationStatus.CONFLICT) {
      this._emitEvent(CollaborationEventNames.CollaborationConflict, {
        unitId,
        reason: meta?.reason ?? 'Concurrent collaboration conflict detected.',
      } satisfies ICollaborationConflictEvent);
    }
  }

  notifyChangesetResend(params: ICollaborationChangesetResendEvent): void {
    this._ensureEntry(params.unitId);
    this._emitEvent(CollaborationEventNames.CollaborationChangesetResend, {
      ...params,
    });
  }

  notifyConflict(params: ICollaborationConflictEvent): void {
    const entry = this._ensureEntry(params.unitId);
    const prev = entry.status;
    entry.status = CollaborationStatus.CONFLICT;
    if (prev !== CollaborationStatus.CONFLICT) {
      this._emitEvent(CollaborationEventNames.CollaborationStatusChanged, {
        unitId: params.unitId,
        previousStatus: prev,
        status: CollaborationStatus.CONFLICT,
        hasWritePending: this.hasWritePending(params.unitId),
      } satisfies ICollaborationStatusChangedEvent);
    }
    this._emitEvent(CollaborationEventNames.CollaborationConflict, {
      ...params,
    });
  }

  updateCollaborators(unitId: string, collaborators: IRealtimeCollaborator[]): void {
    const entry = this._ensureEntry(unitId);
    entry.collaborators = deepCloneSnapshot(collaborators);
    const subs = this._collaboratorSubscribers.get(unitId);
    if (subs) {
      for (const cb of Array.from(subs)) {
        cb(deepCloneSnapshot(entry.collaborators));
      }
    }
  }

  getCollaborationStatus(unitId?: string): CollaborationStatus {
    const targetId = this._resolveEffectiveUnitId(unitId);
    if (!targetId) return CollaborationStatus.NOT_COLLAB;
    const entry = this._units.get(targetId);
    return entry ? entry.status : CollaborationStatus.NOT_COLLAB;
  }

  hasWritePending(unitId?: string): boolean {
    const targetId = this._resolveEffectiveUnitId(unitId);
    if (!targetId) return false;
    const entry = this._units.get(targetId);
    if (!entry) return false;
    if (entry.boundClient && entry.boundClient.getPendingCount() > 0) {
      return true;
    }
    return (
      entry.pendingWrites > 0 ||
      entry.status === CollaborationStatus.PENDING ||
      entry.status === CollaborationStatus.AWAITING ||
      entry.status === CollaborationStatus.AWAITING_WITH_PENDING
    );
  }

  async flush(unitId?: string, options?: { timeoutMs?: number }): Promise<boolean> {
    const targetId = this._resolveEffectiveUnitId(unitId);
    if (!targetId) return true;
    const entry = this._units.get(targetId);
    if (!entry) return true;

    if (entry.boundClient && entry.boundClient.isOffline()) {
      return false;
    }
    if (entry.status === CollaborationStatus.OFFLINE || entry.status === CollaborationStatus.CONFLICT) {
      return false;
    }

    if (entry.boundClient) {
      const clientAny = entry.boundClient as IRealtimeCollabClient & {
        flush?: () => Promise<unknown>;
      };
      const drainClient = async (): Promise<boolean> => {
        if (typeof clientAny.flush === 'function') {
          await clientAny.flush();
        }
        if (entry.boundClient!.getPendingCount() === 0) {
          return true;
        }
        return new Promise<boolean>((resolve) => {
          const unsub = entry.boundClient!.onStatusChange((st) => {
            if (st.offline) {
              unsub();
              resolve(false);
            } else if (st.pendingCount === 0) {
              unsub();
              resolve(true);
            }
          });
        });
      };

      const timeoutMs = options?.timeoutMs;
      const drained =
        typeof timeoutMs === 'number' && timeoutMs >= 0
          ? await Promise.race<boolean>([
              drainClient(),
              new Promise<boolean>((resolve) => setTimeout(() => resolve(false), timeoutMs)),
            ])
          : await drainClient();
      if (!drained) {
        return false;
      }
    }

    if (entry.status !== CollaborationStatus.NOT_COLLAB) {
      this.setUnitStatus(targetId, CollaborationStatus.SYNCED, { pendingWrites: 0 });
    }
    return true;
  }

  subscribeCollaborators(
    unitId: string,
    callback: (collaborators: IRealtimeCollaborator[]) => void
  ): IDisposable {
    const cleanId = unitId.trim();
    const entry = this._ensureEntry(cleanId);
    const subs = this._collaboratorSubscribers.get(cleanId) ?? new Set();
    subs.add(callback);
    this._collaboratorSubscribers.set(cleanId, subs);
    callback(deepCloneSnapshot(entry.collaborators));
    return {
      dispose: () => {
        subs.delete(callback);
        if (subs.size === 0) {
          this._collaboratorSubscribers.delete(cleanId);
        }
      },
    };
  }

  async loadServerUnitInternal(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    options?: { subUnitId?: string; revision?: number; context?: Record<string, unknown> }
  ): Promise<{
    unitId: string;
    unitType: DesignerType;
    subUnitId?: string;
    revision: number;
    snapshot: unknown;
  }> {
    const cleanId = unitId.trim();
    if (!cleanId) {
      throw new Error('loadServerUnit requires a non-empty unitId.');
    }
    const normType = normalizeCollabUnitType(unitType);
    const stored = this._serverUnits.get(cleanId);

    if (options?.revision !== undefined) {
      if (stored?.revisions.has(options.revision)) {
        return {
          unitId: cleanId,
          unitType: stored.unitType,
          ...(options.subUnitId ? { subUnitId: options.subUnitId } : {}),
          revision: options.revision,
          snapshot: deepCloneSnapshot(stored.revisions.get(options.revision)),
        };
      }
      if (this._serverLoader) {
        const loaded = await this._serverLoader({
          unitId: cleanId,
          unitType: normType,
          subUnitId: options.subUnitId,
          revision: options.revision,
        });
        const snap =
          loaded && typeof loaded === 'object' && 'snapshot' in (loaded as Record<string, unknown>)
            ? (loaded as { snapshot: unknown }).snapshot
            : loaded;
        this.registerServerRevision(cleanId, options.revision, snap, normType);
        return {
          unitId: cleanId,
          unitType: normType,
          ...(options.subUnitId ? { subUnitId: options.subUnitId } : {}),
          revision: options.revision,
          snapshot: deepCloneSnapshot(snap),
        };
      }
      this.setUnitStatus(cleanId, CollaborationStatus.FETCH_MISS);
      throw new Error(
        `Server revision ${options.revision} for unit "${cleanId}" is not available.`
      );
    }

    if (stored) {
      this._ensureEntry(cleanId, stored.unitType);
      this.setUnitStatus(cleanId, CollaborationStatus.SYNCED, { pendingWrites: 0 });
      return {
        unitId: cleanId,
        unitType: stored.unitType,
        ...(options?.subUnitId ? { subUnitId: options.subUnitId } : {}),
        revision: stored.revision,
        snapshot: deepCloneSnapshot(stored.snapshot),
      };
    }

    if (this._serverLoader) {
      const loaded = await this._serverLoader({
        unitId: cleanId,
        unitType: normType,
        subUnitId: options?.subUnitId,
      });
      const payloadObj =
        loaded && typeof loaded === 'object' && 'snapshot' in (loaded as Record<string, unknown>)
          ? (loaded as { snapshot: unknown; revision?: number })
          : { snapshot: loaded, revision: 1 };
      const rec = this.registerServerUnit(
        cleanId,
        normType,
        payloadObj.snapshot,
        payloadObj.revision ?? 1
      );
      this._ensureEntry(cleanId, normType);
      this.setUnitStatus(cleanId, CollaborationStatus.SYNCED, { pendingWrites: 0 });
      return {
        unitId: cleanId,
        unitType: normType,
        ...(options?.subUnitId ? { subUnitId: options.subUnitId } : {}),
        revision: rec.revision,
        snapshot: deepCloneSnapshot(rec.snapshot),
      };
    }

    // Create default empty collaborative unit placeholder and mark SYNCED
    const placeholder = { id: cleanId, ...(options?.context ?? {}) };
    const created = this.registerServerUnit(cleanId, normType, placeholder, 1);
    this._ensureEntry(cleanId, normType);
    this.setUnitStatus(cleanId, CollaborationStatus.SYNCED, { pendingWrites: 0 });
    return {
      unitId: cleanId,
      unitType: normType,
      ...(options?.subUnitId ? { subUnitId: options.subUnitId } : {}),
      revision: created.revision,
      snapshot: deepCloneSnapshot(created.snapshot),
    };
  }

  async loadSheetAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'excel', { context });
  }

  async loadDocAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'word', { context });
  }

  async loadSlideAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'slides', { context });
  }

  async loadBoardAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'boards', { context });
  }

  async loadBaseAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'bases', { context });
  }

  async loadPdfAsync(unitId: string, context?: Record<string, unknown>) {
    return this.loadServerUnitInternal(unitId, 'pdf', { context });
  }
}

export interface IFUniverCollaborationMixin {
  getCollaboration(): FCollaboration;
  loadServerUnit(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    subUnitId?: string
  ): Promise<{
    unitId: string;
    unitType: DesignerType;
    subUnitId?: string;
    revision: number;
    snapshot: unknown;
  }>;
  loadServerUnitOfRevision(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    revision: number
  ): Promise<{
    unitId: string;
    unitType: DesignerType;
    revision: number;
    snapshot: unknown;
  }>;
}

const collabInstanceByFacade = new WeakMap<object, FCollaboration>();

export function getOrCreateCollaborationForFacade(
  univerAPI: object,
  options?: { serverLoader?: ServerUnitLoader }
): FCollaboration {
  let inst = collabInstanceByFacade.get(univerAPI);
  if (!inst) {
    inst = new FCollaboration(univerAPI as Record<string, unknown>, options);
    collabInstanceByFacade.set(univerAPI, inst);
  } else if (options?.serverLoader) {
    inst.setServerLoader(options.serverLoader);
  }
  return inst;
}

export function attachCollaborationFacade<T extends object>(
  univerAPI: T,
  options?: { serverLoader?: ServerUnitLoader }
): T & IFUniverCollaborationMixin {
  const apiRecord = univerAPI as unknown as Record<string, unknown>;
  const collab = getOrCreateCollaborationForFacade(univerAPI, options);

  const origAddEvent = apiRecord.addEvent as
    | ((event: string, callback: (params: any) => void) => IDisposable)
    | undefined;

  const collabEventSet = new Set<string>(Object.values(CollaborationEventNames));

  apiRecord.addEvent = function (event: string, callback: (params: any) => void): IDisposable {
    if (collabEventSet.has(event)) {
      return collab.onEvent(event, callback);
    }
    if (typeof origAddEvent === 'function') {
      return origAddEvent.call(univerAPI, event, callback);
    }
    return collab.onEvent(event, callback);
  };

  const mixin: IFUniverCollaborationMixin = {
    getCollaboration() {
      return collab;
    },

    loadServerUnit(unitId, unitType, subUnitId) {
      return collab.loadServerUnitInternal(unitId, unitType, { subUnitId });
    },

    loadServerUnitOfRevision(unitId, unitType, revision) {
      return collab.loadServerUnitInternal(unitId, unitType, { revision });
    },
  };

  const existingEnum = (apiRecord.Enum ?? {}) as Record<string, unknown>;
  apiRecord.Enum = Object.assign(existingEnum, {
    CollaborationStatus,
  });

  const existingEvent = (apiRecord.Event ?? {}) as Record<string, unknown>;
  apiRecord.Event = Object.assign(existingEvent, CollaborationEventNames);

  Object.assign(apiRecord, mixin);
  return univerAPI as T & IFUniverCollaborationMixin;
}
