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
