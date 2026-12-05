import { CommandType, ICommandService } from '@univerjs/core';
import React from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import { deepCloneSnapshot } from './history-compare';
import {
  createRealtimeCollabClient,
  type IInMemoryCollabHub,
  type IRealtimeCollabClient,
  type IRealtimeCollaborator,
  type IRealtimeCursorLocation,
  type IRealtimeUserIdentity,
  type IWebSocketLike,
  type RealtimeCollabConflictStrategy,
  type RealtimeCollabSyncStatus,
} from './realtime-collab';
import type { IDesignerHandle } from './types';

export interface IMountCollabPresenceOptions<TSnapshot = unknown> {
  client?: IRealtimeCollabClient<TSnapshot>;
  disposeClientOnUnmount?: boolean;
  user?: IRealtimeUserIdentity;
  userId?: string;
  userName?: string;
  color?: string;
  wsUrl?: string;
  webSocketFactory?: (url: string) => IWebSocketLike;
  channelName?: string;
  hub?: IInMemoryCollabHub;
  conflictStrategy?: RealtimeCollabConflictStrategy;
  initialOffline?: boolean;
  autoSyncHandle?: boolean;
}

export interface ICollabPresenceBarState {
  status: RealtimeCollabSyncStatus;
  statusLabel: string;
  offline: boolean;
  pendingCount: number;
  revision: number;
  collaborators: IRealtimeCollaborator[];
}

export interface ICollabPresenceBarHandle<TSnapshot = unknown> {
  readonly client: IRealtimeCollabClient<TSnapshot>;
  getState(): ICollabPresenceBarState;
  getElement(): React.ReactElement;
  updateLocalCursor(cursor: IRealtimeCursorLocation): void;
  setOffline(offline: boolean): Promise<{ flushedCount: number; revision: number }>;
  publishSnapshot(
    summary?: string
  ): Promise<{ revision: number; queued: boolean; snapshot: TSnapshot }>;
  dispose(): void;
}

export function formatCollabStatusLabel(
  status: RealtimeCollabSyncStatus,
  pendingCount: number
): string {
  if (status === 'offline') {
    return `离线缓存 ${pendingCount} 项`;
  }
  if (status === 'resynced') {
    return '重连同步完成';
  }
  return '实时协同已连接';
}

function avatarInitial(name: string): string {
  const trimmed = (name || '?').trim();
  return trimmed.slice(0, 1).toUpperCase();
}

export interface ICollabPresenceBarViewProps {
  state: ICollabPresenceBarState;
  onToggleOffline?: () => void;
}

export const CollabPresenceBarView: React.FC<ICollabPresenceBarViewProps> = ({
  state,
  onToggleOffline,
}) => {
  const remoteCursors = state.collaborators.filter((c) => !c.isSelf && c.cursor?.label);
  const dotColor =
    state.status === 'offline'
      ? '#d97706'
      : state.status === 'resynced'
        ? '#2563eb'
        : '#059669';

  return (
    <div
      data-yudao-collab-presence="bar"
      style={{
        position: 'absolute',
        top: 8,
        right: 16,
        zIndex: 115,
        display: 'inline-flex',
        alignItems: 'center',
        gap: 8,
        padding: '4px 10px',
        borderRadius: 999,
        border: '1px solid #e2e8f0',
        background: 'rgba(255, 255, 255, 0.96)',
        boxShadow: '0 2px 10px rgba(15, 23, 42, 0.08)',
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
        fontSize: 12,
        color: '#0f172a',
      }}
    >
      <span
        data-collab-status={state.status}
        onClick={onToggleOffline}
        style={{
          display: 'inline-flex',
          alignItems: 'center',
          gap: 5,
          fontWeight: 500,
          color: '#334155',
          cursor: onToggleOffline ? 'pointer' : 'default',
        }}
      >
        <svg
          width="10"
          height="10"
          viewBox="0 0 10 10"
          fill="none"
          aria-hidden="true"
        >
          <circle cx="5" cy="5" r="4" fill={dotColor} />
        </svg>
        <span>{state.statusLabel}</span>
      </span>

      <div
        data-collab-avatars="list"
        style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
      >
        {state.collaborators.map((c) => (
          <span
            key={c.clientId}
            title={`${c.userName}${c.cursor?.label ? ` (${c.cursor.label})` : ''}`}
            style={{
              width: 22,
              height: 22,
              borderRadius: '50%',
              background: c.color,
              color: '#ffffff',
              fontSize: 11,
              fontWeight: 600,
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              border: c.isSelf ? '2px solid #0f172a' : '1.5px solid #ffffff',
              boxSizing: 'border-box',
            }}
          >
            {avatarInitial(c.userName)}
          </span>
        ))}
      </div>

      {remoteCursors.map((c) => (
        <span
          key={`cursor-${c.clientId}`}
          data-collab-cursor-badge={c.userId}
          style={{
            display: 'inline-flex',
            alignItems: 'center',
            gap: 4,
            padding: '2px 8px',
            borderRadius: 999,
            background: '#f1f5f9',
            border: `1px solid ${c.color}`,
            color: '#1e293b',
            fontSize: 11,
            fontWeight: 500,
          }}
        >
          <svg
            width="10"
            height="10"
            viewBox="0 0 12 12"
            fill={c.color}
            aria-hidden="true"
          >
            <path d="M2 1l8 4.2-3.6 1.3L5.1 10 2 1z" />
          </svg>
          <span>
            {c.userName} · {c.cursor!.label}
          </span>
        </span>
      ))}
    </div>
  );
};

/**
 * Mounts a compact top-right multi-user collaboration presence bar onto `container`
 * and optionally synchronizes live snapshots with `handle`.
 */
export function mountCollabPresenceBar<TSnapshot = unknown>(
  container: HTMLElement,
  handle: IDesignerHandle<TSnapshot>,
  options: IMountCollabPresenceOptions<TSnapshot> = {}
): ICollabPresenceBarHandle<TSnapshot> {
  const ownsClient = !options.client;
  const client: IRealtimeCollabClient<TSnapshot> =
    options.client ??
    createRealtimeCollabClient<TSnapshot>({
      unitId: handle.unitId,
      unitType: handle.type,
      user: options.user,
      userId: options.userId,
      userName: options.userName ?? '当前成员',
      color: options.color,
      initialSnapshot: deepCloneSnapshot(handle.getSnapshot()),
      wsUrl: options.wsUrl,
      webSocketFactory: options.webSocketFactory,
      channelName: options.channelName,
      hub: options.hub,
      conflictStrategy: options.conflictStrategy,
      initialOffline: options.initialOffline,
    });

  let disposed = false;
  let applyingRemote = false;
  let hostNode: HTMLElement | null = null;
  let reactRoot: Root | null = null;

  if (
    typeof document !== 'undefined' &&
    container &&
    typeof (container as { appendChild?: unknown }).appendChild === 'function'
  ) {
    if (
      typeof window !== 'undefined' &&
      typeof window.getComputedStyle === 'function' &&
      typeof Element !== 'undefined' &&
      container instanceof Element
    ) {
      const computedPos = window.getComputedStyle(container).position;
      if (!computedPos || computedPos === 'static') {
        container.style.position = 'relative';
      }
    }
    const created = document.createElement('div');
    created.setAttribute('data-yudao-collab-host', 'true');
    container.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const computeState = (): ICollabPresenceBarState => {
    const status = client.getStatus();
    const pendingCount = client.getPendingCount();
    return {
      status,
      statusLabel: formatCollabStatusLabel(status, pendingCount),
      offline: client.isOffline(),
      pendingCount,
      revision: client.getRevision(),
      collaborators: client.getOnlineCollaborators(),
    };
  };

  const buildElement = (): React.ReactElement => (
    <CollabPresenceBarView
      state={computeState()}
      onToggleOffline={() => {
        void client.setOffline(!client.isOffline());
      }}
    />
  );

  const rerender = () => {
    if (disposed || !reactRoot) return;
    const el = buildElement();
    try {
      flushSync(() => {
        reactRoot?.render(el);
      });
    } catch {
      reactRoot.render(el);
    }
  };

  const unsubPresence = client.onPresenceChange(() => rerender());
  const unsubStatus = client.onStatusChange(() => rerender());

  const disposables: Array<() => void> = [unsubPresence, unsubStatus];

  if (options.autoSyncHandle !== false) {
    const unsubRemote = client.onRemoteSnapshot(async (evt) => {
      if (disposed) return;
      applyingRemote = true;
      try {
        await handle.loadSnapshot(deepCloneSnapshot(evt.snapshot));
        handle.markSaved();
      } catch {
        // Ignore transient invalid remote snapshot
      } finally {
        applyingRemote = false;
      }
    });
    disposables.push(unsubRemote);

    try {
      const injector = handle.univer?.__getInjector?.();
      if (injector?.has(ICommandService)) {
        const cmdSub = injector.get(ICommandService).onCommandExecuted((info) => {
          if (disposed || applyingRemote) return;
          if (info.type === CommandType.OPERATION) return;
          if (info.type === CommandType.COMMAND || info.type === undefined) {
            void client.publishLocalSnapshot(handle.getSnapshot(), info.id);
          }
        });
        disposables.push(() => cmdSub.dispose());
      }
    } catch {
      // Optional command listener when handle uses a mock Univer instance
    }
  }

  rerender();

  return {
    client,
    getState: () => computeState(),
    getElement: () => buildElement(),
    updateLocalCursor(cursor: IRealtimeCursorLocation) {
      client.updateLocalCursor(cursor);
      rerender();
    },
    async setOffline(nextOffline: boolean) {
      const res = await client.setOffline(nextOffline);
      rerender();
      return res;
    },
    async publishSnapshot(summary?: string) {
      const res = await client.publishLocalSnapshot(handle.getSnapshot(), summary);
      rerender();
      return res;
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      for (const fn of disposables) {
        try {
          fn();
        } catch {
          // Ignore cleanup error
        }
      }
      disposables.length = 0;
      if (reactRoot) {
        try {
          reactRoot.unmount();
        } catch {
          // Ignore unmount error
        }
        reactRoot = null;
      }
      if (hostNode && typeof hostNode.remove === 'function') {
        hostNode.remove();
      }
      hostNode = null;
      if (ownsClient || options.disposeClientOnUnmount) {
        client.dispose();
      }
    },
  };
}
