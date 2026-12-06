import React, { useMemo, useState } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import {
  compareUnitSnapshots,
  createRevisionHistoryStore,
  deepCloneSnapshot,
  type IRevisionHistoryStore,
  type IRevisionSubmitMeta,
  type IUnitCompareSummary,
  type IUnitDiffEntry,
  type IUnitRevisionRecord,
  type UnitDiffChangeType,
} from './history-compare';
import type { DesignerType } from './types';
import { formatDiffDisplayValue, formatDiffLocationLabel } from './worktree-review-ui';

export const VERSION_DIFF_SEMANTIC_COLORS: Readonly<
  Record<
    UnitDiffChangeType,
    {
      label: string;
      accent: string;
      bg: string;
      border: string;
    }
  >
> = {
  added: {
    label: '新增',
    accent: '#16a34a',
    bg: '#f0fdf4',
    border: '#bbf7d0',
  },
  removed: {
    label: '删除',
    accent: '#dc2626',
    bg: '#fef2f2',
    border: '#fecaca',
  },
  modified: {
    label: '修改',
    accent: '#2563eb',
    bg: '#eff6ff',
    border: '#bfdbfe',
  },
};

export const ENGINE_BADGE_LABELS: Readonly<Record<DesignerType, string>> = {
  excel: '表格',
  word: '文档',
  pdf: 'PDF',
  bases: '多维表',
  slides: '演示',
  boards: '白板',
};

export interface IRevisionSummaryItem
  extends Omit<IUnitRevisionRecord, 'checkpointSnapshot' | 'patch'> {
  isMilestone?: boolean;
  milestoneName?: string;
}

export interface IVersionTimelineGroup {
  groupId: string;
  headRevision: number;
  startRevision: number;
  endRevision: number;
  author: string;
  startTimestamp: string;
  endTimestamp: string;
  isMilestone: boolean;
  isBaseline: boolean;
  milestoneName?: string;
  label: string;
  revisionCount: number;
  summary: IUnitCompareSummary;
  revisions: IRevisionSummaryItem[];
}

export interface IGroupRevisionsOptions {
  /** Rapid-save grouping window in milliseconds (default: 5 minutes = 300_000 ms) */
  windowMs?: number;
  /** Group sort order: `'desc'` (newest first, default) or `'asc'` (oldest first) */
  order?: 'desc' | 'asc';
  milestoneOverrides?: ReadonlyMap<number, string>;
}

export interface IVersionMilestoneInfo {
  unitId: string;
  revision: number;
  milestoneName: string;
  isMilestone: true;
}

export interface IVersionHistoryFilterOptions {
  onlyMilestones?: boolean;
  author?: string;
  windowMs?: number;
}

export interface IVersionDiffFilterOptions {
  changeTypes?: UnitDiffChangeType[];
  search?: string;
}

export interface IVersionComparisonResult {
  unitType: DesignerType;
  fromRevision: number;
  toRevision: number;
  summary: IUnitCompareSummary;
  entries: IUnitDiffEntry[];
  totalUnfilteredCount: number;
}

export interface IVersionHistoryControllerOptions<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  initialSnapshot?: TSnapshot;
  store?: IRevisionHistoryStore;
  author?: string;
  windowMs?: number;
  onRestoreSnapshot?: (
    restoredSnapshot: TSnapshot,
    record: IUnitRevisionRecord<TSnapshot>
  ) => void | Promise<void>;
}

export interface IVersionHistoryController<TSnapshot = unknown> {
  readonly unitId: string;
  readonly unitType: DesignerType;
  readonly store: IRevisionHistoryStore;
  recordChangeset(
    nextSnapshot: TSnapshot,
    meta?: IRevisionSubmitMeta
  ): IUnitRevisionRecord<TSnapshot>;
  createMilestone(name: string, author?: string): IUnitRevisionRecord<TSnapshot>;
  nameMilestone(revision: number, milestoneName: string): IVersionMilestoneInfo;
  listRevisions(): IRevisionSummaryItem[];
  listTimelineGroups(options?: IVersionHistoryFilterOptions): IVersionTimelineGroup[];
  compareRevisions(
    fromRev: number,
    toRev: number,
    filter?: IVersionDiffFilterOptions
  ): IVersionComparisonResult;
  restoreVersion(
    targetRevision: number,
    author?: string
  ): {
    revision: number;
    snapshot: TSnapshot;
    record: IUnitRevisionRecord<TSnapshot>;
  };
  getSnapshotAtRevision(revision: number): TSnapshot;
  getLatestRevision(): number;
  subscribe(listener: () => void): () => void;
}

const externalMilestoneRegistry = new WeakMap<
  IRevisionHistoryStore,
  Map<string, Map<number, string>>
>();

function getStoreUnitMilestoneMap(
  store: IRevisionHistoryStore,
  unitId: string
): Map<number, string> {
  let byUnit = externalMilestoneRegistry.get(store);
  if (!byUnit) {
    byUnit = new Map();
    externalMilestoneRegistry.set(store, byUnit);
  }
  let revMap = byUnit.get(unitId);
  if (!revMap) {
    revMap = new Map();
    byUnit.set(unitId, revMap);
  }
  return revMap;
}

function isExplicitMilestoneLabel(rev: {
  revision: number;
  label?: string;
  isMilestone?: boolean;
  restoredFromRevision?: number;
}): boolean {
  if (rev.isMilestone === true) return true;
  if (rev.revision === 0) return false;
  const trimmed = rev.label?.trim() ?? '';
  if (!trimmed) return false;
  if (rev.restoredFromRevision !== undefined && /^Restored from revision \d+$/i.test(trimmed)) {
    return false;
  }
  return true;
}

function parseTimestampMs(iso: string): number {
  const ms = Date.parse(iso);
  return Number.isFinite(ms) ? ms : 0;
}

function mergeGroupSummaries(items: IRevisionSummaryItem[]): IUnitCompareSummary {
  let added = 0;
  let removed = 0;
  let modified = 0;
  for (const r of items) {
    added += r.summary?.added ?? 0;
    removed += r.summary?.removed ?? 0;
    modified += r.summary?.modified ?? 0;
  }
  return {
    added,
    removed,
    modified,
    total: added + removed + modified,
  };
}

/**
 * Pins and names a specific revision in `IRevisionHistoryStore` as a top-level milestone.
 */
export function nameVersionMilestone(
  store: IRevisionHistoryStore,
  unitId: string,
  revision: number,
  milestoneName: string
): IVersionMilestoneInfo {
  const cleanName = String(milestoneName ?? '').trim();
  if (!cleanName) {
    throw new Error('nameVersionMilestone requires a non-empty milestoneName.');
  }
  if (typeof store.setRevisionMilestone === 'function') {
    store.setRevisionMilestone(unitId, revision, cleanName);
  } else {
    // Validate revision exists in external store implementation
    store.getSnapshotAtRevision(unitId, revision);
  }
  const revMap = getStoreUnitMilestoneMap(store, unitId);
  revMap.set(revision, cleanName);

  return {
    unitId,
    revision,
    milestoneName: cleanName,
    isMilestone: true,
  };
}

/**
 * Groups rapid consecutive auto-saves within `windowMs` (default 5 minutes) by the same author
 * into collapsible version groups, while keeping named milestones (`isMilestone` / explicit `label`)
 * pinned at top level.
 */
export function groupRevisionsByTimeWindow(
  revisions: ReadonlyArray<Omit<IUnitRevisionRecord, 'checkpointSnapshot'>>,
  options: IGroupRevisionsOptions = {}
): IVersionTimelineGroup[] {
  const windowMs = Math.max(0, options.windowMs ?? 5 * 60 * 1000);
  const order = options.order ?? 'desc';
  const overrides = options.milestoneOverrides;

  const sortedAsc: IRevisionSummaryItem[] = [...revisions]
    .sort((a, b) => a.revision - b.revision)
    .map((raw) => {
      const overrideName = overrides?.get(raw.revision);
      const isMilestone = Boolean(overrideName) || isExplicitMilestoneLabel(raw);
      const milestoneName =
        overrideName ?? (isMilestone ? raw.label?.trim() || `里程碑 v${raw.revision}` : undefined);
      const { patch: _patch, ...clean } = raw;
      return {
        ...deepCloneSnapshot(clean),
        isMilestone,
        ...(milestoneName ? { milestoneName, label: milestoneName } : {}),
      };
    });

  const chronologicalGroups: IVersionTimelineGroup[] = [];
  let activeAutoBucket: IRevisionSummaryItem[] = [];

  const flushAutoBucket = () => {
    if (activeAutoBucket.length === 0) return;
    const orderedNewestFirst = [...activeAutoBucket].sort((a, b) => b.revision - a.revision);
    const first = activeAutoBucket[0];
    const last = activeAutoBucket[activeAutoBucket.length - 1];
    chronologicalGroups.push({
      groupId:
        first.revision === last.revision
          ? `rev-${last.revision}`
          : `group-${first.revision}-${last.revision}`,
      headRevision: last.revision,
      startRevision: first.revision,
      endRevision: last.revision,
      author: last.author,
      startTimestamp: first.timestamp,
      endTimestamp: last.timestamp,
      isMilestone: false,
      isBaseline: false,
      label:
        last.label?.trim() ||
        (activeAutoBucket.length > 1
          ? `自动保存组 (${activeAutoBucket.length} 次修订)`
          : `修订 #${last.revision}`),
      revisionCount: activeAutoBucket.length,
      summary: mergeGroupSummaries(activeAutoBucket),
      revisions: orderedNewestFirst,
    });
    activeAutoBucket = [];
  };

  for (const item of sortedAsc) {
    // Baseline revision 0 or named milestones never merge into rapid auto-save buckets
    if (item.revision === 0 || item.isMilestone) {
      flushAutoBucket();
      chronologicalGroups.push({
        groupId: item.isMilestone ? `milestone-${item.revision}` : `baseline-${item.revision}`,
        headRevision: item.revision,
        startRevision: item.revision,
        endRevision: item.revision,
        author: item.author,
        startTimestamp: item.timestamp,
        endTimestamp: item.timestamp,
        isMilestone: Boolean(item.isMilestone),
        isBaseline: item.revision === 0,
        ...(item.milestoneName ? { milestoneName: item.milestoneName } : {}),
        label:
          item.milestoneName ||
          item.label?.trim() ||
          (item.revision === 0 ? '初始基线版本' : `修订 #${item.revision}`),
        revisionCount: 1,
        summary: deepCloneSnapshot(item.summary),
        revisions: [item],
      });
      continue;
    }

    if (activeAutoBucket.length === 0) {
      activeAutoBucket.push(item);
      continue;
    }

    const prev = activeAutoBucket[activeAutoBucket.length - 1];
    const prevMs = parseTimestampMs(prev.timestamp);
    const currMs = parseTimestampMs(item.timestamp);
    const deltaMs = Math.abs(currMs - prevMs);

    if (prev.author === item.author && deltaMs <= windowMs) {
      activeAutoBucket.push(item);
    } else {
      flushAutoBucket();
      activeAutoBucket.push(item);
    }
  }

  flushAutoBucket();

  if (order === 'asc') {
    return chronologicalGroups;
  }
  return [...chronologicalGroups].reverse();
}

/**
 * Creates a universal 6-engine Version History Controller (`excel`, `word`, `pdf`, `bases`, `slides`, `boards`).
 */
export function createVersionHistoryController<TSnapshot = unknown>(
  options: IVersionHistoryControllerOptions<TSnapshot>
): IVersionHistoryController<TSnapshot> {
  const store = options.store ?? createRevisionHistoryStore();
  const unitId = options.unitId;
  const unitType = options.unitType;
  const defaultAuthor = options.author ?? 'editor';
  const defaultWindowMs = options.windowMs ?? 5 * 60 * 1000;
  const subscribers = new Set<() => void>();

  // Initialize baseline if unitId has not been registered in store yet
  let alreadyInitialized = false;
  try {
    store.getLatestRevision(unitId);
    alreadyInitialized = true;
  } catch {
    alreadyInitialized = false;
  }

  if (!alreadyInitialized) {
    store.createUnitBaseline(
      unitId,
      unitType,
      (options.initialSnapshot ?? {}) as TSnapshot,
      defaultAuthor
    );
  }

  const notify = () => {
    for (const fn of Array.from(subscribers)) {
      fn();
    }
  };

  return {
    unitId,
    unitType,
    store,

    recordChangeset(nextSnapshot, meta) {
      const rec = store.submitChangeset<TSnapshot>(unitId, nextSnapshot, {
        author: meta?.author ?? defaultAuthor,
        label: meta?.label,
        isMilestone: meta?.isMilestone,
        timestamp: meta?.timestamp,
      });
      if (meta?.isMilestone && meta.label) {
        getStoreUnitMilestoneMap(store, unitId).set(rec.revision, meta.label.trim());
      }
      notify();
      return rec;
    },

    createMilestone(name, author) {
      const cleanName = String(name ?? '').trim();
      if (!cleanName) {
        throw new Error('createMilestone requires a non-empty milestone name.');
      }
      const latestRev = store.getLatestRevision(unitId);
      const currentSnap = store.getSnapshotAtRevision<TSnapshot>(unitId, latestRev);
      const rec = store.submitChangeset<TSnapshot>(unitId, currentSnap, {
        author: author ?? defaultAuthor,
        label: cleanName,
        isMilestone: true,
      });
      getStoreUnitMilestoneMap(store, unitId).set(rec.revision, cleanName);
      notify();
      return rec;
    },

    nameMilestone(revision, milestoneName) {
      const info = nameVersionMilestone(store, unitId, revision, milestoneName);
      notify();
      return info;
    },

    listRevisions() {
      const milestoneMap = getStoreUnitMilestoneMap(store, unitId);
      return store.listRevisions(unitId).map((raw) => {
        const overrideName = milestoneMap.get(raw.revision);
        const isMilestone = Boolean(overrideName) || isExplicitMilestoneLabel(raw);
        const milestoneName =
          overrideName ?? (isMilestone ? raw.label?.trim() : undefined);
        const { patch: _patch, ...rest } = raw;
        return {
          ...deepCloneSnapshot(rest),
          isMilestone,
          ...(milestoneName ? { milestoneName, label: milestoneName } : {}),
        };
      });
    },

    listTimelineGroups(filterOptions) {
      const milestoneMap = getStoreUnitMilestoneMap(store, unitId);
      let rawRevs = store.listRevisions(unitId);

      if (filterOptions?.author) {
        const authorFilter = filterOptions.author.trim().toLowerCase();
        rawRevs = rawRevs.filter((r) => r.author.toLowerCase() === authorFilter);
      }

      const grouped = groupRevisionsByTimeWindow(rawRevs, {
        windowMs: filterOptions?.windowMs ?? defaultWindowMs,
        milestoneOverrides: milestoneMap,
      });

      if (filterOptions?.onlyMilestones) {
        return grouped.filter((g) => g.isMilestone);
      }
      return grouped;
    },

    compareRevisions(fromRev, toRev, filter) {
      const fromSnap = store.getSnapshotAtRevision<TSnapshot>(unitId, fromRev);
      const toSnap = store.getSnapshotAtRevision<TSnapshot>(unitId, toRev);
      const fullDiff = compareUnitSnapshots(unitType, fromSnap, toSnap);

      let filtered = fullDiff.entries;
      if (filter?.changeTypes && filter.changeTypes.length > 0) {
        const allowed = new Set(filter.changeTypes);
        filtered = filtered.filter((e) => allowed.has(e.changeType));
      }
      if (filter?.search && filter.search.trim()) {
        const q = filter.search.trim().toLowerCase();
        filtered = filtered.filter((e) => {
          const loc = formatDiffLocationLabel(e).toLowerCase();
          const before = formatDiffDisplayValue(e.beforeValue).toLowerCase();
          const after = formatDiffDisplayValue(e.afterValue).toLowerCase();
          return (
            e.description.toLowerCase().includes(q) ||
            e.key.toLowerCase().includes(q) ||
            loc.includes(q) ||
            before.includes(q) ||
            after.includes(q)
          );
        });
      }

      let added = 0;
      let removed = 0;
      let modified = 0;
      for (const e of filtered) {
        if (e.changeType === 'added') added++;
        else if (e.changeType === 'removed') removed++;
        else modified++;
      }

      return {
        unitType,
        fromRevision: fromRev,
        toRevision: toRev,
        summary: {
          added,
          removed,
          modified,
          total: filtered.length,
        },
        entries: filtered,
        totalUnfilteredCount: fullDiff.entries.length,
      };
    },

    restoreVersion(targetRevision, author) {
      const res = store.restoreRevision<TSnapshot>(
        unitId,
        targetRevision,
        author ?? defaultAuthor
      );
      if (options.onRestoreSnapshot) {
        void options.onRestoreSnapshot(deepCloneSnapshot(res.snapshot), res.record);
      }
      notify();
      return res;
    },

    getSnapshotAtRevision(revision) {
      return store.getSnapshotAtRevision<TSnapshot>(unitId, revision);
    },

    getLatestRevision() {
      return store.getLatestRevision(unitId);
    },

    subscribe(listener) {
      subscribers.add(listener);
      return () => {
        subscribers.delete(listener);
      };
    },
  };
}

// ============================================================================
// Interactive React VersionHistoryDrawer & Imperative DOM Mounter
// ============================================================================

export interface IVersionHistoryDrawerProps<TSnapshot = unknown> {
  controller: IVersionHistoryController<TSnapshot>;
  title?: string;
  defaultOpen?: boolean;
  defaultSelectedRevision?: number;
  defaultBaseRevision?: number;
  defaultOnlyMilestones?: boolean;
  defaultChangeTypeFilter?: 'all' | UnitDiffChangeType;
  onClose?: () => void;
  onRestored?: (result: {
    revision: number;
    snapshot: TSnapshot;
    record: IUnitRevisionRecord<TSnapshot>;
  }) => void;
}

export interface IVersionHistoryDrawerState {
  open: boolean;
  selectedRevision: number;
  baseRevision: number;
  onlyMilestones: boolean;
  changeTypeFilter: 'all' | UnitDiffChangeType;
  searchQuery: string;
  activeDiffIndex: number;
  expandedGroupIds: string[];
  groups: IVersionTimelineGroup[];
  comparison: IVersionComparisonResult;
}

export interface IVersionHistoryDrawerHandle<TSnapshot = unknown> {
  open(): void;
  close(): void;
  selectRevision(revision: number, baseRevision?: number): void;
  setOnlyMilestones(onlyMilestones: boolean): void;
  setChangeTypeFilter(filter: 'all' | UnitDiffChangeType): void;
  setSearchQuery(query: string): void;
  toggleGroupExpanded(groupId: string): void;
  nextDiff(): number;
  prevDiff(): number;
  createMilestone(name: string, author?: string): IUnitRevisionRecord<TSnapshot>;
  restoreSelectedVersion(author?: string): {
    revision: number;
    snapshot: TSnapshot;
    record: IUnitRevisionRecord<TSnapshot>;
  };
  getState(): IVersionHistoryDrawerState;
  getElement(): React.ReactElement;
  dispose(): void;
}

function formatReadableTimestamp(iso: string): string {
  if (!iso) return '';
  return iso.replace('T', ' ').replace(/\.\d+Z$/, ' UTC').slice(0, 19);
}

interface IVersionHistoryDrawerPureViewProps {
  unitType: DesignerType;
  title: string;
  state: IVersionHistoryDrawerState;
  onClose?: () => void;
  onSelectRevision: (revision: number) => void;
  onToggleOnlyMilestones: () => void;
  onChangeTypeFilter: (filter: 'all' | UnitDiffChangeType) => void;
  onSearchChange: (q: string) => void;
  onToggleGroup: (groupId: string) => void;
  onPrevDiff: () => void;
  onNextDiff: () => void;
  onRestoreVersion: () => void;
}

export const VersionHistoryDrawerView: React.FC<IVersionHistoryDrawerPureViewProps> = ({
  unitType,
  title,
  state,
  onClose,
  onSelectRevision,
  onToggleOnlyMilestones,
  onChangeTypeFilter,
  onSearchChange,
  onToggleGroup,
  onPrevDiff,
  onNextDiff,
  onRestoreVersion,
}) => {
  if (!state.open) {
    return null;
  }

  const expandedSet = new Set(state.expandedGroupIds);
  const diffEntries = state.comparison.entries;
  const safeActiveIdx =
    diffEntries.length === 0
      ? -1
      : Math.max(0, Math.min(state.activeDiffIndex, diffEntries.length - 1));

  const filterPills: Array<{ key: 'all' | UnitDiffChangeType; label: string; color: string }> = [
    { key: 'all', label: `全部 (${state.comparison.totalUnfilteredCount})`, color: '#334155' },
    { key: 'added', label: '新增', color: '#16a34a' },
    { key: 'modified', label: '修改', color: '#2563eb' },
    { key: 'removed', label: '删除', color: '#dc2626' },
  ];

  return (
    <aside
      data-univer-version-history="drawer"
      data-unit-type={unitType}
      style={{
        width: 520,
        maxWidth: '96vw',
        height: '100%',
        display: 'flex',
        flexDirection: 'column',
        background: '#ffffff',
        borderLeft: '1px solid #e2e8f0',
        boxShadow: '-8px 0 28px rgba(15, 23, 42, 0.12)',
        color: '#0f172a',
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
      }}
    >
      {/* Header */}
      <header
        style={{
          padding: '12px 16px',
          borderBottom: '1px solid #e2e8f0',
          background: '#f8fafc',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <svg
            width="16"
            height="16"
            viewBox="0 0 16 16"
            fill="none"
            stroke="#2563eb"
            strokeWidth="1.6"
            strokeLinecap="round"
            strokeLinejoin="round"
            aria-hidden="true"
          >
            <circle cx="8" cy="8" r="6" />
            <path d="M8 4.5V8l2.5 1.5" />
          </svg>
          <strong style={{ fontSize: 13 }}>{title}</strong>
          <span
            data-version-engine-badge={unitType}
            style={{
              padding: '2px 7px',
              borderRadius: 999,
              background: '#dbeafe',
              color: '#1d4ed8',
              fontSize: 11,
              fontWeight: 600,
            }}
          >
            {ENGINE_BADGE_LABELS[unitType]}
          </span>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <button
            type="button"
            data-action="toggle-milestones"
            onClick={onToggleOnlyMilestones}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 4,
              padding: '4px 9px',
              borderRadius: 999,
              border: `1px solid ${state.onlyMilestones ? '#2563eb' : '#cbd5e1'}`,
              background: state.onlyMilestones ? '#eff6ff' : '#ffffff',
              color: state.onlyMilestones ? '#1d4ed8' : '#475569',
              fontSize: 11,
              fontWeight: 600,
              cursor: 'pointer',
            }}
          >
            <svg
              width="12"
              height="12"
              viewBox="0 0 16 16"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.6"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M3 2v12M3 3h8l-2 3 2 3H3" />
            </svg>
            <span>{state.onlyMilestones ? '仅看里程碑' : '全部版本'}</span>
          </button>

          {onClose && (
            <button
              type="button"
              aria-label="关闭版本历史抽屉"
              onClick={onClose}
              style={{
                border: 'none',
                background: 'transparent',
                color: '#64748b',
                cursor: 'pointer',
                padding: 4,
                display: 'inline-flex',
              }}
            >
              <svg
                width="14"
                height="14"
                viewBox="0 0 16 16"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.8"
                strokeLinecap="round"
              >
                <path d="M4 4l8 8M12 4l-8 8" />
              </svg>
            </button>
          )}
        </div>
      </header>

      {/* Body Split: Left Timeline + Right 3-Color Semantic Diff */}
      <div
        style={{
          flex: 1,
          minHeight: 0,
          display: 'grid',
          gridTemplateColumns: '205px minmax(0, 1fr)',
        }}
      >
        {/* Left Timeline Column */}
        <div
          data-version-timeline="list"
          style={{
            borderRight: '1px solid #e2e8f0',
            overflowY: 'auto',
            padding: '10px',
            display: 'flex',
            flexDirection: 'column',
            gap: 8,
            background: '#f8fafc',
          }}
        >
          {state.groups.length === 0 ? (
            <div style={{ fontSize: 12, color: '#64748b', textAlign: 'center', padding: 16 }}>
              暂无符合筛选条件的版本记录
            </div>
          ) : (
            state.groups.map((group) => {
              const isSelected =
                group.revisions.some((r) => r.revision === state.selectedRevision) ||
                group.headRevision === state.selectedRevision;
              const isCollapsible = group.revisionCount > 1;
              const isExpanded = expandedSet.has(group.groupId);

              return (
                <div
                  key={group.groupId}
                  data-timeline-group={group.groupId}
                  data-milestone={group.isMilestone ? 'true' : 'false'}
                  style={{
                    borderRadius: 8,
                    border: `1px solid ${isSelected ? '#2563eb' : '#e2e8f0'}`,
                    background: isSelected ? '#eff6ff' : '#ffffff',
                    padding: '8px 10px',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: 4,
                    }}
                  >
                    <button
                      type="button"
                      data-select-revision={group.headRevision}
                      onClick={() => onSelectRevision(group.headRevision)}
                      style={{
                        border: 'none',
                        background: 'transparent',
                        padding: 0,
                        textAlign: 'left',
                        fontSize: 12,
                        fontWeight: 600,
                        color: '#0f172a',
                        cursor: 'pointer',
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 5,
                      }}
                    >
                      {group.isMilestone && (
                        <svg
                          width="12"
                          height="12"
                          viewBox="0 0 16 16"
                          fill="none"
                          stroke="#2563eb"
                          strokeWidth="1.7"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                          aria-hidden="true"
                        >
                          <path d="M3 2v12M3 3h8l-2 3 2 3H3" />
                        </svg>
                      )}
                      <span>{group.label}</span>
                    </button>

                    {isCollapsible && (
                      <button
                        type="button"
                        data-toggle-group={group.groupId}
                        onClick={() => onToggleGroup(group.groupId)}
                        style={{
                          border: '1px solid #cbd5e1',
                          background: '#f1f5f9',
                          borderRadius: 4,
                          padding: '1px 5px',
                          fontSize: 10,
                          color: '#475569',
                          cursor: 'pointer',
                        }}
                      >
                        {isExpanded ? '收起' : `${group.revisionCount}版`}
                      </button>
                    )}
                  </div>

                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      fontSize: 10.5,
                      color: '#64748b',
                    }}
                  >
                    <span
                      data-author-badge={group.author}
                      style={{
                        padding: '1px 5px',
                        borderRadius: 4,
                        background: '#e2e8f0',
                        color: '#334155',
                        fontWeight: 500,
                      }}
                    >
                      {group.author}
                    </span>
                    <span>v{group.headRevision}</span>
                  </div>

                  <div style={{ fontSize: 10, color: '#94a3b8' }}>
                    {formatReadableTimestamp(group.endTimestamp)}
                  </div>

                  {isCollapsible && isExpanded && (
                    <div
                      style={{
                        marginTop: 4,
                        paddingTop: 4,
                        borderTop: '1px dashed #cbd5e1',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: 3,
                      }}
                    >
                      {group.revisions.map((sub) => (
                        <button
                          key={sub.revision}
                          type="button"
                          data-select-revision={sub.revision}
                          onClick={() => onSelectRevision(sub.revision)}
                          style={{
                            border: 'none',
                            borderRadius: 4,
                            padding: '3px 6px',
                            textAlign: 'left',
                            fontSize: 11,
                            cursor: 'pointer',
                            background:
                              state.selectedRevision === sub.revision ? '#dbeafe' : 'transparent',
                            color: '#334155',
                          }}
                        >
                          v{sub.revision} · {formatReadableTimestamp(sub.timestamp).slice(11, 19)}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>

        {/* Right Semantic Diff Column */}
        <div
          data-version-diff="panel"
          style={{
            display: 'flex',
            flexDirection: 'column',
            minHeight: 0,
          }}
        >
          {/* Filter Pills + Prev/Next Diff Navigation */}
          <div
            style={{
              padding: '10px 12px',
              borderBottom: '1px solid #f1f5f9',
              display: 'flex',
              flexDirection: 'column',
              gap: 8,
            }}
          >
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 6,
                flexWrap: 'wrap',
              }}
            >
              <div style={{ display: 'inline-flex', gap: 4, flexWrap: 'wrap' }}>
                {filterPills.map((pill) => {
                  const active = state.changeTypeFilter === pill.key;
                  return (
                    <button
                      key={pill.key}
                      type="button"
                      data-diff-filter={pill.key}
                      onClick={() => onChangeTypeFilter(pill.key)}
                      style={{
                        padding: '3px 8px',
                        borderRadius: 999,
                        border: `1px solid ${active ? pill.color : '#cbd5e1'}`,
                        background: active ? pill.color : '#ffffff',
                        color: active ? '#ffffff' : pill.color,
                        fontSize: 11,
                        fontWeight: 600,
                        cursor: 'pointer',
                      }}
                    >
                      {pill.label}
                    </button>
                  );
                })}
              </div>

              <div style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                <button
                  type="button"
                  data-action="prev-diff"
                  onClick={onPrevDiff}
                  disabled={diffEntries.length === 0}
                  style={{
                    padding: '3px 7px',
                    borderRadius: 4,
                    border: '1px solid #cbd5e1',
                    background: '#ffffff',
                    color: '#334155',
                    fontSize: 11,
                    cursor: diffEntries.length > 0 ? 'pointer' : 'not-allowed',
                  }}
                >
                  上一处差异
                </button>
                <span style={{ fontSize: 11, color: '#64748b' }}>
                  {diffEntries.length === 0 ? '0 / 0' : `${safeActiveIdx + 1} / ${diffEntries.length}`}
                </span>
                <button
                  type="button"
                  data-action="next-diff"
                  onClick={onNextDiff}
                  disabled={diffEntries.length === 0}
                  style={{
                    padding: '3px 7px',
                    borderRadius: 4,
                    border: '1px solid #cbd5e1',
                    background: '#ffffff',
                    color: '#334155',
                    fontSize: 11,
                    cursor: diffEntries.length > 0 ? 'pointer' : 'not-allowed',
                  }}
                >
                  下一处差异
                </button>
              </div>
            </div>

            <input
              type="search"
              placeholder="搜索位置或变更内容..."
              value={state.searchQuery}
              onChange={(e) => onSearchChange(e.target.value)}
              style={{
                width: '100%',
                padding: '5px 8px',
                borderRadius: 6,
                border: '1px solid #cbd5e1',
                fontSize: 11.5,
              }}
            />
          </div>

          {/* Diff Entries List */}
          <div
            style={{
              flex: 1,
              overflowY: 'auto',
              padding: '10px 12px',
              display: 'flex',
              flexDirection: 'column',
              gap: 8,
            }}
          >
            {diffEntries.length === 0 ? (
              <div
                style={{
                  padding: '24px 12px',
                  border: '1px dashed #cbd5e1',
                  borderRadius: 8,
                  textAlign: 'center',
                  fontSize: 12,
                  color: '#64748b',
                }}
              >
                对比基线 v{state.baseRevision} 与版本 v{state.selectedRevision} 无差异项
              </div>
            ) : (
              diffEntries.map((entry, idx) => {
                const palette = VERSION_DIFF_SEMANTIC_COLORS[entry.changeType];
                const isFocused = idx === safeActiveIdx;
                return (
                  <div
                    key={entry.key}
                    data-diff-entry={entry.key}
                    data-diff-type={entry.changeType}
                    data-diff-focused={isFocused ? 'true' : 'false'}
                    style={{
                      padding: '8px 10px',
                      borderRadius: 8,
                      border: `${isFocused ? '2px' : '1px'} solid ${
                        isFocused ? palette.accent : palette.border
                      }`,
                      background: palette.bg,
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 5,
                    }}
                  >
                    <div
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: 6,
                        fontSize: 12,
                        fontWeight: 600,
                      }}
                    >
                      <span
                        data-diff-badge={entry.changeType}
                        style={{
                          padding: '1px 6px',
                          borderRadius: 4,
                          background: palette.accent,
                          color: '#ffffff',
                          fontSize: 11,
                        }}
                      >
                        {palette.label}
                      </span>
                      <span>{formatDiffLocationLabel(entry)}</span>
                    </div>
                    <div
                      style={{
                        fontSize: 11,
                        color: '#334155',
                        background: 'rgba(255, 255, 255, 0.78)',
                        padding: '4px 7px',
                        borderRadius: 4,
                        wordBreak: 'break-all',
                      }}
                    >
                      <span>变更前: {formatDiffDisplayValue(entry.beforeValue)}</span>
                      <span style={{ margin: '0 6px', color: '#64748b' }}>-&gt;</span>
                      <span>变更后: {formatDiffDisplayValue(entry.afterValue)}</span>
                    </div>
                  </div>
                );
              })
            )}
          </div>

          {/* Footer Restore Action */}
          <footer
            style={{
              padding: '10px 12px',
              borderTop: '1px solid #e2e8f0',
              background: '#f8fafc',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: 8,
            }}
          >
            <span style={{ fontSize: 11, color: '#475569' }}>
              对比 v{state.baseRevision} -&gt; v{state.selectedRevision}
            </span>
            <button
              type="button"
              data-action="restore-version"
              onClick={onRestoreVersion}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                padding: '6px 14px',
                borderRadius: 6,
                border: 'none',
                background: '#2563eb',
                color: '#ffffff',
                fontSize: 12,
                fontWeight: 600,
                cursor: 'pointer',
              }}
            >
              <svg
                width="13"
                height="13"
                viewBox="0 0 16 16"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.7"
                strokeLinecap="round"
                strokeLinejoin="round"
                aria-hidden="true"
              >
                <path d="M3 8a5 5 0 1 0 1.5-3.5L3 6" />
                <path d="M3 2.5V6h3.5" />
              </svg>
              <span>恢复此版本</span>
            </button>
          </footer>
        </div>
      </div>
    </aside>
  );
};

/**
 * Standalone stateful React `VersionHistoryDrawer` component for SSR / React host trees.
 */
export const VersionHistoryDrawer = <TSnapshot = unknown,>(
  props: IVersionHistoryDrawerProps<TSnapshot>
): React.ReactElement | null => {
  const { controller } = props;
  const [, setTick] = useState(0);
  const [open, setOpen] = useState(props.defaultOpen ?? true);
  const latestRev = controller.getLatestRevision();
  const [selectedRevision, setSelectedRevision] = useState(
    props.defaultSelectedRevision ?? latestRev
  );
  const [baseRevision, setBaseRevision] = useState(
    props.defaultBaseRevision ?? Math.max(0, (props.defaultSelectedRevision ?? latestRev) - 1)
  );
  const [onlyMilestones, setOnlyMilestones] = useState(Boolean(props.defaultOnlyMilestones));
  const [changeTypeFilter, setChangeTypeFilter] = useState<'all' | UnitDiffChangeType>(
    props.defaultChangeTypeFilter ?? 'all'
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [activeDiffIndex, setActiveDiffIndex] = useState(0);
  const [expandedGroupIds, setExpandedGroupIds] = useState<string[]>([]);

  React.useEffect(() => {
    return controller.subscribe(() => {
      setTick((v) => v + 1);
    });
  }, [controller]);

  const groups = useMemo(
    () => controller.listTimelineGroups({ onlyMilestones }),
    [controller, onlyMilestones, selectedRevision]
  );

  const comparison = useMemo(
    () =>
      controller.compareRevisions(baseRevision, selectedRevision, {
        ...(changeTypeFilter !== 'all' ? { changeTypes: [changeTypeFilter] } : {}),
        ...(searchQuery.trim() ? { search: searchQuery } : {}),
      }),
    [controller, baseRevision, selectedRevision, changeTypeFilter, searchQuery]
  );

  const state: IVersionHistoryDrawerState = {
    open,
    selectedRevision,
    baseRevision,
    onlyMilestones,
    changeTypeFilter,
    searchQuery,
    activeDiffIndex,
    expandedGroupIds,
    groups,
    comparison,
  };

  return (
    <VersionHistoryDrawerView
      unitType={controller.unitType}
      title={props.title ?? '全引擎版本历史与语义差异对比'}
      state={state}
      onClose={() => {
        setOpen(false);
        props.onClose?.();
      }}
      onSelectRevision={(rev) => {
        setSelectedRevision(rev);
        setBaseRevision(Math.max(0, rev - 1));
        setActiveDiffIndex(0);
      }}
      onToggleOnlyMilestones={() => {
        setOnlyMilestones((prev) => !prev);
      }}
      onChangeTypeFilter={(f) => {
        setChangeTypeFilter(f);
        setActiveDiffIndex(0);
      }}
      onSearchChange={(q) => {
        setSearchQuery(q);
        setActiveDiffIndex(0);
      }}
      onToggleGroup={(gid) => {
        setExpandedGroupIds((prev) =>
          prev.includes(gid) ? prev.filter((id) => id !== gid) : [...prev, gid]
        );
      }}
      onPrevDiff={() => {
        if (comparison.entries.length === 0) return;
        setActiveDiffIndex(
          (prev) => (prev - 1 + comparison.entries.length) % comparison.entries.length
        );
      }}
      onNextDiff={() => {
        if (comparison.entries.length === 0) return;
        setActiveDiffIndex((prev) => (prev + 1) % comparison.entries.length);
      }}
      onRestoreVersion={() => {
        const res = controller.restoreVersion(selectedRevision);
        setSelectedRevision(res.revision);
        setBaseRevision(Math.max(0, res.revision - 1));
        props.onRestored?.(res);
      }}
    />
  );
};

/**
 * Mounts an interactive `VersionHistoryDrawer` onto `container` and returns an imperative handle.
 */
export function mountVersionHistoryDrawer<TSnapshot = unknown>(
  container: HTMLElement,
  props: IVersionHistoryDrawerProps<TSnapshot>
): IVersionHistoryDrawerHandle<TSnapshot> {
  const { controller } = props;
  let open = props.defaultOpen ?? true;
  let selectedRevision = props.defaultSelectedRevision ?? controller.getLatestRevision();
  let baseRevision = props.defaultBaseRevision ?? Math.max(0, selectedRevision - 1);
  let onlyMilestones = Boolean(props.defaultOnlyMilestones);
  let changeTypeFilter: 'all' | UnitDiffChangeType = props.defaultChangeTypeFilter ?? 'all';
  let searchQuery = '';
  let activeDiffIndex = 0;
  let expandedGroupIds = new Set<string>();
  let disposed = false;

  let hostNode: HTMLElement | null = null;
  let reactRoot: Root | null = null;

  if (
    typeof document !== 'undefined' &&
    container &&
    typeof (container as { appendChild?: unknown }).appendChild === 'function'
  ) {
    const created = document.createElement('div');
    created.setAttribute('data-univer-version-history-host', 'true');
    container.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const computeState = (): IVersionHistoryDrawerState => {
    const latest = controller.getLatestRevision();
    const clampedSelected = Math.max(0, Math.min(selectedRevision, latest));
    const clampedBase = Math.max(0, Math.min(baseRevision, latest));
    const groups = controller.listTimelineGroups({ onlyMilestones });
    const comparison = controller.compareRevisions(clampedBase, clampedSelected, {
      ...(changeTypeFilter !== 'all' ? { changeTypes: [changeTypeFilter] } : {}),
      ...(searchQuery.trim() ? { search: searchQuery } : {}),
    });
    const safeIdx =
      comparison.entries.length === 0
        ? 0
        : Math.max(0, Math.min(activeDiffIndex, comparison.entries.length - 1));

    return {
      open,
      selectedRevision: clampedSelected,
      baseRevision: clampedBase,
      onlyMilestones,
      changeTypeFilter,
      searchQuery,
      activeDiffIndex: safeIdx,
      expandedGroupIds: Array.from(expandedGroupIds),
      groups,
      comparison,
    };
  };

  const buildElement = (): React.ReactElement => {
    const state = computeState();
    return (
      <VersionHistoryDrawerView
        unitType={controller.unitType}
        title={props.title ?? '全引擎版本历史与语义差异对比'}
        state={state}
        onClose={() => {
          handle.close();
          props.onClose?.();
        }}
        onSelectRevision={(rev) => handle.selectRevision(rev)}
        onToggleOnlyMilestones={() => handle.setOnlyMilestones(!onlyMilestones)}
        onChangeTypeFilter={(f) => handle.setChangeTypeFilter(f)}
        onSearchChange={(q) => handle.setSearchQuery(q)}
        onToggleGroup={(gid) => handle.toggleGroupExpanded(gid)}
        onPrevDiff={() => {
          handle.prevDiff();
        }}
        onNextDiff={() => {
          handle.nextDiff();
        }}
        onRestoreVersion={() => {
          handle.restoreSelectedVersion();
        }}
      />
    );
  };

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

  const unsubController = controller.subscribe(() => {
    selectedRevision = controller.getLatestRevision();
    baseRevision = Math.max(0, selectedRevision - 1);
    rerender();
  });

  const handle: IVersionHistoryDrawerHandle<TSnapshot> = {
    open() {
      open = true;
      rerender();
    },

    close() {
      open = false;
      rerender();
    },

    selectRevision(revision, explicitBaseRevision) {
      selectedRevision = revision;
      baseRevision = explicitBaseRevision ?? Math.max(0, revision - 1);
      activeDiffIndex = 0;
      rerender();
    },

    setOnlyMilestones(flag) {
      onlyMilestones = flag;
      rerender();
    },

    setChangeTypeFilter(filter) {
      changeTypeFilter = filter;
      activeDiffIndex = 0;
      rerender();
    },

    setSearchQuery(query) {
      searchQuery = query;
      activeDiffIndex = 0;
      rerender();
    },

    toggleGroupExpanded(groupId) {
      if (expandedGroupIds.has(groupId)) expandedGroupIds.delete(groupId);
      else expandedGroupIds.add(groupId);
      rerender();
    },

    nextDiff() {
      const len = computeState().comparison.entries.length;
      if (len === 0) return -1;
      activeDiffIndex = (activeDiffIndex + 1) % len;
      rerender();
      return activeDiffIndex;
    },

    prevDiff() {
      const len = computeState().comparison.entries.length;
      if (len === 0) return -1;
      activeDiffIndex = (activeDiffIndex - 1 + len) % len;
      rerender();
      return activeDiffIndex;
    },

    createMilestone(name, author) {
      return controller.createMilestone(name, author);
    },

    restoreSelectedVersion(author) {
      const res = controller.restoreVersion(selectedRevision, author);
      selectedRevision = res.revision;
      baseRevision = Math.max(0, res.revision - 1);
      props.onRestored?.(res);
      rerender();
      return res;
    },

    getState: () => computeState(),
    getElement: () => buildElement(),

    dispose() {
      if (disposed) return;
      disposed = true;
      unsubController();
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
    },
  };

  rerender();
  return handle;
}
