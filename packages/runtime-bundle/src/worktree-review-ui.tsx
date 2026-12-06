import { createDefaultBoardUnitData } from '@yudaocode/univer-boards';
import React from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import {
  compareUnitSnapshots,
  deepCloneSnapshot,
  extractDocParagraphs,
  type IUnitDiffEntry,
} from './history-compare';
import type { DesignerType, IDesignerHandle } from './types';
import {
  applySelectedDiffEntries,
  createWorktreeManager,
  type IWorktreeManager,
  type IWorktreeMergeConflict,
  type IWorktreeMergeResult,
  type IWorktreeRecord,
} from './worktree-manager';

export type WorktreePreviewMode = 'trunk' | 'draft';

export interface IMountWorktreeReviewOptions<TSnapshot = unknown> {
  manager?: IWorktreeManager;
  defaultOpen?: boolean;
  author?: string;
  onGenerateAiDraft?: (context: {
    unitType: DesignerType;
    baselineSnapshot: TSnapshot;
    currentSnapshot: TSnapshot;
  }) => Promise<TSnapshot> | TSnapshot;
  onMerged?: (result: IWorktreeMergeResult<TSnapshot>) => void;
}

export interface IWorktreeReviewDrawerState<TSnapshot = unknown> {
  open: boolean;
  previewMode: WorktreePreviewMode;
  conflictStrategy: 'ours' | 'theirs';
  activeWorktree: IWorktreeRecord<TSnapshot> | null;
  diffEntries: IUnitDiffEntry[];
  acceptedKeys: string[];
  conflicts: IWorktreeMergeConflict[];
  busy: boolean;
  statusMessage: string | null;
}

export interface IWorktreeReviewDrawerHandle<TSnapshot = unknown> {
  open(): void;
  close(): void;
  isOpen(): boolean;
  createBranch(summary?: string): IWorktreeRecord<TSnapshot>;
  commitDraftSnapshot(nextSnapshot: TSnapshot, summary?: string): IWorktreeRecord<TSnapshot>;
  generateSampleDraft(): Promise<IWorktreeRecord<TSnapshot>>;
  switchPreviewMode(mode: WorktreePreviewMode): Promise<void>;
  setAcceptedKeys(keys: Iterable<string>): void;
  acceptEntry(key: string): void;
  rejectEntry(key: string): void;
  setConflictStrategy(strategy: 'ours' | 'theirs'): void;
  mergeSelected(): Promise<IWorktreeMergeResult<TSnapshot>>;
  discardDraft(): Promise<void>;
  getState(): IWorktreeReviewDrawerState<TSnapshot>;
  getElement(): React.ReactElement;
  getManager(): IWorktreeManager;
  dispose(): void;
}

export function formatDiffLocationLabel(entry: IUnitDiffEntry): string {
  const loc = entry.location;
  if (loc.sheetName && loc.cellA1) return `${loc.sheetName}!${loc.cellA1}`;
  if (loc.sheetId && loc.cellA1) return `${loc.sheetId}!${loc.cellA1}`;
  if (loc.tableName && loc.fieldName) return `${loc.tableName} · 字段「${loc.fieldName}」`;
  if (loc.tableName && loc.recordId) return `${loc.tableName} · 记录 ${loc.recordId}`;
  if (loc.slideTitle && loc.elementId) return `${loc.slideTitle} · 元素 ${loc.elementId}`;
  if (loc.slideTitle) return `幻灯片 · ${loc.slideTitle}`;
  if (loc.frameTitle) return `画框 · ${loc.frameTitle}`;
  if (loc.pageId && loc.elementId) return `页面 ${loc.pageId} · 元素 ${loc.elementId}`;
  if (loc.pageId) return `页面 ${loc.pageId}`;
  if (loc.paragraphIndex !== undefined) return `正文第 ${loc.paragraphIndex + 1} 段`;
  if (loc.controlId) return `结构化控件 ${loc.controlId}`;
  if (loc.elementId) return `画布元素 ${loc.elementId}`;
  if (loc.path) return loc.path;
  return entry.key;
}

export function formatDiffDisplayValue(val: unknown): string {
  if (val === null || val === undefined || val === '') return '（空）';
  if (typeof val === 'string') {
    return val.length > 72 ? `${val.slice(0, 69)}...` : val;
  }
  if (typeof val === 'number' || typeof val === 'boolean') {
    return String(val);
  }
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if (typeof obj.text === 'string' && obj.text.trim()) {
      return obj.text.length > 64 ? `${obj.text.slice(0, 61)}...` : obj.text;
    }
    if (typeof obj.content === 'string' && obj.content.trim()) {
      return obj.content.length > 64 ? `${obj.content.slice(0, 61)}...` : obj.content;
    }
    if (typeof obj.title === 'string' && obj.title.trim()) {
      return obj.title;
    }
    if (typeof obj.name === 'string' && obj.name.trim()) {
      return obj.name;
    }
    const raw = JSON.stringify(val);
    return raw.length > 76 ? `${raw.slice(0, 73)}...` : raw;
  }
  return String(val);
}

export function buildSmartSampleDraftSnapshot<TSnapshot>(
  unitType: DesignerType,
  sourceSnapshot: TSnapshot
): TSnapshot {
  const clone = deepCloneSnapshot(sourceSnapshot) as Record<string, any>;

  if (unitType === 'excel') {
    const firstSheetId = clone.sheetOrder?.[0] ?? Object.keys(clone.sheets ?? {})[0];
    if (firstSheetId && clone.sheets?.[firstSheetId]) {
      const sheet = clone.sheets[firstSheetId];
      sheet.cellData = sheet.cellData ?? {};
      sheet.cellData[0] = sheet.cellData[0] ?? {};
      sheet.cellData[0][5] = { v: '智能审阅：复核通过' };
    }
    return clone as TSnapshot;
  }

  if (unitType === 'word') {
    const paras = extractDocParagraphs(clone as any);
    paras.push('智能草稿建议：核心条款与数据字段已完成一致性校验。');
    const stream = `${paras.join('\r')}\r\n`;
    clone.body = {
      ...(clone.body ?? {}),
      dataStream: stream,
      paragraphs: paras.map((_, idx) => {
        let offset = 0;
        for (let k = 0; k <= idx; k++) {
          offset += paras[k].length + (k < idx ? 1 : 0);
        }
        return { startIndex: offset };
      }),
      sectionBreaks: [{ startIndex: stream.length - 1 }],
    };
    return clone as TSnapshot;
  }

  if (unitType === 'pdf') {
    const firstPageId = clone.document?.pageOrder?.[0] ?? Object.keys(clone.document?.pages ?? {})[0];
    if (firstPageId) {
      clone.editState = clone.editState ?? { elementsByPage: {}, elementOrderByPage: {} };
      clone.editState.elementsByPage[firstPageId] = clone.editState.elementsByPage[firstPageId] ?? {};
      clone.editState.elementOrderByPage[firstPageId] =
        clone.editState.elementOrderByPage[firstPageId] ?? [];
      const elId = 'el-worktree-audit';
      clone.editState.elementsByPage[firstPageId][elId] = {
        id: elId,
        type: 'text',
        content: '智能版式校对：页眉与签章定位已核准',
        transform: { left: 36, top: 36, width: 220, height: 26 },
      };
      if (!clone.editState.elementOrderByPage[firstPageId].includes(elId)) {
        clone.editState.elementOrderByPage[firstPageId].push(elId);
      }
    }
    return clone as TSnapshot;
  }

  if (unitType === 'bases') {
    const tblId = clone.activeTableId ?? clone.tableOrder?.[0] ?? Object.keys(clone.tables ?? {})[0];
    const tbl = tblId ? clone.tables?.[tblId] : undefined;
    if (tbl) {
      tbl.records = tbl.records ?? {};
      tbl.recordOrder = tbl.recordOrder ?? [];
      const recId = 'rec_worktree_draft';
      const primaryFid = tbl.primaryFieldId ?? tbl.fieldOrder?.[0];
      tbl.records[recId] = {
        id: recId,
        autoNumber: (tbl.nextAutoNumber ?? tbl.recordOrder.length + 1),
        createdTime: '2026-03-25 10:00:00',
        lastModifiedTime: '2026-03-25 10:00:00',
        cells: primaryFid ? { [primaryFid]: '智能排期巡检新增记录' } : {},
      };
      if (!tbl.recordOrder.includes(recId)) {
        tbl.recordOrder.push(recId);
      }
    }
    return clone as TSnapshot;
  }

  if (unitType === 'slides') {
    const slideId = clone.activeSlideId ?? clone.slideOrder?.[0] ?? Object.keys(clone.slides ?? {})[0];
    const slide = slideId ? clone.slides?.[slideId] : undefined;
    if (slide) {
      slide.elements = slide.elements ?? {};
      slide.elementOrder = slide.elementOrder ?? [];
      const elId = 'el-slide-draft-note';
      slide.elements[elId] = {
        id: elId,
        type: 'shape',
        name: '智能提炼要点卡',
        shapeType: 'roundRect',
        x: 620,
        y: 36,
        width: 280,
        height: 44,
        fillColor: '#eff6ff',
        strokeColor: '#2563eb',
        strokeWidth: 1.5,
        cornerRadius: 10,
        text: '智能摘要：关键增长指标达成率 108%',
        textColor: '#1e3a8a',
        fontSize: 13,
        fontWeight: 'bold',
      };
      if (!slide.elementOrder.includes(elId)) {
        slide.elementOrder.push(elId);
      }
    }
    return clone as TSnapshot;
  }

  if (unitType === 'boards') {
    clone.elements = clone.elements ?? {};
    clone.elementOrder = clone.elementOrder ?? [];
    const frameId = 'frame-worktree-draft';
    clone.elements[frameId] = {
      id: frameId,
      type: 'frame',
      title: '智能评审治理分区',
      backgroundColor: 'rgba(239, 246, 255, 0.45)',
      strokeColor: '#3b82f6',
      x: 88,
      y: 84,
      width: 320,
      height: 220,
    };
    if (!clone.elementOrder.includes(frameId)) {
      clone.elementOrder.push(frameId);
    }
    const stickyId = 'sticky-worktree-draft';
    clone.elements[stickyId] = {
      id: stickyId,
      type: 'sticky',
      text: '智能架构评审：核心链路容灾策略核验通过',
      color: 'green',
      author: '智能助手',
      votes: [],
      frameId,
      x: 120,
      y: 120,
      width: 196,
      height: 140,
    };
    if (!clone.elementOrder.includes(stickyId)) {
      clone.elementOrder.push(stickyId);
    }
    return createDefaultBoardUnitData(clone) as unknown as TSnapshot;
  }

  return clone as TSnapshot;
}

export interface IWorktreeReviewDrawerViewProps {
  unitType: DesignerType;
  state: IWorktreeReviewDrawerState<any>;
  onOpen(): void;
  onClose(): void;
  onCreateBranch(): void;
  onGenerateDraft(): void;
  onSwitchPreview(mode: WorktreePreviewMode): void;
  onToggleEntry(key: string, accepted: boolean): void;
  onChangeConflictStrategy(strategy: 'ours' | 'theirs'): void;
  onMergeSelected(): void;
  onDiscardDraft(): void;
}

export const WorktreeReviewDrawerView: React.FC<IWorktreeReviewDrawerViewProps> = ({
  state,
  onOpen,
  onClose,
  onCreateBranch,
  onGenerateDraft,
  onSwitchPreview,
  onToggleEntry,
  onChangeConflictStrategy,
  onMergeSelected,
  onDiscardDraft,
}) => {
  const acceptedSet = new Set(state.acceptedKeys);
  const diffCount = state.diffEntries.length;

  const renderBadgeMeta = (changeType: IUnitDiffEntry['changeType']) => {
    if (changeType === 'added') {
      return {
        label: '新增',
        bg: '#ecfdf5',
        border: '#a7f3d0',
        badgeBg: '#059669',
      };
    }
    if (changeType === 'removed') {
      return {
        label: '删除',
        bg: '#fef2f2',
        border: '#fecaca',
        badgeBg: '#dc2626',
      };
    }
    return {
      label: '修改',
      bg: '#fffbeb',
      border: '#fde68a',
      badgeBg: '#d97706',
    };
  };

  return (
    <div
      data-yudao-worktree-ui="container"
      style={{
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
      }}
    >
      <button
        type="button"
        data-yudao-worktree-pill="trigger"
        onClick={state.open ? onClose : onOpen}
        style={{
          position: 'absolute',
          right: 16,
          bottom: 36,
          zIndex: 120,
          display: 'inline-flex',
          alignItems: 'center',
          gap: 6,
          padding: '7px 13px',
          borderRadius: 999,
          border: '1px solid #cbd5e1',
          background: '#ffffff',
          color: '#0f172a',
          fontSize: 12,
          fontWeight: 600,
          cursor: 'pointer',
          boxShadow: '0 4px 14px rgba(15, 23, 42, 0.12)',
        }}
      >
        <svg
          width="14"
          height="14"
          viewBox="0 0 16 16"
          fill="none"
          stroke="#2563eb"
          strokeWidth="1.6"
          strokeLinecap="round"
          strokeLinejoin="round"
          aria-hidden="true"
        >
          <circle cx="4" cy="4" r="2" />
          <circle cx="4" cy="12" r="2" />
          <circle cx="12" cy="6" r="2" />
          <path d="M4 6v4" />
          <path d="M6 12c3.5 0 6-1.5 6-4" />
        </svg>
        <span>分支审阅</span>
        {diffCount > 0 && (
          <span
            style={{
              padding: '1px 6px',
              borderRadius: 999,
              background: '#2563eb',
              color: '#ffffff',
              fontSize: 11,
              lineHeight: '16px',
            }}
          >
            {diffCount}
          </span>
        )}
      </button>

      {state.open && (
        <aside
          data-yudao-worktree-drawer="panel"
          style={{
            position: 'absolute',
            top: 0,
            right: 0,
            bottom: 0,
            width: 384,
            maxWidth: '92vw',
            zIndex: 130,
            display: 'flex',
            flexDirection: 'column',
            background: '#ffffff',
            borderLeft: '1px solid #e2e8f0',
            boxShadow: '-8px 0 28px rgba(15, 23, 42, 0.14)',
            color: '#0f172a',
          }}
        >
          <div
            style={{
              padding: '12px 16px',
              borderBottom: '1px solid #e2e8f0',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              background: '#f8fafc',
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
                <circle cx="4" cy="4" r="2" />
                <circle cx="4" cy="12" r="2" />
                <circle cx="12" cy="6" r="2" />
                <path d="M4 6v4" />
                <path d="M6 12c3.5 0 6-1.5 6-4" />
              </svg>
              <strong style={{ fontSize: 13 }}>智能草稿工作树与可视化变更审阅</strong>
            </div>
            <button
              type="button"
              aria-label="关闭审阅抽屉"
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
          </div>

          <div
            style={{
              padding: '10px 16px',
              borderBottom: '1px solid #f1f5f9',
              display: 'flex',
              flexDirection: 'column',
              gap: 8,
            }}
          >
            <div style={{ display: 'flex', gap: 8 }}>
              <button
                type="button"
                onClick={onCreateBranch}
                disabled={state.busy}
                style={{
                  flex: 1,
                  padding: '6px 10px',
                  borderRadius: 6,
                  border: '1px solid #cbd5e1',
                  background: '#ffffff',
                  color: '#0f172a',
                  fontSize: 12,
                  fontWeight: 500,
                  cursor: 'pointer',
                }}
              >
                新建草稿分支
              </button>
              <button
                type="button"
                onClick={onGenerateDraft}
                disabled={state.busy}
                style={{
                  flex: 1,
                  padding: '6px 10px',
                  borderRadius: 6,
                  border: '1px solid #2563eb',
                  background: '#eff6ff',
                  color: '#1d4ed8',
                  fontSize: 12,
                  fontWeight: 600,
                  cursor: 'pointer',
                }}
              >
                智能生成草稿
              </button>
            </div>

            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 8,
              }}
            >
              <div
                style={{
                  display: 'inline-flex',
                  borderRadius: 6,
                  border: '1px solid #e2e8f0',
                  overflow: 'hidden',
                }}
              >
                <button
                  type="button"
                  onClick={() => onSwitchPreview('trunk')}
                  style={{
                    padding: '4px 10px',
                    border: 'none',
                    fontSize: 12,
                    cursor: 'pointer',
                    background: state.previewMode === 'trunk' ? '#1e293b' : '#ffffff',
                    color: state.previewMode === 'trunk' ? '#ffffff' : '#475569',
                  }}
                >
                  主干视图
                </button>
                <button
                  type="button"
                  onClick={() => onSwitchPreview('draft')}
                  disabled={!state.activeWorktree}
                  style={{
                    padding: '4px 10px',
                    border: 'none',
                    fontSize: 12,
                    cursor: state.activeWorktree ? 'pointer' : 'not-allowed',
                    background: state.previewMode === 'draft' ? '#2563eb' : '#ffffff',
                    color: state.previewMode === 'draft' ? '#ffffff' : '#475569',
                  }}
                >
                  草稿预览
                </button>
              </div>

              <label
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: 4,
                  fontSize: 11,
                  color: '#475569',
                }}
              >
                <span>冲突策略:</span>
                <select
                  value={state.conflictStrategy}
                  onChange={(e) =>
                    onChangeConflictStrategy(e.target.value as 'ours' | 'theirs')
                  }
                  style={{
                    padding: '3px 6px',
                    borderRadius: 4,
                    border: '1px solid #cbd5e1',
                    fontSize: 11,
                    background: '#ffffff',
                    color: '#0f172a',
                  }}
                >
                  <option value="ours">保留草稿</option>
                  <option value="theirs">保留主干</option>
                </select>
              </label>
            </div>

            {state.statusMessage && (
              <div
                style={{
                  padding: '5px 8px',
                  borderRadius: 6,
                  background: '#f1f5f9',
                  color: '#334155',
                  fontSize: 11,
                }}
              >
                {state.statusMessage}
              </div>
            )}
          </div>

          <div
            style={{
              flex: 1,
              overflowY: 'auto',
              padding: '12px 16px',
              display: 'flex',
              flexDirection: 'column',
              gap: 10,
            }}
          >
            {!state.activeWorktree ? (
              <div
                style={{
                  padding: '28px 14px',
                  textAlign: 'center',
                  color: '#64748b',
                  fontSize: 12,
                  border: '1px dashed #cbd5e1',
                  borderRadius: 8,
                }}
              >
                当前暂无活动草稿分支，点击上方「新建草稿分支」或「智能生成草稿」开始隔离审阅。
              </div>
            ) : state.diffEntries.length === 0 ? (
              <div
                style={{
                  padding: '24px 14px',
                  textAlign: 'center',
                  color: '#64748b',
                  fontSize: 12,
                  border: '1px dashed #cbd5e1',
                  borderRadius: 8,
                }}
              >
                草稿分支（{state.activeWorktree.id}）与基线尚无结构化差异。
              </div>
            ) : (
              state.diffEntries.map((entry) => {
                const meta = renderBadgeMeta(entry.changeType);
                const checked = acceptedSet.has(entry.key);
                return (
                  <div
                    key={entry.key}
                    data-diff-key={entry.key}
                    style={{
                      padding: '10px 12px',
                      borderRadius: 8,
                      border: `1px solid ${meta.border}`,
                      background: meta.bg,
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 6,
                    }}
                  >
                    <div
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 8,
                      }}
                    >
                      <label
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: 6,
                          fontSize: 12,
                          fontWeight: 600,
                          cursor: 'pointer',
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={(e) => onToggleEntry(entry.key, e.target.checked)}
                        />
                        <span
                          style={{
                            padding: '1px 6px',
                            borderRadius: 4,
                            background: meta.badgeBg,
                            color: '#ffffff',
                            fontSize: 11,
                          }}
                        >
                          {meta.label}
                        </span>
                        <span>{formatDiffLocationLabel(entry)}</span>
                      </label>

                      <div style={{ display: 'inline-flex', gap: 4 }}>
                        <button
                          type="button"
                          onClick={() => onToggleEntry(entry.key, true)}
                          style={{
                            padding: '2px 7px',
                            borderRadius: 4,
                            border: '1px solid #059669',
                            background: checked ? '#059669' : '#ffffff',
                            color: checked ? '#ffffff' : '#059669',
                            fontSize: 11,
                            cursor: 'pointer',
                          }}
                        >
                          采纳
                        </button>
                        <button
                          type="button"
                          onClick={() => onToggleEntry(entry.key, false)}
                          style={{
                            padding: '2px 7px',
                            borderRadius: 4,
                            border: '1px solid #94a3b8',
                            background: !checked ? '#475569' : '#ffffff',
                            color: !checked ? '#ffffff' : '#475569',
                            fontSize: 11,
                            cursor: 'pointer',
                          }}
                        >
                          退回
                        </button>
                      </div>
                    </div>

                    <div
                      style={{
                        fontSize: 11,
                        color: '#334155',
                        background: 'rgba(255, 255, 255, 0.72)',
                        padding: '5px 8px',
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

          <div
            style={{
              padding: '10px 16px',
              borderTop: '1px solid #e2e8f0',
              background: '#f8fafc',
              display: 'flex',
              justifyContent: 'space-between',
              gap: 8,
            }}
          >
            <button
              type="button"
              onClick={onDiscardDraft}
              disabled={!state.activeWorktree || state.busy}
              style={{
                padding: '7px 12px',
                borderRadius: 6,
                border: '1px solid #fecaca',
                background: '#fef2f2',
                color: '#dc2626',
                fontSize: 12,
                fontWeight: 500,
                cursor: state.activeWorktree ? 'pointer' : 'not-allowed',
              }}
            >
              丢弃草稿
            </button>
            <button
              type="button"
              onClick={onMergeSelected}
              disabled={!state.activeWorktree || state.acceptedKeys.length === 0 || state.busy}
              style={{
                flex: 1,
                padding: '7px 14px',
                borderRadius: 6,
                border: 'none',
                background:
                  state.activeWorktree && state.acceptedKeys.length > 0 ? '#2563eb' : '#94a3b8',
                color: '#ffffff',
                fontSize: 12,
                fontWeight: 600,
                cursor:
                  state.activeWorktree && state.acceptedKeys.length > 0 ? 'pointer' : 'not-allowed',
              }}
            >
              合并已选变更 ({state.acceptedKeys.length})
            </button>
          </div>
        </aside>
      )}
    </div>
  );
};

/**
 * Mounts a non-intrusive floating pill (`分支审阅`) and slide-out visual diff review drawer
 * onto `container`, wired directly to any of the 6 `IDesignerHandle` engines.
 */
export function mountWorktreeReviewDrawer<TSnapshot = unknown>(
  container: HTMLElement,
  handle: IDesignerHandle<TSnapshot>,
  options: IMountWorktreeReviewOptions<TSnapshot> = {}
): IWorktreeReviewDrawerHandle<TSnapshot> {
  const manager = options.manager ?? createWorktreeManager();
  const author = options.author ?? 'reviewer';

  let open = Boolean(options.defaultOpen);
  let previewMode: WorktreePreviewMode = 'trunk';
  let conflictStrategy: 'ours' | 'theirs' = 'ours';
  let activeWorktreeId: string | null = null;
  let savedTrunkSnapshot: TSnapshot | null = null;
  let acceptedKeys = new Set<string>();
  let busy = false;
  let statusMessage: string | null = null;
  let disposed = false;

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
    created.setAttribute('data-yudao-worktree-host', 'true');
    container.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const getActiveWorktree = (): IWorktreeRecord<TSnapshot> | null => {
    if (!activeWorktreeId) return null;
    try {
      return manager.getWorktree<TSnapshot>(activeWorktreeId);
    } catch {
      return null;
    }
  };

  const getLiveTrunkSnapshot = (): TSnapshot => {
    if (previewMode === 'draft' && savedTrunkSnapshot !== null) {
      return deepCloneSnapshot(savedTrunkSnapshot);
    }
    return deepCloneSnapshot(handle.getSnapshot());
  };

  const computeState = (): IWorktreeReviewDrawerState<TSnapshot> => {
    const wt = getActiveWorktree();
    if (!wt || wt.status === 'merged' || wt.status === 'discarded') {
      return {
        open,
        previewMode,
        conflictStrategy,
        activeWorktree: null,
        diffEntries: [],
        acceptedKeys: [],
        conflicts: [],
        busy,
        statusMessage,
      };
    }

    const diff = compareUnitSnapshots(handle.type, wt.baselineSnapshot, wt.draftSnapshot);
    const trunkSnap = getLiveTrunkSnapshot();
    const evalRes = manager.evaluateUnitMerge<TSnapshot>(wt.id, trunkSnap);
    const validAccepted = diff.entries
      .map((e) => e.key)
      .filter((k) => acceptedKeys.has(k));

    return {
      open,
      previewMode,
      conflictStrategy,
      activeWorktree: wt,
      diffEntries: diff.entries,
      acceptedKeys: validAccepted,
      conflicts: evalRes.conflicts,
      busy,
      statusMessage,
    };
  };

  const buildElement = (): React.ReactElement => {
    const state = computeState();
    return (
      <WorktreeReviewDrawerView
        unitType={handle.type}
        state={state}
        onOpen={() => controller.open()}
        onClose={() => controller.close()}
        onCreateBranch={() => {
          controller.createBranch();
        }}
        onGenerateDraft={() => {
          void controller.generateSampleDraft();
        }}
        onSwitchPreview={(mode) => {
          void controller.switchPreviewMode(mode);
        }}
        onToggleEntry={(key, isAccepted) => {
          if (isAccepted) controller.acceptEntry(key);
          else controller.rejectEntry(key);
        }}
        onChangeConflictStrategy={(strategy) => {
          controller.setConflictStrategy(strategy);
        }}
        onMergeSelected={() => {
          void controller.mergeSelected();
        }}
        onDiscardDraft={() => {
          void controller.discardDraft();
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

  const createBranch = (summary = '新建草稿分支'): IWorktreeRecord<TSnapshot> => {
    const baseline = getLiveTrunkSnapshot();
    const wt = manager.createWorktree<TSnapshot>({
      unitId: handle.unitId,
      unitType: handle.type,
      baselineSnapshot: baseline,
      author,
    });
    activeWorktreeId = wt.id;
    acceptedKeys = new Set<string>();
    statusMessage = `${summary} (${wt.id})`;
    rerender();
    return wt;
  };

  const commitDraftSnapshot = (
    nextSnapshot: TSnapshot,
    summary = '提交草稿变更'
  ): IWorktreeRecord<TSnapshot> => {
    let wt = getActiveWorktree();
    if (!wt || wt.status !== 'draft') {
      wt = createBranch();
    }
    const updated = manager.commit<TSnapshot>(wt.id, nextSnapshot, summary, author);
    const diff = compareUnitSnapshots(handle.type, updated.baselineSnapshot, updated.draftSnapshot);
    acceptedKeys = new Set(diff.entries.map((e) => e.key));
    statusMessage = `已记录 ${diff.entries.length} 项草稿变更`;
    rerender();
    return updated;
  };

  const controller: IWorktreeReviewDrawerHandle<TSnapshot> = {
    open() {
      open = true;
      rerender();
    },

    close() {
      open = false;
      rerender();
    },

    isOpen: () => open,

    createBranch,

    commitDraftSnapshot,

    async generateSampleDraft(): Promise<IWorktreeRecord<TSnapshot>> {
      busy = true;
      rerender();
      try {
        let wt = getActiveWorktree();
        if (!wt || wt.status !== 'draft') {
          wt = createBranch('智能草稿分支');
        }
        const currentDraft = wt.draftSnapshot;
        const generated = options.onGenerateAiDraft
          ? await options.onGenerateAiDraft({
              unitType: handle.type,
              baselineSnapshot: wt.baselineSnapshot,
              currentSnapshot: currentDraft,
            })
          : buildSmartSampleDraftSnapshot<TSnapshot>(handle.type, currentDraft);
        return commitDraftSnapshot(generated, '智能生成草稿修订');
      } finally {
        busy = false;
        rerender();
      }
    },

    async switchPreviewMode(nextMode: WorktreePreviewMode): Promise<void> {
      if (nextMode === previewMode) return;
      const wt = getActiveWorktree();
      if (nextMode === 'draft') {
        if (!wt) return;
        savedTrunkSnapshot = deepCloneSnapshot(handle.getSnapshot());
        previewMode = 'draft';
        await handle.loadSnapshot(deepCloneSnapshot(wt.draftSnapshot));
      } else {
        previewMode = 'trunk';
        if (savedTrunkSnapshot !== null) {
          const restore = savedTrunkSnapshot;
          savedTrunkSnapshot = null;
          await handle.loadSnapshot(restore);
        }
      }
      rerender();
    },

    setAcceptedKeys(keys: Iterable<string>) {
      acceptedKeys = new Set(keys);
      rerender();
    },

    acceptEntry(key: string) {
      acceptedKeys.add(key);
      rerender();
    },

    rejectEntry(key: string) {
      acceptedKeys.delete(key);
      rerender();
    },

    setConflictStrategy(strategy: 'ours' | 'theirs') {
      conflictStrategy = strategy;
      rerender();
    },

    async mergeSelected(): Promise<IWorktreeMergeResult<TSnapshot>> {
      const wt = getActiveWorktree();
      if (!wt) {
        throw new Error('No active worktree branch to merge.');
      }
      busy = true;
      rerender();
      try {
        const trunkSnap = getLiveTrunkSnapshot();
        const selectiveDraft = applySelectedDiffEntries<TSnapshot>(
          wt.baselineSnapshot,
          wt.draftSnapshot,
          acceptedKeys,
          handle.type
        );

        // Merge via an ephemeral selective worktree so only accepted keys apply onto trunk
        const selectiveWt = manager.createWorktree<TSnapshot>({
          unitId: handle.unitId,
          unitType: handle.type,
          baselineSnapshot: wt.baselineSnapshot,
          author,
        });
        manager.commit(selectiveWt.id, selectiveDraft, 'Selective review subset', author);
        const mergeRes = manager.mergeWorktree<TSnapshot>(selectiveWt.id, trunkSnap, {
          conflictStrategy,
        });

        // Also mark primary branch merged
        manager.discardWorktree(wt.id);
        activeWorktreeId = null;
        previewMode = 'trunk';
        savedTrunkSnapshot = null;
        acceptedKeys.clear();

        await handle.loadSnapshot(deepCloneSnapshot(mergeRes.mergedSnapshot));
        statusMessage = `已成功合并 ${mergeRes.appliedChanges.length} 项变更至主干`;
        options.onMerged?.(mergeRes);
        return mergeRes;
      } finally {
        busy = false;
        rerender();
      }
    },

    async discardDraft(): Promise<void> {
      const wt = getActiveWorktree();
      if (wt && wt.status !== 'merged' && wt.status !== 'discarded') {
        manager.discardWorktree(wt.id);
      }
      activeWorktreeId = null;
      acceptedKeys.clear();
      if (previewMode === 'draft' && savedTrunkSnapshot !== null) {
        const restore = savedTrunkSnapshot;
        savedTrunkSnapshot = null;
        previewMode = 'trunk';
        await handle.loadSnapshot(restore);
      } else {
        previewMode = 'trunk';
        savedTrunkSnapshot = null;
      }
      statusMessage = '已丢弃草稿分支';
      rerender();
    },

    getState: () => computeState(),
    getElement: () => buildElement(),
    getManager: () => manager,

    dispose() {
      if (disposed) return;
      disposed = true;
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
  return controller;
}
