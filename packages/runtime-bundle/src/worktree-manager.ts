import type {
  IDocumentBody,
  IDocumentData,
  IWorkbookData,
  IWorksheetData,
} from '@univerjs/core';
import type {
  IBaseField,
  IBaseRecord,
  IBaseTable,
  IBaseUnitData,
} from '@yudaocode/univer-bases';
import type {
  IBoardCommentPin,
  IBoardElement,
  IBoardFrameElement,
  IBoardUnitData,
} from '@yudaocode/univer-boards';
import { spliceDocumentBodySpan } from '@yudaocode/univer-docs';
import type {
  IPdfAttachment,
  IPdfLayer,
  IPdfNativeTextSpan,
  IPdfPage,
  IPdfPageElement,
  IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import { cellCoordsToA1 } from '@yudaocode/univer-sheets';
import type {
  ISlideElement,
  ISlidePage,
  ISlideUnitData,
} from '@yudaocode/univer-slides';
import {
  canonicalJson,
  compareUnitSnapshots,
  deepCloneSnapshot,
  extractDocParagraphs,
  extractSheetCellDisplayValue,
  isSheetCellNonEmpty,
  normalizeComparableCell,
  type IUnitDiffEntry,
  type IUnitDiffLocation,
  type UnitDiffTargetType,
} from './history-compare';
import type { DesignerType } from './types';

export type WorktreeStatus = 'draft' | 'ready' | 'merged' | 'partially-merged' | 'discarded';
export type WorktreeConflictStrategy = 'fail' | 'ours' | 'theirs';

export interface IWorktreeCommitRecord {
  revision: number;
  unitId?: string;
  summary: string;
  author: string;
  timestamp: string;
  changeset: IUnitDiffEntry[];
}

export interface IWorktreeUnitState<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  baselineRevision: number;
  draftHeadRevision: number;
  readyHeadRevision: number | null;
  baselineSnapshot: TSnapshot;
  draftSnapshot: TSnapshot;
  readySnapshot: TSnapshot | null;
  mergedSnapshot: TSnapshot | null;
  commits: IWorktreeCommitRecord[];
}

export interface IWorktreeRecord<TSnapshot = unknown> {
  id: string;
  unitId: string;
  unitType: DesignerType;
  unitIds: string[];
  units: Record<string, IWorktreeUnitState>;
  author: string;
  status: WorktreeStatus;
  baselineRevision: number;
  draftHeadRevision: number;
  readyHeadRevision: number | null;
  baselineSnapshot: TSnapshot;
  draftSnapshot: TSnapshot;
  readySnapshot: TSnapshot | null;
  mergedSnapshot: TSnapshot | null;
  commits: IWorktreeCommitRecord[];
  createdAt: string;
  updatedAt: string;
}

export interface IWorktreeUnitInit<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  baselineSnapshot: TSnapshot;
  baselineRevision?: number;
}

export interface ICreateSingleUnitWorktreeOptions<TSnapshot = unknown> {
  id?: string;
  unitId: string;
  unitType: DesignerType;
  baselineSnapshot: TSnapshot;
  baselineRevision?: number;
  author?: string;
}

export interface ICreateMultiUnitWorktreeOptions {
  id?: string;
  units:
    | IWorktreeUnitInit[]
    | Record<
        string,
        {
          unitType: DesignerType;
          baselineSnapshot: unknown;
          baselineRevision?: number;
        }
      >;
  author?: string;
}

export type ICreateWorktreeOptions<TSnapshot = unknown> =
  | ICreateSingleUnitWorktreeOptions<TSnapshot>
  | ICreateMultiUnitWorktreeOptions;

export interface IWorktreeMergeConflict {
  key: string;
  unitId?: string;
  unitType: DesignerType;
  targetType: UnitDiffTargetType;
  location: IUnitDiffLocation;
  baselineValue: unknown;
  draftValue: unknown;
  trunkValue: unknown;
  message: string;
}

export interface IWorktreeMergeEvaluation<TSnapshot = unknown> {
  worktreeId: string;
  unitId: string;
  unitType: DesignerType;
  canAutoMerge: boolean;
  mergedPreview: TSnapshot;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
}

export interface IWorktreeMultiUnitMergeEvaluation {
  worktreeId: string;
  canAutoMerge: boolean;
  unitIds: string[];
  unitEvaluations: Record<string, IWorktreeMergeEvaluation>;
  conflicts: IWorktreeMergeConflict[];
}

export interface IWorktreeMergeOptions {
  conflictStrategy?: WorktreeConflictStrategy;
}

export interface IWorktreeMergeResult<TSnapshot = unknown> {
  merged: boolean;
  partiallyMerged?: boolean;
  status: WorktreeStatus;
  mergedSnapshot: TSnapshot;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
  resolvedStrategy?: WorktreeConflictStrategy;
  mergedUnitIds?: string[];
  failedUnitId?: string;
  unitResults?: Record<string, IWorktreeMergeResult>;
  mergedSnapshotsByUnitId?: Record<string, unknown>;
}

export interface IWorktreeManager {
  createWorktree<TSnapshot = unknown>(
    options: ICreateWorktreeOptions<TSnapshot>
  ): IWorktreeRecord<TSnapshot>;
  addUnitToWorktree<TSnapshot = unknown>(
    worktreeId: string,
    unitInit: IWorktreeUnitInit<TSnapshot>
  ): IWorktreeRecord;
  getWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  listWorktrees(unitId?: string): IWorktreeRecord[];
  commit<TSnapshot = unknown>(
    worktreeId: string,
    nextSnapshot: TSnapshot,
    summary?: string,
    author?: string
  ): IWorktreeRecord<TSnapshot>;
  commitUnit<TSnapshot = unknown>(
    worktreeId: string,
    unitId: string,
    nextSnapshot: TSnapshot,
    summary?: string,
    author?: string
  ): IWorktreeRecord;
  markReady<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  reopenWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  discardWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  evaluateUnitMerge<TSnapshot = unknown>(
    worktreeId: string,
    latestTrunkSnapshot: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot>;
  evaluateUnitMerge<TSnapshot = unknown>(
    worktreeId: string,
    unitId: string,
    latestTrunkSnapshot: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot>;
  evaluateWorktreeMerge(
    worktreeId: string,
    trunkSnapshotsByUnitId: Record<string, unknown>
  ): IWorktreeMultiUnitMergeEvaluation;
  mergeWorktree<TSnapshot = unknown>(
    worktreeId: string,
    latestTrunkSnapshot: TSnapshot,
    options?: IWorktreeMergeOptions
  ): IWorktreeMergeResult<TSnapshot>;
}

function mergeExcelThreeWay(
  baseline: Partial<IWorkbookData>,
  draft: Partial<IWorkbookData>,
  trunk: Partial<IWorkbookData>,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: Partial<IWorkbookData>;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  const merged = deepCloneSnapshot(trunk ?? {});
  merged.sheets = merged.sheets ?? {};
  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  const baseSheets = baseline?.sheets ?? {};
  const draftSheets = draft?.sheets ?? {};
  const trunkSheets = trunk?.sheets ?? {};

  const allSheetIds = Array.from(
    new Set([
      ...(baseline?.sheetOrder ?? []),
      ...Object.keys(baseSheets),
      ...(draft?.sheetOrder ?? []),
      ...Object.keys(draftSheets),
      ...(trunk?.sheetOrder ?? []),
      ...Object.keys(trunkSheets),
    ])
  );

  const ensureDraftStyleCopied = (styleRef: unknown) => {
    if (typeof styleRef === 'string' && draft?.styles?.[styleRef]) {
      merged.styles = merged.styles ?? {};
      if (!merged.styles[styleRef]) {
        merged.styles[styleRef] = deepCloneSnapshot(draft.styles[styleRef]);
      }
    }
  };

  for (const sheetId of allSheetIds) {
    const bSheet = baseSheets[sheetId];
    const dSheet = draftSheets[sheetId];
    const tSheet = trunkSheets[sheetId];
    const sheetName = dSheet?.name ?? tSheet?.name ?? bSheet?.name ?? sheetId;

    // Sheet added in draft
    if (!bSheet && dSheet) {
      if (!tSheet) {
        merged.sheets[sheetId] = deepCloneSnapshot(dSheet);
        if (merged.sheetOrder && !merged.sheetOrder.includes(sheetId)) {
          merged.sheetOrder.push(sheetId);
        }
        appliedChanges.push({
          key: `sheet:${sheetId}`,
          unitType: 'excel',
          targetType: 'sheet-meta',
          changeType: 'added',
          color: 'green',
          location: { sheetId, sheetName },
          beforeValue: null,
          afterValue: sheetName,
          description: `Added worksheet "${sheetName}" from draft`,
        });
      } else if (canonicalJson(dSheet) !== canonicalJson(tSheet)) {
        conflicts.push({
          key: `sheet:${sheetId}`,
          unitType: 'excel',
          targetType: 'sheet-meta',
          location: { sheetId, sheetName },
          baselineValue: null,
          draftValue: dSheet.name ?? sheetId,
          trunkValue: tSheet.name ?? sheetId,
          message: `Worksheet "${sheetId}" was concurrently added with different contents in draft and trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.sheets[sheetId] = deepCloneSnapshot(dSheet);
        }
      }
      continue;
    }

    // Sheet removed in draft
    if (bSheet && !dSheet) {
      if (!tSheet) {
        continue;
      }
      const trunkSheetDiff = compareUnitSnapshots(
        'excel',
        { sheets: { [sheetId]: bSheet } },
        { sheets: { [sheetId]: tSheet } }
      );
      if (trunkSheetDiff.entries.length === 0) {
        delete merged.sheets[sheetId];
        if (merged.sheetOrder) {
          merged.sheetOrder = merged.sheetOrder.filter((id) => id !== sheetId);
        }
        appliedChanges.push({
          key: `sheet:${sheetId}`,
          unitType: 'excel',
          targetType: 'sheet-meta',
          changeType: 'removed',
          color: 'red',
          location: { sheetId, sheetName },
          beforeValue: sheetName,
          afterValue: null,
          description: `Removed worksheet "${sheetName}" from draft`,
        });
      } else {
        conflicts.push({
          key: `sheet:${sheetId}`,
          unitType: 'excel',
          targetType: 'sheet-meta',
          location: { sheetId, sheetName },
          baselineValue: sheetName,
          draftValue: null,
          trunkValue: tSheet.name ?? sheetId,
          message: `Worksheet "${sheetName}" was removed in draft while modified in trunk.`,
        });
        if (conflictWinner === 'ours') {
          delete merged.sheets[sheetId];
          if (merged.sheetOrder) {
            merged.sheetOrder = merged.sheetOrder.filter((id) => id !== sheetId);
          }
        }
      }
      continue;
    }

    if (!dSheet || !tSheet) {
      continue;
    }

    const mergedSheet = (merged.sheets[sheetId] ?? {}) as Partial<IWorksheetData>;
    merged.sheets[sheetId] = mergedSheet;
    mergedSheet.cellData = mergedSheet.cellData ?? {};

    const bCells = bSheet?.cellData ?? {};
    const dCells = dSheet.cellData ?? {};
    const tCells = tSheet.cellData ?? {};

    const rows = Array.from(
      new Set([
        ...Object.keys(bCells).map(Number),
        ...Object.keys(dCells).map(Number),
        ...Object.keys(tCells).map(Number),
      ])
    )
      .filter((n) => Number.isFinite(n))
      .sort((a, b) => a - b);

    for (const r of rows) {
      const bRow = bCells[r] ?? {};
      const dRow = dCells[r] ?? {};
      const tRow = tCells[r] ?? {};
      const cols = Array.from(
        new Set([
          ...Object.keys(bRow).map(Number),
          ...Object.keys(dRow).map(Number),
          ...Object.keys(tRow).map(Number),
        ])
      )
        .filter((n) => Number.isFinite(n))
        .sort((a, b) => a - b);

      for (const c of cols) {
        const bCell = bRow[c];
        const dCell = dRow[c];
        const tCell = tRow[c];

        const bNorm = normalizeComparableCell(baseline, bCell);
        const dNorm = normalizeComparableCell(draft, dCell);
        const tNorm = normalizeComparableCell(trunk, tCell);

        const bStr = canonicalJson(bNorm);
        const dStr = canonicalJson(dNorm);
        const tStr = canonicalJson(tNorm);

        const draftChanged = bStr !== dStr;
        const trunkChanged = bStr !== tStr;

        if (!draftChanged) {
          continue;
        }

        const cellA1 = cellCoordsToA1(r, c);

        const applyDraftCellToMerged = () => {
          mergedSheet.cellData![r] = mergedSheet.cellData![r] ?? {};
          if (!dCell || !isSheetCellNonEmpty(dCell)) {
            delete mergedSheet.cellData![r][c];
            if (Object.keys(mergedSheet.cellData![r]).length === 0) {
              delete mergedSheet.cellData![r];
            }
          } else {
            ensureDraftStyleCopied(dCell.s);
            mergedSheet.cellData![r][c] = deepCloneSnapshot(dCell);
          }

          const changeType = !bNorm ? 'added' : !dNorm ? 'removed' : 'modified';
          appliedChanges.push({
            key: `sheet:${sheetId}:cell:${r},${c}`,
            unitType: 'excel',
            targetType: 'cell',
            changeType,
            color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
            beforeValue: extractSheetCellDisplayValue(tCell),
            afterValue: extractSheetCellDisplayValue(dCell),
            description: `Applied draft ${changeType} on ${sheetName}!${cellA1}`,
          });
        };

        if (!trunkChanged) {
          applyDraftCellToMerged();
        } else if (dStr !== tStr) {
          conflicts.push({
            key: `sheet:${sheetId}:cell:${r},${c}`,
            unitType: 'excel',
            targetType: 'cell',
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
            baselineValue: extractSheetCellDisplayValue(bCell),
            draftValue: extractSheetCellDisplayValue(dCell),
            trunkValue: extractSheetCellDisplayValue(tCell),
            message: `Concurrent conflicting edit at ${sheetName}!${cellA1}.`,
          });
          if (conflictWinner === 'ours') {
            applyDraftCellToMerged();
          }
        }
      }
    }
  }

  return { mergedPreview: merged, appliedChanges, conflicts };
}

interface ICarriageParagraphSpan {
  index: number;
  start: number;
  crIndex: number;
  text: string;
}

function parseCarriageParagraphSpans(dataStream: string): ICarriageParagraphSpan[] | null {
  if (!dataStream.includes('\r')) {
    return null;
  }
  const spans: ICarriageParagraphSpan[] = [];
  let cursor = 0;
  let idx = 0;
  for (let pos = 0; pos < dataStream.length; pos++) {
    if (dataStream[pos] === '\r') {
      spans.push({
        index: idx++,
        start: cursor,
        crIndex: pos,
        text: dataStream.slice(cursor, pos),
      });
      cursor = pos + 1;
    }
  }
  return spans;
}

function applyParagraphEditsToDocSnapshot(
  trunkDoc: Partial<IDocumentData>,
  edits: Array<{ index: number; nextText: string | undefined }>
): Partial<IDocumentData> {
  const merged = deepCloneSnapshot(trunkDoc ?? {});
  if (edits.length === 0) return merged;

  const currentBody: IDocumentBody = merged.body ?? { dataStream: '\r\n' };
  const spans = parseCarriageParagraphSpans(currentBody.dataStream ?? '');

  if (spans && Array.isArray(currentBody.paragraphs)) {
    let body = currentBody;
    const existingEdits = edits
      .filter((e) => e.index < spans.length)
      .sort((a, b) => b.index - a.index);
    const appendedEdits = edits
      .filter((e) => e.index >= spans.length && e.nextText !== undefined)
      .sort((a, b) => a.index - b.index);

    for (const edit of existingEdits) {
      const span = spans[edit.index];
      const replacement = edit.nextText === undefined ? '' : `${edit.nextText}\r`;
      body = spliceDocumentBodySpan(body, span.start, span.crIndex, replacement);
    }

    for (const append of appendedEdits) {
      const stream = body.dataStream ?? '\r\n';
      const insertPos = stream.endsWith('\n') ? stream.length - 1 : stream.length;
      if (insertPos > 0 && stream[insertPos - 1] === '\r') {
        body = spliceDocumentBodySpan(
          body,
          insertPos - 1,
          insertPos - 1,
          `\r${append.nextText}\r`
        );
      } else {
        body = {
          ...body,
          dataStream: `${stream.slice(0, insertPos)}${append.nextText}\r${stream.slice(insertPos)}`,
        };
      }
    }

    merged.body = body;
    return merged;
  }

  // Fallback for lightweight Partial<IDocumentData> fixtures without Univer paragraph index tables
  const useCrLf = (currentBody.dataStream ?? '').includes('\r');
  const paras = extractDocParagraphs(merged);
  const sortedDesc = [...edits].sort((a, b) => b.index - a.index);
  for (const edit of sortedDesc) {
    if (edit.nextText === undefined) {
      if (edit.index < paras.length) {
        paras.splice(edit.index, 1);
      }
    } else if (edit.index < paras.length) {
      paras[edit.index] = edit.nextText;
    } else {
      paras.push(edit.nextText);
    }
  }
  const nextDataStream =
    paras.length === 0
      ? useCrLf
        ? '\r\n'
        : ''
      : useCrLf
        ? `${paras.join('\r')}\r\n`
        : paras.join('\n');

  merged.body = {
    ...currentBody,
    dataStream: nextDataStream,
    ...(useCrLf
      ? {
          paragraphs: paras.map((_, idx) => {
            let offset = 0;
            for (let k = 0; k <= idx; k++) {
              offset += paras[k].length + (k < idx ? 1 : 0);
            }
            return { startIndex: offset, paragraphId: `para-${idx}` };
          }),
          sectionBreaks: [{ startIndex: nextDataStream.length - 1, sectionId: 'sec-0' }],
        }
      : {}),
  };

  return merged;
}

function mergeWordThreeWay(
  baseline: Partial<IDocumentData>,
  draft: Partial<IDocumentData>,
  trunk: Partial<IDocumentData>,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: Partial<IDocumentData>;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  let merged = deepCloneSnapshot(trunk ?? {});
  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  // Title check
  const bTitle = baseline?.title;
  const dTitle = draft?.title;
  const tTitle = trunk?.title;
  if (bTitle !== dTitle) {
    if (bTitle === tTitle) {
      merged.title = dTitle;
      appliedChanges.push({
        key: 'doc:property:title',
        unitType: 'word',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: 'title' },
        beforeValue: tTitle ?? null,
        afterValue: dTitle ?? null,
        description: 'Applied draft document title update',
      });
    } else if (dTitle !== tTitle) {
      conflicts.push({
        key: 'doc:property:title',
        unitType: 'word',
        targetType: 'property',
        location: { path: 'title' },
        baselineValue: bTitle ?? null,
        draftValue: dTitle ?? null,
        trunkValue: tTitle ?? null,
        message: 'Concurrent conflicting edit on document title.',
      });
      if (conflictWinner === 'ours') {
        merged.title = dTitle;
      }
    }
  }

  const bParas = extractDocParagraphs(baseline);
  const dParas = extractDocParagraphs(draft);
  const tParas = extractDocParagraphs(trunk);
  const maxLen = Math.max(bParas.length, dParas.length, tParas.length);
  const editsToApply: Array<{ index: number; nextText: string | undefined }> = [];

  for (let i = 0; i < maxLen; i++) {
    const bP = i < bParas.length ? bParas[i] : undefined;
    const dP = i < dParas.length ? dParas[i] : undefined;
    const tP = i < tParas.length ? tParas[i] : undefined;

    const draftChanged = bP !== dP;
    const trunkChanged = bP !== tP;

    if (!draftChanged) {
      continue;
    }

    const recordDraftParagraphEdit = () => {
      editsToApply.push({ index: i, nextText: dP });
      const changeType = bP === undefined ? 'added' : dP === undefined ? 'removed' : 'modified';
      appliedChanges.push({
        key: `doc:paragraph:${i}`,
        unitType: 'word',
        targetType: 'paragraph',
        changeType,
        color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
        location: { paragraphIndex: i },
        beforeValue: tP ?? null,
        afterValue: dP ?? null,
        description: `Applied draft ${changeType} on paragraph #${i + 1}`,
      });
    };

    if (!trunkChanged) {
      recordDraftParagraphEdit();
    } else if (dP !== tP) {
      conflicts.push({
        key: `doc:paragraph:${i}`,
        unitType: 'word',
        targetType: 'paragraph',
        location: { paragraphIndex: i },
        baselineValue: bP ?? null,
        draftValue: dP ?? null,
        trunkValue: tP ?? null,
        message: `Concurrent conflicting edit on paragraph #${i + 1}.`,
      });
      if (conflictWinner === 'ours') {
        recordDraftParagraphEdit();
      }
    }
  }

  merged = applyParagraphEditsToDocSnapshot(merged, editsToApply);
  return { mergedPreview: merged, appliedChanges, conflicts };
}

const PDF_PAGE_PROPS = ['rotation', 'cropBox', 'pageSize', 'title', 'backgroundColor'] as const;
const PDF_METADATA_MERGE_KEYS = [
  'bookmarks',
  'batesConfig',
  'headerFooterConfig',
  'watermarkConfig',
  'watermarkText',
] as const;

function hasPdfPageInSnapshot(snap: Partial<IPdfUnitData> | undefined, pageId: string): boolean {
  const pages = snap?.document?.pages;
  const order = snap?.document?.pageOrder;
  if (pages && Object.keys(pages).length > 0) {
    if (!pages[pageId]) return false;
    return !Array.isArray(order) || order.length === 0 || order.includes(pageId);
  }
  if (Array.isArray(order) && order.length > 0) {
    return order.includes(pageId);
  }
  return Boolean(snap?.editState?.elementsByPage?.[pageId]);
}

function normalizePagePropValue(prop: (typeof PDF_PAGE_PROPS)[number], val: unknown): unknown {
  if (prop === 'rotation') {
    return val ?? 0;
  }
  return val ?? null;
}

function mergePdfThreeWay(
  baseline: IPdfUnitData,
  draft: IPdfUnitData,
  trunk: IPdfUnitData,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: IPdfUnitData;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  const merged = deepCloneSnapshot(trunk);
  merged.document = merged.document ?? {
    pageSize: draft?.document?.pageSize ?? { width: 595.28, height: 841.89, preset: 'A4' },
    pages: {},
    pageOrder: [],
  };
  merged.editState = merged.editState ?? { elementsByPage: {}, elementOrderByPage: {} };

  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  // 1. Document-level pageSize & margins
  for (const docProp of ['pageSize', 'margins'] as const) {
    const bVal = baseline?.document?.[docProp] ?? null;
    const dVal = draft?.document?.[docProp] ?? null;
    const tVal = trunk?.document?.[docProp] ?? null;
    const bStr = canonicalJson(bVal);
    const dStr = canonicalJson(dVal);
    const tStr = canonicalJson(tVal);
    if (bStr !== dStr) {
      const applyDraftDocProp = () => {
        if (dVal === null) {
          delete (merged.document as unknown as Record<string, unknown>)[docProp];
        } else {
          (merged.document as unknown as Record<string, unknown>)[docProp] =
            deepCloneSnapshot(dVal);
        }
        const changeType = bVal === null ? 'added' : dVal === null ? 'removed' : 'modified';
        appliedChanges.push({
          key: `pdf:document:${docProp}`,
          unitType: 'pdf',
          targetType: 'property',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { path: `document.${docProp}` },
          beforeValue: tVal,
          afterValue: dVal,
          description: `Applied draft ${changeType} on PDF document.${docProp}`,
        });
      };

      if (bStr === tStr) {
        applyDraftDocProp();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `pdf:document:${docProp}`,
          unitType: 'pdf',
          targetType: 'property',
          location: { path: `document.${docProp}` },
          baselineValue: bVal,
          draftValue: dVal,
          trunkValue: tVal,
          message: `Concurrent conflicting edit on PDF document.${docProp}.`,
        });
        if (conflictWinner === 'ours') {
          applyDraftDocProp();
        }
      }
    }
  }

  const bByPage = baseline?.editState?.elementsByPage ?? {};
  const dByPage = draft?.editState?.elementsByPage ?? {};
  const tByPage = trunk?.editState?.elementsByPage ?? {};

  const bPages = baseline?.document?.pages ?? {};
  const dPages = draft?.document?.pages ?? {};
  const tPages = trunk?.document?.pages ?? {};

  const allPageIds = Array.from(
    new Set([
      ...(baseline?.document?.pageOrder ?? []),
      ...Object.keys(bPages),
      ...Object.keys(bByPage),
      ...(draft?.document?.pageOrder ?? []),
      ...Object.keys(dPages),
      ...Object.keys(dByPage),
      ...(trunk?.document?.pageOrder ?? []),
      ...Object.keys(tPages),
      ...Object.keys(tByPage),
    ])
  );

  const commonSurvivingPages = new Set<string>();

  // 2. Per-page lifecycle (add / delete-vs-edit / per-page properties / elements)
  for (const pageId of allPageIds) {
    const inBase = hasPdfPageInSnapshot(baseline, pageId);
    const inDraft = hasPdfPageInSnapshot(draft, pageId);
    const inTrunk = hasPdfPageInSnapshot(trunk, pageId);

    const bPage = bPages[pageId];
    const dPage = dPages[pageId];
    const tPage = tPages[pageId];

    const bEls = bByPage[pageId] ?? {};
    const dEls = dByPage[pageId] ?? {};
    const tEls = tByPage[pageId] ?? {};

    // Case A: Page added in draft
    if (!inBase && inDraft) {
      if (!inTrunk) {
        merged.document.pages[pageId] = deepCloneSnapshot(
          dPage ?? ({ id: pageId, title: pageId } as IPdfPage)
        );
        if (!merged.document.pageOrder.includes(pageId)) {
          merged.document.pageOrder.push(pageId);
        }
        merged.editState.elementsByPage[pageId] = deepCloneSnapshot(dEls);
        merged.editState.elementOrderByPage[pageId] = deepCloneSnapshot(
          draft?.editState?.elementOrderByPage?.[pageId] ?? Object.keys(dEls)
        );
        appliedChanges.push({
          key: `pdf:page:${pageId}`,
          unitType: 'pdf',
          targetType: 'pdf-page',
          changeType: 'added',
          color: 'green',
          location: { pageId },
          beforeValue: null,
          afterValue: dPage?.title ?? pageId,
          description: `Added PDF page "${pageId}" from draft`,
        });
        for (const [eid, el] of Object.entries(dEls)) {
          appliedChanges.push({
            key: `pdf:page:${pageId}:element:${eid}`,
            unitType: 'pdf',
            targetType: 'pdf-element',
            changeType: 'added',
            color: 'green',
            location: { pageId, elementId: eid },
            beforeValue: null,
            afterValue: el,
            description: `Applied draft added on PDF element "${eid}"`,
          });
        }
      } else if (
        canonicalJson(dPage ?? null) !== canonicalJson(tPage ?? null) ||
        canonicalJson(dEls) !== canonicalJson(tEls)
      ) {
        conflicts.push({
          key: `pdf:page:${pageId}`,
          unitType: 'pdf',
          targetType: 'pdf-page',
          location: { pageId },
          baselineValue: null,
          draftValue: dPage ?? pageId,
          trunkValue: tPage ?? pageId,
          message: `PDF page "${pageId}" was concurrently added with different contents in draft and trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.document.pages[pageId] = deepCloneSnapshot(
            dPage ?? ({ id: pageId, title: pageId } as IPdfPage)
          );
          merged.editState.elementsByPage[pageId] = deepCloneSnapshot(dEls);
          merged.editState.elementOrderByPage[pageId] = deepCloneSnapshot(
            draft?.editState?.elementOrderByPage?.[pageId] ?? Object.keys(dEls)
          );
        }
      }
      continue;
    }

    // Case B: Page deleted in draft
    if (inBase && !inDraft) {
      if (!inTrunk) {
        continue;
      }
      const trunkModifiedPage =
        canonicalJson(bPage ?? null) !== canonicalJson(tPage ?? null) ||
        canonicalJson(bEls) !== canonicalJson(tEls);

      const applyDraftPageDeletion = () => {
        delete merged.document.pages[pageId];
        merged.document.pageOrder = merged.document.pageOrder.filter((id) => id !== pageId);
        delete merged.editState.elementsByPage[pageId];
        delete merged.editState.elementOrderByPage[pageId];
        appliedChanges.push({
          key: `pdf:page:${pageId}`,
          unitType: 'pdf',
          targetType: 'pdf-page',
          changeType: 'removed',
          color: 'red',
          location: { pageId },
          beforeValue: tPage?.title ?? bPage?.title ?? pageId,
          afterValue: null,
          description: `Removed PDF page "${pageId}" from draft`,
        });
      };

      if (!trunkModifiedPage) {
        applyDraftPageDeletion();
      } else {
        conflicts.push({
          key: `pdf:page:${pageId}`,
          unitType: 'pdf',
          targetType: 'pdf-page',
          location: { pageId },
          baselineValue: bPage ?? pageId,
          draftValue: null,
          trunkValue: tPage ?? pageId,
          message: `PDF page "${pageId}" was deleted in draft while modified in trunk.`,
        });
        if (conflictWinner === 'ours') {
          applyDraftPageDeletion();
        }
      }
      continue;
    }

    // Case C: Page deleted in trunk while still present in draft
    if (inBase && inDraft && !inTrunk) {
      const draftModifiedPage =
        canonicalJson(bPage ?? null) !== canonicalJson(dPage ?? null) ||
        canonicalJson(bEls) !== canonicalJson(dEls);

      if (draftModifiedPage) {
        conflicts.push({
          key: `pdf:page:${pageId}`,
          unitType: 'pdf',
          targetType: 'pdf-page',
          location: { pageId },
          baselineValue: bPage ?? pageId,
          draftValue: dPage ?? pageId,
          trunkValue: null,
          message: `PDF page "${pageId}" was modified in draft while deleted in trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.document.pages[pageId] = deepCloneSnapshot(
            dPage ?? ({ id: pageId, title: pageId } as IPdfPage)
          );
          if (!merged.document.pageOrder.includes(pageId)) {
            merged.document.pageOrder.push(pageId);
          }
          merged.editState.elementsByPage[pageId] = deepCloneSnapshot(dEls);
          merged.editState.elementOrderByPage[pageId] = deepCloneSnapshot(
            draft?.editState?.elementOrderByPage?.[pageId] ?? Object.keys(dEls)
          );
          appliedChanges.push({
            key: `pdf:page:${pageId}`,
            unitType: 'pdf',
            targetType: 'pdf-page',
            changeType: 'added',
            color: 'green',
            location: { pageId },
            beforeValue: null,
            afterValue: dPage?.title ?? pageId,
            description: `Restored modified PDF page "${pageId}" from draft`,
          });
        }
      }
      continue;
    }

    if (!inDraft || !inTrunk) {
      continue;
    }

    commonSurvivingPages.add(pageId);
    if (!merged.document.pages[pageId] && (tPage || dPage || bPage)) {
      merged.document.pages[pageId] = deepCloneSnapshot(
        (tPage ?? dPage ?? bPage)!
      );
    }

    // Per-page properties: rotation, cropBox, pageSize, title, backgroundColor
    if (merged.document.pages[pageId]) {
      for (const prop of PDF_PAGE_PROPS) {
        const bVal = normalizePagePropValue(prop, bPage?.[prop]);
        const dVal = normalizePagePropValue(prop, dPage?.[prop]);
        const tVal = normalizePagePropValue(prop, tPage?.[prop]);
        const bStr = canonicalJson(bVal);
        const dStr = canonicalJson(dVal);
        const tStr = canonicalJson(tVal);

        if (bStr === dStr) continue;

        const rawDraftVal = dPage?.[prop];
        const applyDraftPageProp = () => {
          const pageTarget = merged.document.pages[pageId] as unknown as Record<string, unknown>;
          if (rawDraftVal === undefined) {
            delete pageTarget[prop];
          } else {
            pageTarget[prop] = deepCloneSnapshot(rawDraftVal);
          }
          const changeType =
            bPage?.[prop] === undefined
              ? 'added'
              : rawDraftVal === undefined
                ? 'removed'
                : 'modified';
          appliedChanges.push({
            key: `pdf:page:${pageId}:${prop}`,
            unitType: 'pdf',
            targetType: 'property',
            changeType,
            color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
            location: { pageId, path: `document.pages.${pageId}.${prop}` },
            beforeValue: tPage?.[prop] ?? null,
            afterValue: rawDraftVal ?? null,
            description: `Applied draft ${changeType} on PDF page "${pageId}" property "${prop}"`,
          });
        };

        if (bStr === tStr) {
          applyDraftPageProp();
        } else if (dStr !== tStr) {
          conflicts.push({
            key: `pdf:page:${pageId}:${prop}`,
            unitType: 'pdf',
            targetType: 'property',
            location: { pageId, path: `document.pages.${pageId}.${prop}` },
            baselineValue: bPage?.[prop] ?? null,
            draftValue: rawDraftVal ?? null,
            trunkValue: tPage?.[prop] ?? null,
            message: `Concurrent conflicting edit on PDF page "${pageId}" property "${prop}".`,
          });
          if (conflictWinner === 'ours') {
            applyDraftPageProp();
          }
        }
      }
    }

    // Per-page elements 3-way merge
    const allElIds = Array.from(
      new Set([...Object.keys(bEls), ...Object.keys(dEls), ...Object.keys(tEls)])
    );

    for (const elementId of allElIds) {
      const bEl = bEls[elementId];
      const dEl = dEls[elementId];
      const tEl = tEls[elementId];

      const bStr = canonicalJson(bEl ?? null);
      const dStr = canonicalJson(dEl ?? null);
      const tStr = canonicalJson(tEl ?? null);

      const draftChanged = bStr !== dStr;
      const trunkChanged = bStr !== tStr;

      if (!draftChanged) {
        continue;
      }

      const applyDraftElementToMerged = () => {
        merged.editState.elementsByPage[pageId] = merged.editState.elementsByPage[pageId] ?? {};
        merged.editState.elementOrderByPage[pageId] =
          merged.editState.elementOrderByPage[pageId] ?? [];

        if (!dEl) {
          delete merged.editState.elementsByPage[pageId][elementId];
          merged.editState.elementOrderByPage[pageId] =
            merged.editState.elementOrderByPage[pageId].filter((id) => id !== elementId);
        } else {
          merged.editState.elementsByPage[pageId][elementId] = deepCloneSnapshot(
            dEl as IPdfPageElement
          );
          if (!merged.editState.elementOrderByPage[pageId].includes(elementId)) {
            merged.editState.elementOrderByPage[pageId].push(elementId);
          }
        }

        const changeType = !bEl ? 'added' : !dEl ? 'removed' : 'modified';
        appliedChanges.push({
          key: `pdf:page:${pageId}:element:${elementId}`,
          unitType: 'pdf',
          targetType: 'pdf-element',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { pageId, elementId },
          beforeValue: tEl ?? null,
          afterValue: dEl ?? null,
          description: `Applied draft ${changeType} on PDF element "${elementId}"`,
        });
      };

      if (!trunkChanged) {
        applyDraftElementToMerged();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `pdf:page:${pageId}:element:${elementId}`,
          unitType: 'pdf',
          targetType: 'pdf-element',
          location: { pageId, elementId },
          baselineValue: bEl ?? null,
          draftValue: dEl ?? null,
          trunkValue: tEl ?? null,
          message: `Concurrent conflicting edit on PDF element "${elementId}" on page "${pageId}".`,
        });
        if (conflictWinner === 'ours') {
          applyDraftElementToMerged();
        }
      }
    }
  }

  // 3. Page order (reordering of common surviving pages)
  const bOrder = baseline?.document?.pageOrder ?? [];
  const dOrder = draft?.document?.pageOrder ?? [];
  const tOrder = trunk?.document?.pageOrder ?? [];
  if (commonSurvivingPages.size > 1) {
    const bRel = bOrder.filter((id) => commonSurvivingPages.has(id));
    const dRel = dOrder.filter((id) => commonSurvivingPages.has(id));
    const tRel = tOrder.filter((id) => commonSurvivingPages.has(id));
    const draftReordered = canonicalJson(bRel) !== canonicalJson(dRel);
    const trunkReordered = canonicalJson(bRel) !== canonicalJson(tRel);

    const applyDraftPageOrder = () => {
      const currentSet = new Set(merged.document.pageOrder);
      const nextOrder: string[] = [];
      for (const pid of dOrder) {
        if (currentSet.has(pid) && !nextOrder.includes(pid)) {
          nextOrder.push(pid);
        }
      }
      for (const pid of merged.document.pageOrder) {
        if (!nextOrder.includes(pid)) {
          nextOrder.push(pid);
        }
      }
      const prevOrder = [...merged.document.pageOrder];
      merged.document.pageOrder = nextOrder;
      appliedChanges.push({
        key: 'pdf:document:pageOrder',
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: 'document.pageOrder' },
        beforeValue: prevOrder,
        afterValue: nextOrder,
        description: 'Applied draft PDF page order update',
      });
    };

    if (draftReordered) {
      if (!trunkReordered) {
        applyDraftPageOrder();
      } else if (canonicalJson(dRel) !== canonicalJson(tRel)) {
        conflicts.push({
          key: 'pdf:document:pageOrder',
          unitType: 'pdf',
          targetType: 'property',
          location: { path: 'document.pageOrder' },
          baselineValue: bOrder,
          draftValue: dOrder,
          trunkValue: tOrder,
          message: 'Concurrent conflicting page reorder on PDF document.',
        });
        if (conflictWinner === 'ours') {
          applyDraftPageOrder();
        }
      }
    }
  }

  // 4. Layers (`/OCProperties`) 3-way merge by layer.id
  const bLayers = new Map((baseline?.layers ?? []).map((l) => [l.id, l]));
  const dLayers = new Map((draft?.layers ?? []).map((l) => [l.id, l]));
  const tLayers = new Map((trunk?.layers ?? []).map((l) => [l.id, l]));
  const allLayerIds = Array.from(
    new Set([...bLayers.keys(), ...dLayers.keys(), ...tLayers.keys()])
  );
  if (allLayerIds.length > 0) {
    const mergedLayerMap = new Map<string, IPdfLayer>(
      (merged.layers ?? []).map((l) => [l.id, deepCloneSnapshot(l)])
    );
    for (const lid of allLayerIds) {
      const bL = bLayers.get(lid) ?? null;
      const dL = dLayers.get(lid) ?? null;
      const tL = tLayers.get(lid) ?? null;
      const bStr = canonicalJson(bL);
      const dStr = canonicalJson(dL);
      const tStr = canonicalJson(tL);
      if (bStr === dStr) continue;

      const applyDraftLayer = () => {
        if (!dL) {
          mergedLayerMap.delete(lid);
        } else {
          mergedLayerMap.set(lid, deepCloneSnapshot(dL));
        }
        const changeType = !bL ? 'added' : !dL ? 'removed' : 'modified';
        appliedChanges.push({
          key: `pdf:layer:${lid}`,
          unitType: 'pdf',
          targetType: 'property',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { path: `layers.${lid}` },
          beforeValue: tL,
          afterValue: dL,
          description: `Applied draft ${changeType} on PDF layer "${dL?.name ?? bL?.name ?? lid}"`,
        });
      };

      if (bStr === tStr) {
        applyDraftLayer();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `pdf:layer:${lid}`,
          unitType: 'pdf',
          targetType: 'property',
          location: { path: `layers.${lid}` },
          baselineValue: bL,
          draftValue: dL,
          trunkValue: tL,
          message: `Concurrent conflicting edit on PDF layer "${lid}".`,
        });
        if (conflictWinner === 'ours') {
          applyDraftLayer();
        }
      }
    }
    if (mergedLayerMap.size > 0 || baseline?.layers || draft?.layers || trunk?.layers) {
      merged.layers = Array.from(mergedLayerMap.values());
    }
  }

  // 5. Attachments 3-way merge by attachment.id
  const readAttachments = (s?: Partial<IPdfUnitData>): IPdfAttachment[] =>
    s?.attachments ?? s?.metadata?.attachments ?? [];
  const bAtts = new Map(readAttachments(baseline).map((a) => [a.id, a]));
  const dAtts = new Map(readAttachments(draft).map((a) => [a.id, a]));
  const tAtts = new Map(readAttachments(trunk).map((a) => [a.id, a]));
  const allAttIds = Array.from(new Set([...bAtts.keys(), ...dAtts.keys(), ...tAtts.keys()]));
  if (allAttIds.length > 0) {
    const mergedAttMap = new Map<string, IPdfAttachment>(
      readAttachments(merged).map((a) => [a.id, deepCloneSnapshot(a)])
    );
    let attachmentsChanged = false;
    for (const aid of allAttIds) {
      const bA = bAtts.get(aid) ?? null;
      const dA = dAtts.get(aid) ?? null;
      const tA = tAtts.get(aid) ?? null;
      const bStr = canonicalJson(bA);
      const dStr = canonicalJson(dA);
      const tStr = canonicalJson(tA);
      if (bStr === dStr) continue;

      const applyDraftAttachment = () => {
        attachmentsChanged = true;
        if (!dA) {
          mergedAttMap.delete(aid);
        } else {
          mergedAttMap.set(aid, deepCloneSnapshot(dA));
        }
        const changeType = !bA ? 'added' : !dA ? 'removed' : 'modified';
        appliedChanges.push({
          key: `pdf:attachment:${aid}`,
          unitType: 'pdf',
          targetType: 'property',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { path: `attachments.${aid}` },
          beforeValue: tA,
          afterValue: dA,
          description: `Applied draft ${changeType} on PDF attachment "${dA?.fileName ?? bA?.fileName ?? aid}"`,
        });
      };

      if (bStr === tStr) {
        applyDraftAttachment();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `pdf:attachment:${aid}`,
          unitType: 'pdf',
          targetType: 'property',
          location: { path: `attachments.${aid}` },
          baselineValue: bA,
          draftValue: dA,
          trunkValue: tA,
          message: `Concurrent conflicting edit on PDF attachment "${aid}".`,
        });
        if (conflictWinner === 'ours') {
          applyDraftAttachment();
        }
      }
    }
    if (attachmentsChanged) {
      const nextAtts = Array.from(mergedAttMap.values());
      merged.attachments = nextAtts;
      if (merged.metadata?.attachments !== undefined) {
        merged.metadata.attachments = deepCloneSnapshot(nextAtts);
      }
    }
  }

  // 6. editState.suppressedSourceIds & nativeTextSpansByPage
  const bSupp = new Set(baseline?.editState?.suppressedSourceIds ?? []);
  const dSupp = new Set(draft?.editState?.suppressedSourceIds ?? []);
  const tSupp = new Set(trunk?.editState?.suppressedSourceIds ?? []);
  const allSuppIds = Array.from(new Set([...bSupp, ...dSupp, ...tSupp]));
  if (allSuppIds.length > 0) {
    const mergedSupp = new Set(merged.editState.suppressedSourceIds ?? []);
    let suppMutated = false;
    for (const sid of allSuppIds) {
      const inB = bSupp.has(sid);
      const inD = dSupp.has(sid);
      const inT = tSupp.has(sid);
      if (inB === inD) continue;
      if (inB === inT) {
        suppMutated = true;
        if (inD) mergedSupp.add(sid);
        else mergedSupp.delete(sid);
        appliedChanges.push({
          key: `pdf:suppressedSource:${sid}`,
          unitType: 'pdf',
          targetType: 'property',
          changeType: inD ? 'added' : 'removed',
          color: inD ? 'green' : 'red',
          location: { path: `editState.suppressedSourceIds.${sid}` },
          beforeValue: inT,
          afterValue: inD,
          description: `${inD ? 'Suppressed' : 'Restored'} native PDF source "${sid}" from draft`,
        });
      }
    }
    if (suppMutated) {
      merged.editState.suppressedSourceIds = Array.from(mergedSupp);
    }
  }

  const readSpansByPage = (
    s?: Partial<IPdfUnitData>
  ): Record<string, IPdfNativeTextSpan[]> =>
    s?.editState?.nativeTextSpansByPage ?? s?.metadata?.nativeTextSpansByPage ?? {};
  const bSpansMap = readSpansByPage(baseline);
  const dSpansMap = readSpansByPage(draft);
  const tSpansMap = readSpansByPage(trunk);
  const spanPageIds = Array.from(
    new Set([...Object.keys(bSpansMap), ...Object.keys(dSpansMap), ...Object.keys(tSpansMap)])
  );
  if (spanPageIds.length > 0) {
    const mergedSpansByPage = deepCloneSnapshot(readSpansByPage(merged));
    let spansMutated = false;

    for (const pid of spanPageIds) {
      if (!merged.document.pages[pid] && Object.keys(merged.document.pages).length > 0) {
        delete mergedSpansByPage[pid];
        continue;
      }
      const bPageSpans = new Map((bSpansMap[pid] ?? []).map((s) => [s.id, s]));
      const dPageSpans = new Map((dSpansMap[pid] ?? []).map((s) => [s.id, s]));
      const tPageSpans = new Map((tSpansMap[pid] ?? []).map((s) => [s.id, s]));
      const allSpanIds = Array.from(
        new Set([...bPageSpans.keys(), ...dPageSpans.keys(), ...tPageSpans.keys()])
      );
      const mergedPageSpanMap = new Map(
        (mergedSpansByPage[pid] ?? []).map((s) => [s.id, deepCloneSnapshot(s)])
      );

      for (const spanId of allSpanIds) {
        const bS = bPageSpans.get(spanId) ?? null;
        const dS = dPageSpans.get(spanId) ?? null;
        const tS = tPageSpans.get(spanId) ?? null;
        const bStr = canonicalJson(bS);
        const dStr = canonicalJson(dS);
        const tStr = canonicalJson(tS);
        if (bStr === dStr) continue;

        const applyDraftSpan = () => {
          spansMutated = true;
          if (!dS) {
            mergedPageSpanMap.delete(spanId);
          } else {
            mergedPageSpanMap.set(spanId, deepCloneSnapshot(dS));
          }
          const changeType = !bS ? 'added' : !dS ? 'removed' : 'modified';
          appliedChanges.push({
            key: `pdf:page:${pid}:nativeSpan:${spanId}`,
            unitType: 'pdf',
            targetType: 'property',
            changeType,
            color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
            location: { pageId: pid, path: `editState.nativeTextSpansByPage.${pid}.${spanId}` },
            beforeValue: tS,
            afterValue: dS,
            description: `Applied draft ${changeType} on native text span "${spanId}" on page "${pid}"`,
          });
        };

        if (bStr === tStr) {
          applyDraftSpan();
        } else if (dStr !== tStr) {
          conflicts.push({
            key: `pdf:page:${pid}:nativeSpan:${spanId}`,
            unitType: 'pdf',
            targetType: 'property',
            location: { pageId: pid, path: `editState.nativeTextSpansByPage.${pid}.${spanId}` },
            baselineValue: bS,
            draftValue: dS,
            trunkValue: tS,
            message: `Concurrent conflicting edit on native PDF text span "${spanId}" on page "${pid}".`,
          });
          if (conflictWinner === 'ours') {
            applyDraftSpan();
          }
        }
      }

      mergedSpansByPage[pid] = Array.from(mergedPageSpanMap.values());
    }

    if (spansMutated) {
      merged.editState.nativeTextSpansByPage = mergedSpansByPage;
      if (merged.metadata?.nativeTextSpansByPage !== undefined) {
        merged.metadata.nativeTextSpansByPage = deepCloneSnapshot(mergedSpansByPage);
      }
    }
  }

  // 7. Metadata sub-keys (bookmarks, batesConfig, headerFooterConfig, watermarkConfig, watermarkText)
  for (const metaKey of PDF_METADATA_MERGE_KEYS) {
    const bVal = baseline?.metadata?.[metaKey] ?? null;
    const dVal = draft?.metadata?.[metaKey] ?? null;
    const tVal = trunk?.metadata?.[metaKey] ?? null;
    const bStr = canonicalJson(bVal);
    const dStr = canonicalJson(dVal);
    const tStr = canonicalJson(tVal);

    if (bStr === dStr) continue;

    const rawDraftVal = draft?.metadata?.[metaKey];
    const applyDraftMetadata = () => {
      merged.metadata = merged.metadata ?? {};
      if (rawDraftVal === undefined) {
        delete (merged.metadata as Record<string, unknown>)[metaKey];
      } else {
        (merged.metadata as Record<string, unknown>)[metaKey] = deepCloneSnapshot(rawDraftVal);
      }
      const changeType =
        baseline?.metadata?.[metaKey] === undefined
          ? 'added'
          : rawDraftVal === undefined
            ? 'removed'
            : 'modified';
      appliedChanges.push({
        key: `pdf:metadata:${metaKey}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType,
        color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
        location: { path: `metadata.${metaKey}` },
        beforeValue: trunk?.metadata?.[metaKey] ?? null,
        afterValue: rawDraftVal ?? null,
        description: `Applied draft ${changeType} on PDF metadata.${metaKey}`,
      });
    };

    if (bStr === tStr) {
      applyDraftMetadata();
    } else if (dStr !== tStr) {
      conflicts.push({
        key: `pdf:metadata:${metaKey}`,
        unitType: 'pdf',
        targetType: 'property',
        location: { path: `metadata.${metaKey}` },
        baselineValue: baseline?.metadata?.[metaKey] ?? null,
        draftValue: rawDraftVal ?? null,
        trunkValue: trunk?.metadata?.[metaKey] ?? null,
        message: `Concurrent conflicting edit on PDF metadata "${metaKey}".`,
      });
      if (conflictWinner === 'ours') {
        applyDraftMetadata();
      }
    }
  }

  return { mergedPreview: merged, appliedChanges, conflicts };
}

function mergeBasesThreeWay(
  baseline: Partial<IBaseUnitData>,
  draft: Partial<IBaseUnitData>,
  trunk: Partial<IBaseUnitData>,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: Partial<IBaseUnitData>;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  const merged = deepCloneSnapshot(trunk ?? {});
  merged.tables = merged.tables ?? {};
  merged.tableOrder = merged.tableOrder ?? Object.keys(merged.tables);

  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  if (baseline?.name !== draft?.name && draft?.name !== undefined) {
    if (baseline?.name === trunk?.name) {
      const before = merged.name;
      merged.name = draft.name;
      appliedChanges.push({
        key: 'base:prop:name',
        unitType: 'bases',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: 'name' },
        beforeValue: before,
        afterValue: draft.name,
        description: `Applied draft base rename to "${draft.name}"`,
      });
    } else if (draft.name !== trunk?.name) {
      conflicts.push({
        key: 'base:prop:name',
        unitType: 'bases',
        targetType: 'property',
        location: { path: 'name' },
        baselineValue: baseline?.name ?? null,
        draftValue: draft.name,
        trunkValue: trunk?.name ?? null,
        message: 'Concurrent conflicting rename on Base unit.',
      });
      if (conflictWinner === 'ours') {
        merged.name = draft.name;
      }
    }
  }

  const bTables = baseline?.tables ?? {};
  const dTables = draft?.tables ?? {};
  const tTables = trunk?.tables ?? {};
  const allTableIds = Array.from(
    new Set([
      ...(baseline?.tableOrder ?? []),
      ...Object.keys(bTables),
      ...(draft?.tableOrder ?? []),
      ...Object.keys(dTables),
      ...(trunk?.tableOrder ?? []),
      ...Object.keys(tTables),
    ])
  );

  for (const tableId of allTableIds) {
    const bTable = bTables[tableId];
    const dTable = dTables[tableId];
    const tTable = tTables[tableId];
    const tableName = dTable?.name ?? tTable?.name ?? bTable?.name ?? tableId;

    if (!bTable && dTable) {
      if (!tTable) {
        merged.tables[tableId] = deepCloneSnapshot(dTable);
        if (!merged.tableOrder.includes(tableId)) {
          merged.tableOrder.push(tableId);
        }
        appliedChanges.push({
          key: `base:table:${tableId}`,
          unitType: 'bases',
          targetType: 'property',
          changeType: 'added',
          color: 'green',
          location: { tableId, tableName, path: `tables.${tableId}` },
          beforeValue: null,
          afterValue: dTable.name,
          description: `Added table "${tableName}" from draft`,
        });
      } else if (canonicalJson(dTable) !== canonicalJson(tTable)) {
        conflicts.push({
          key: `base:table:${tableId}`,
          unitType: 'bases',
          targetType: 'property',
          location: { tableId, tableName, path: `tables.${tableId}` },
          baselineValue: null,
          draftValue: dTable.name,
          trunkValue: tTable.name,
          message: `Table "${tableName}" was concurrently added with different contents in draft and trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.tables[tableId] = deepCloneSnapshot(dTable);
        }
      }
      continue;
    }

    if (bTable && !dTable) {
      if (!tTable) continue;
      const trunkSubDiff = compareUnitSnapshots(
        'bases',
        { tables: { [tableId]: bTable }, tableOrder: [tableId] },
        { tables: { [tableId]: tTable }, tableOrder: [tableId] }
      );
      const deleteDraftTable = () => {
        delete merged.tables![tableId];
        merged.tableOrder = merged.tableOrder!.filter((id) => id !== tableId);
        appliedChanges.push({
          key: `base:table:${tableId}`,
          unitType: 'bases',
          targetType: 'property',
          changeType: 'removed',
          color: 'red',
          location: { tableId, tableName, path: `tables.${tableId}` },
          beforeValue: tTable.name,
          afterValue: null,
          description: `Removed table "${tableName}" from draft`,
        });
      };
      if (trunkSubDiff.entries.length === 0) {
        deleteDraftTable();
      } else {
        conflicts.push({
          key: `base:table:${tableId}`,
          unitType: 'bases',
          targetType: 'property',
          location: { tableId, tableName, path: `tables.${tableId}` },
          baselineValue: bTable.name,
          draftValue: null,
          trunkValue: tTable.name,
          message: `Table "${tableName}" was removed in draft while modified in trunk.`,
        });
        if (conflictWinner === 'ours') {
          deleteDraftTable();
        }
      }
      continue;
    }

    if (!dTable || !tTable) continue;

    const mTable = merged.tables[tableId] as IBaseTable;
    mTable.fields = mTable.fields ?? {};
    mTable.fieldOrder = mTable.fieldOrder ?? Object.keys(mTable.fields);
    mTable.records = mTable.records ?? {};
    mTable.recordOrder = mTable.recordOrder ?? Object.keys(mTable.records);

    if (bTable?.name !== dTable.name) {
      if (bTable?.name === tTable.name) {
        mTable.name = dTable.name;
        appliedChanges.push({
          key: `base:table:${tableId}:name`,
          unitType: 'bases',
          targetType: 'property',
          changeType: 'modified',
          color: 'blue',
          location: { tableId, tableName: dTable.name, path: `tables.${tableId}.name` },
          beforeValue: tTable.name,
          afterValue: dTable.name,
          description: `Renamed table to "${dTable.name}" from draft`,
        });
      } else if (dTable.name !== tTable.name) {
        conflicts.push({
          key: `base:table:${tableId}:name`,
          unitType: 'bases',
          targetType: 'property',
          location: { tableId, tableName: dTable.name, path: `tables.${tableId}.name` },
          baselineValue: bTable?.name ?? null,
          draftValue: dTable.name,
          trunkValue: tTable.name,
          message: `Concurrent conflicting rename on table "${tableId}".`,
        });
        if (conflictWinner === 'ours') {
          mTable.name = dTable.name;
        }
      }
    }

    // Fields 3-way merge
    const bFields = bTable?.fields ?? {};
    const dFields = dTable.fields ?? {};
    const tFields = tTable.fields ?? {};
    const allFieldIds = Array.from(
      new Set([
        ...(bTable?.fieldOrder ?? []),
        ...Object.keys(bFields),
        ...(dTable.fieldOrder ?? []),
        ...Object.keys(dFields),
        ...(tTable.fieldOrder ?? []),
        ...Object.keys(tFields),
      ])
    );

    for (const fieldId of allFieldIds) {
      const bF = bFields[fieldId] ?? null;
      const dF = dFields[fieldId] ?? null;
      const tF = tFields[fieldId] ?? null;
      const bStr = canonicalJson(bF);
      const dStr = canonicalJson(dF);
      const tStr = canonicalJson(tF);
      if (bStr === dStr) continue;

      const fieldName = dF?.name ?? tF?.name ?? bF?.name ?? fieldId;
      const applyDraftField = () => {
        if (!dF) {
          delete mTable.fields[fieldId];
          mTable.fieldOrder = mTable.fieldOrder.filter((id) => id !== fieldId);
          for (const rec of Object.values(mTable.records)) {
            delete rec.cells?.[fieldId];
          }
        } else {
          mTable.fields[fieldId] = deepCloneSnapshot(dF);
          if (!mTable.fieldOrder.includes(fieldId)) {
            mTable.fieldOrder.push(fieldId);
          }
        }
        const changeType = !bF ? 'added' : !dF ? 'removed' : 'modified';
        appliedChanges.push({
          key: `base:table:${tableId}:field:${fieldId}`,
          unitType: 'bases',
          targetType: 'base-field',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { tableId, tableName, fieldId, fieldName },
          beforeValue: tF ? deepCloneSnapshot(tF) : null,
          afterValue: dF ? deepCloneSnapshot(dF) : null,
          description: `Applied draft ${changeType} on field "${fieldName}"`,
        });
      };

      if (bStr === tStr) {
        applyDraftField();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `base:table:${tableId}:field:${fieldId}`,
          unitType: 'bases',
          targetType: 'base-field',
          location: { tableId, tableName, fieldId, fieldName },
          baselineValue: bF ? deepCloneSnapshot(bF) : null,
          draftValue: dF ? deepCloneSnapshot(dF) : null,
          trunkValue: tF ? deepCloneSnapshot(tF) : null,
          message: `Concurrent conflicting edit on field "${fieldName}" in "${tableName}".`,
        });
        if (conflictWinner === 'ours') {
          applyDraftField();
        }
      }
    }

    // Records 3-way merge
    const bRecords = bTable?.records ?? {};
    const dRecords = dTable.records ?? {};
    const tRecords = tTable.records ?? {};
    const allRecordIds = Array.from(
      new Set([
        ...(bTable?.recordOrder ?? []),
        ...Object.keys(bRecords),
        ...(dTable.recordOrder ?? []),
        ...Object.keys(dRecords),
        ...(tTable.recordOrder ?? []),
        ...Object.keys(tRecords),
      ])
    );

    for (const recordId of allRecordIds) {
      const bRec = bRecords[recordId];
      const dRec = dRecords[recordId];
      const tRec = tRecords[recordId];
      const bCells = bRec ? (bRec.cells ?? {}) : null;
      const dCells = dRec ? (dRec.cells ?? {}) : null;
      const tCells = tRec ? (tRec.cells ?? {}) : null;

      const bStr = canonicalJson(bCells);
      const dStr = canonicalJson(dCells);
      const tStr = canonicalJson(tCells);
      if (bStr === dStr) continue;

      const applyDraftRecordFull = () => {
        if (!dRec) {
          delete mTable.records[recordId];
          mTable.recordOrder = mTable.recordOrder.filter((id) => id !== recordId);
        } else {
          mTable.records[recordId] = deepCloneSnapshot(dRec);
          if (!mTable.recordOrder.includes(recordId)) {
            mTable.recordOrder.push(recordId);
          }
        }
        const changeType = !bRec ? 'added' : !dRec ? 'removed' : 'modified';
        appliedChanges.push({
          key: `base:table:${tableId}:record:${recordId}`,
          unitType: 'bases',
          targetType: 'base-record',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { tableId, tableName, recordId },
          beforeValue: tCells ? deepCloneSnapshot(tCells) : null,
          afterValue: dCells ? deepCloneSnapshot(dCells) : null,
          description: `Applied draft ${changeType} on record "${recordId}"`,
        });
      };

      if (bStr === tStr) {
        applyDraftRecordFull();
        continue;
      }

      if (dStr === tStr) {
        continue;
      }

      // If both exist in base, draft, and trunk, check per-field cell overlap
      if (bRec && dRec && tRec) {
        const cellKeys = Array.from(
          new Set([
            ...Object.keys(bCells!),
            ...Object.keys(dCells!),
            ...Object.keys(tCells!),
          ])
        );
        let hasCellConflict = false;
        for (const ck of cellKeys) {
          const bv = canonicalJson(bCells![ck] ?? null);
          const dv = canonicalJson(dCells![ck] ?? null);
          const tv = canonicalJson(tCells![ck] ?? null);
          if (bv !== dv && bv !== tv && dv !== tv) {
            hasCellConflict = true;
            break;
          }
        }

        if (!hasCellConflict) {
          const targetRec = mTable.records[recordId];
          targetRec.cells = targetRec.cells ?? {};
          for (const ck of cellKeys) {
            const bv = canonicalJson(bCells![ck] ?? null);
            const dv = canonicalJson(dCells![ck] ?? null);
            if (bv !== dv) {
              if (dCells![ck] === undefined) {
                delete targetRec.cells[ck];
              } else {
                targetRec.cells[ck] = deepCloneSnapshot(dCells![ck]);
              }
            }
          }
          appliedChanges.push({
            key: `base:table:${tableId}:record:${recordId}`,
            unitType: 'bases',
            targetType: 'base-record',
            changeType: 'modified',
            color: 'blue',
            location: { tableId, tableName, recordId },
            beforeValue: deepCloneSnapshot(tCells),
            afterValue: deepCloneSnapshot(targetRec.cells),
            description: `Merged non-overlapping field updates on record "${recordId}"`,
          });
          continue;
        }
      }

      conflicts.push({
        key: `base:table:${tableId}:record:${recordId}`,
        unitType: 'bases',
        targetType: 'base-record',
        location: { tableId, tableName, recordId },
        baselineValue: bCells ? deepCloneSnapshot(bCells) : null,
        draftValue: dCells ? deepCloneSnapshot(dCells) : null,
        trunkValue: tCells ? deepCloneSnapshot(tCells) : null,
        message: `Concurrent conflicting edit on record "${recordId}" in "${tableName}".`,
      });
      if (conflictWinner === 'ours') {
        applyDraftRecordFull();
      } else if (bRec && dRec && tRec && conflictWinner === 'theirs') {
        // Apply non-conflicting draft cells while keeping trunk on conflicting cells
        const targetRec = mTable.records[recordId];
        targetRec.cells = targetRec.cells ?? {};
        for (const ck of new Set([...Object.keys(bCells!), ...Object.keys(dCells!)])) {
          const bv = canonicalJson(bCells![ck] ?? null);
          const dv = canonicalJson(dCells![ck] ?? null);
          const tv = canonicalJson(tCells![ck] ?? null);
          if (bv !== dv && bv === tv) {
            if (dCells![ck] === undefined) delete targetRec.cells[ck];
            else targetRec.cells[ck] = deepCloneSnapshot(dCells![ck]);
          }
        }
      }
    }
  }

  return { mergedPreview: merged, appliedChanges, conflicts };
}

const SLIDE_MERGE_PAGE_PROPS = [
  'title',
  'layoutId',
  'hidden',
  'speakerNotes',
  'background',
  'transition',
  'animations',
] as const;

function mergeSlidesThreeWay(
  baseline: Partial<ISlideUnitData>,
  draft: Partial<ISlideUnitData>,
  trunk: Partial<ISlideUnitData>,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: Partial<ISlideUnitData>;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  const merged = deepCloneSnapshot(trunk ?? {});
  merged.slides = merged.slides ?? {};
  merged.slideOrder = merged.slideOrder ?? Object.keys(merged.slides);

  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  for (const deckProp of ['name', 'slideSize', 'theme'] as const) {
    const bVal = baseline?.[deckProp] ?? null;
    const dVal = draft?.[deckProp] ?? null;
    const tVal = trunk?.[deckProp] ?? null;
    const bStr = canonicalJson(bVal);
    const dStr = canonicalJson(dVal);
    const tStr = canonicalJson(tVal);
    if (bStr === dStr || dVal === null) continue;

    const applyDeckProp = () => {
      (merged as Record<string, unknown>)[deckProp] = deepCloneSnapshot(dVal);
      appliedChanges.push({
        key: `slide:deck:${deckProp}`,
        unitType: 'slides',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: deckProp },
        beforeValue: deepCloneSnapshot(tVal),
        afterValue: deepCloneSnapshot(dVal),
        description: `Applied draft slide deck ${deckProp}`,
      });
    };

    if (bStr === tStr) {
      applyDeckProp();
    } else if (dStr !== tStr) {
      conflicts.push({
        key: `slide:deck:${deckProp}`,
        unitType: 'slides',
        targetType: 'property',
        location: { path: deckProp },
        baselineValue: deepCloneSnapshot(bVal),
        draftValue: deepCloneSnapshot(dVal),
        trunkValue: deepCloneSnapshot(tVal),
        message: `Concurrent conflicting edit on slide deck "${deckProp}".`,
      });
      if (conflictWinner === 'ours') {
        applyDeckProp();
      }
    }
  }

  const bSlides = baseline?.slides ?? {};
  const dSlides = draft?.slides ?? {};
  const tSlides = trunk?.slides ?? {};
  const allSlideIds = Array.from(
    new Set([
      ...(baseline?.slideOrder ?? []),
      ...Object.keys(bSlides),
      ...(draft?.slideOrder ?? []),
      ...Object.keys(dSlides),
      ...(trunk?.slideOrder ?? []),
      ...Object.keys(tSlides),
    ])
  );

  const commonSurvivingSlides = new Set<string>();

  for (const slideId of allSlideIds) {
    const bSlide = bSlides[slideId];
    const dSlide = dSlides[slideId];
    const tSlide = tSlides[slideId];
    const slideTitle = dSlide?.title ?? tSlide?.title ?? bSlide?.title ?? slideId;

    // Added in draft
    if (!bSlide && dSlide) {
      if (!tSlide) {
        merged.slides[slideId] = deepCloneSnapshot(dSlide);
        if (!merged.slideOrder.includes(slideId)) {
          merged.slideOrder.push(slideId);
        }
        appliedChanges.push({
          key: `slide:page:${slideId}`,
          unitType: 'slides',
          targetType: 'slide-page',
          changeType: 'added',
          color: 'green',
          location: { pageId: slideId, slideId, slideTitle },
          beforeValue: null,
          afterValue: slideTitle,
          description: `Added slide "${slideTitle}" from draft`,
        });
      } else if (canonicalJson(dSlide) !== canonicalJson(tSlide)) {
        conflicts.push({
          key: `slide:page:${slideId}`,
          unitType: 'slides',
          targetType: 'slide-page',
          location: { pageId: slideId, slideId, slideTitle },
          baselineValue: null,
          draftValue: dSlide.title,
          trunkValue: tSlide.title,
          message: `Slide "${slideId}" was concurrently added with different contents in draft and trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.slides[slideId] = deepCloneSnapshot(dSlide);
        }
      }
      continue;
    }

    // Deleted in draft
    if (bSlide && !dSlide) {
      if (!tSlide) continue;
      const trunkModified = canonicalJson(bSlide) !== canonicalJson(tSlide);
      const deleteDraftSlide = () => {
        delete merged.slides![slideId];
        merged.slideOrder = merged.slideOrder!.filter((id) => id !== slideId);
        appliedChanges.push({
          key: `slide:page:${slideId}`,
          unitType: 'slides',
          targetType: 'slide-page',
          changeType: 'removed',
          color: 'red',
          location: { pageId: slideId, slideId, slideTitle },
          beforeValue: tSlide.title,
          afterValue: null,
          description: `Removed slide "${slideTitle}" from draft`,
        });
      };
      if (!trunkModified) {
        deleteDraftSlide();
      } else {
        conflicts.push({
          key: `slide:page:${slideId}`,
          unitType: 'slides',
          targetType: 'slide-page',
          location: { pageId: slideId, slideId, slideTitle },
          baselineValue: bSlide.title,
          draftValue: null,
          trunkValue: tSlide.title,
          message: `Slide "${slideTitle}" was removed in draft while modified in trunk.`,
        });
        if (conflictWinner === 'ours') {
          deleteDraftSlide();
        }
      }
      continue;
    }

    // Deleted in trunk while modified in draft
    if (bSlide && dSlide && !tSlide) {
      if (canonicalJson(bSlide) !== canonicalJson(dSlide)) {
        conflicts.push({
          key: `slide:page:${slideId}`,
          unitType: 'slides',
          targetType: 'slide-page',
          location: { pageId: slideId, slideId, slideTitle },
          baselineValue: bSlide.title,
          draftValue: dSlide.title,
          trunkValue: null,
          message: `Slide "${slideTitle}" was modified in draft while deleted in trunk.`,
        });
        if (conflictWinner === 'ours') {
          merged.slides[slideId] = deepCloneSnapshot(dSlide);
          if (!merged.slideOrder.includes(slideId)) {
            merged.slideOrder.push(slideId);
          }
          appliedChanges.push({
            key: `slide:page:${slideId}`,
            unitType: 'slides',
            targetType: 'slide-page',
            changeType: 'added',
            color: 'green',
            location: { pageId: slideId, slideId, slideTitle },
            beforeValue: null,
            afterValue: dSlide.title,
            description: `Restored modified slide "${slideTitle}" from draft`,
          });
        }
      }
      continue;
    }

    if (!dSlide || !tSlide) continue;
    commonSurvivingSlides.add(slideId);

    const mSlide = merged.slides[slideId] as ISlidePage;
    mSlide.elements = mSlide.elements ?? {};
    mSlide.elementOrder = mSlide.elementOrder ?? Object.keys(mSlide.elements);

    for (const prop of SLIDE_MERGE_PAGE_PROPS) {
      const bVal = prop === 'animations' ? (bSlide?.animations ?? []) : (bSlide?.[prop] ?? null);
      const dVal = prop === 'animations' ? (dSlide.animations ?? []) : (dSlide[prop] ?? null);
      const tVal = prop === 'animations' ? (tSlide.animations ?? []) : (tSlide[prop] ?? null);
      const bStr = canonicalJson(bVal);
      const dStr = canonicalJson(dVal);
      const tStr = canonicalJson(tVal);
      if (bStr === dStr) continue;

      const applySlideProp = () => {
        if (dSlide[prop] === undefined) {
          delete (mSlide as unknown as Record<string, unknown>)[prop];
        } else {
          (mSlide as unknown as Record<string, unknown>)[prop] = deepCloneSnapshot(dSlide[prop]);
        }
        appliedChanges.push({
          key: `slide:page:${slideId}:${prop}`,
          unitType: 'slides',
          targetType: 'slide-page',
          changeType: 'modified',
          color: 'blue',
          location: { pageId: slideId, slideId, slideTitle, path: `slides.${slideId}.${prop}` },
          beforeValue: deepCloneSnapshot(tVal),
          afterValue: deepCloneSnapshot(dVal),
          description: `Applied draft slide "${slideTitle}" property "${prop}"`,
        });
      };

      if (bStr === tStr) {
        applySlideProp();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `slide:page:${slideId}:${prop}`,
          unitType: 'slides',
          targetType: 'slide-page',
          location: { pageId: slideId, slideId, slideTitle, path: `slides.${slideId}.${prop}` },
          baselineValue: deepCloneSnapshot(bVal),
          draftValue: deepCloneSnapshot(dVal),
          trunkValue: deepCloneSnapshot(tVal),
          message: `Concurrent conflicting edit on slide "${slideTitle}" property "${prop}".`,
        });
        if (conflictWinner === 'ours') {
          applySlideProp();
        }
      }
    }

    const bEls = bSlide?.elements ?? {};
    const dEls = dSlide.elements ?? {};
    const tEls = tSlide.elements ?? {};
    const allElIds = Array.from(
      new Set([
        ...(bSlide?.elementOrder ?? []),
        ...Object.keys(bEls),
        ...(dSlide.elementOrder ?? []),
        ...Object.keys(dEls),
        ...(tSlide.elementOrder ?? []),
        ...Object.keys(tEls),
      ])
    );

    for (const elementId of allElIds) {
      const bEl = bEls[elementId] ?? null;
      const dEl = dEls[elementId] ?? null;
      const tEl = tEls[elementId] ?? null;
      const bStr = canonicalJson(bEl);
      const dStr = canonicalJson(dEl);
      const tStr = canonicalJson(tEl);
      if (bStr === dStr) continue;

      const applySlideEl = () => {
        if (!dEl) {
          delete mSlide.elements[elementId];
          mSlide.elementOrder = mSlide.elementOrder.filter((id) => id !== elementId);
        } else {
          mSlide.elements[elementId] = deepCloneSnapshot(dEl);
          if (!mSlide.elementOrder.includes(elementId)) {
            mSlide.elementOrder.push(elementId);
          }
        }
        const changeType = !bEl ? 'added' : !dEl ? 'removed' : 'modified';
        appliedChanges.push({
          key: `slide:page:${slideId}:element:${elementId}`,
          unitType: 'slides',
          targetType: 'slide-element',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { pageId: slideId, slideId, slideTitle, elementId },
          beforeValue: tEl ? deepCloneSnapshot(tEl) : null,
          afterValue: dEl ? deepCloneSnapshot(dEl) : null,
          description: `Applied draft ${changeType} on slide element "${elementId}"`,
        });
      };

      if (bStr === tStr) {
        applySlideEl();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `slide:page:${slideId}:element:${elementId}`,
          unitType: 'slides',
          targetType: 'slide-element',
          location: { pageId: slideId, slideId, slideTitle, elementId },
          baselineValue: bEl ? deepCloneSnapshot(bEl) : null,
          draftValue: dEl ? deepCloneSnapshot(dEl) : null,
          trunkValue: tEl ? deepCloneSnapshot(tEl) : null,
          message: `Concurrent conflicting edit on element "${elementId}" on slide "${slideTitle}".`,
        });
        if (conflictWinner === 'ours') {
          applySlideEl();
        }
      }
    }
  }

  // Slide order reorder 3-way
  const bOrder = baseline?.slideOrder ?? [];
  const dOrder = draft?.slideOrder ?? [];
  const tOrder = trunk?.slideOrder ?? [];
  if (commonSurvivingSlides.size > 1) {
    const bRel = bOrder.filter((id) => commonSurvivingSlides.has(id));
    const dRel = dOrder.filter((id) => commonSurvivingSlides.has(id));
    const tRel = tOrder.filter((id) => commonSurvivingSlides.has(id));
    const draftReordered = canonicalJson(bRel) !== canonicalJson(dRel);
    const trunkReordered = canonicalJson(bRel) !== canonicalJson(tRel);
    const applyDraftSlideOrder = () => {
      const currentSet = new Set(merged.slideOrder);
      const nextOrder: string[] = [];
      for (const sid of dOrder) {
        if (currentSet.has(sid) && !nextOrder.includes(sid)) nextOrder.push(sid);
      }
      for (const sid of merged.slideOrder ?? []) {
        if (!nextOrder.includes(sid)) nextOrder.push(sid);
      }
      const prev = [...(merged.slideOrder ?? [])];
      merged.slideOrder = nextOrder;
      appliedChanges.push({
        key: 'slide:deck:slideOrder',
        unitType: 'slides',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: 'slideOrder' },
        beforeValue: prev,
        afterValue: nextOrder,
        description: 'Applied draft slide order update',
      });
    };
    if (draftReordered) {
      if (!trunkReordered) {
        applyDraftSlideOrder();
      } else if (canonicalJson(dRel) !== canonicalJson(tRel)) {
        conflicts.push({
          key: 'slide:deck:slideOrder',
          unitType: 'slides',
          targetType: 'property',
          location: { path: 'slideOrder' },
          baselineValue: bOrder,
          draftValue: dOrder,
          trunkValue: tOrder,
          message: 'Concurrent conflicting slide reorder.',
        });
        if (conflictWinner === 'ours') {
          applyDraftSlideOrder();
        }
      }
    }
  }

  return { mergedPreview: merged, appliedChanges, conflicts };
}

function mergeBoardsThreeWay(
  baseline: Partial<IBoardUnitData>,
  draft: Partial<IBoardUnitData>,
  trunk: Partial<IBoardUnitData>,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: Partial<IBoardUnitData>;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  const merged = deepCloneSnapshot(trunk ?? {});
  merged.elements = merged.elements ?? {};
  merged.elementOrder = merged.elementOrder ?? Object.keys(merged.elements);
  merged.frameOrder =
    merged.frameOrder ??
    merged.elementOrder.filter((id) => merged.elements![id]?.type === 'frame');
  merged.comments = merged.comments ?? [];

  const appliedChanges: IUnitDiffEntry[] = [];
  const conflicts: IWorktreeMergeConflict[] = [];

  for (const prop of ['name', 'gridStyle', 'backgroundColor'] as const) {
    const bVal = baseline?.[prop] ?? null;
    const dVal = draft?.[prop] ?? null;
    const tVal = trunk?.[prop] ?? null;
    if (bVal === dVal || dVal === null) continue;

    const applyBoardProp = () => {
      (merged as Record<string, unknown>)[prop] = dVal;
      appliedChanges.push({
        key: `board:prop:${prop}`,
        unitType: 'boards',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: prop },
        beforeValue: tVal,
        afterValue: dVal,
        description: `Applied draft board ${prop}`,
      });
    };

    if (bVal === tVal) {
      applyBoardProp();
    } else if (dVal !== tVal) {
      conflicts.push({
        key: `board:prop:${prop}`,
        unitType: 'boards',
        targetType: 'property',
        location: { path: prop },
        baselineValue: bVal,
        draftValue: dVal,
        trunkValue: tVal,
        message: `Concurrent conflicting edit on board "${prop}".`,
      });
      if (conflictWinner === 'ours') {
        applyBoardProp();
      }
    }
  }

  const bEls = baseline?.elements ?? {};
  const dEls = draft?.elements ?? {};
  const tEls = trunk?.elements ?? {};
  const allElIds = Array.from(
    new Set([
      ...(baseline?.elementOrder ?? []),
      ...Object.keys(bEls),
      ...(draft?.elementOrder ?? []),
      ...Object.keys(dEls),
      ...(trunk?.elementOrder ?? []),
      ...Object.keys(tEls),
    ])
  );

  for (const elementId of allElIds) {
    const bEl = bEls[elementId] ?? null;
    const dEl = dEls[elementId] ?? null;
    const tEl = tEls[elementId] ?? null;
    const bStr = canonicalJson(bEl);
    const dStr = canonicalJson(dEl);
    const tStr = canonicalJson(tEl);
    if (bStr === dStr) continue;

    const sample = (dEl ?? tEl ?? bEl)!;
    const isFrame = sample?.type === 'frame';
    const targetType: UnitDiffTargetType = isFrame ? 'board-frame' : 'board-element';
    const key = isFrame ? `board:frame:${elementId}` : `board:element:${elementId}`;
    const frameId = isFrame ? elementId : sample?.frameId;
    const frameTitle = isFrame ? (sample as IBoardFrameElement).title : undefined;

    const applyBoardEl = () => {
      if (!dEl) {
        delete merged.elements![elementId];
        merged.elementOrder = merged.elementOrder!.filter((id) => id !== elementId);
        merged.frameOrder = merged.frameOrder!.filter((id) => id !== elementId);
      } else {
        merged.elements![elementId] = deepCloneSnapshot(dEl);
        if (!merged.elementOrder!.includes(elementId)) {
          if (dEl.type === 'frame') {
            const firstNonFrame = merged.elementOrder!.findIndex(
              (id) => merged.elements![id]?.type !== 'frame'
            );
            if (firstNonFrame < 0) merged.elementOrder!.push(elementId);
            else merged.elementOrder!.splice(firstNonFrame, 0, elementId);
          } else {
            merged.elementOrder!.push(elementId);
          }
        }
        if (dEl.type === 'frame' && !merged.frameOrder!.includes(elementId)) {
          merged.frameOrder!.push(elementId);
        }
      }
      const changeType = !bEl ? 'added' : !dEl ? 'removed' : 'modified';
      appliedChanges.push({
        key,
        unitType: 'boards',
        targetType,
        changeType,
        color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
        location: { elementId, frameId, frameTitle },
        beforeValue: tEl ? deepCloneSnapshot(tEl) : null,
        afterValue: dEl ? deepCloneSnapshot(dEl) : null,
        description: `Applied draft ${changeType} on board ${isFrame ? 'frame' : 'element'} "${elementId}"`,
      });
    };

    if (bStr === tStr) {
      applyBoardEl();
    } else if (dStr !== tStr) {
      conflicts.push({
        key,
        unitType: 'boards',
        targetType,
        location: { elementId, frameId, frameTitle },
        baselineValue: bEl ? deepCloneSnapshot(bEl) : null,
        draftValue: dEl ? deepCloneSnapshot(dEl) : null,
        trunkValue: tEl ? deepCloneSnapshot(tEl) : null,
        message: `Concurrent conflicting edit on board ${isFrame ? 'frame' : 'element'} "${elementId}".`,
      });
      if (conflictWinner === 'ours') {
        applyBoardEl();
      }
    }
  }

  // Comments 3-way
  const bComments = new Map<string, IBoardCommentPin>(
    (baseline?.comments ?? []).map((c) => [c.id, c])
  );
  const dComments = new Map<string, IBoardCommentPin>(
    (draft?.comments ?? []).map((c) => [c.id, c])
  );
  const tComments = new Map<string, IBoardCommentPin>(
    (trunk?.comments ?? []).map((c) => [c.id, c])
  );
  const allCommentIds = Array.from(
    new Set([...bComments.keys(), ...dComments.keys(), ...tComments.keys()])
  );
  if (allCommentIds.length > 0) {
    const mergedMap = new Map<string, IBoardCommentPin>(
      (merged.comments ?? []).map((c) => [c.id, deepCloneSnapshot(c)])
    );
    let mutated = false;
    for (const cid of allCommentIds) {
      const bC = bComments.get(cid) ?? null;
      const dC = dComments.get(cid) ?? null;
      const tC = tComments.get(cid) ?? null;
      const bStr = canonicalJson(bC);
      const dStr = canonicalJson(dC);
      const tStr = canonicalJson(tC);
      if (bStr === dStr) continue;
      const applyComment = () => {
        mutated = true;
        if (!dC) mergedMap.delete(cid);
        else mergedMap.set(cid, deepCloneSnapshot(dC));
        const changeType = !bC ? 'added' : !dC ? 'removed' : 'modified';
        appliedChanges.push({
          key: `board:comment:${cid}`,
          unitType: 'boards',
          targetType: 'property',
          changeType,
          color: changeType === 'added' ? 'green' : changeType === 'removed' ? 'red' : 'blue',
          location: { path: `comments.${cid}` },
          beforeValue: tC ? deepCloneSnapshot(tC) : null,
          afterValue: dC ? deepCloneSnapshot(dC) : null,
          description: `Applied draft ${changeType} on board comment "${cid}"`,
        });
      };
      if (bStr === tStr) {
        applyComment();
      } else if (dStr !== tStr) {
        conflicts.push({
          key: `board:comment:${cid}`,
          unitType: 'boards',
          targetType: 'property',
          location: { path: `comments.${cid}` },
          baselineValue: bC ? deepCloneSnapshot(bC) : null,
          draftValue: dC ? deepCloneSnapshot(dC) : null,
          trunkValue: tC ? deepCloneSnapshot(tC) : null,
          message: `Concurrent conflicting edit on board comment "${cid}".`,
        });
        if (conflictWinner === 'ours') {
          applyComment();
        }
      }
    }
    if (mutated) {
      merged.comments = Array.from(mergedMap.values());
    }
  }

  return { mergedPreview: merged, appliedChanges, conflicts };
}

/**
 * Selectively applies ONLY the diff entries whose `key` is included in `acceptedKeys`
 * from `draftSnapshot` onto a deep clone of `baseSnapshot` across all 6 engines
 * (`excel`, `word`, `pdf`, `bases`, `slides`, `boards`).
 */
export function applySelectedDiffEntries<TSnapshot = unknown>(
  baseSnapshot: TSnapshot,
  draftSnapshot: TSnapshot,
  acceptedKeys: Iterable<string>,
  unitType: DesignerType
): TSnapshot {
  const keySet = new Set<string>(acceptedKeys);
  const out = deepCloneSnapshot(baseSnapshot);
  if (keySet.size === 0) {
    return out;
  }

  const diff = compareUnitSnapshots(unitType, baseSnapshot, draftSnapshot);
  const chosen = diff.entries.filter((e) => keySet.has(e.key));
  if (chosen.length === 0) {
    return out;
  }

  if (unitType === 'excel') {
    const wb = out as Partial<IWorkbookData>;
    const draftWb = (draftSnapshot ?? {}) as Partial<IWorkbookData>;
    wb.sheets = wb.sheets ?? {};

    const ensureStyle = (styleRef: unknown) => {
      if (typeof styleRef === 'string' && draftWb.styles?.[styleRef]) {
        wb.styles = wb.styles ?? {};
        wb.styles[styleRef] = deepCloneSnapshot(draftWb.styles[styleRef]);
      }
    };

    for (const entry of chosen) {
      const { sheetId, row, col } = entry.location;
      if (entry.key.startsWith('sheet:') && entry.targetType === 'sheet-meta') {
        if (!sheetId) continue;
        if (entry.key.endsWith(':name')) {
          if (wb.sheets[sheetId] && draftWb.sheets?.[sheetId]) {
            wb.sheets[sheetId]!.name = draftWb.sheets[sheetId]!.name;
          }
        } else if (entry.changeType === 'added' && draftWb.sheets?.[sheetId]) {
          wb.sheets[sheetId] = deepCloneSnapshot(draftWb.sheets[sheetId]);
          wb.sheetOrder = wb.sheetOrder ?? Object.keys(wb.sheets);
          if (!wb.sheetOrder.includes(sheetId)) wb.sheetOrder.push(sheetId);
        } else if (entry.changeType === 'removed') {
          delete wb.sheets[sheetId];
          if (wb.sheetOrder) {
            wb.sheetOrder = wb.sheetOrder.filter((id) => id !== sheetId);
          }
        }
      } else if (entry.targetType === 'cell' && sheetId !== undefined && row !== undefined && col !== undefined) {
        const dCell = draftWb.sheets?.[sheetId]?.cellData?.[row]?.[col];
        wb.sheets[sheetId] = wb.sheets[sheetId] ?? ({ id: sheetId, name: entry.location.sheetName ?? sheetId, cellData: {} } as Partial<IWorksheetData>);
        const sheet = wb.sheets[sheetId]!;
        sheet.cellData = sheet.cellData ?? {};
        sheet.cellData[row] = sheet.cellData[row] ?? {};
        if (!dCell || !isSheetCellNonEmpty(dCell)) {
          delete sheet.cellData[row][col];
          if (Object.keys(sheet.cellData[row]).length === 0) {
            delete sheet.cellData[row];
          }
        } else {
          ensureStyle(dCell.s);
          sheet.cellData[row][col] = deepCloneSnapshot(dCell);
        }
      }
    }
    return wb as TSnapshot;
  }

  if (unitType === 'word') {
    let doc = out as Partial<IDocumentData>;
    const draftDoc = (draftSnapshot ?? {}) as Partial<IDocumentData>;
    const draftParas = extractDocParagraphs(draftDoc);
    const paraEdits: Array<{ index: number; nextText: string | undefined }> = [];

    for (const entry of chosen) {
      if (entry.key === 'doc:property:title') {
        doc.title = draftDoc.title;
      } else if (entry.targetType === 'paragraph' && entry.location.paragraphIndex !== undefined) {
        const idx = entry.location.paragraphIndex;
        paraEdits.push({
          index: idx,
          nextText: idx < draftParas.length ? draftParas[idx] : undefined,
        });
      }
    }

    if (paraEdits.length > 0) {
      doc = applyParagraphEditsToDocSnapshot(doc, paraEdits);
    }
    return doc as TSnapshot;
  }

  if (unitType === 'pdf') {
    const pdf = out as IPdfUnitData;
    const draftPdf = (draftSnapshot ?? {}) as IPdfUnitData;
    pdf.document = pdf.document ?? {
      pageSize: draftPdf?.document?.pageSize ?? { width: 595.28, height: 841.89, preset: 'A4' },
      pages: {},
      pageOrder: [],
    };
    pdf.editState = pdf.editState ?? { elementsByPage: {}, elementOrderByPage: {} };

    for (const entry of chosen) {
      const { pageId, elementId } = entry.location;
      if (entry.key === 'pdf:document:pageSize' && draftPdf.document?.pageSize) {
        pdf.document.pageSize = deepCloneSnapshot(draftPdf.document.pageSize);
      } else if (entry.key === 'pdf:document:margins') {
        if (draftPdf.document?.margins) {
          pdf.document.margins = [...draftPdf.document.margins];
        } else {
          delete pdf.document.margins;
        }
      } else if (entry.key === 'pdf:document:pageOrder' && draftPdf.document?.pageOrder) {
        const existing = new Set(pdf.document.pageOrder);
        const reordered = draftPdf.document.pageOrder.filter((id) => existing.has(id));
        for (const id of pdf.document.pageOrder) {
          if (!reordered.includes(id)) reordered.push(id);
        }
        pdf.document.pageOrder = reordered;
      } else if (entry.targetType === 'pdf-page' && pageId) {
        const dPage = draftPdf.document?.pages?.[pageId];
        if (!dPage) {
          delete pdf.document.pages[pageId];
          pdf.document.pageOrder = pdf.document.pageOrder.filter((id) => id !== pageId);
          delete pdf.editState.elementsByPage[pageId];
          delete pdf.editState.elementOrderByPage[pageId];
        } else {
          pdf.document.pages[pageId] = deepCloneSnapshot(dPage);
          if (!pdf.document.pageOrder.includes(pageId)) {
            pdf.document.pageOrder.push(pageId);
          }
          pdf.editState.elementsByPage[pageId] = pdf.editState.elementsByPage[pageId] ?? {};
          pdf.editState.elementOrderByPage[pageId] = pdf.editState.elementOrderByPage[pageId] ?? [];
        }
      } else if (entry.targetType === 'pdf-element' && pageId && elementId) {
        const dEl = draftPdf.editState?.elementsByPage?.[pageId]?.[elementId];
        pdf.editState.elementsByPage[pageId] = pdf.editState.elementsByPage[pageId] ?? {};
        pdf.editState.elementOrderByPage[pageId] = pdf.editState.elementOrderByPage[pageId] ?? [];
        if (!dEl) {
          delete pdf.editState.elementsByPage[pageId][elementId];
          pdf.editState.elementOrderByPage[pageId] = pdf.editState.elementOrderByPage[pageId].filter(
            (id) => id !== elementId
          );
        } else {
          pdf.editState.elementsByPage[pageId][elementId] = deepCloneSnapshot(dEl);
          if (!pdf.editState.elementOrderByPage[pageId].includes(elementId)) {
            pdf.editState.elementOrderByPage[pageId].push(elementId);
          }
        }
      } else if (entry.key.startsWith('pdf:page:') && pageId) {
        const prop = entry.key.split(':')[3] as keyof IPdfPage;
        const dPage = draftPdf.document?.pages?.[pageId];
        if (pdf.document.pages[pageId] && prop) {
          if (dPage && dPage[prop] !== undefined) {
            (pdf.document.pages[pageId] as unknown as Record<string, unknown>)[prop] = deepCloneSnapshot(dPage[prop]);
          } else {
            delete (pdf.document.pages[pageId] as unknown as Record<string, unknown>)[prop];
          }
        }
      } else if (entry.key.startsWith('pdf:metadata:')) {
        const metaKey = entry.key.slice('pdf:metadata:'.length);
        pdf.metadata = pdf.metadata ?? {};
        const dMetaVal = (draftPdf.metadata as Record<string, unknown> | undefined)?.[metaKey];
        if (dMetaVal === undefined) {
          delete (pdf.metadata as Record<string, unknown>)[metaKey];
        } else {
          (pdf.metadata as Record<string, unknown>)[metaKey] = deepCloneSnapshot(dMetaVal);
        }
      }
    }
    return pdf as TSnapshot;
  }

  if (unitType === 'bases') {
    const base = out as Partial<IBaseUnitData>;
    const draftBase = (draftSnapshot ?? {}) as Partial<IBaseUnitData>;
    base.tables = base.tables ?? {};
    base.tableOrder = base.tableOrder ?? Object.keys(base.tables);

    for (const entry of chosen) {
      const { tableId, fieldId, recordId } = entry.location;
      if (entry.key === 'base:prop:name' && draftBase.name !== undefined) {
        base.name = draftBase.name;
      } else if (tableId && entry.key === `base:table:${tableId}`) {
        const dTbl = draftBase.tables?.[tableId];
        if (!dTbl) {
          delete base.tables[tableId];
          base.tableOrder = base.tableOrder.filter((id) => id !== tableId);
        } else {
          base.tables[tableId] = deepCloneSnapshot(dTbl);
          if (!base.tableOrder.includes(tableId)) {
            base.tableOrder.push(tableId);
          }
        }
      } else if (tableId && entry.key === `base:table:${tableId}:name`) {
        if (base.tables[tableId] && draftBase.tables?.[tableId]) {
          base.tables[tableId].name = draftBase.tables[tableId].name;
        }
      } else if (entry.targetType === 'base-field' && tableId && fieldId) {
        const tbl = base.tables[tableId];
        const dField: IBaseField | undefined = draftBase.tables?.[tableId]?.fields?.[fieldId];
        if (!tbl) continue;
        tbl.fields = tbl.fields ?? {};
        tbl.fieldOrder = tbl.fieldOrder ?? Object.keys(tbl.fields);
        if (!dField) {
          delete tbl.fields[fieldId];
          tbl.fieldOrder = tbl.fieldOrder.filter((id) => id !== fieldId);
          for (const rec of Object.values(tbl.records ?? {})) {
            delete rec.cells?.[fieldId];
          }
        } else {
          tbl.fields[fieldId] = deepCloneSnapshot(dField);
          if (!tbl.fieldOrder.includes(fieldId)) {
            tbl.fieldOrder.push(fieldId);
          }
        }
      } else if (entry.targetType === 'base-record' && tableId && recordId) {
        const tbl = base.tables[tableId];
        const dRec: IBaseRecord | undefined = draftBase.tables?.[tableId]?.records?.[recordId];
        if (!tbl) continue;
        tbl.records = tbl.records ?? {};
        tbl.recordOrder = tbl.recordOrder ?? Object.keys(tbl.records);
        if (!dRec) {
          delete tbl.records[recordId];
          tbl.recordOrder = tbl.recordOrder.filter((id) => id !== recordId);
        } else {
          tbl.records[recordId] = deepCloneSnapshot(dRec);
          if (!tbl.recordOrder.includes(recordId)) {
            tbl.recordOrder.push(recordId);
          }
        }
      }
    }
    return base as TSnapshot;
  }

  if (unitType === 'slides') {
    const deck = out as Partial<ISlideUnitData>;
    const draftDeck = (draftSnapshot ?? {}) as Partial<ISlideUnitData>;
    const slidesMap: Record<string, ISlidePage> = deck.slides ?? {};
    const slideOrder: string[] = deck.slideOrder ?? Object.keys(slidesMap);
    deck.slides = slidesMap;
    deck.slideOrder = slideOrder;

    for (const entry of chosen) {
      const slideId = entry.location.slideId ?? entry.location.pageId;
      const elementId = entry.location.elementId;

      if (entry.key === 'slide:deck:name' && draftDeck.name !== undefined) {
        deck.name = draftDeck.name;
      } else if (entry.key === 'slide:deck:slideSize' && draftDeck.slideSize) {
        deck.slideSize = deepCloneSnapshot(draftDeck.slideSize);
      } else if (entry.key === 'slide:deck:theme' && draftDeck.theme) {
        deck.theme = deepCloneSnapshot(draftDeck.theme);
      } else if (entry.key === 'slide:deck:slideOrder' && draftDeck.slideOrder) {
        const curOrder = deck.slideOrder ?? [];
        const existing = new Set<string>(curOrder);
        const reordered: string[] = draftDeck.slideOrder.filter((id) => existing.has(id));
        for (const id of curOrder) {
          if (!reordered.includes(id)) reordered.push(id);
        }
        deck.slideOrder = reordered;
      } else if (entry.targetType === 'slide-page' && slideId) {
        if (entry.key === `slide:page:${slideId}`) {
          const dSlide = draftDeck.slides?.[slideId];
          if (!dSlide) {
            delete slidesMap[slideId];
            deck.slideOrder = (deck.slideOrder ?? []).filter((id) => id !== slideId);
          } else {
            slidesMap[slideId] = deepCloneSnapshot(dSlide);
            deck.slideOrder = deck.slideOrder ?? [];
            if (!deck.slideOrder.includes(slideId)) {
              deck.slideOrder.push(slideId);
            }
          }
        } else {
          const prop = entry.key.slice(`slide:page:${slideId}:`.length) as keyof ISlidePage;
          const mSlide = slidesMap[slideId];
          const dSlide = draftDeck.slides?.[slideId];
          if (mSlide && dSlide && prop) {
            if (dSlide[prop] === undefined) {
              delete (mSlide as unknown as Record<string, unknown>)[prop];
            } else {
              (mSlide as unknown as Record<string, unknown>)[prop] = deepCloneSnapshot(dSlide[prop]);
            }
          }
        }
      } else if (entry.targetType === 'slide-element' && slideId && elementId) {
        const mSlide = slidesMap[slideId];
        const dEl: ISlideElement | undefined = draftDeck.slides?.[slideId]?.elements?.[elementId];
        if (!mSlide) continue;
        mSlide.elements = mSlide.elements ?? {};
        mSlide.elementOrder = mSlide.elementOrder ?? Object.keys(mSlide.elements);
        if (!dEl) {
          delete mSlide.elements[elementId];
          mSlide.elementOrder = mSlide.elementOrder.filter((id) => id !== elementId);
        } else {
          mSlide.elements[elementId] = deepCloneSnapshot(dEl);
          if (!mSlide.elementOrder.includes(elementId)) {
            mSlide.elementOrder.push(elementId);
          }
        }
      }
    }
    return deck as TSnapshot;
  }

  if (unitType === 'boards') {
    const board = out as Partial<IBoardUnitData>;
    const draftBoard = (draftSnapshot ?? {}) as Partial<IBoardUnitData>;
    board.elements = board.elements ?? {};
    board.elementOrder = board.elementOrder ?? Object.keys(board.elements);
    board.frameOrder =
      board.frameOrder ??
      board.elementOrder.filter((id) => board.elements![id]?.type === 'frame');
    board.comments = board.comments ?? [];

    for (const entry of chosen) {
      const { elementId } = entry.location;
      if (entry.key.startsWith('board:prop:')) {
        const prop = entry.key.slice('board:prop:'.length) as 'name' | 'gridStyle' | 'backgroundColor';
        if (draftBoard[prop] !== undefined) {
          (board as Record<string, unknown>)[prop] = draftBoard[prop];
        }
      } else if (
        (entry.targetType === 'board-element' || entry.targetType === 'board-frame') &&
        elementId
      ) {
        const dEl: IBoardElement | undefined = draftBoard.elements?.[elementId];
        if (!dEl) {
          delete board.elements[elementId];
          board.elementOrder = board.elementOrder.filter((id) => id !== elementId);
          board.frameOrder = board.frameOrder.filter((id) => id !== elementId);
        } else {
          board.elements[elementId] = deepCloneSnapshot(dEl);
          if (!board.elementOrder.includes(elementId)) {
            if (dEl.type === 'frame') {
              const firstNonFrame = board.elementOrder.findIndex(
                (id) => board.elements![id]?.type !== 'frame'
              );
              if (firstNonFrame < 0) board.elementOrder.push(elementId);
              else board.elementOrder.splice(firstNonFrame, 0, elementId);
            } else {
              board.elementOrder.push(elementId);
            }
          }
          if (dEl.type === 'frame' && !board.frameOrder.includes(elementId)) {
            board.frameOrder.push(elementId);
          }
        }
      } else if (entry.key.startsWith('board:comment:')) {
        const cid = entry.key.slice('board:comment:'.length);
        const dComment = (draftBoard.comments ?? []).find((c) => c.id === cid);
        const idx = board.comments.findIndex((c) => c.id === cid);
        if (!dComment) {
          if (idx >= 0) board.comments.splice(idx, 1);
        } else if (idx >= 0) {
          board.comments[idx] = deepCloneSnapshot(dComment);
        } else {
          board.comments.push(deepCloneSnapshot(dComment));
        }
      }
    }
    return board as TSnapshot;
  }

  return out;
}

function runThreeWayMerge<TSnapshot>(
  unitType: DesignerType,
  baselineSnapshot: TSnapshot,
  draftSnapshot: TSnapshot,
  trunkSnapshot: TSnapshot,
  conflictWinner: 'none' | 'ours' | 'theirs'
): {
  mergedPreview: TSnapshot;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
} {
  if (unitType === 'excel') {
    return mergeExcelThreeWay(
      baselineSnapshot as Partial<IWorkbookData>,
      draftSnapshot as Partial<IWorkbookData>,
      trunkSnapshot as Partial<IWorkbookData>,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  if (unitType === 'word') {
    return mergeWordThreeWay(
      baselineSnapshot as Partial<IDocumentData>,
      draftSnapshot as Partial<IDocumentData>,
      trunkSnapshot as Partial<IDocumentData>,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  if (unitType === 'pdf') {
    return mergePdfThreeWay(
      baselineSnapshot as IPdfUnitData,
      draftSnapshot as IPdfUnitData,
      trunkSnapshot as IPdfUnitData,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  if (unitType === 'bases') {
    return mergeBasesThreeWay(
      baselineSnapshot as Partial<IBaseUnitData>,
      draftSnapshot as Partial<IBaseUnitData>,
      trunkSnapshot as Partial<IBaseUnitData>,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  if (unitType === 'slides') {
    return mergeSlidesThreeWay(
      baselineSnapshot as Partial<ISlideUnitData>,
      draftSnapshot as Partial<ISlideUnitData>,
      trunkSnapshot as Partial<ISlideUnitData>,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  if (unitType === 'boards') {
    return mergeBoardsThreeWay(
      baselineSnapshot as Partial<IBoardUnitData>,
      draftSnapshot as Partial<IBoardUnitData>,
      trunkSnapshot as Partial<IBoardUnitData>,
      conflictWinner
    ) as unknown as {
      mergedPreview: TSnapshot;
      appliedChanges: IUnitDiffEntry[];
      conflicts: IWorktreeMergeConflict[];
    };
  }
  throw new Error(`Unsupported worktree unitType: ${String(unitType)}`);
}

export function createWorktreeManager(): IWorktreeManager {
  const worktrees = new Map<string, IWorktreeRecord>();
  let nextCounter = 1;

  function requireWorktree(worktreeId: string): IWorktreeRecord {
    const wt = worktrees.get(worktreeId);
    if (!wt) {
      throw new Error(`Worktree "${worktreeId}" does not exist.`);
    }
    return wt;
  }

  function requireWorktreeUnit(wt: IWorktreeRecord, unitId: string): IWorktreeUnitState {
    const unitState = wt.units[unitId];
    if (!unitState) {
      throw new Error(`Unit "${unitId}" is not registered in worktree "${wt.id}".`);
    }
    return unitState;
  }

  function syncPrimaryUnitFields(wt: IWorktreeRecord): void {
    const primary = wt.units[wt.unitId];
    if (!primary) return;
    wt.baselineRevision = primary.baselineRevision;
    wt.draftHeadRevision = primary.draftHeadRevision;
    wt.readyHeadRevision = primary.readyHeadRevision;
    wt.baselineSnapshot = deepCloneSnapshot(primary.baselineSnapshot);
    wt.draftSnapshot = deepCloneSnapshot(primary.draftSnapshot);
    wt.readySnapshot =
      primary.readySnapshot !== null ? deepCloneSnapshot(primary.readySnapshot) : null;
    wt.mergedSnapshot =
      primary.mergedSnapshot !== null ? deepCloneSnapshot(primary.mergedSnapshot) : null;
  }

  function normalizeCreateUnits(
    options: ICreateWorktreeOptions<any>
  ): IWorktreeUnitInit<any>[] {
    if ('units' in options && options.units) {
      if (Array.isArray(options.units)) {
        return options.units;
      }
      return Object.entries(options.units).map(([unitId, u]) => ({
        unitId,
        unitType: u.unitType,
        baselineSnapshot: u.baselineSnapshot,
        baselineRevision: u.baselineRevision,
      }));
    }
    const single = options as ICreateSingleUnitWorktreeOptions<any>;
    return [
      {
        unitId: single.unitId,
        unitType: single.unitType,
        baselineSnapshot: single.baselineSnapshot,
        baselineRevision: single.baselineRevision,
      },
    ];
  }

  function evaluateUnitMergeOverloaded<TSnapshot = unknown>(
    worktreeId: string,
    latestTrunkSnapshot: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot>;
  function evaluateUnitMergeOverloaded<TSnapshot = unknown>(
    worktreeId: string,
    unitId: string,
    latestTrunkSnapshot: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot>;
  function evaluateUnitMergeOverloaded<TSnapshot = unknown>(
    worktreeId: string,
    unitIdOrTrunk: string | TSnapshot,
    maybeTrunk?: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot> {
    const wt = requireWorktree(worktreeId);
    const hasExplicitUnitId = arguments.length >= 3 && typeof unitIdOrTrunk === 'string';
    const targetUnitId = hasExplicitUnitId ? (unitIdOrTrunk as string) : wt.unitId;
    const latestTrunkSnapshot = (hasExplicitUnitId ? maybeTrunk : unitIdOrTrunk) as TSnapshot;

    const unitState = requireWorktreeUnit(wt, targetUnitId);
    const sourceHead = (unitState.readySnapshot ?? unitState.draftSnapshot) as TSnapshot;
    const result = runThreeWayMerge<TSnapshot>(
      unitState.unitType,
      unitState.baselineSnapshot as TSnapshot,
      sourceHead,
      latestTrunkSnapshot,
      'none'
    );

    return {
      worktreeId: wt.id,
      unitId: unitState.unitId,
      unitType: unitState.unitType,
      canAutoMerge: result.conflicts.length === 0,
      mergedPreview: result.mergedPreview,
      appliedChanges: result.appliedChanges,
      conflicts: result.conflicts.map((c) => ({ ...c, unitId: unitState.unitId })),
    };
  }

  return {
    createWorktree<TSnapshot = unknown>(
      options: ICreateWorktreeOptions<TSnapshot>
    ): IWorktreeRecord<TSnapshot> {
      const unitInits = normalizeCreateUnits(options);
      if (unitInits.length === 0) {
        throw new Error('createWorktree requires at least one unit.');
      }
      const primaryInit = unitInits[0];
      const id = options.id ?? `wt-${primaryInit.unitId}-${nextCounter++}`;
      if (worktrees.has(id)) {
        throw new Error(`Worktree "${id}" already exists.`);
      }
      const now = new Date().toISOString();
      const unitIds: string[] = [];
      const unitsMap: Record<string, IWorktreeUnitState> = {};

      for (const init of unitInits) {
        const uid = init.unitId.trim();
        if (!uid) {
          throw new Error('Worktree unitId cannot be empty.');
        }
        if (unitsMap[uid]) {
          throw new Error(`Duplicate unitId "${uid}" in worktree "${id}".`);
        }
        const baseRev = init.baselineRevision ?? 0;
        const clonedBase = deepCloneSnapshot(init.baselineSnapshot);
        unitIds.push(uid);
        unitsMap[uid] = {
          unitId: uid,
          unitType: init.unitType,
          baselineRevision: baseRev,
          draftHeadRevision: baseRev,
          readyHeadRevision: null,
          baselineSnapshot: clonedBase,
          draftSnapshot: deepCloneSnapshot(clonedBase),
          readySnapshot: null,
          mergedSnapshot: null,
          commits: [],
        };
      }

      const primaryUnit = unitsMap[unitIds[0]];
      const record: IWorktreeRecord<TSnapshot> = {
        id,
        unitId: primaryUnit.unitId,
        unitType: primaryUnit.unitType,
        unitIds,
        units: unitsMap,
        author: options.author ?? 'agent',
        status: 'draft',
        baselineRevision: primaryUnit.baselineRevision,
        draftHeadRevision: primaryUnit.draftHeadRevision,
        readyHeadRevision: null,
        baselineSnapshot: deepCloneSnapshot(primaryUnit.baselineSnapshot) as TSnapshot,
        draftSnapshot: deepCloneSnapshot(primaryUnit.draftSnapshot) as TSnapshot,
        readySnapshot: null,
        mergedSnapshot: null,
        commits: [],
        createdAt: now,
        updatedAt: now,
      };

      worktrees.set(id, record as IWorktreeRecord);
      return deepCloneSnapshot(record);
    },

    addUnitToWorktree<TSnapshot = unknown>(
      worktreeId: string,
      unitInit: IWorktreeUnitInit<TSnapshot>
    ): IWorktreeRecord {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'ready') {
        throw new Error(
          `Worktree "${worktreeId}" is in "ready" status and frozen against edits. Call reopenWorktree("${worktreeId}") before adding units.`
        );
      }
      if (wt.status !== 'draft') {
        throw new Error(`Cannot add unit to worktree "${worktreeId}" in "${wt.status}" status.`);
      }
      const uid = unitInit.unitId.trim();
      if (!uid) {
        throw new Error('addUnitToWorktree requires a non-empty unitId.');
      }
      if (wt.units[uid]) {
        throw new Error(`Unit "${uid}" already exists in worktree "${worktreeId}".`);
      }
      const baseRev = unitInit.baselineRevision ?? 0;
      const clonedBase = deepCloneSnapshot(unitInit.baselineSnapshot);
      wt.unitIds.push(uid);
      wt.units[uid] = {
        unitId: uid,
        unitType: unitInit.unitType,
        baselineRevision: baseRev,
        draftHeadRevision: baseRev,
        readyHeadRevision: null,
        baselineSnapshot: clonedBase,
        draftSnapshot: deepCloneSnapshot(clonedBase),
        readySnapshot: null,
        mergedSnapshot: null,
        commits: [],
      };
      wt.updatedAt = new Date().toISOString();
      return deepCloneSnapshot(wt);
    },

    getWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      return deepCloneSnapshot(requireWorktree(worktreeId)) as IWorktreeRecord<TSnapshot>;
    },

    listWorktrees(unitId?: string): IWorktreeRecord[] {
      const all = Array.from(worktrees.values());
      const filtered = unitId
        ? all.filter((wt) => wt.unitId === unitId || wt.unitIds.includes(unitId))
        : all;
      return filtered.map((wt) => deepCloneSnapshot(wt));
    },

    commit<TSnapshot = unknown>(
      worktreeId: string,
      nextSnapshot: TSnapshot,
      summary = 'Update draft',
      author?: string
    ): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      return this.commitUnit(
        worktreeId,
        wt.unitId,
        nextSnapshot,
        summary,
        author
      ) as IWorktreeRecord<TSnapshot>;
    },

    commitUnit<TSnapshot = unknown>(
      worktreeId: string,
      unitId: string,
      nextSnapshot: TSnapshot,
      summary = 'Update draft',
      author?: string
    ): IWorktreeRecord {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'ready') {
        throw new Error(
          `Worktree "${worktreeId}" is in "ready" status and frozen against edits. Call reopenWorktree("${worktreeId}") before committing.`
        );
      }
      if (wt.status !== 'draft' && wt.status !== 'partially-merged') {
        throw new Error(`Cannot commit to worktree "${worktreeId}" in "${wt.status}" status.`);
      }

      const unitState = requireWorktreeUnit(wt, unitId);
      const diff = compareUnitSnapshots(unitState.unitType, unitState.draftSnapshot, nextSnapshot);
      const nextRevision = unitState.draftHeadRevision + 1;
      const now = new Date().toISOString();

      unitState.draftHeadRevision = nextRevision;
      unitState.draftSnapshot = deepCloneSnapshot(nextSnapshot);
      const commitRec: IWorktreeCommitRecord = {
        revision: nextRevision,
        unitId: unitState.unitId,
        summary,
        author: author ?? wt.author,
        timestamp: now,
        changeset: diff.entries,
      };
      unitState.commits.push(commitRec);
      wt.commits.push(deepCloneSnapshot(commitRec));
      wt.updatedAt = now;
      syncPrimaryUnitFields(wt);

      return deepCloneSnapshot(wt);
    },

    markReady<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'merged' || wt.status === 'discarded') {
        throw new Error(`Cannot mark "${wt.status}" worktree "${worktreeId}" as ready.`);
      }
      for (const uid of wt.unitIds) {
        const u = wt.units[uid];
        if (!u) continue;
        u.readyHeadRevision = u.draftHeadRevision;
        u.readySnapshot = deepCloneSnapshot(u.draftSnapshot);
      }
      wt.status = 'ready';
      wt.updatedAt = new Date().toISOString();
      syncPrimaryUnitFields(wt);
      return deepCloneSnapshot(wt) as IWorktreeRecord<TSnapshot>;
    },

    reopenWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'merged' || wt.status === 'discarded') {
        throw new Error(`Cannot reopen "${wt.status}" worktree "${worktreeId}".`);
      }
      for (const uid of wt.unitIds) {
        const u = wt.units[uid];
        if (!u) continue;
        u.readyHeadRevision = null;
        u.readySnapshot = null;
      }
      wt.status = 'draft';
      wt.updatedAt = new Date().toISOString();
      syncPrimaryUnitFields(wt);
      return deepCloneSnapshot(wt) as IWorktreeRecord<TSnapshot>;
    },

    discardWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'merged') {
        throw new Error(`Cannot discard already merged worktree "${worktreeId}".`);
      }
      wt.status = 'discarded';
      wt.updatedAt = new Date().toISOString();
      return deepCloneSnapshot(wt) as IWorktreeRecord<TSnapshot>;
    },

    evaluateUnitMerge: evaluateUnitMergeOverloaded,

    evaluateWorktreeMerge(
      worktreeId: string,
      trunkSnapshotsByUnitId: Record<string, unknown>
    ): IWorktreeMultiUnitMergeEvaluation {
      const wt = requireWorktree(worktreeId);
      const unitEvaluations: Record<string, IWorktreeMergeEvaluation> = {};
      const allConflicts: IWorktreeMergeConflict[] = [];
      let canAutoMerge = true;

      for (const uid of wt.unitIds) {
        const trunkSnap = trunkSnapshotsByUnitId[uid];
        const evaluation = evaluateUnitMergeOverloaded(worktreeId, uid, trunkSnap);
        unitEvaluations[uid] = evaluation;
        if (!evaluation.canAutoMerge) {
          canAutoMerge = false;
          allConflicts.push(...evaluation.conflicts);
        }
      }

      return {
        worktreeId: wt.id,
        canAutoMerge,
        unitIds: [...wt.unitIds],
        unitEvaluations,
        conflicts: allConflicts,
      };
    },

    mergeWorktree<TSnapshot = unknown>(
      worktreeId: string,
      latestTrunkSnapshot: TSnapshot,
      options?: IWorktreeMergeOptions
    ): IWorktreeMergeResult<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'discarded') {
        throw new Error(`Cannot merge discarded worktree "${worktreeId}".`);
      }
      if (wt.status === 'merged') {
        throw new Error(`Worktree "${worktreeId}" has already been merged.`);
      }

      const strategy: WorktreeConflictStrategy = options?.conflictStrategy ?? 'fail';
      const conflictWinner =
        strategy === 'ours' ? 'ours' : strategy === 'theirs' ? 'theirs' : 'none';

      const trunkObj =
        latestTrunkSnapshot && typeof latestTrunkSnapshot === 'object'
          ? (latestTrunkSnapshot as Record<string, unknown>)
          : null;
      const unwrappedUnitsObj =
        trunkObj &&
        trunkObj.units &&
        typeof trunkObj.units === 'object' &&
        !Array.isArray(trunkObj.units)
          ? (trunkObj.units as Record<string, unknown>)
          : null;
      const isMultiUnitTrunkMap =
        wt.unitIds.length > 1 ||
        Boolean(unwrappedUnitsObj) ||
        Boolean(
          trunkObj &&
            !Array.isArray(trunkObj) &&
            wt.unitIds.every((uid) => Object.prototype.hasOwnProperty.call(trunkObj, uid)) &&
            !('sheets' in trunkObj) &&
            !('body' in trunkObj) &&
            !('document' in trunkObj) &&
            !('slides' in trunkObj) &&
            !('tables' in trunkObj) &&
            !('elements' in trunkObj)
        );

      if (isMultiUnitTrunkMap) {
        const trunkMap = (unwrappedUnitsObj ?? trunkObj ?? {}) as Record<string, unknown>;
        const resolveTrunkUnitSnap = (entry: unknown): unknown => {
          if (
            entry &&
            typeof entry === 'object' &&
            !Array.isArray(entry) &&
            'snapshot' in (entry as Record<string, unknown>)
          ) {
            return (entry as { snapshot: unknown }).snapshot;
          }
          return entry;
        };
        const mergedUnitIds: string[] = [];
        const unitResults: Record<string, IWorktreeMergeResult> = {};
        const mergedSnapshotsByUnitId: Record<string, unknown> = {};
        const allApplied: IUnitDiffEntry[] = [];
        const allConflicts: IWorktreeMergeConflict[] = [];
        let failedUnitId: string | undefined;

        for (const uid of wt.unitIds) {
          const uState = requireWorktreeUnit(wt, uid);
          if (uState.mergedSnapshot !== null) {
            mergedUnitIds.push(uid);
            mergedSnapshotsByUnitId[uid] = deepCloneSnapshot(uState.mergedSnapshot);
            continue;
          }

          if (!Object.prototype.hasOwnProperty.call(trunkMap, uid)) {
            failedUnitId = uid;
            const missingConflict: IWorktreeMergeConflict = {
              key: `unit:${uid}:missing-trunk`,
              unitId: uid,
              unitType: uState.unitType,
              targetType: 'property',
              location: { path: uid },
              baselineValue: null,
              draftValue: null,
              trunkValue: undefined,
              message: `Missing latest trunk snapshot for unit "${uid}" during multi-unit worktree merge.`,
            };
            allConflicts.push(missingConflict);
            unitResults[uid] = {
              merged: false,
              status: wt.status,
              mergedSnapshot: uState.draftSnapshot,
              appliedChanges: [],
              conflicts: [missingConflict],
            };
            break;
          }

          const sourceHead = uState.readySnapshot ?? uState.draftSnapshot;
          const res = runThreeWayMerge(
            uState.unitType,
            uState.baselineSnapshot,
            sourceHead,
            resolveTrunkUnitSnap(trunkMap[uid]),
            conflictWinner
          );
          const taggedConflicts = res.conflicts.map((c) => ({ ...c, unitId: uid }));

          if (taggedConflicts.length > 0 && strategy === 'fail') {
            failedUnitId = uid;
            allConflicts.push(...taggedConflicts);
            unitResults[uid] = {
              merged: false,
              status: wt.status,
              mergedSnapshot: res.mergedPreview,
              appliedChanges: res.appliedChanges,
              conflicts: taggedConflicts,
            };
            break;
          }

          uState.mergedSnapshot = deepCloneSnapshot(res.mergedPreview);
          mergedUnitIds.push(uid);
          mergedSnapshotsByUnitId[uid] = deepCloneSnapshot(res.mergedPreview);
          allApplied.push(...res.appliedChanges);
          allConflicts.push(...taggedConflicts);
          unitResults[uid] = {
            merged: true,
            status: 'merged',
            mergedSnapshot: deepCloneSnapshot(res.mergedPreview),
            appliedChanges: res.appliedChanges,
            conflicts: taggedConflicts,
            resolvedStrategy: taggedConflicts.length > 0 ? strategy : undefined,
          };
        }

        wt.updatedAt = new Date().toISOString();

        if (failedUnitId) {
          if (mergedUnitIds.length > 0) {
            wt.status = 'partially-merged';
          }
          syncPrimaryUnitFields(wt);
          return {
            merged: false,
            partiallyMerged: mergedUnitIds.length > 0,
            status: wt.status,
            mergedSnapshot: (mergedSnapshotsByUnitId[wt.unitId] ??
              wt.draftSnapshot) as TSnapshot,
            appliedChanges: allApplied,
            conflicts: allConflicts,
            mergedUnitIds,
            failedUnitId,
            unitResults,
            mergedSnapshotsByUnitId,
          };
        }

        wt.status = 'merged';
        syncPrimaryUnitFields(wt);
        return {
          merged: true,
          partiallyMerged: false,
          status: 'merged',
          mergedSnapshot: (mergedSnapshotsByUnitId[wt.unitId] ??
            wt.mergedSnapshot) as TSnapshot,
          appliedChanges: allApplied,
          conflicts: allConflicts,
          resolvedStrategy: allConflicts.length > 0 ? strategy : undefined,
          mergedUnitIds,
          unitResults,
          mergedSnapshotsByUnitId,
        };
      }

      const primaryUnit = requireWorktreeUnit(wt, wt.unitId);
      const sourceHead = (primaryUnit.readySnapshot ?? primaryUnit.draftSnapshot) as TSnapshot;

      const result = runThreeWayMerge<TSnapshot>(
        primaryUnit.unitType,
        primaryUnit.baselineSnapshot as TSnapshot,
        sourceHead,
        latestTrunkSnapshot,
        conflictWinner
      );

      if (result.conflicts.length > 0 && strategy === 'fail') {
        return {
          merged: false,
          status: wt.status,
          mergedSnapshot: result.mergedPreview,
          appliedChanges: result.appliedChanges,
          conflicts: result.conflicts,
        };
      }

      primaryUnit.mergedSnapshot = deepCloneSnapshot(result.mergedPreview);
      wt.status = 'merged';
      wt.updatedAt = new Date().toISOString();
      syncPrimaryUnitFields(wt);

      return {
        merged: true,
        status: 'merged',
        mergedSnapshot: deepCloneSnapshot(result.mergedPreview),
        appliedChanges: result.appliedChanges,
        conflicts: result.conflicts,
        resolvedStrategy: result.conflicts.length > 0 ? strategy : undefined,
        mergedUnitIds: [wt.unitId],
      };
    },
  };
}

export interface IWorktreeContentInspectionCommandOptions {
  worktreeManager: IWorktreeManager;
  getTrunkUnit: (
    unitId: string
  ) => { unitType: DesignerType; snapshot: unknown; revision?: number } | undefined;
}

export interface IWorktreeContentInspectionTarget {
  source: 'trunk' | 'worktree';
  worktreeId?: string;
  unitId: string;
  unitType: DesignerType;
  revision: number;
  snapshot: unknown;
}

/**
 * CLI / Agent content-inspection command guard requiring an explicit `--trunk` or `--worktree <id>` target flag.
 */
export function createWorktreeContentInspectionCommand(
  options: IWorktreeContentInspectionCommandOptions
) {
  function parseArgs(argv: string[]): {
    trunk: boolean;
    worktreeId?: string;
    unitId?: string;
  } {
    let trunk = false;
    let worktreeId: string | undefined;
    let unitId: string | undefined;

    for (let i = 0; i < argv.length; i++) {
      const arg = argv[i];
      if (arg === '--trunk') {
        trunk = true;
      } else if (arg === '--worktree') {
        worktreeId = argv[++i];
      } else if (arg.startsWith('--worktree=')) {
        worktreeId = arg.slice('--worktree='.length);
      } else if (arg === '--unit' || arg === '--unit-id') {
        unitId = argv[++i];
      } else if (arg.startsWith('--unit=')) {
        unitId = arg.slice('--unit='.length);
      } else if (arg.startsWith('--unit-id=')) {
        unitId = arg.slice('--unit-id='.length);
      } else if (!arg.startsWith('-') && !unitId) {
        unitId = arg;
      }
    }

    return { trunk, worktreeId, unitId };
  }

  function execute(
    argvOrInput:
      | string[]
      | {
          trunk?: boolean;
          worktreeId?: string;
          unitId?: string;
        }
  ): IWorktreeContentInspectionTarget {
    const parsed = Array.isArray(argvOrInput) ? parseArgs(argvOrInput) : argvOrInput;
    const isTrunk = Boolean(parsed.trunk);
    const wtId = parsed.worktreeId?.trim() || undefined;

    if (!isTrunk && !wtId) {
      throw new Error(
        'Explicit inspection target required: specify either "--trunk" or "--worktree <id>".'
      );
    }
    if (isTrunk && wtId) {
      throw new Error(
        'Conflicting inspection target flags: cannot specify both "--trunk" and "--worktree <id>".'
      );
    }

    if (isTrunk) {
      const uid = parsed.unitId?.trim();
      if (!uid) {
        throw new Error('Trunk inspection requires a target unitId ("--unit <unitId>").');
      }
      const trunkUnit = options.getTrunkUnit(uid);
      if (!trunkUnit) {
        throw new Error(`Trunk unit "${uid}" was not found.`);
      }
      return {
        source: 'trunk',
        unitId: uid,
        unitType: trunkUnit.unitType,
        revision: trunkUnit.revision ?? 0,
        snapshot: deepCloneSnapshot(trunkUnit.snapshot),
      };
    }

    const wt = options.worktreeManager.getWorktree(wtId!);
    const targetUnitId = parsed.unitId?.trim() || wt.unitId;
    const unitState = wt.units[targetUnitId];
    if (!unitState) {
      throw new Error(`Unit "${targetUnitId}" does not exist in worktree "${wtId}".`);
    }
    const effectiveSnapshot = unitState.readySnapshot ?? unitState.draftSnapshot;
    const effectiveRev = unitState.readyHeadRevision ?? unitState.draftHeadRevision;

    return {
      source: 'worktree',
      worktreeId: wt.id,
      unitId: unitState.unitId,
      unitType: unitState.unitType,
      revision: effectiveRev,
      snapshot: deepCloneSnapshot(effectiveSnapshot),
    };
  }

  return {
    parseArgs,
    execute,
  };
}
