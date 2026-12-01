import type { IDocumentBody, IDocumentData, IWorkbookData, IWorksheetData } from '@univerjs/core';
import { spliceDocumentBodySpan } from '@yudao/univer-docs';
import type { IPdfPageElement, IPdfUnitData } from '@yudao/univer-pdfs';
import { cellCoordsToA1 } from '@yudao/univer-sheets';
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
} from './history-compare';
import type { DesignerType } from './types';

export type WorktreeStatus = 'draft' | 'ready' | 'merged' | 'discarded';
export type WorktreeConflictStrategy = 'fail' | 'ours' | 'theirs';

export interface IWorktreeCommitRecord {
  revision: number;
  summary: string;
  author: string;
  timestamp: string;
  changeset: IUnitDiffEntry[];
}

export interface IWorktreeRecord<TSnapshot = unknown> {
  id: string;
  unitId: string;
  unitType: DesignerType;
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

export interface ICreateWorktreeOptions<TSnapshot = unknown> {
  id?: string;
  unitId: string;
  unitType: DesignerType;
  baselineSnapshot: TSnapshot;
  baselineRevision?: number;
  author?: string;
}

export interface IWorktreeMergeConflict {
  key: string;
  unitType: DesignerType;
  targetType: 'cell' | 'sheet-meta' | 'paragraph' | 'pdf-element' | 'property';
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

export interface IWorktreeMergeOptions {
  conflictStrategy?: WorktreeConflictStrategy;
}

export interface IWorktreeMergeResult<TSnapshot = unknown> {
  merged: boolean;
  status: WorktreeStatus;
  mergedSnapshot: TSnapshot;
  appliedChanges: IUnitDiffEntry[];
  conflicts: IWorktreeMergeConflict[];
  resolvedStrategy?: WorktreeConflictStrategy;
}

export interface IWorktreeManager {
  createWorktree<TSnapshot = unknown>(
    options: ICreateWorktreeOptions<TSnapshot>
  ): IWorktreeRecord<TSnapshot>;
  getWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  listWorktrees(unitId?: string): IWorktreeRecord[];
  commit<TSnapshot = unknown>(
    worktreeId: string,
    nextSnapshot: TSnapshot,
    summary?: string,
    author?: string
  ): IWorktreeRecord<TSnapshot>;
  markReady<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  reopenWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  discardWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot>;
  evaluateUnitMerge<TSnapshot = unknown>(
    worktreeId: string,
    latestTrunkSnapshot: TSnapshot
  ): IWorktreeMergeEvaluation<TSnapshot>;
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

  const bByPage = baseline?.editState?.elementsByPage ?? {};
  const dByPage = draft?.editState?.elementsByPage ?? {};
  const tByPage = trunk?.editState?.elementsByPage ?? {};

  const allPageIds = Array.from(
    new Set([
      ...(baseline?.document?.pageOrder ?? []),
      ...Object.keys(bByPage),
      ...(draft?.document?.pageOrder ?? []),
      ...Object.keys(dByPage),
      ...(trunk?.document?.pageOrder ?? []),
      ...Object.keys(tByPage),
    ])
  );

  for (const pageId of allPageIds) {
    if (!merged.document.pages[pageId] && draft?.document?.pages?.[pageId]) {
      merged.document.pages[pageId] = deepCloneSnapshot(draft.document.pages[pageId]);
      if (!merged.document.pageOrder.includes(pageId)) {
        merged.document.pageOrder.push(pageId);
      }
    }

    const bEls = bByPage[pageId] ?? {};
    const dEls = dByPage[pageId] ?? {};
    const tEls = tByPage[pageId] ?? {};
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

  return { mergedPreview: merged, appliedChanges, conflicts };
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

  return {
    createWorktree<TSnapshot = unknown>(
      options: ICreateWorktreeOptions<TSnapshot>
    ): IWorktreeRecord<TSnapshot> {
      const id = options.id ?? `wt-${options.unitId}-${nextCounter++}`;
      if (worktrees.has(id)) {
        throw new Error(`Worktree "${id}" already exists.`);
      }
      const now = new Date().toISOString();
      const baseRev = options.baselineRevision ?? 0;
      const clonedBase = deepCloneSnapshot(options.baselineSnapshot);

      const record: IWorktreeRecord<TSnapshot> = {
        id,
        unitId: options.unitId,
        unitType: options.unitType,
        author: options.author ?? 'agent',
        status: 'draft',
        baselineRevision: baseRev,
        draftHeadRevision: baseRev,
        readyHeadRevision: null,
        baselineSnapshot: clonedBase,
        draftSnapshot: deepCloneSnapshot(clonedBase),
        readySnapshot: null,
        mergedSnapshot: null,
        commits: [],
        createdAt: now,
        updatedAt: now,
      };

      worktrees.set(id, record as IWorktreeRecord);
      return deepCloneSnapshot(record);
    },

    getWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      return deepCloneSnapshot(requireWorktree(worktreeId)) as IWorktreeRecord<TSnapshot>;
    },

    listWorktrees(unitId?: string): IWorktreeRecord[] {
      const all = Array.from(worktrees.values());
      const filtered = unitId ? all.filter((wt) => wt.unitId === unitId) : all;
      return filtered.map((wt) => deepCloneSnapshot(wt));
    },

    commit<TSnapshot = unknown>(
      worktreeId: string,
      nextSnapshot: TSnapshot,
      summary = 'Update draft',
      author?: string
    ): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'ready') {
        throw new Error(
          `Worktree "${worktreeId}" is in "ready" status and frozen against edits. Call reopenWorktree("${worktreeId}") before committing.`
        );
      }
      if (wt.status !== 'draft') {
        throw new Error(`Cannot commit to worktree "${worktreeId}" in "${wt.status}" status.`);
      }

      const diff = compareUnitSnapshots(wt.unitType, wt.draftSnapshot, nextSnapshot);
      const nextRevision = wt.draftHeadRevision + 1;
      const now = new Date().toISOString();

      wt.draftHeadRevision = nextRevision;
      wt.draftSnapshot = deepCloneSnapshot(nextSnapshot);
      wt.updatedAt = now;
      wt.commits.push({
        revision: nextRevision,
        summary,
        author: author ?? wt.author,
        timestamp: now,
        changeset: diff.entries,
      });

      return deepCloneSnapshot(wt) as IWorktreeRecord<TSnapshot>;
    },

    markReady<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'merged' || wt.status === 'discarded') {
        throw new Error(`Cannot mark "${wt.status}" worktree "${worktreeId}" as ready.`);
      }
      wt.readyHeadRevision = wt.draftHeadRevision;
      wt.readySnapshot = deepCloneSnapshot(wt.draftSnapshot);
      wt.status = 'ready';
      wt.updatedAt = new Date().toISOString();
      return deepCloneSnapshot(wt) as IWorktreeRecord<TSnapshot>;
    },

    reopenWorktree<TSnapshot = unknown>(worktreeId: string): IWorktreeRecord<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      if (wt.status === 'merged' || wt.status === 'discarded') {
        throw new Error(`Cannot reopen "${wt.status}" worktree "${worktreeId}".`);
      }
      wt.status = 'draft';
      wt.readyHeadRevision = null;
      wt.readySnapshot = null;
      wt.updatedAt = new Date().toISOString();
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

    evaluateUnitMerge<TSnapshot = unknown>(
      worktreeId: string,
      latestTrunkSnapshot: TSnapshot
    ): IWorktreeMergeEvaluation<TSnapshot> {
      const wt = requireWorktree(worktreeId);
      const sourceHead = (wt.readySnapshot ?? wt.draftSnapshot) as TSnapshot;
      const result = runThreeWayMerge<TSnapshot>(
        wt.unitType,
        wt.baselineSnapshot as TSnapshot,
        sourceHead,
        latestTrunkSnapshot,
        'none'
      );

      return {
        worktreeId: wt.id,
        unitId: wt.unitId,
        unitType: wt.unitType,
        canAutoMerge: result.conflicts.length === 0,
        mergedPreview: result.mergedPreview,
        appliedChanges: result.appliedChanges,
        conflicts: result.conflicts,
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
      const sourceHead = (wt.readySnapshot ?? wt.draftSnapshot) as TSnapshot;
      const conflictWinner =
        strategy === 'ours' ? 'ours' : strategy === 'theirs' ? 'theirs' : 'none';

      const result = runThreeWayMerge<TSnapshot>(
        wt.unitType,
        wt.baselineSnapshot as TSnapshot,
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

      wt.status = 'merged';
      wt.mergedSnapshot = deepCloneSnapshot(result.mergedPreview);
      wt.updatedAt = new Date().toISOString();

      return {
        merged: true,
        status: 'merged',
        mergedSnapshot: deepCloneSnapshot(result.mergedPreview),
        appliedChanges: result.appliedChanges,
        conflicts: result.conflicts,
        resolvedStrategy: result.conflicts.length > 0 ? strategy : undefined,
      };
    },
  };
}
