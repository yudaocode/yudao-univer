import {
  type ICellData,
  type IDocumentData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
  UniverInstanceType,
} from '@univerjs/core';
import type {
  IBaseField,
  IBaseRecord,
  IBaseUnitData,
} from '@yudaocode/univer-bases';
import type {
  IBoardCommentPin,
  IBoardElement,
  IBoardFrameElement,
  IBoardUnitData,
} from '@yudaocode/univer-boards';
import { listDocSdtControls } from '@yudaocode/univer-docs';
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
import type { DesignerType } from './types';

export type UnitDiffChangeType = 'added' | 'removed' | 'modified';
export type UnitDiffColor = 'green' | 'red' | 'blue';

export type UnitDiffTargetType =
  | 'cell'
  | 'sheet-meta'
  | 'paragraph'
  | 'sdt'
  | 'pdf-element'
  | 'pdf-page'
  | 'base-record'
  | 'base-field'
  | 'slide-page'
  | 'slide-element'
  | 'board-element'
  | 'board-frame'
  | 'property';

export interface IUnitDiffLocation {
  sheetId?: string;
  sheetName?: string;
  row?: number;
  col?: number;
  cellA1?: string;
  paragraphIndex?: number;
  controlId?: string;
  pageId?: string;
  elementId?: string;
  tableId?: string;
  tableName?: string;
  fieldId?: string;
  fieldName?: string;
  recordId?: string;
  slideId?: string;
  slideTitle?: string;
  frameId?: string;
  frameTitle?: string;
  path?: string;
}

export interface IUnitDiffEntry {
  key: string;
  unitType: DesignerType;
  targetType: UnitDiffTargetType;
  changeType: UnitDiffChangeType;
  color: UnitDiffColor;
  location: IUnitDiffLocation;
  beforeValue?: unknown;
  afterValue?: unknown;
  description: string;
  contextWindow?: {
    offset: number;
    limit: number;
    hasMoreBefore: boolean;
    hasMoreAfter: boolean;
  };
}

export enum UnitComparisonFidelity {
  SNAPSHOT = 'snapshot',
  HISTORY = 'history',
}

export enum UnitComparisonDetailLevel {
  SUMMARY = 'summary',
  FULL = 'full',
}

export interface IUnitCompareSummary {
  added: number;
  removed: number;
  modified: number;
  total: number;
}

export interface IUnitCompareResult {
  unitType: DesignerType;
  summary: IUnitCompareSummary;
  entries: IUnitDiffEntry[];
}

export interface IUnitComparisonInput {
  comparisonId?: string;
  unitId?: string;
  type: DesignerType | UniverInstanceType | string;
  fidelity?: UnitComparisonFidelity | 'snapshot' | 'history';
  leftData: unknown;
  rightData: unknown;
  unsupportedMutationIds?: string[];
  codes?: string[];
}

export interface IUnitComparisonDiagnostics {
  readiness: 'ready' | 'partial' | 'unsupported';
  codes: string[];
  unsupportedMutationIds: string[];
}

export interface IUnitComparisonCoverage {
  totalScopes: number;
  matchedScopes: number;
  evaluatedEntries: number;
  complete: boolean;
}

export interface IUnitComparisonQueryOptions {
  /**
   * Optional scope filter (e.g. Excel `sheetId` / `sheetName`, PDF `pageId` / `'metadata'` / `'layers'`,
   * Word `controlId` / `'paragraph'` / `'sdt'`, or location `path` prefix).
   */
  scope?: string;
  /** `'summary'` omits `beforeValue` / `afterValue` payloads; `'full'` (default) returns complete entries */
  detail?: UnitComparisonDetailLevel | 'summary' | 'full';
  changeTypes?: Array<UnitDiffChangeType>;
  cursor?: number;
  offset?: number;
  limit?: number;
  contextOffset?: number;
  contextLimit?: number;
}

export interface IUnitComparisonQueryResult {
  comparisonId: string;
  unitId: string;
  type: DesignerType;
  fidelity: UnitComparisonFidelity;
  scopes: string[];
  summary: IUnitCompareSummary;
  coverage: IUnitComparisonCoverage;
  items: IUnitDiffEntry[];
  nextCursor: number | null;
  totalCount: number;
  hasMore: boolean;
  page: {
    offset: number;
    limit: number;
    hasMore: boolean;
  };
  diagnostics: IUnitComparisonDiagnostics;
}

export interface IPreparedUnitComparisonSession {
  readonly comparisonId?: string;
  readonly unitId?: string;
  readonly unitType: DesignerType;
  readonly fidelity?: UnitComparisonFidelity;
  getSummary(scope?: string): IUnitCompareSummary;
  query(options?: IUnitComparisonQueryOptions): IUnitComparisonQueryResult;
  getScopes?(): string[];
  getDiagnostics?(): IUnitComparisonDiagnostics;
}

export interface IUnitComparisonAdapter<TSnapshot = unknown> {
  readonly unitType: DesignerType;
  compare(
    leftData: TSnapshot,
    rightData: TSnapshot,
    options?: { contextOffset?: number; contextLimit?: number }
  ): IUnitCompareResult;
}

export interface IUnitComparisonEngine {
  registerAdapter<TSnapshot = unknown>(adapter: IUnitComparisonAdapter<TSnapshot>): void;
  getAdapter(unitType: DesignerType): IUnitComparisonAdapter | undefined;
  compareUnitData(
    input: IUnitComparisonInput,
    query?: IUnitComparisonQueryOptions
  ): IUnitComparisonQueryResult;
  prepareUnitComparison(input: IUnitComparisonInput): FUnitComparison;
}

export interface IFUniverComparisonMixin {
  compareUnits(
    unitType: DesignerType,
    beforeSnapshot: unknown,
    afterSnapshot: unknown
  ): FUnitComparison;
  compareUnitData(
    input: IUnitComparisonInput,
    query?: IUnitComparisonQueryOptions
  ): IUnitComparisonQueryResult;
  prepareUnitComparison(input: IUnitComparisonInput): FUnitComparison;
  prepareUnitComparison(
    unitType: DesignerType,
    beforeSnapshot: unknown,
    afterSnapshot: unknown
  ): FUnitComparison;
}

export interface ICellBlameRecord {
  revision: number;
  author: string;
  timestamp: string;
  label?: string;
  beforeValue: unknown;
  afterValue: unknown;
  beforeFormula?: string;
  afterFormula?: string;
}

interface IExcelSheetCompactPatch {
  metaDelta?: Record<string, unknown>;
  cells?: Array<{ r: number; c: number; cell: Nullable<ICellData> }>;
}

interface IExcelCompactPatch {
  kind: 'excel';
  topDelta?: Record<string, unknown>;
  stylesDelta?: Record<string, Nullable<IStyleData> | null>;
  sheetOrder?: string[];
  addedSheets?: Record<string, Partial<IWorksheetData>>;
  removedSheets?: string[];
  sheetPatches?: Record<string, IExcelSheetCompactPatch>;
}

interface IWordCompactPatch {
  kind: 'word';
  topDelta?: Record<string, unknown>;
  bodyDelta?: Record<string, unknown>;
}

interface IPdfPageElementsPatch {
  upserted?: Record<string, IPdfPageElement>;
  removed?: string[];
  order?: string[];
}

interface IPdfCompactPatch {
  kind: 'pdf';
  topDelta?: Record<string, unknown>;
  documentDelta?: {
    pageSize?: IPdfUnitData['document']['pageSize'];
    margins?: IPdfUnitData['document']['margins'] | null;
    pageOrder?: string[];
    upsertedPages?: Record<string, IPdfPage>;
    removedPages?: string[];
  };
  elementsByPageDelta?: Record<string, IPdfPageElementsPatch>;
  suppressedSourceIds?: string[] | null;
  nativeTextSpansByPage?: Record<string, IPdfNativeTextSpan[]> | null;
}

interface ISnapshotReplaceCompactPatch {
  kind: 'bases' | 'slides' | 'boards';
  snapshot: unknown;
}

export type ICompactChangesetPatch =
  | IExcelCompactPatch
  | IWordCompactPatch
  | IPdfCompactPatch
  | ISnapshotReplaceCompactPatch;

export interface IUnitRevisionRecord<TSnapshot = unknown> {
  unitId: string;
  unitType: DesignerType;
  revision: number;
  author: string;
  label?: string;
  isMilestone?: boolean;
  timestamp: string;
  restoredFromRevision?: number;
  hasCheckpoint: boolean;
  summary: IUnitCompareSummary;
  entries: IUnitDiffEntry[];
  patch?: ICompactChangesetPatch;
  checkpointSnapshot?: TSnapshot;
}

export interface IRevisionSubmitMeta {
  author?: string;
  label?: string;
  isMilestone?: boolean;
  timestamp?: string;
}

export interface IRevisionHistoryStoreOptions {
  /** Store a full checkpoint snapshot every N revisions (default: 4) */
  checkpointInterval?: number;
}

export interface IRevisionHistoryStore {
  createUnitBaseline<TSnapshot = unknown>(
    unitId: string,
    unitType: DesignerType,
    snapshot: TSnapshot,
    author?: string
  ): IUnitRevisionRecord<TSnapshot>;
  submitChangeset<TSnapshot = unknown>(
    unitId: string,
    nextSnapshot: TSnapshot,
    meta?: IRevisionSubmitMeta
  ): IUnitRevisionRecord<TSnapshot>;
  getSnapshotAtRevision<TSnapshot = unknown>(unitId: string, revision: number): TSnapshot;
  restoreRevision<TSnapshot = unknown>(
    unitId: string,
    targetRevision: number,
    author?: string
  ): {
    revision: number;
    snapshot: TSnapshot;
    record: IUnitRevisionRecord<TSnapshot>;
  };
  getCellEditBlame(unitId: string, sheetId: string, row: number, col: number): ICellBlameRecord[];
  getLatestRevision(unitId: string): number;
  listRevisions(unitId: string): Array<Omit<IUnitRevisionRecord, 'checkpointSnapshot'>>;
  setRevisionMilestone?(
    unitId: string,
    revision: number,
    milestoneName: string
  ): Omit<IUnitRevisionRecord, 'checkpointSnapshot'>;
}

const TRANSIENT_SHEET_KEYS = new Set([
  'zoomRatio',
  'scrollTop',
  'scrollLeft',
  'selections',
  'status',
  'activeCell',
]);

const TRANSIENT_WORKBOOK_KEYS = new Set([
  'rev',
  'activeSheetId',
  'zoomRatio',
  'selections',
]);

const TRANSIENT_DOC_KEYS = new Set([
  'rev',
  'zoomRatio',
  'scrollTop',
  'scrollLeft',
  'selections',
]);

const TRANSIENT_PDF_EDIT_KEYS = new Set([
  'zoom',
  'selectedElementIds',
  'editingElementId',
  'interactionMode',
  'viewportRatio',
  'previewOpen',
  'showGrid',
  'showRuler',
  'showMargins',
  'showCalibrationGrid',
]);

export function deepCloneSnapshot<T>(value: T): T {
  if (value === null || typeof value !== 'object') {
    return value;
  }
  if (value instanceof Uint8Array) {
    return new Uint8Array(value) as unknown as T;
  }
  if (Array.isArray(value)) {
    return value.map((item) => deepCloneSnapshot(item)) as unknown as T;
  }
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
    if (v !== undefined) {
      out[k] = deepCloneSnapshot(v);
    }
  }
  return out as T;
}

export function canonicalJson(value: unknown): string {
  if (value === undefined) return 'undefined';
  if (value === null || typeof value !== 'object') {
    return JSON.stringify(value);
  }
  if (Array.isArray(value)) {
    return `[${value.map((item) => canonicalJson(item)).join(',')}]`;
  }
  const entries = Object.keys(value as Record<string, unknown>)
    .filter((k) => (value as Record<string, unknown>)[k] !== undefined)
    .sort()
    .map((k) => `${JSON.stringify(k)}:${canonicalJson((value as Record<string, unknown>)[k])}`);
  return `{${entries.join(',')}}`;
}

function changeColor(changeType: UnitDiffChangeType): UnitDiffColor {
  if (changeType === 'added') return 'green';
  if (changeType === 'removed') return 'red';
  return 'blue';
}

export function isSheetCellNonEmpty(cell: Nullable<ICellData> | undefined): cell is ICellData {
  if (!cell) return false;
  if (cell.v !== undefined && cell.v !== null && cell.v !== '') return true;
  if (cell.f !== undefined && cell.f !== null && cell.f !== '') return true;
  const richStream = cell.p?.body?.dataStream?.replace(/\r\n$/, '');
  if (richStream && richStream.length > 0) return true;
  if (cell.s !== undefined && cell.s !== null && cell.s !== '') return true;
  if (cell.custom && Object.keys(cell.custom).length > 0) return true;
  return false;
}

export function extractSheetCellDisplayValue(cell: Nullable<ICellData> | undefined): unknown {
  if (!cell) return null;
  if (cell.v !== undefined && cell.v !== null && cell.v !== '') return cell.v;
  const richStream = cell.p?.body?.dataStream?.replace(/\r\n$/, '');
  if (richStream && richStream.length > 0) return richStream;
  if (cell.f !== undefined && cell.f !== null && cell.f !== '') return cell.f;
  return null;
}

export function normalizeComparableCell(
  workbook: Partial<IWorkbookData> | undefined,
  cell: Nullable<ICellData> | undefined
): Record<string, unknown> | null {
  if (!isSheetCellNonEmpty(cell)) return null;
  const resolvedStyle =
    typeof cell.s === 'string' ? (workbook?.styles?.[cell.s] ?? cell.s) : (cell.s ?? undefined);
  const richText = cell.p?.body?.dataStream?.replace(/\r\n$/, '') || undefined;
  return {
    v: cell.v ?? null,
    f: cell.f ?? undefined,
    richText,
    s: resolvedStyle ?? undefined,
    custom: cell.custom && Object.keys(cell.custom).length > 0 ? cell.custom : undefined,
  };
}

export function extractDocParagraphs(snapshot: Partial<IDocumentData> | null | undefined): string[] {
  const raw = snapshot?.body?.dataStream ?? '';
  if (!raw || raw === '\r\n' || raw === '\n') {
    return [];
  }
  const stripped = raw.endsWith('\r\n')
    ? raw.slice(0, -2)
    : raw.endsWith('\n') || raw.endsWith('\r')
      ? raw.slice(0, -1)
      : raw;
  if (stripped.length === 0) return [];
  if (stripped.includes('\r')) {
    return stripped.split('\r');
  }
  if (stripped.includes('\n')) {
    return stripped.split('\n');
  }
  return [stripped];
}

function stripTransientPdfElement(el: IPdfPageElement | undefined): Record<string, unknown> | null {
  if (!el) return null;
  const clone = deepCloneSnapshot(el) as unknown as Record<string, unknown>;
  delete clone.selected;
  delete clone.editing;
  return clone;
}

function compareExcelSnapshots(
  baseSnapshot: Partial<IWorkbookData>,
  targetSnapshot: Partial<IWorkbookData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];
  const baseSheets = baseSnapshot?.sheets ?? {};
  const targetSheets = targetSnapshot?.sheets ?? {};
  const allSheetIds = Array.from(
    new Set([
      ...(baseSnapshot?.sheetOrder ?? []),
      ...Object.keys(baseSheets),
      ...(targetSnapshot?.sheetOrder ?? []),
      ...Object.keys(targetSheets),
    ])
  );

  for (const sheetId of allSheetIds) {
    const baseSheet = baseSheets[sheetId];
    const targetSheet = targetSheets[sheetId];
    const sheetName = targetSheet?.name ?? baseSheet?.name ?? sheetId;

    if (!baseSheet && targetSheet) {
      entries.push({
        key: `sheet:${sheetId}`,
        unitType: 'excel',
        targetType: 'sheet-meta',
        changeType: 'added',
        color: 'green',
        location: { sheetId, sheetName },
        beforeValue: null,
        afterValue: targetSheet.name ?? sheetId,
        description: `Added worksheet "${sheetName}"`,
      });
    } else if (baseSheet && !targetSheet) {
      entries.push({
        key: `sheet:${sheetId}`,
        unitType: 'excel',
        targetType: 'sheet-meta',
        changeType: 'removed',
        color: 'red',
        location: { sheetId, sheetName },
        beforeValue: baseSheet.name ?? sheetId,
        afterValue: null,
        description: `Removed worksheet "${sheetName}"`,
      });
      continue;
    } else if (baseSheet && targetSheet && baseSheet.name !== targetSheet.name) {
      entries.push({
        key: `sheet:${sheetId}:name`,
        unitType: 'excel',
        targetType: 'sheet-meta',
        changeType: 'modified',
        color: 'blue',
        location: { sheetId, sheetName },
        beforeValue: baseSheet.name,
        afterValue: targetSheet.name,
        description: `Renamed worksheet "${baseSheet.name ?? sheetId}" to "${targetSheet.name ?? sheetId}"`,
      });
    }

    const baseCells = baseSheet?.cellData ?? {};
    const targetCells = targetSheet?.cellData ?? {};
    const rowSet = new Set<number>([
      ...Object.keys(baseCells).map(Number),
      ...Object.keys(targetCells).map(Number),
    ]);
    const sortedRows = Array.from(rowSet)
      .filter((n) => Number.isFinite(n))
      .sort((a, b) => a - b);

    for (const r of sortedRows) {
      const baseRow = baseCells[r] ?? {};
      const targetRow = targetCells[r] ?? {};
      const colSet = new Set<number>([
        ...Object.keys(baseRow).map(Number),
        ...Object.keys(targetRow).map(Number),
      ]);
      const sortedCols = Array.from(colSet)
        .filter((n) => Number.isFinite(n))
        .sort((a, b) => a - b);

      for (const c of sortedCols) {
        const bCell = baseRow[c];
        const tCell = targetRow[c];
        const bNorm = normalizeComparableCell(baseSnapshot, bCell);
        const tNorm = normalizeComparableCell(targetSnapshot, tCell);
        const cellA1 = cellCoordsToA1(r, c);

        if (!bNorm && tNorm) {
          const afterVal = extractSheetCellDisplayValue(tCell) ?? tNorm;
          entries.push({
            key: `sheet:${sheetId}:cell:${r},${c}`,
            unitType: 'excel',
            targetType: 'cell',
            changeType: 'added',
            color: 'green',
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
            beforeValue: null,
            afterValue: afterVal,
            description: `Added cell ${sheetName}!${cellA1}`,
          });
        } else if (bNorm && !tNorm) {
          const beforeVal = extractSheetCellDisplayValue(bCell) ?? bNorm;
          entries.push({
            key: `sheet:${sheetId}:cell:${r},${c}`,
            unitType: 'excel',
            targetType: 'cell',
            changeType: 'removed',
            color: 'red',
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
            beforeValue: beforeVal,
            afterValue: null,
            description: `Cleared cell ${sheetName}!${cellA1}`,
          });
        } else if (bNorm && tNorm && canonicalJson(bNorm) !== canonicalJson(tNorm)) {
          const beforeVal = extractSheetCellDisplayValue(bCell) ?? bNorm;
          const afterVal = extractSheetCellDisplayValue(tCell) ?? tNorm;
          entries.push({
            key: `sheet:${sheetId}:cell:${r},${c}`,
            unitType: 'excel',
            targetType: 'cell',
            changeType: 'modified',
            color: 'blue',
            location: { sheetId, sheetName, row: r, col: c, cellA1 },
            beforeValue: beforeVal,
            afterValue: afterVal,
            description: `Modified cell ${sheetName}!${cellA1}`,
          });
        }
      }
    }
  }

  return entries;
}

function compareWordSnapshots(
  baseSnapshot: Partial<IDocumentData>,
  targetSnapshot: Partial<IDocumentData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];

  if ((baseSnapshot?.title ?? '') !== (targetSnapshot?.title ?? '')) {
    const changeType: UnitDiffChangeType = !baseSnapshot?.title
      ? 'added'
      : !targetSnapshot?.title
        ? 'removed'
        : 'modified';
    entries.push({
      key: 'doc:property:title',
      unitType: 'word',
      targetType: 'property',
      changeType,
      color: changeColor(changeType),
      location: { path: 'title' },
      beforeValue: baseSnapshot?.title ?? null,
      afterValue: targetSnapshot?.title ?? null,
      description: `Document title ${changeType}`,
    });
  }

  const baseParas = extractDocParagraphs(baseSnapshot);
  const targetParas = extractDocParagraphs(targetSnapshot);
  const maxLen = Math.max(baseParas.length, targetParas.length);

  for (let i = 0; i < maxLen; i++) {
    const bPara = i < baseParas.length ? baseParas[i] : undefined;
    const tPara = i < targetParas.length ? targetParas[i] : undefined;
    if (bPara === undefined && tPara !== undefined) {
      entries.push({
        key: `doc:paragraph:${i}`,
        unitType: 'word',
        targetType: 'paragraph',
        changeType: 'added',
        color: 'green',
        location: { paragraphIndex: i },
        beforeValue: null,
        afterValue: tPara,
        description: `Added paragraph #${i + 1}`,
      });
    } else if (bPara !== undefined && tPara === undefined) {
      entries.push({
        key: `doc:paragraph:${i}`,
        unitType: 'word',
        targetType: 'paragraph',
        changeType: 'removed',
        color: 'red',
        location: { paragraphIndex: i },
        beforeValue: bPara,
        afterValue: null,
        description: `Removed paragraph #${i + 1}`,
      });
    } else if (bPara !== tPara) {
      entries.push({
        key: `doc:paragraph:${i}`,
        unitType: 'word',
        targetType: 'paragraph',
        changeType: 'modified',
        color: 'blue',
        location: { paragraphIndex: i },
        beforeValue: bPara,
        afterValue: tPara,
        description: `Modified paragraph #${i + 1}`,
      });
    }
  }

  // Check SDT controls whose boolean/metadata value changed even if paragraph text did not change
  const baseControls = new Map(
    listDocSdtControls(baseSnapshot as IDocumentData).map((c) => [c.id, c])
  );
  const targetControls = new Map(
    listDocSdtControls(targetSnapshot as IDocumentData).map((c) => [c.id, c])
  );
  const allControlIds = new Set([...baseControls.keys(), ...targetControls.keys()]);
  for (const ctrlId of allControlIds) {
    const bCtrl = baseControls.get(ctrlId);
    const tCtrl = targetControls.get(ctrlId);
    if (bCtrl && tCtrl && bCtrl.displayText === tCtrl.displayText && bCtrl.value !== tCtrl.value) {
      entries.push({
        key: `doc:sdt:${ctrlId}`,
        unitType: 'word',
        targetType: 'sdt',
        changeType: 'modified',
        color: 'blue',
        location: { controlId: ctrlId },
        beforeValue: bCtrl.value,
        afterValue: tCtrl.value,
        description: `Modified SDT control "${tCtrl.alias || ctrlId}"`,
      });
    }
  }

  return entries;
}

const PDF_COMPARE_PAGE_PROPS = [
  'rotation',
  'cropBox',
  'pageSize',
  'title',
  'backgroundColor',
] as const;

const PDF_COMPARE_METADATA_KEYS = [
  'bookmarks',
  'batesConfig',
  'watermarkConfig',
  'headerFooterConfig',
] as const;

function normalizePdfMetaComparable(value: unknown): unknown {
  if (value === undefined || value === null) return null;
  if (Array.isArray(value) && value.length === 0) return null;
  return value;
}

function comparePdfSnapshots(
  baseSnapshot: Partial<IPdfUnitData>,
  targetSnapshot: Partial<IPdfUnitData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];
  const baseDoc = baseSnapshot?.document;
  const targetDoc = targetSnapshot?.document;

  if (
    baseDoc?.pageSize &&
    targetDoc?.pageSize &&
    canonicalJson(baseDoc.pageSize) !== canonicalJson(targetDoc.pageSize)
  ) {
    entries.push({
      key: 'pdf:document:pageSize',
      unitType: 'pdf',
      targetType: 'property',
      changeType: 'modified',
      color: 'blue',
      location: { path: 'document.pageSize' },
      beforeValue: baseDoc.pageSize,
      afterValue: targetDoc.pageSize,
      description: 'Modified PDF document page size',
    });
  }

  const bMargins = baseDoc?.margins ?? null;
  const tMargins = targetDoc?.margins ?? null;
  if (canonicalJson(bMargins) !== canonicalJson(tMargins)) {
    const changeType: UnitDiffChangeType = !bMargins
      ? 'added'
      : !tMargins
        ? 'removed'
        : 'modified';
    entries.push({
      key: 'pdf:document:margins',
      unitType: 'pdf',
      targetType: 'property',
      changeType,
      color: changeColor(changeType),
      location: { path: 'document.margins' },
      beforeValue: bMargins,
      afterValue: tMargins,
      description: `PDF document margins ${changeType}`,
    });
  }

  const basePages = baseDoc?.pages ?? {};
  const targetPages = targetDoc?.pages ?? {};
  const baseElementsByPage = baseSnapshot?.editState?.elementsByPage ?? {};
  const targetElementsByPage = targetSnapshot?.editState?.elementsByPage ?? {};

  const bOrder = baseDoc?.pageOrder ?? [];
  const tOrder = targetDoc?.pageOrder ?? [];
  if (bOrder.length > 1 && tOrder.length > 1) {
    const commonIds = new Set(bOrder.filter((id) => tOrder.includes(id)));
    if (commonIds.size > 1) {
      const bCommon = bOrder.filter((id) => commonIds.has(id));
      const tCommon = tOrder.filter((id) => commonIds.has(id));
      if (canonicalJson(bCommon) !== canonicalJson(tCommon)) {
        entries.push({
          key: 'pdf:document:pageOrder',
          unitType: 'pdf',
          targetType: 'property',
          changeType: 'modified',
          color: 'blue',
          location: { path: 'document.pageOrder' },
          beforeValue: bOrder,
          afterValue: tOrder,
          description: 'Reordered PDF pages',
        });
      }
    }
  }

  const allPageIds = Array.from(
    new Set([
      ...bOrder,
      ...Object.keys(basePages),
      ...Object.keys(baseElementsByPage),
      ...tOrder,
      ...Object.keys(targetPages),
      ...Object.keys(targetElementsByPage),
    ])
  );

  for (const pageId of allPageIds) {
    const bPage = basePages[pageId];
    const tPage = targetPages[pageId];
    if (!bPage && tPage) {
      entries.push({
        key: `pdf:page:${pageId}`,
        unitType: 'pdf',
        targetType: 'pdf-page',
        changeType: 'added',
        color: 'green',
        location: { pageId },
        beforeValue: null,
        afterValue: tPage.title ?? pageId,
        description: `Added PDF page "${pageId}"`,
      });
    } else if (bPage && !tPage) {
      entries.push({
        key: `pdf:page:${pageId}`,
        unitType: 'pdf',
        targetType: 'pdf-page',
        changeType: 'removed',
        color: 'red',
        location: { pageId },
        beforeValue: bPage.title ?? pageId,
        afterValue: null,
        description: `Removed PDF page "${pageId}"`,
      });
    } else if (bPage && tPage) {
      for (const prop of PDF_COMPARE_PAGE_PROPS) {
        const bVal = prop === 'rotation' ? (bPage.rotation ?? 0) : (bPage[prop] ?? null);
        const tVal = prop === 'rotation' ? (tPage.rotation ?? 0) : (tPage[prop] ?? null);
        if (canonicalJson(bVal) !== canonicalJson(tVal)) {
          const rawB = bPage[prop];
          const rawT = tPage[prop];
          const changeType: UnitDiffChangeType =
            prop !== 'rotation' && rawB === undefined
              ? 'added'
              : prop !== 'rotation' && rawT === undefined
                ? 'removed'
                : 'modified';
          entries.push({
            key: `pdf:page:${pageId}:${prop}`,
            unitType: 'pdf',
            targetType: 'property',
            changeType,
            color: changeColor(changeType),
            location: { pageId, path: `document.pages.${pageId}.${prop}` },
            beforeValue: rawB ?? (prop === 'rotation' ? 0 : null),
            afterValue: rawT ?? (prop === 'rotation' ? 0 : null),
            description: `PDF page "${pageId}" ${prop} ${changeType}`,
          });
        }
      }
    }

    const bEls = baseElementsByPage[pageId] ?? {};
    const tEls = targetElementsByPage[pageId] ?? {};
    const allElIds = Array.from(new Set([...Object.keys(bEls), ...Object.keys(tEls)]));

    for (const elementId of allElIds) {
      const bEl = stripTransientPdfElement(bEls[elementId]);
      const tEl = stripTransientPdfElement(tEls[elementId]);

      if (!bEl && tEl) {
        entries.push({
          key: `pdf:page:${pageId}:element:${elementId}`,
          unitType: 'pdf',
          targetType: 'pdf-element',
          changeType: 'added',
          color: 'green',
          location: { pageId, elementId },
          beforeValue: null,
          afterValue: tEls[elementId],
          description: `Added PDF element "${elementId}" on page "${pageId}"`,
        });
      } else if (bEl && !tEl) {
        entries.push({
          key: `pdf:page:${pageId}:element:${elementId}`,
          unitType: 'pdf',
          targetType: 'pdf-element',
          changeType: 'removed',
          color: 'red',
          location: { pageId, elementId },
          beforeValue: bEls[elementId],
          afterValue: null,
          description: `Removed PDF element "${elementId}" on page "${pageId}"`,
        });
      } else if (bEl && tEl && canonicalJson(bEl) !== canonicalJson(tEl)) {
        entries.push({
          key: `pdf:page:${pageId}:element:${elementId}`,
          unitType: 'pdf',
          targetType: 'pdf-element',
          changeType: 'modified',
          color: 'blue',
          location: { pageId, elementId },
          beforeValue: bEls[elementId],
          afterValue: tEls[elementId],
          description: `Modified PDF element "${elementId}" on page "${pageId}"`,
        });
      }
    }
  }

  // Layers diff
  const bLayers = new Map<string, IPdfLayer>(
    (baseSnapshot?.layers ?? []).map((l) => [l.id, l])
  );
  const tLayers = new Map<string, IPdfLayer>(
    (targetSnapshot?.layers ?? []).map((l) => [l.id, l])
  );
  for (const lid of new Set([...bLayers.keys(), ...tLayers.keys()])) {
    const bL = bLayers.get(lid);
    const tL = tLayers.get(lid);
    if (!bL && tL) {
      entries.push({
        key: `pdf:layer:${lid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'added',
        color: 'green',
        location: { path: `layers.${lid}` },
        beforeValue: null,
        afterValue: tL,
        description: `Added PDF layer "${tL.name || lid}"`,
      });
    } else if (bL && !tL) {
      entries.push({
        key: `pdf:layer:${lid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'removed',
        color: 'red',
        location: { path: `layers.${lid}` },
        beforeValue: bL,
        afterValue: null,
        description: `Removed PDF layer "${bL.name || lid}"`,
      });
    } else if (bL && tL && canonicalJson(bL) !== canonicalJson(tL)) {
      entries.push({
        key: `pdf:layer:${lid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: `layers.${lid}` },
        beforeValue: bL,
        afterValue: tL,
        description: `Modified PDF layer "${tL.name || lid}"`,
      });
    }
  }

  // Attachments diff
  const bAttList: IPdfAttachment[] =
    baseSnapshot?.attachments ?? baseSnapshot?.metadata?.attachments ?? [];
  const tAttList: IPdfAttachment[] =
    targetSnapshot?.attachments ?? targetSnapshot?.metadata?.attachments ?? [];
  const bAtts = new Map(bAttList.map((a) => [a.id, a]));
  const tAtts = new Map(tAttList.map((a) => [a.id, a]));
  for (const aid of new Set([...bAtts.keys(), ...tAtts.keys()])) {
    const bA = bAtts.get(aid);
    const tA = tAtts.get(aid);
    if (!bA && tA) {
      entries.push({
        key: `pdf:attachment:${aid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'added',
        color: 'green',
        location: { path: `attachments.${aid}` },
        beforeValue: null,
        afterValue: tA,
        description: `Added PDF attachment "${tA.fileName || aid}"`,
      });
    } else if (bA && !tA) {
      entries.push({
        key: `pdf:attachment:${aid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'removed',
        color: 'red',
        location: { path: `attachments.${aid}` },
        beforeValue: bA,
        afterValue: null,
        description: `Removed PDF attachment "${bA.fileName || aid}"`,
      });
    } else if (bA && tA && canonicalJson(bA) !== canonicalJson(tA)) {
      entries.push({
        key: `pdf:attachment:${aid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: `attachments.${aid}` },
        beforeValue: bA,
        afterValue: tA,
        description: `Modified PDF attachment "${tA.fileName || aid}"`,
      });
    }
  }

  // suppressedSourceIds diff
  const bSupp = new Set(baseSnapshot?.editState?.suppressedSourceIds ?? []);
  const tSupp = new Set(targetSnapshot?.editState?.suppressedSourceIds ?? []);
  for (const sid of new Set([...bSupp, ...tSupp])) {
    const inB = bSupp.has(sid);
    const inT = tSupp.has(sid);
    if (!inB && inT) {
      entries.push({
        key: `pdf:suppressedSource:${sid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'added',
        color: 'green',
        location: { path: `editState.suppressedSourceIds.${sid}` },
        beforeValue: false,
        afterValue: true,
        description: `Suppressed PDF native source "${sid}"`,
      });
    } else if (inB && !inT) {
      entries.push({
        key: `pdf:suppressedSource:${sid}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType: 'removed',
        color: 'red',
        location: { path: `editState.suppressedSourceIds.${sid}` },
        beforeValue: true,
        afterValue: false,
        description: `Restored PDF native source "${sid}"`,
      });
    }
  }

  // Metadata sub-keys diff (bookmarks, batesConfig, watermarkConfig, headerFooterConfig)
  for (const metaKey of PDF_COMPARE_METADATA_KEYS) {
    const bMeta = normalizePdfMetaComparable(baseSnapshot?.metadata?.[metaKey]);
    const tMeta = normalizePdfMetaComparable(targetSnapshot?.metadata?.[metaKey]);
    if (canonicalJson(bMeta) !== canonicalJson(tMeta)) {
      const changeType: UnitDiffChangeType = !bMeta
        ? 'added'
        : !tMeta
          ? 'removed'
          : 'modified';
      entries.push({
        key: `pdf:metadata:${metaKey}`,
        unitType: 'pdf',
        targetType: 'property',
        changeType,
        color: changeColor(changeType),
        location: { path: `metadata.${metaKey}` },
        beforeValue: baseSnapshot?.metadata?.[metaKey] ?? null,
        afterValue: targetSnapshot?.metadata?.[metaKey] ?? null,
        description: `PDF metadata "${metaKey}" ${changeType}`,
      });
    }
  }

  return entries;
}

function compareBasesSnapshots(
  baseSnapshot: Partial<IBaseUnitData>,
  targetSnapshot: Partial<IBaseUnitData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];

  if (
    baseSnapshot?.name !== undefined &&
    targetSnapshot?.name !== undefined &&
    baseSnapshot.name !== targetSnapshot.name
  ) {
    entries.push({
      key: 'base:prop:name',
      unitType: 'bases',
      targetType: 'property',
      changeType: 'modified',
      color: 'blue',
      location: { path: 'name' },
      beforeValue: baseSnapshot.name,
      afterValue: targetSnapshot.name,
      description: `Renamed base "${baseSnapshot.name}" to "${targetSnapshot.name}"`,
    });
  }

  const bTables = baseSnapshot?.tables ?? {};
  const tTables = targetSnapshot?.tables ?? {};
  const allTableIds = Array.from(
    new Set([
      ...(baseSnapshot?.tableOrder ?? []),
      ...Object.keys(bTables),
      ...(targetSnapshot?.tableOrder ?? []),
      ...Object.keys(tTables),
    ])
  );

  for (const tableId of allTableIds) {
    const bTable = bTables[tableId];
    const tTable = tTables[tableId];
    const tableName = tTable?.name ?? bTable?.name ?? tableId;

    if (!bTable && tTable) {
      entries.push({
        key: `base:table:${tableId}`,
        unitType: 'bases',
        targetType: 'property',
        changeType: 'added',
        color: 'green',
        location: { tableId, tableName, path: `tables.${tableId}` },
        beforeValue: null,
        afterValue: tTable.name,
        description: `Added table "${tableName}"`,
      });
    } else if (bTable && !tTable) {
      entries.push({
        key: `base:table:${tableId}`,
        unitType: 'bases',
        targetType: 'property',
        changeType: 'removed',
        color: 'red',
        location: { tableId, tableName, path: `tables.${tableId}` },
        beforeValue: bTable.name,
        afterValue: null,
        description: `Removed table "${tableName}"`,
      });
      continue;
    } else if (bTable && tTable && bTable.name !== tTable.name) {
      entries.push({
        key: `base:table:${tableId}:name`,
        unitType: 'bases',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { tableId, tableName, path: `tables.${tableId}.name` },
        beforeValue: bTable.name,
        afterValue: tTable.name,
        description: `Renamed table "${bTable.name}" to "${tTable.name}"`,
      });
    }

    const bFields: Record<string, IBaseField> = bTable?.fields ?? {};
    const tFields: Record<string, IBaseField> = tTable?.fields ?? {};
    const allFieldIds = Array.from(
      new Set([
        ...(bTable?.fieldOrder ?? []),
        ...Object.keys(bFields),
        ...(tTable?.fieldOrder ?? []),
        ...Object.keys(tFields),
      ])
    );

    for (const fieldId of allFieldIds) {
      const bField = bFields[fieldId];
      const tField = tFields[fieldId];
      const fieldName = tField?.name ?? bField?.name ?? fieldId;

      if (!bField && tField) {
        entries.push({
          key: `base:table:${tableId}:field:${fieldId}`,
          unitType: 'bases',
          targetType: 'base-field',
          changeType: 'added',
          color: 'green',
          location: { tableId, tableName, fieldId, fieldName },
          beforeValue: null,
          afterValue: deepCloneSnapshot(tField),
          description: `Added field "${fieldName}" in "${tableName}"`,
        });
      } else if (bField && !tField) {
        entries.push({
          key: `base:table:${tableId}:field:${fieldId}`,
          unitType: 'bases',
          targetType: 'base-field',
          changeType: 'removed',
          color: 'red',
          location: { tableId, tableName, fieldId, fieldName },
          beforeValue: deepCloneSnapshot(bField),
          afterValue: null,
          description: `Removed field "${fieldName}" in "${tableName}"`,
        });
      } else if (bField && tField && canonicalJson(bField) !== canonicalJson(tField)) {
        entries.push({
          key: `base:table:${tableId}:field:${fieldId}`,
          unitType: 'bases',
          targetType: 'base-field',
          changeType: 'modified',
          color: 'blue',
          location: { tableId, tableName, fieldId, fieldName },
          beforeValue: deepCloneSnapshot(bField),
          afterValue: deepCloneSnapshot(tField),
          description: `Modified field "${fieldName}" in "${tableName}"`,
        });
      }
    }

    const bRecords: Record<string, IBaseRecord> = bTable?.records ?? {};
    const tRecords: Record<string, IBaseRecord> = tTable?.records ?? {};
    const allRecordIds = Array.from(
      new Set([
        ...(bTable?.recordOrder ?? []),
        ...Object.keys(bRecords),
        ...(tTable?.recordOrder ?? []),
        ...Object.keys(tRecords),
      ])
    );

    for (const recordId of allRecordIds) {
      const bRec = bRecords[recordId];
      const tRec = tRecords[recordId];

      if (!bRec && tRec) {
        entries.push({
          key: `base:table:${tableId}:record:${recordId}`,
          unitType: 'bases',
          targetType: 'base-record',
          changeType: 'added',
          color: 'green',
          location: { tableId, tableName, recordId },
          beforeValue: null,
          afterValue: deepCloneSnapshot(tRec.cells ?? {}),
          description: `Added record "${recordId}" in "${tableName}"`,
        });
      } else if (bRec && !tRec) {
        entries.push({
          key: `base:table:${tableId}:record:${recordId}`,
          unitType: 'bases',
          targetType: 'base-record',
          changeType: 'removed',
          color: 'red',
          location: { tableId, tableName, recordId },
          beforeValue: deepCloneSnapshot(bRec.cells ?? {}),
          afterValue: null,
          description: `Removed record "${recordId}" in "${tableName}"`,
        });
      } else if (
        bRec &&
        tRec &&
        canonicalJson(bRec.cells ?? {}) !== canonicalJson(tRec.cells ?? {})
      ) {
        entries.push({
          key: `base:table:${tableId}:record:${recordId}`,
          unitType: 'bases',
          targetType: 'base-record',
          changeType: 'modified',
          color: 'blue',
          location: { tableId, tableName, recordId },
          beforeValue: deepCloneSnapshot(bRec.cells ?? {}),
          afterValue: deepCloneSnapshot(tRec.cells ?? {}),
          description: `Modified record "${recordId}" in "${tableName}"`,
        });
      }
    }
  }

  return entries;
}

const SLIDE_PAGE_COMPARE_PROPS = [
  'title',
  'layoutId',
  'hidden',
  'speakerNotes',
  'background',
  'transition',
  'animations',
] as const;

function compareSlidesSnapshots(
  baseSnapshot: Partial<ISlideUnitData>,
  targetSnapshot: Partial<ISlideUnitData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];

  if (
    baseSnapshot?.name !== undefined &&
    targetSnapshot?.name !== undefined &&
    baseSnapshot.name !== targetSnapshot.name
  ) {
    entries.push({
      key: 'slide:deck:name',
      unitType: 'slides',
      targetType: 'property',
      changeType: 'modified',
      color: 'blue',
      location: { path: 'name' },
      beforeValue: baseSnapshot.name,
      afterValue: targetSnapshot.name,
      description: `Renamed presentation "${baseSnapshot.name}" to "${targetSnapshot.name}"`,
    });
  }

  if (
    baseSnapshot?.slideSize &&
    targetSnapshot?.slideSize &&
    canonicalJson(baseSnapshot.slideSize) !== canonicalJson(targetSnapshot.slideSize)
  ) {
    entries.push({
      key: 'slide:deck:slideSize',
      unitType: 'slides',
      targetType: 'property',
      changeType: 'modified',
      color: 'blue',
      location: { path: 'slideSize' },
      beforeValue: deepCloneSnapshot(baseSnapshot.slideSize),
      afterValue: deepCloneSnapshot(targetSnapshot.slideSize),
      description: 'Modified presentation slide dimensions',
    });
  }

  if (
    baseSnapshot?.theme &&
    targetSnapshot?.theme &&
    canonicalJson(baseSnapshot.theme) !== canonicalJson(targetSnapshot.theme)
  ) {
    entries.push({
      key: 'slide:deck:theme',
      unitType: 'slides',
      targetType: 'property',
      changeType: 'modified',
      color: 'blue',
      location: { path: 'theme' },
      beforeValue: baseSnapshot.theme.name,
      afterValue: targetSnapshot.theme.name,
      description: `Updated presentation theme to "${targetSnapshot.theme.name}"`,
    });
  }

  const bSlides: Record<string, ISlidePage> = baseSnapshot?.slides ?? {};
  const tSlides: Record<string, ISlidePage> = targetSnapshot?.slides ?? {};
  const bOrder = baseSnapshot?.slideOrder ?? [];
  const tOrder = targetSnapshot?.slideOrder ?? [];

  if (bOrder.length > 1 && tOrder.length > 1) {
    const common = new Set(bOrder.filter((id) => tOrder.includes(id)));
    if (common.size > 1) {
      const bCommon = bOrder.filter((id) => common.has(id));
      const tCommon = tOrder.filter((id) => common.has(id));
      if (canonicalJson(bCommon) !== canonicalJson(tCommon)) {
        entries.push({
          key: 'slide:deck:slideOrder',
          unitType: 'slides',
          targetType: 'property',
          changeType: 'modified',
          color: 'blue',
          location: { path: 'slideOrder' },
          beforeValue: [...bOrder],
          afterValue: [...tOrder],
          description: 'Reordered presentation slides',
        });
      }
    }
  }

  const allSlideIds = Array.from(
    new Set([...bOrder, ...Object.keys(bSlides), ...tOrder, ...Object.keys(tSlides)])
  );

  for (const slideId of allSlideIds) {
    const bSlide = bSlides[slideId];
    const tSlide = tSlides[slideId];
    const slideTitle = tSlide?.title ?? bSlide?.title ?? slideId;

    if (!bSlide && tSlide) {
      entries.push({
        key: `slide:page:${slideId}`,
        unitType: 'slides',
        targetType: 'slide-page',
        changeType: 'added',
        color: 'green',
        location: { pageId: slideId, slideId, slideTitle },
        beforeValue: null,
        afterValue: slideTitle,
        description: `Added slide "${slideTitle}"`,
      });
      continue;
    }

    if (bSlide && !tSlide) {
      entries.push({
        key: `slide:page:${slideId}`,
        unitType: 'slides',
        targetType: 'slide-page',
        changeType: 'removed',
        color: 'red',
        location: { pageId: slideId, slideId, slideTitle },
        beforeValue: slideTitle,
        afterValue: null,
        description: `Removed slide "${slideTitle}"`,
      });
      continue;
    }

    if (!bSlide || !tSlide) continue;

    for (const prop of SLIDE_PAGE_COMPARE_PROPS) {
      const bVal = prop === 'animations' ? (bSlide.animations ?? []) : (bSlide[prop] ?? null);
      const tVal = prop === 'animations' ? (tSlide.animations ?? []) : (tSlide[prop] ?? null);
      if (canonicalJson(bVal) !== canonicalJson(tVal)) {
        entries.push({
          key: `slide:page:${slideId}:${prop}`,
          unitType: 'slides',
          targetType: 'slide-page',
          changeType: 'modified',
          color: 'blue',
          location: { pageId: slideId, slideId, slideTitle, path: `slides.${slideId}.${prop}` },
          beforeValue: deepCloneSnapshot(bVal),
          afterValue: deepCloneSnapshot(tVal),
          description: `Modified slide "${slideTitle}" ${prop}`,
        });
      }
    }

    const bEls: Record<string, ISlideElement> = bSlide.elements ?? {};
    const tEls: Record<string, ISlideElement> = tSlide.elements ?? {};
    const allElIds = Array.from(
      new Set([
        ...(bSlide.elementOrder ?? []),
        ...Object.keys(bEls),
        ...(tSlide.elementOrder ?? []),
        ...Object.keys(tEls),
      ])
    );

    for (const elementId of allElIds) {
      const bEl = bEls[elementId];
      const tEl = tEls[elementId];

      if (!bEl && tEl) {
        entries.push({
          key: `slide:page:${slideId}:element:${elementId}`,
          unitType: 'slides',
          targetType: 'slide-element',
          changeType: 'added',
          color: 'green',
          location: { pageId: slideId, slideId, slideTitle, elementId },
          beforeValue: null,
          afterValue: deepCloneSnapshot(tEl),
          description: `Added element "${tEl.name || elementId}" on slide "${slideTitle}"`,
        });
      } else if (bEl && !tEl) {
        entries.push({
          key: `slide:page:${slideId}:element:${elementId}`,
          unitType: 'slides',
          targetType: 'slide-element',
          changeType: 'removed',
          color: 'red',
          location: { pageId: slideId, slideId, slideTitle, elementId },
          beforeValue: deepCloneSnapshot(bEl),
          afterValue: null,
          description: `Removed element "${bEl.name || elementId}" on slide "${slideTitle}"`,
        });
      } else if (bEl && tEl && canonicalJson(bEl) !== canonicalJson(tEl)) {
        entries.push({
          key: `slide:page:${slideId}:element:${elementId}`,
          unitType: 'slides',
          targetType: 'slide-element',
          changeType: 'modified',
          color: 'blue',
          location: { pageId: slideId, slideId, slideTitle, elementId },
          beforeValue: deepCloneSnapshot(bEl),
          afterValue: deepCloneSnapshot(tEl),
          description: `Modified element "${tEl.name || elementId}" on slide "${slideTitle}"`,
        });
      }
    }
  }

  return entries;
}

function compareBoardsSnapshots(
  baseSnapshot: Partial<IBoardUnitData>,
  targetSnapshot: Partial<IBoardUnitData>
): IUnitDiffEntry[] {
  const entries: IUnitDiffEntry[] = [];

  for (const prop of ['name', 'gridStyle', 'backgroundColor'] as const) {
    const bVal = baseSnapshot?.[prop];
    const tVal = targetSnapshot?.[prop];
    if (bVal !== undefined && tVal !== undefined && bVal !== tVal) {
      entries.push({
        key: `board:prop:${prop}`,
        unitType: 'boards',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: prop },
        beforeValue: bVal,
        afterValue: tVal,
        description: `Modified board ${prop}`,
      });
    }
  }

  const bEls: Record<string, IBoardElement> = baseSnapshot?.elements ?? {};
  const tEls: Record<string, IBoardElement> = targetSnapshot?.elements ?? {};
  const allElIds = Array.from(
    new Set([
      ...(baseSnapshot?.elementOrder ?? []),
      ...Object.keys(bEls),
      ...(targetSnapshot?.elementOrder ?? []),
      ...Object.keys(tEls),
    ])
  );

  for (const elementId of allElIds) {
    const bEl = bEls[elementId];
    const tEl = tEls[elementId];
    const sample = (tEl ?? bEl)!;
    const isFrame = sample?.type === 'frame';
    const targetType = isFrame ? 'board-frame' : 'board-element';
    const key = isFrame ? `board:frame:${elementId}` : `board:element:${elementId}`;
    const frameId = isFrame ? elementId : sample?.frameId;
    const frameTitle = isFrame ? (sample as IBoardFrameElement).title : undefined;

    if (!bEl && tEl) {
      entries.push({
        key,
        unitType: 'boards',
        targetType,
        changeType: 'added',
        color: 'green',
        location: { elementId, frameId, frameTitle },
        beforeValue: null,
        afterValue: deepCloneSnapshot(tEl),
        description: isFrame
          ? `Added board frame "${(tEl as IBoardFrameElement).title || elementId}"`
          : `Added board ${tEl.type} "${elementId}"`,
      });
    } else if (bEl && !tEl) {
      entries.push({
        key,
        unitType: 'boards',
        targetType,
        changeType: 'removed',
        color: 'red',
        location: { elementId, frameId, frameTitle },
        beforeValue: deepCloneSnapshot(bEl),
        afterValue: null,
        description: isFrame
          ? `Removed board frame "${(bEl as IBoardFrameElement).title || elementId}"`
          : `Removed board ${bEl.type} "${elementId}"`,
      });
    } else if (bEl && tEl && canonicalJson(bEl) !== canonicalJson(tEl)) {
      entries.push({
        key,
        unitType: 'boards',
        targetType,
        changeType: 'modified',
        color: 'blue',
        location: { elementId, frameId, frameTitle },
        beforeValue: deepCloneSnapshot(bEl),
        afterValue: deepCloneSnapshot(tEl),
        description: isFrame
          ? `Modified board frame "${(tEl as IBoardFrameElement).title || elementId}"`
          : `Modified board ${tEl.type} "${elementId}"`,
      });
    }
  }

  const bComments = new Map<string, IBoardCommentPin>(
    (baseSnapshot?.comments ?? []).map((c) => [c.id, c])
  );
  const tComments = new Map<string, IBoardCommentPin>(
    (targetSnapshot?.comments ?? []).map((c) => [c.id, c])
  );
  for (const cid of new Set([...bComments.keys(), ...tComments.keys()])) {
    const bC = bComments.get(cid);
    const tC = tComments.get(cid);
    if (!bC && tC) {
      entries.push({
        key: `board:comment:${cid}`,
        unitType: 'boards',
        targetType: 'property',
        changeType: 'added',
        color: 'green',
        location: { path: `comments.${cid}` },
        beforeValue: null,
        afterValue: deepCloneSnapshot(tC),
        description: `Added board comment "${cid}"`,
      });
    } else if (bC && !tC) {
      entries.push({
        key: `board:comment:${cid}`,
        unitType: 'boards',
        targetType: 'property',
        changeType: 'removed',
        color: 'red',
        location: { path: `comments.${cid}` },
        beforeValue: deepCloneSnapshot(bC),
        afterValue: null,
        description: `Removed board comment "${cid}"`,
      });
    } else if (bC && tC && canonicalJson(bC) !== canonicalJson(tC)) {
      entries.push({
        key: `board:comment:${cid}`,
        unitType: 'boards',
        targetType: 'property',
        changeType: 'modified',
        color: 'blue',
        location: { path: `comments.${cid}` },
        beforeValue: deepCloneSnapshot(bC),
        afterValue: deepCloneSnapshot(tC),
        description: `Modified board comment "${cid}"`,
      });
    }
  }

  return entries;
}

function summarizeDiffEntries(entries: IUnitDiffEntry[]): IUnitCompareSummary {
  let added = 0;
  let removed = 0;
  let modified = 0;
  for (const entry of entries) {
    if (entry.changeType === 'added') added++;
    else if (entry.changeType === 'removed') removed++;
    else modified++;
  }
  return {
    added,
    removed,
    modified,
    total: entries.length,
  };
}

function matchesComparisonScope(entry: IUnitDiffEntry, scope: string | undefined): boolean {
  if (!scope) return true;
  const trimmed = scope.trim();
  if (!trimmed) return true;
  const loc = entry.location;
  if (loc.sheetId === trimmed || loc.sheetName === trimmed) return true;
  if (loc.pageId === trimmed || loc.controlId === trimmed || loc.elementId === trimmed) return true;
  if (
    loc.tableId === trimmed ||
    loc.tableName === trimmed ||
    loc.fieldId === trimmed ||
    loc.recordId === trimmed ||
    loc.slideId === trimmed ||
    loc.frameId === trimmed
  ) {
    return true;
  }
  if (entry.targetType === trimmed || entry.key === trimmed || entry.key.includes(trimmed)) {
    return true;
  }
  if (loc.path && (loc.path === trimmed || loc.path.startsWith(trimmed))) {
    return true;
  }
  return false;
}

/**
 * Unified product-aware snapshot comparison for `excel`, `word`, and `pdf`,
 * ignoring transient UI zoom/selection/scroll states.
 */
export function compareUnitSnapshots(
  unitType: DesignerType,
  baseSnapshot: unknown,
  targetSnapshot: unknown
): IUnitCompareResult {
  let entries: IUnitDiffEntry[] = [];
  if (unitType === 'excel') {
    entries = compareExcelSnapshots(
      (baseSnapshot ?? {}) as Partial<IWorkbookData>,
      (targetSnapshot ?? {}) as Partial<IWorkbookData>
    );
  } else if (unitType === 'word') {
    entries = compareWordSnapshots(
      (baseSnapshot ?? {}) as Partial<IDocumentData>,
      (targetSnapshot ?? {}) as Partial<IDocumentData>
    );
  } else if (unitType === 'pdf') {
    entries = comparePdfSnapshots(
      (baseSnapshot ?? {}) as Partial<IPdfUnitData>,
      (targetSnapshot ?? {}) as Partial<IPdfUnitData>
    );
  } else if (unitType === 'bases') {
    entries = compareBasesSnapshots(
      (baseSnapshot ?? {}) as Partial<IBaseUnitData>,
      (targetSnapshot ?? {}) as Partial<IBaseUnitData>
    );
  } else if (unitType === 'slides') {
    entries = compareSlidesSnapshots(
      (baseSnapshot ?? {}) as Partial<ISlideUnitData>,
      (targetSnapshot ?? {}) as Partial<ISlideUnitData>
    );
  } else if (unitType === 'boards') {
    entries = compareBoardsSnapshots(
      (baseSnapshot ?? {}) as Partial<IBoardUnitData>,
      (targetSnapshot ?? {}) as Partial<IBoardUnitData>
    );
  } else {
    throw new Error(`Unsupported unitType for compareUnitSnapshots: ${String(unitType)}`);
  }

  return {
    unitType,
    summary: summarizeDiffEntries(entries),
    entries,
  };
}

function extractDiffEntryScope(entry: IUnitDiffEntry): string | undefined {
  const loc = entry.location;
  if (loc.sheetId) return loc.sheetId;
  if (loc.slideId) return loc.slideId;
  if (loc.pageId) return loc.pageId;
  if (loc.tableId) return loc.tableId;
  if (loc.frameId) return loc.frameId;
  if (loc.controlId) return loc.controlId;
  if (loc.path) {
    const rootSegment = loc.path.split('.')[0]?.trim();
    if (rootSegment) return rootSegment;
  }
  if (entry.targetType === 'paragraph' || entry.targetType === 'board-element') {
    return entry.targetType;
  }
  return undefined;
}

function collectDistinctDiffScopes(entries: readonly IUnitDiffEntry[]): string[] {
  const scopes: string[] = [];
  const seen = new Set<string>();
  for (const entry of entries) {
    const scope = extractDiffEntryScope(entry);
    if (scope && !seen.has(scope)) {
      seen.add(scope);
      scopes.push(scope);
    }
  }
  return scopes;
}

function normalizeComparisonUnitType(
  rawType: DesignerType | UniverInstanceType | string
): DesignerType {
  const enumMap = UniverInstanceType as unknown as Record<string, number>;
  if (typeof rawType === 'number') {
    if (rawType === UniverInstanceType.UNIVER_SHEET) return 'excel';
    if (rawType === UniverInstanceType.UNIVER_DOC) return 'word';
    if (rawType === UniverInstanceType.UNIVER_SLIDE) return 'slides';
    if (enumMap.UNIVER_BASE !== undefined && rawType === enumMap.UNIVER_BASE) return 'bases';
    if (enumMap.UNIVER_BOARD !== undefined && rawType === enumMap.UNIVER_BOARD) return 'boards';
    if (enumMap.UNIVER_PDF !== undefined && rawType === enumMap.UNIVER_PDF) return 'pdf';
    throw new Error(`Unsupported UniverInstanceType for comparison: "${String(rawType)}".`);
  }
  const s = String(rawType).trim().toLowerCase();
  if (s === 'excel' || s === 'sheet' || s === 'sheets') return 'excel';
  if (s === 'word' || s === 'doc' || s === 'docs') return 'word';
  if (s === 'slides' || s === 'slide') return 'slides';
  if (s === 'bases' || s === 'base') return 'bases';
  if (s === 'boards' || s === 'board') return 'boards';
  if (s === 'pdf' || s === 'pdfs') return 'pdf';
  throw new Error(`Unsupported comparison unit type: "${String(rawType)}".`);
}

function applyDocContextWindowToEntry(
  entry: IUnitDiffEntry,
  contextOffset?: number,
  contextLimit?: number
): IUnitDiffEntry {
  const cloned = deepCloneSnapshot(entry);
  if (
    cloned.unitType !== 'word' ||
    (contextOffset === undefined && contextLimit === undefined)
  ) {
    return cloned;
  }
  const offset = Math.max(0, Math.floor(contextOffset ?? 0));
  const limit = Math.max(1, Math.floor(contextLimit ?? 200));
  let hasMoreBefore = false;
  let hasMoreAfter = false;

  if (typeof cloned.beforeValue === 'string') {
    hasMoreBefore = offset + limit < cloned.beforeValue.length;
    cloned.beforeValue = cloned.beforeValue.slice(offset, offset + limit);
  }
  if (typeof cloned.afterValue === 'string') {
    hasMoreAfter = offset + limit < cloned.afterValue.length;
    cloned.afterValue = cloned.afterValue.slice(offset, offset + limit);
  }
  cloned.contextWindow = {
    offset,
    limit,
    hasMoreBefore,
    hasMoreAfter,
  };
  return cloned;
}

export const SheetsUnitComparisonAdapter: IUnitComparisonAdapter<Partial<IWorkbookData>> = {
  unitType: 'excel',
  compare(leftData, rightData) {
    return compareUnitSnapshots('excel', leftData, rightData);
  },
};

export const DocsUnitComparisonAdapter: IUnitComparisonAdapter<Partial<IDocumentData>> = {
  unitType: 'word',
  compare(leftData, rightData, options) {
    const res = compareUnitSnapshots('word', leftData, rightData);
    if (options?.contextOffset === undefined && options?.contextLimit === undefined) {
      return res;
    }
    return {
      ...res,
      entries: res.entries.map((entry) =>
        applyDocContextWindowToEntry(entry, options.contextOffset, options.contextLimit)
      ),
    };
  },
};

export const SlidesUnitComparisonAdapter: IUnitComparisonAdapter<Partial<ISlideUnitData>> = {
  unitType: 'slides',
  compare(leftData, rightData) {
    return compareUnitSnapshots('slides', leftData, rightData);
  },
};

export const BasesUnitComparisonAdapter: IUnitComparisonAdapter<Partial<IBaseUnitData>> = {
  unitType: 'bases',
  compare(leftData, rightData) {
    return compareUnitSnapshots('bases', leftData, rightData);
  },
};

export const BoardsUnitComparisonAdapter: IUnitComparisonAdapter<Partial<IBoardUnitData>> = {
  unitType: 'boards',
  compare(leftData, rightData) {
    return compareUnitSnapshots('boards', leftData, rightData);
  },
};

export const PdfsUnitComparisonAdapter: IUnitComparisonAdapter<Partial<IPdfUnitData>> = {
  unitType: 'pdf',
  compare(leftData, rightData) {
    return compareUnitSnapshots('pdf', leftData, rightData);
  },
};

let nextComparisonSeq = 1;

function createPreparedSessionInternal(params: {
  comparisonId?: string;
  unitId?: string;
  unitType: DesignerType;
  fidelity?: UnitComparisonFidelity;
  compareResult: IUnitCompareResult;
  unsupportedMutationIds?: string[];
  codes?: string[];
}): IPreparedUnitComparisonSession {
  const comparisonId = params.comparisonId ?? `cmp-${params.unitType}-${nextComparisonSeq++}`;
  const unitId = params.unitId ?? 'default-unit';
  const fidelity = params.fidelity ?? UnitComparisonFidelity.SNAPSHOT;
  const allEntries = params.compareResult.entries.map((entry) => deepCloneSnapshot(entry));
  const distinctScopes = collectDistinctDiffScopes(allEntries);
  const unsupportedMutationIds = [...(params.unsupportedMutationIds ?? [])];
  const codes = [...(params.codes ?? [])];
  const readiness: IUnitComparisonDiagnostics['readiness'] =
    unsupportedMutationIds.length > 0 ? 'partial' : 'ready';

  return {
    comparisonId,
    unitId,
    unitType: params.unitType,
    fidelity,

    getSummary(scope?: string): IUnitCompareSummary {
      if (!scope) {
        return { ...params.compareResult.summary };
      }
      const scoped = allEntries.filter((e) => matchesComparisonScope(e, scope));
      return summarizeDiffEntries(scoped);
    },

    query(options: IUnitComparisonQueryOptions = {}): IUnitComparisonQueryResult {
      const changeSet =
        options.changeTypes && options.changeTypes.length > 0
          ? new Set<UnitDiffChangeType>(options.changeTypes)
          : null;

      const filtered = allEntries.filter((entry) => {
        if (!matchesComparisonScope(entry, options.scope)) return false;
        if (changeSet && !changeSet.has(entry.changeType)) return false;
        return true;
      });

      const totalCount = filtered.length;
      const offset = Math.max(0, Math.floor(options.offset ?? options.cursor ?? 0));
      const limit = Math.max(1, Math.floor(options.limit ?? 100));
      const slice = filtered.slice(offset, offset + limit);
      const nextIndex = offset + slice.length;
      const hasMore = nextIndex < totalCount;
      const detail = options.detail ?? UnitComparisonDetailLevel.FULL;

      const items: IUnitDiffEntry[] = slice.map((entry) => {
        if (String(detail) === UnitComparisonDetailLevel.SUMMARY) {
          return {
            key: entry.key,
            unitType: entry.unitType,
            targetType: entry.targetType,
            changeType: entry.changeType,
            color: entry.color,
            location: deepCloneSnapshot(entry.location),
            description: entry.description,
          };
        }
        return applyDocContextWindowToEntry(entry, options.contextOffset, options.contextLimit);
      });

      const matchedScopes = collectDistinctDiffScopes(filtered);

      return {
        comparisonId,
        unitId,
        type: params.unitType,
        fidelity,
        scopes: [...distinctScopes],
        summary: summarizeDiffEntries(filtered),
        coverage: {
          totalScopes: distinctScopes.length,
          matchedScopes: matchedScopes.length,
          evaluatedEntries: allEntries.length,
          complete: unsupportedMutationIds.length === 0,
        },
        items,
        nextCursor: hasMore ? nextIndex : null,
        totalCount,
        hasMore,
        page: {
          offset,
          limit,
          hasMore,
        },
        diagnostics: {
          readiness,
          codes: [...codes],
          unsupportedMutationIds: [...unsupportedMutationIds],
        },
      };
    },

    getScopes(): string[] {
      return [...distinctScopes];
    },

    getDiagnostics(): IUnitComparisonDiagnostics {
      return {
        readiness,
        codes: [...codes],
        unsupportedMutationIds: [...unsupportedMutationIds],
      };
    },
  };
}

export function createUnitComparisonEngine(
  customAdapters: IUnitComparisonAdapter<any>[] = []
): IUnitComparisonEngine {
  const adapterMap = new Map<DesignerType, IUnitComparisonAdapter<any>>([
    ['excel', SheetsUnitComparisonAdapter],
    ['word', DocsUnitComparisonAdapter],
    ['slides', SlidesUnitComparisonAdapter],
    ['bases', BasesUnitComparisonAdapter],
    ['boards', BoardsUnitComparisonAdapter],
    ['pdf', PdfsUnitComparisonAdapter],
  ]);

  for (const adapter of customAdapters) {
    adapterMap.set(adapter.unitType, adapter);
  }

  return {
    registerAdapter(adapter) {
      adapterMap.set(adapter.unitType, adapter);
    },

    getAdapter(unitType) {
      return adapterMap.get(unitType);
    },

    prepareUnitComparison(input: IUnitComparisonInput): FUnitComparison {
      const unitType = normalizeComparisonUnitType(input.type);
      const adapter = adapterMap.get(unitType);
      const compareResult = adapter
        ? adapter.compare(input.leftData, input.rightData)
        : compareUnitSnapshots(unitType, input.leftData, input.rightData);
      const fidelity =
        String(input.fidelity) === UnitComparisonFidelity.HISTORY
          ? UnitComparisonFidelity.HISTORY
          : UnitComparisonFidelity.SNAPSHOT;
      const inferredUnitId =
        input.unitId ??
        (input.leftData && typeof input.leftData === 'object'
          ? ((input.leftData as { id?: string }).id ?? undefined)
          : undefined) ??
        'default-unit';

      const session = createPreparedSessionInternal({
        comparisonId: input.comparisonId,
        unitId: inferredUnitId,
        unitType,
        fidelity,
        compareResult,
        unsupportedMutationIds: input.unsupportedMutationIds,
        codes: input.codes,
      });
      return new FUnitComparison(session);
    },

    compareUnitData(
      input: IUnitComparisonInput,
      query?: IUnitComparisonQueryOptions
    ): IUnitComparisonQueryResult {
      return this.prepareUnitComparison(input).query(query);
    },
  };
}

const defaultComparisonEngine = createUnitComparisonEngine();

/**
 * Creates a bounded, paginated, and scope-filterable comparison session for large
 * `excel`, `word`, `pdf`, `bases`, `slides`, and `boards` units so callers and agents can inspect diffs incrementally.
 */
export function prepareUnitComparison(input: IUnitComparisonInput): FUnitComparison;
export function prepareUnitComparison(
  unitType: DesignerType,
  baseSnapshot: unknown,
  targetSnapshot: unknown
): FUnitComparison;
export function prepareUnitComparison(
  inputOrUnitType: IUnitComparisonInput | DesignerType,
  baseSnapshot?: unknown,
  targetSnapshot?: unknown
): FUnitComparison {
  if (typeof inputOrUnitType === 'object' && inputOrUnitType !== null) {
    return defaultComparisonEngine.prepareUnitComparison(inputOrUnitType);
  }
  return defaultComparisonEngine.prepareUnitComparison({
    type: inputOrUnitType,
    leftData: baseSnapshot,
    rightData: targetSnapshot,
  });
}

/**
 * First-class Facade wrapper over `prepareUnitComparison(...)`:
 * a prepared semantic comparison that can be filtered and paged without rerunning product algorithms.
 */
export class FUnitComparison implements IPreparedUnitComparisonSession {
  private readonly _session: IPreparedUnitComparisonSession;

  constructor(session: IPreparedUnitComparisonSession);
  constructor(unitType: DesignerType, beforeSnapshot: unknown, afterSnapshot: unknown);
  constructor(
    sessionOrUnitType: IPreparedUnitComparisonSession | DesignerType,
    beforeSnapshot?: unknown,
    afterSnapshot?: unknown
  ) {
    if (typeof sessionOrUnitType === 'string') {
      const compareResult = compareUnitSnapshots(sessionOrUnitType, beforeSnapshot, afterSnapshot);
      this._session = createPreparedSessionInternal({
        unitType: sessionOrUnitType,
        compareResult,
      });
    } else {
      this._session = sessionOrUnitType;
    }
  }

  static create(
    unitType: DesignerType,
    beforeSnapshot: unknown,
    afterSnapshot: unknown
  ): FUnitComparison {
    return new FUnitComparison(unitType, beforeSnapshot, afterSnapshot);
  }

  static fromInput(input: IUnitComparisonInput): FUnitComparison {
    return defaultComparisonEngine.prepareUnitComparison(input);
  }

  get comparisonId(): string | undefined {
    return this._session.comparisonId;
  }

  get unitId(): string | undefined {
    return this._session.unitId;
  }

  get unitType(): DesignerType {
    return this._session.unitType;
  }

  get fidelity(): UnitComparisonFidelity {
    return this._session.fidelity ?? UnitComparisonFidelity.SNAPSHOT;
  }

  getUnitType(): DesignerType {
    return this._session.unitType;
  }

  getSummary(scope?: string): IUnitCompareSummary {
    return this._session.getSummary(scope);
  }

  query(options?: IUnitComparisonQueryOptions): IUnitComparisonQueryResult {
    return this._session.query(options);
  }

  getDiagnostics(): IUnitComparisonDiagnostics {
    if (typeof this._session.getDiagnostics === 'function') {
      return this._session.getDiagnostics();
    }
    return this._session.query({ limit: 1 }).diagnostics;
  }

  private _queryByChangeType(changeType: UnitDiffChangeType, limit?: number): IUnitDiffEntry[] {
    if (limit !== undefined) {
      if (limit === Number.POSITIVE_INFINITY) {
        return this._session.query({
          changeTypes: [changeType],
          detail: 'full',
          limit: Number.MAX_SAFE_INTEGER,
        }).items;
      }
      if (!Number.isFinite(limit) || limit <= 0) {
        return [];
      }
      return this._session.query({
        changeTypes: [changeType],
        detail: 'full',
        limit: Math.floor(limit),
      }).items;
    }
    return this._session.query({
      changeTypes: [changeType],
      detail: 'full',
      limit: Number.MAX_SAFE_INTEGER,
    }).items;
  }

  getAddedEntries(limit?: number): IUnitDiffEntry[] {
    return this._queryByChangeType('added', limit);
  }

  getRemovedEntries(limit?: number): IUnitDiffEntry[] {
    return this._queryByChangeType('removed', limit);
  }

  getModifiedEntries(limit?: number): IUnitDiffEntry[] {
    return this._queryByChangeType('modified', limit);
  }

  getScopes(): string[] {
    if (typeof this._session.getScopes === 'function') {
      return this._session.getScopes();
    }
    const allSummaryEntries = this._session.query({
      detail: 'summary',
      limit: Number.MAX_SAFE_INTEGER,
    }).items;
    return collectDistinctDiffScopes(allSummaryEntries);
  }

  getSession(): IPreparedUnitComparisonSession {
    return this._session;
  }
}

/**
 * Convenience factory returning a prepared `FUnitComparison` Facade instance.
 */
export function createUnitComparisonFacade(
  unitType: DesignerType,
  beforeSnapshot: unknown,
  afterSnapshot: unknown
): FUnitComparison {
  return FUnitComparison.create(unitType, beforeSnapshot, afterSnapshot);
}

/**
 * Attaches `compareUnits`, `compareUnitData`, and `prepareUnitComparison`
 * onto any `FUniver` (or compatible host facade) instance.
 */
export function attachComparisonFacade<T extends object>(
  univerAPI: T
): T & IFUniverComparisonMixin {
  const apiRecord = univerAPI as unknown as Record<string, unknown>;
  const prepareOverload = ((
    inputOrUnitType: IUnitComparisonInput | DesignerType,
    beforeSnapshot?: unknown,
    afterSnapshot?: unknown
  ): FUnitComparison => {
    if (typeof inputOrUnitType === 'object' && inputOrUnitType !== null) {
      return defaultComparisonEngine.prepareUnitComparison(inputOrUnitType);
    }
    return FUnitComparison.create(inputOrUnitType, beforeSnapshot, afterSnapshot);
  }) as IFUniverComparisonMixin['prepareUnitComparison'];

  const mixin: IFUniverComparisonMixin = {
    compareUnits(
      unitType: DesignerType,
      beforeSnapshot: unknown,
      afterSnapshot: unknown
    ): FUnitComparison {
      return FUnitComparison.create(unitType, beforeSnapshot, afterSnapshot);
    },

    compareUnitData(
      input: IUnitComparisonInput,
      query?: IUnitComparisonQueryOptions
    ): IUnitComparisonQueryResult {
      return defaultComparisonEngine.compareUnitData(input, query);
    },

    prepareUnitComparison: prepareOverload,
  };

  const existingEnum = (apiRecord.Enum ?? {}) as Record<string, unknown>;
  apiRecord.Enum = Object.assign(existingEnum, {
    UnitComparisonFidelity,
    UnitComparisonDetailLevel,
  });

  Object.assign(apiRecord, mixin);
  return univerAPI as T & IFUniverComparisonMixin;
}

declare module '@univerjs/core/facade' {
  interface FUniver extends IFUniverComparisonMixin {}
}

function buildCompactPatch(
  unitType: DesignerType,
  prevSnapshot: unknown,
  nextSnapshot: unknown
): ICompactChangesetPatch {
  if (unitType === 'excel') {
    const prev = (prevSnapshot ?? {}) as Partial<IWorkbookData>;
    const next = (nextSnapshot ?? {}) as Partial<IWorkbookData>;
    const patch: IExcelCompactPatch = { kind: 'excel' };

    const topDelta: Record<string, unknown> = {};
    const topKeys = new Set([...Object.keys(prev), ...Object.keys(next)]);
    for (const k of topKeys) {
      if (k === 'sheets' || k === 'styles' || k === 'sheetOrder' || TRANSIENT_WORKBOOK_KEYS.has(k)) {
        continue;
      }
      const pv = (prev as Record<string, unknown>)[k];
      const nv = (next as Record<string, unknown>)[k];
      if (canonicalJson(pv) !== canonicalJson(nv)) {
        topDelta[k] = nv === undefined ? null : deepCloneSnapshot(nv);
      }
    }
    if (Object.keys(topDelta).length > 0) patch.topDelta = topDelta;

    if (canonicalJson(prev.sheetOrder) !== canonicalJson(next.sheetOrder) && next.sheetOrder) {
      patch.sheetOrder = [...next.sheetOrder];
    }

    const prevStyles = prev.styles ?? {};
    const nextStyles = next.styles ?? {};
    const stylesDelta: Record<string, Nullable<IStyleData> | null> = {};
    for (const sk of new Set([...Object.keys(prevStyles), ...Object.keys(nextStyles)])) {
      if (canonicalJson(prevStyles[sk]) !== canonicalJson(nextStyles[sk])) {
        stylesDelta[sk] = nextStyles[sk] === undefined ? null : deepCloneSnapshot(nextStyles[sk]);
      }
    }
    if (Object.keys(stylesDelta).length > 0) patch.stylesDelta = stylesDelta;

    const prevSheets = prev.sheets ?? {};
    const nextSheets = next.sheets ?? {};
    const addedSheets: Record<string, Partial<IWorksheetData>> = {};
    const removedSheets: string[] = [];
    const sheetPatches: Record<string, IExcelSheetCompactPatch> = {};

    for (const sid of new Set([...Object.keys(prevSheets), ...Object.keys(nextSheets)])) {
      const ps = prevSheets[sid];
      const ns = nextSheets[sid];
      if (!ps && ns) {
        addedSheets[sid] = deepCloneSnapshot(ns);
        continue;
      }
      if (ps && !ns) {
        removedSheets.push(sid);
        continue;
      }
      if (!ps || !ns) continue;

      const sp: IExcelSheetCompactPatch = {};
      const metaDelta: Record<string, unknown> = {};
      for (const mk of new Set([...Object.keys(ps), ...Object.keys(ns)])) {
        if (mk === 'cellData' || TRANSIENT_SHEET_KEYS.has(mk)) continue;
        const pmv = (ps as Record<string, unknown>)[mk];
        const nmv = (ns as Record<string, unknown>)[mk];
        if (canonicalJson(pmv) !== canonicalJson(nmv)) {
          metaDelta[mk] = nmv === undefined ? null : deepCloneSnapshot(nmv);
        }
      }
      if (Object.keys(metaDelta).length > 0) sp.metaDelta = metaDelta;

      const cells: Array<{ r: number; c: number; cell: Nullable<ICellData> }> = [];
      const pCells = ps.cellData ?? {};
      const nCells = ns.cellData ?? {};
      for (const rStr of new Set([...Object.keys(pCells), ...Object.keys(nCells)])) {
        const r = Number(rStr);
        const pRow = pCells[r] ?? {};
        const nRow = nCells[r] ?? {};
        for (const cStr of new Set([...Object.keys(pRow), ...Object.keys(nRow)])) {
          const c = Number(cStr);
          const pc = pRow[c];
          const nc = nRow[c];
          if (canonicalJson(pc ?? null) !== canonicalJson(nc ?? null)) {
            cells.push({
              r,
              c,
              cell: nc && isSheetCellNonEmpty(nc) ? deepCloneSnapshot(nc) : null,
            });
          }
        }
      }
      if (cells.length > 0) sp.cells = cells;
      if (sp.metaDelta || sp.cells) {
        sheetPatches[sid] = sp;
      }
    }

    if (Object.keys(addedSheets).length > 0) patch.addedSheets = addedSheets;
    if (removedSheets.length > 0) patch.removedSheets = removedSheets;
    if (Object.keys(sheetPatches).length > 0) patch.sheetPatches = sheetPatches;
    return patch;
  }

  if (unitType === 'word') {
    const prev = (prevSnapshot ?? {}) as Partial<IDocumentData>;
    const next = (nextSnapshot ?? {}) as Partial<IDocumentData>;
    const patch: IWordCompactPatch = { kind: 'word' };

    const topDelta: Record<string, unknown> = {};
    for (const k of new Set([...Object.keys(prev), ...Object.keys(next)])) {
      if (k === 'body' || TRANSIENT_DOC_KEYS.has(k)) continue;
      const pv = (prev as Record<string, unknown>)[k];
      const nv = (next as Record<string, unknown>)[k];
      if (canonicalJson(pv) !== canonicalJson(nv)) {
        topDelta[k] = nv === undefined ? null : deepCloneSnapshot(nv);
      }
    }
    if (Object.keys(topDelta).length > 0) patch.topDelta = topDelta;

    const prevBody = (prev.body ?? {}) as Record<string, unknown>;
    const nextBody = (next.body ?? {}) as Record<string, unknown>;
    const bodyDelta: Record<string, unknown> = {};
    for (const bk of new Set([...Object.keys(prevBody), ...Object.keys(nextBody)])) {
      if (canonicalJson(prevBody[bk]) !== canonicalJson(nextBody[bk])) {
        bodyDelta[bk] = nextBody[bk] === undefined ? null : deepCloneSnapshot(nextBody[bk]);
      }
    }
    if (Object.keys(bodyDelta).length > 0) patch.bodyDelta = bodyDelta;
    return patch;
  }

  if (unitType === 'bases' || unitType === 'slides' || unitType === 'boards') {
    return {
      kind: unitType,
      snapshot: deepCloneSnapshot(nextSnapshot),
    };
  }

  const prev = (prevSnapshot ?? {}) as Partial<IPdfUnitData>;
  const next = (nextSnapshot ?? {}) as Partial<IPdfUnitData>;
  const patch: IPdfCompactPatch = { kind: 'pdf' };

  const topDelta: Record<string, unknown> = {};
  for (const k of new Set([...Object.keys(prev), ...Object.keys(next)])) {
    if (k === 'document' || k === 'editState' || k === 'rev') continue;
    const pv = (prev as Record<string, unknown>)[k];
    const nv = (next as Record<string, unknown>)[k];
    if (canonicalJson(pv) !== canonicalJson(nv)) {
      topDelta[k] = nv === undefined ? null : deepCloneSnapshot(nv);
    }
  }
  if (Object.keys(topDelta).length > 0) patch.topDelta = topDelta;

  const pDoc = prev.document;
  const nDoc = next.document;
  if (nDoc) {
    const docDelta: NonNullable<IPdfCompactPatch['documentDelta']> = {};
    if (canonicalJson(pDoc?.pageSize) !== canonicalJson(nDoc.pageSize)) {
      docDelta.pageSize = deepCloneSnapshot(nDoc.pageSize);
    }
    if (canonicalJson(pDoc?.margins) !== canonicalJson(nDoc.margins)) {
      docDelta.margins = nDoc.margins ? deepCloneSnapshot(nDoc.margins) : null;
    }
    if (canonicalJson(pDoc?.pageOrder) !== canonicalJson(nDoc.pageOrder)) {
      docDelta.pageOrder = [...nDoc.pageOrder];
    }
    const upsertedPages: Record<string, IPdfPage> = {};
    const removedPages: string[] = [];
    for (const pid of new Set([
      ...Object.keys(pDoc?.pages ?? {}),
      ...Object.keys(nDoc.pages ?? {}),
    ])) {
      const pp = pDoc?.pages?.[pid];
      const np = nDoc.pages?.[pid];
      if (!np && pp) removedPages.push(pid);
      else if (np && canonicalJson(pp) !== canonicalJson(np)) {
        upsertedPages[pid] = deepCloneSnapshot(np);
      }
    }
    if (Object.keys(upsertedPages).length > 0) docDelta.upsertedPages = upsertedPages;
    if (removedPages.length > 0) docDelta.removedPages = removedPages;
    if (Object.keys(docDelta).length > 0) patch.documentDelta = docDelta;
  }

  const pEdit = prev.editState;
  const nEdit = next.editState;
  if (nEdit) {
    const byPageDelta: Record<string, IPdfPageElementsPatch> = {};
    const pageIds = new Set([
      ...Object.keys(pEdit?.elementsByPage ?? {}),
      ...Object.keys(nEdit.elementsByPage ?? {}),
      ...Object.keys(pEdit?.elementOrderByPage ?? {}),
      ...Object.keys(nEdit.elementOrderByPage ?? {}),
    ]);
    for (const pid of pageIds) {
      if (TRANSIENT_PDF_EDIT_KEYS.has(pid)) continue;
      const pMap = pEdit?.elementsByPage?.[pid] ?? {};
      const nMap = nEdit.elementsByPage?.[pid] ?? {};
      const upserted: Record<string, IPdfPageElement> = {};
      const removed: string[] = [];
      for (const eid of new Set([...Object.keys(pMap), ...Object.keys(nMap)])) {
        const pe = pMap[eid];
        const ne = nMap[eid];
        if (!ne && pe) removed.push(eid);
        else if (ne && canonicalJson(pe) !== canonicalJson(ne)) {
          upserted[eid] = deepCloneSnapshot(ne);
        }
      }
      const pOrder = pEdit?.elementOrderByPage?.[pid];
      const nOrder = nEdit.elementOrderByPage?.[pid];
      const pagePatch: IPdfPageElementsPatch = {};
      if (Object.keys(upserted).length > 0) pagePatch.upserted = upserted;
      if (removed.length > 0) pagePatch.removed = removed;
      if (canonicalJson(pOrder) !== canonicalJson(nOrder) && nOrder) {
        pagePatch.order = [...nOrder];
      }
      if (pagePatch.upserted || pagePatch.removed || pagePatch.order) {
        byPageDelta[pid] = pagePatch;
      }
    }
    if (Object.keys(byPageDelta).length > 0) patch.elementsByPageDelta = byPageDelta;
    if (canonicalJson(pEdit?.suppressedSourceIds) !== canonicalJson(nEdit.suppressedSourceIds)) {
      patch.suppressedSourceIds = nEdit.suppressedSourceIds
        ? [...nEdit.suppressedSourceIds]
        : null;
    }
    if (
      canonicalJson(pEdit?.nativeTextSpansByPage) !== canonicalJson(nEdit.nativeTextSpansByPage)
    ) {
      patch.nativeTextSpansByPage = nEdit.nativeTextSpansByPage
        ? deepCloneSnapshot(nEdit.nativeTextSpansByPage)
        : null;
    }
  }

  return patch;
}

function applyCompactPatch(baseSnapshot: unknown, patch: ICompactChangesetPatch): unknown {
  if (patch.kind === 'excel') {
    const wb = deepCloneSnapshot((baseSnapshot ?? {}) as Partial<IWorkbookData>);
    if (patch.topDelta) {
      for (const [k, v] of Object.entries(patch.topDelta)) {
        if (v === null) delete (wb as Record<string, unknown>)[k];
        else (wb as Record<string, unknown>)[k] = deepCloneSnapshot(v);
      }
    }
    if (patch.sheetOrder) {
      wb.sheetOrder = [...patch.sheetOrder];
    }
    if (patch.stylesDelta) {
      wb.styles = wb.styles ?? {};
      for (const [sk, sv] of Object.entries(patch.stylesDelta)) {
        if (sv === null) delete wb.styles[sk];
        else wb.styles[sk] = deepCloneSnapshot(sv);
      }
    }
    wb.sheets = wb.sheets ?? {};
    if (patch.removedSheets) {
      for (const sid of patch.removedSheets) {
        delete wb.sheets[sid];
      }
    }
    if (patch.addedSheets) {
      for (const [sid, sheet] of Object.entries(patch.addedSheets)) {
        wb.sheets[sid] = deepCloneSnapshot(sheet);
      }
    }
    if (patch.sheetPatches) {
      for (const [sid, sp] of Object.entries(patch.sheetPatches)) {
        const sheet = (wb.sheets[sid] ?? {}) as Partial<IWorksheetData>;
        wb.sheets[sid] = sheet;
        if (sp.metaDelta) {
          for (const [mk, mv] of Object.entries(sp.metaDelta)) {
            if (mv === null) delete (sheet as Record<string, unknown>)[mk];
            else (sheet as Record<string, unknown>)[mk] = deepCloneSnapshot(mv);
          }
        }
        if (sp.cells) {
          sheet.cellData = sheet.cellData ?? {};
          for (const { r, c, cell } of sp.cells) {
            sheet.cellData[r] = sheet.cellData[r] ?? {};
            if (!cell) {
              delete sheet.cellData[r][c];
              if (Object.keys(sheet.cellData[r]).length === 0) {
                delete sheet.cellData[r];
              }
            } else {
              sheet.cellData[r][c] = deepCloneSnapshot(cell as ICellData);
            }
          }
        }
      }
    }
    return wb;
  }

  if (patch.kind === 'word') {
    const doc = deepCloneSnapshot((baseSnapshot ?? {}) as Partial<IDocumentData>);
    if (patch.topDelta) {
      for (const [k, v] of Object.entries(patch.topDelta)) {
        if (v === null) delete (doc as Record<string, unknown>)[k];
        else (doc as Record<string, unknown>)[k] = deepCloneSnapshot(v);
      }
    }
    if (patch.bodyDelta) {
      const body = ((doc.body ?? { dataStream: '\r\n' }) as unknown) as Record<string, unknown>;
      for (const [bk, bv] of Object.entries(patch.bodyDelta)) {
        if (bv === null) delete body[bk];
        else body[bk] = deepCloneSnapshot(bv);
      }
      doc.body = body as unknown as IDocumentData['body'];
    }
    return doc;
  }

  if (patch.kind !== 'pdf') {
    return deepCloneSnapshot(patch.snapshot);
  }

  const pdf = deepCloneSnapshot((baseSnapshot ?? {}) as IPdfUnitData);
  if (patch.topDelta) {
    for (const [k, v] of Object.entries(patch.topDelta)) {
      if (v === null) delete (pdf as unknown as Record<string, unknown>)[k];
      else (pdf as unknown as Record<string, unknown>)[k] = deepCloneSnapshot(v);
    }
  }
  if (patch.documentDelta) {
    pdf.document = pdf.document ?? {
      pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
      pages: {},
      pageOrder: [],
    };
    if (patch.documentDelta.pageSize) {
      pdf.document.pageSize = deepCloneSnapshot(patch.documentDelta.pageSize);
    }
    if (patch.documentDelta.margins !== undefined) {
      if (patch.documentDelta.margins === null) delete pdf.document.margins;
      else pdf.document.margins = [...patch.documentDelta.margins];
    }
    if (patch.documentDelta.pageOrder) {
      pdf.document.pageOrder = [...patch.documentDelta.pageOrder];
    }
    if (patch.documentDelta.removedPages) {
      for (const pid of patch.documentDelta.removedPages) {
        delete pdf.document.pages[pid];
      }
    }
    if (patch.documentDelta.upsertedPages) {
      for (const [pid, pData] of Object.entries(patch.documentDelta.upsertedPages)) {
        pdf.document.pages[pid] = deepCloneSnapshot(pData);
      }
    }
  }
  if (
    patch.elementsByPageDelta ||
    patch.suppressedSourceIds !== undefined ||
    patch.nativeTextSpansByPage !== undefined
  ) {
    pdf.editState = pdf.editState ?? { elementsByPage: {}, elementOrderByPage: {} };
    if (patch.elementsByPageDelta) {
      for (const [pid, delta] of Object.entries(patch.elementsByPageDelta)) {
        pdf.editState.elementsByPage[pid] = pdf.editState.elementsByPage[pid] ?? {};
        pdf.editState.elementOrderByPage[pid] = pdf.editState.elementOrderByPage[pid] ?? [];
        if (delta.removed) {
          for (const eid of delta.removed) {
            delete pdf.editState.elementsByPage[pid][eid];
          }
          pdf.editState.elementOrderByPage[pid] = pdf.editState.elementOrderByPage[pid].filter(
            (id) => !delta.removed!.includes(id)
          );
        }
        if (delta.upserted) {
          for (const [eid, el] of Object.entries(delta.upserted)) {
            pdf.editState.elementsByPage[pid][eid] = deepCloneSnapshot(el);
            if (!pdf.editState.elementOrderByPage[pid].includes(eid)) {
              pdf.editState.elementOrderByPage[pid].push(eid);
            }
          }
        }
        if (delta.order) {
          pdf.editState.elementOrderByPage[pid] = [...delta.order];
        }
      }
    }
    if (patch.suppressedSourceIds !== undefined) {
      if (patch.suppressedSourceIds === null) delete pdf.editState.suppressedSourceIds;
      else pdf.editState.suppressedSourceIds = [...patch.suppressedSourceIds];
    }
    if (patch.nativeTextSpansByPage !== undefined) {
      if (patch.nativeTextSpansByPage === null) delete pdf.editState.nativeTextSpansByPage;
      else pdf.editState.nativeTextSpansByPage = deepCloneSnapshot(patch.nativeTextSpansByPage);
    }
  }
  return pdf;
}

interface IInternalUnitHistoryState {
  unitId: string;
  unitType: DesignerType;
  revisions: IUnitRevisionRecord[];
  latestSnapshot: unknown;
  cellBlameByCoord: Map<string, ICellBlameRecord[]>;
}

function resolveMatchingSheetKey(
  workbook: Partial<IWorkbookData> | undefined,
  requestedSheetId: string
): string {
  const sheets = workbook?.sheets ?? {};
  if (sheets[requestedSheetId]) return requestedSheetId;
  for (const [key, sheet] of Object.entries(sheets)) {
    if (sheet?.id === requestedSheetId || sheet?.name === requestedSheetId) {
      return key;
    }
  }
  return requestedSheetId;
}

export function createRevisionHistoryStore(
  options: IRevisionHistoryStoreOptions = {}
): IRevisionHistoryStore {
  const checkpointInterval = Math.max(1, Math.floor(options.checkpointInterval ?? 4));
  const units = new Map<string, IInternalUnitHistoryState>();

  function getUnitState(unitId: string): IInternalUnitHistoryState {
    const state = units.get(unitId);
    if (!state) {
      throw new Error(`Revision history unit "${unitId}" is not initialized. Call createUnitBaseline first.`);
    }
    return state;
  }

  function recordExcelCellBlame(
    state: IInternalUnitHistoryState,
    prevWb: Partial<IWorkbookData>,
    nextWb: Partial<IWorkbookData>,
    entries: IUnitDiffEntry[],
    revision: number,
    author: string,
    timestamp: string,
    label?: string
  ) {
    for (const entry of entries) {
      if (entry.targetType !== 'cell') continue;
      const { sheetId, row, col } = entry.location;
      if (!sheetId || row === undefined || col === undefined) continue;
      const prevCell = prevWb.sheets?.[sheetId]?.cellData?.[row]?.[col];
      const nextCell = nextWb.sheets?.[sheetId]?.cellData?.[row]?.[col];
      const coordKey = `${sheetId}:${row}:${col}`;
      const list = state.cellBlameByCoord.get(coordKey) ?? [];
      list.push({
        revision,
        author,
        timestamp,
        label,
        beforeValue: extractSheetCellDisplayValue(prevCell),
        afterValue: extractSheetCellDisplayValue(nextCell),
        beforeFormula: prevCell?.f ?? undefined,
        afterFormula: nextCell?.f ?? undefined,
      });
      state.cellBlameByCoord.set(coordKey, list);
    }
  }

  function appendRevision<TSnapshot>(
    state: IInternalUnitHistoryState,
    nextSnapshot: TSnapshot,
    meta?: IRevisionSubmitMeta,
    restoredFromRevision?: number
  ): IUnitRevisionRecord<TSnapshot> {
    const revision = state.revisions.length;
    const author = meta?.author ?? 'system';
    const timestamp = meta?.timestamp ?? new Date().toISOString();
    const diff = compareUnitSnapshots(state.unitType, state.latestSnapshot, nextSnapshot);
    const patch = buildCompactPatch(state.unitType, state.latestSnapshot, nextSnapshot);
    const shouldCheckpoint = revision % checkpointInterval === 0;
    const clonedNext = deepCloneSnapshot(nextSnapshot);

    if (state.unitType === 'excel') {
      recordExcelCellBlame(
        state,
        state.latestSnapshot as Partial<IWorkbookData>,
        clonedNext as Partial<IWorkbookData>,
        diff.entries,
        revision,
        author,
        timestamp,
        meta?.label
      );
    }

    const record: IUnitRevisionRecord<TSnapshot> = {
      unitId: state.unitId,
      unitType: state.unitType,
      revision,
      author,
      label: meta?.label,
      ...(meta?.isMilestone !== undefined ? { isMilestone: meta.isMilestone } : {}),
      timestamp,
      restoredFromRevision,
      hasCheckpoint: shouldCheckpoint,
      summary: diff.summary,
      entries: diff.entries,
      patch,
      checkpointSnapshot: shouldCheckpoint ? deepCloneSnapshot(clonedNext) : undefined,
    };

    state.revisions.push(record as IUnitRevisionRecord);
    state.latestSnapshot = clonedNext;
    return deepCloneSnapshot(record);
  }

  return {
    createUnitBaseline<TSnapshot = unknown>(
      unitId: string,
      unitType: DesignerType,
      snapshot: TSnapshot,
      author = 'system'
    ): IUnitRevisionRecord<TSnapshot> {
      const cloned = deepCloneSnapshot(snapshot);
      const timestamp = new Date().toISOString();
      const baselineRecord: IUnitRevisionRecord<TSnapshot> = {
        unitId,
        unitType,
        revision: 0,
        author,
        label: 'Initial baseline',
        timestamp,
        hasCheckpoint: true,
        summary: { added: 0, removed: 0, modified: 0, total: 0 },
        entries: [],
        checkpointSnapshot: deepCloneSnapshot(cloned),
      };

      units.set(unitId, {
        unitId,
        unitType,
        revisions: [baselineRecord as IUnitRevisionRecord],
        latestSnapshot: cloned,
        cellBlameByCoord: new Map(),
      });

      return deepCloneSnapshot(baselineRecord);
    },

    submitChangeset<TSnapshot = unknown>(
      unitId: string,
      nextSnapshot: TSnapshot,
      meta?: IRevisionSubmitMeta
    ): IUnitRevisionRecord<TSnapshot> {
      const state = getUnitState(unitId);
      return appendRevision(state, nextSnapshot, meta);
    },

    getSnapshotAtRevision<TSnapshot = unknown>(unitId: string, revision: number): TSnapshot {
      const state = getUnitState(unitId);
      if (!Number.isInteger(revision) || revision < 0 || revision >= state.revisions.length) {
        throw new Error(
          `Revision ${revision} out of range for unit "${unitId}" (0..${state.revisions.length - 1}).`
        );
      }

      let ckptRev = revision;
      while (ckptRev > 0 && !state.revisions[ckptRev].hasCheckpoint) {
        ckptRev--;
      }

      const ckptRecord = state.revisions[ckptRev];
      if (ckptRecord.checkpointSnapshot === undefined) {
        throw new Error(`Corrupt revision history: missing baseline checkpoint for "${unitId}".`);
      }

      let current: unknown = deepCloneSnapshot(ckptRecord.checkpointSnapshot);
      for (let r = ckptRev + 1; r <= revision; r++) {
        const stepPatch = state.revisions[r].patch;
        if (stepPatch) {
          current = applyCompactPatch(current, stepPatch);
        }
      }

      return current as TSnapshot;
    },

    restoreRevision<TSnapshot = unknown>(
      unitId: string,
      targetRevision: number,
      author = 'system'
    ) {
      const state = getUnitState(unitId);
      const restoredSnapshot = this.getSnapshotAtRevision<TSnapshot>(unitId, targetRevision);
      const record = appendRevision<TSnapshot>(
        state,
        restoredSnapshot,
        {
          author,
          label: `Restored from revision ${targetRevision}`,
        },
        targetRevision
      );
      return {
        revision: record.revision,
        snapshot: deepCloneSnapshot(restoredSnapshot),
        record,
      };
    },

    getCellEditBlame(unitId: string, sheetId: string, row: number, col: number): ICellBlameRecord[] {
      const state = getUnitState(unitId);
      if (state.unitType !== 'excel') {
        return [];
      }
      const resolvedKey = resolveMatchingSheetKey(
        state.latestSnapshot as Partial<IWorkbookData>,
        sheetId
      );
      const records =
        state.cellBlameByCoord.get(`${resolvedKey}:${row}:${col}`) ??
        state.cellBlameByCoord.get(`${sheetId}:${row}:${col}`) ??
        [];
      return deepCloneSnapshot(records);
    },

    getLatestRevision(unitId: string): number {
      const state = getUnitState(unitId);
      return state.revisions.length - 1;
    },

    listRevisions(unitId: string): Array<Omit<IUnitRevisionRecord, 'checkpointSnapshot'>> {
      const state = getUnitState(unitId);
      return state.revisions.map(({ checkpointSnapshot: _ckpt, ...rest }) =>
        deepCloneSnapshot(rest)
      );
    },

    setRevisionMilestone(
      unitId: string,
      revision: number,
      milestoneName: string
    ): Omit<IUnitRevisionRecord, 'checkpointSnapshot'> {
      const state = getUnitState(unitId);
      if (!Number.isInteger(revision) || revision < 0 || revision >= state.revisions.length) {
        throw new Error(
          `Revision ${revision} out of range for unit "${unitId}" (0..${state.revisions.length - 1}).`
        );
      }
      const trimmed = milestoneName.trim();
      if (!trimmed) {
        throw new Error('Milestone name cannot be empty.');
      }
      const rec = state.revisions[revision];
      rec.label = trimmed;
      rec.isMilestone = true;
      const { checkpointSnapshot: _ckpt, ...rest } = rec;
      return deepCloneSnapshot(rest);
    },
  };
}
