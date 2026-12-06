import {
  DocumentBlockRangeType,
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  DocumentFlavor,
  type DocumentDataModel,
  generateRandomId,
  getParagraphContentStartOffset,
  type IAccessor,
  type ICommandService,
  type ICustomColumnGroup,
  type IDocumentBlockRange,
  type IDocumentBody,
  type IDocumentData,
  type IDocumentNote,
  type IEndnoteSettings,
  type IFootnoteSettings,
  type Injector,
  type IParagraph,
  type ISectionBreak,
  type ITable,
  type ITableCell,
  type ITableCellMargin,
  type ITableRow,
  type ITableRowSize,
  type ITextRun,
  type ITextStyle,
  ListGlyphType,
  NumberUnitType,
  PresetListType,
  TableRowHeightRule,
  Tools,
} from '@univerjs/core';
import {
  applyTextStyleToBodySpan,
  ensureDocsExtCoreBootstrapped,
  executeWave2SnapshotUpdateWithUndoRedo,
  formatCalloutDisplayText,
  formatQuoteDisplayText,
  IDocSdtService,
  type IDocCalloutBlock,
  type IDocEmbeddedCodeBlockEntry,
  type IDocQuoteBlock,
  type IDocTemplateMetadata,
  listDocCallouts,
  listDocCodeBlocks,
  listDocQuotes,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  resolveCalloutPresetTheme,
  spliceDocumentBodySpan,
  spliceMultiParagraphBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import {
  DashStyleType,
  DocsColumnPositionEnum,
  DocsListSelectionMode,
  DocsTableBorderPreset,
  DocsTableColumnInsertPosition,
  type DocsTableColumnType,
  DocsTableInsertTablePosition,
  DocsTableRowInsertPosition,
  DocsTableSelectionKind,
} from './f-doc-enums';

// ============================================================================
// Errors
// ============================================================================

export class DocsColumnUnsupportedDocumentFlavorError extends Error {
  constructor(
    message = 'ColumnGroup is only supported in modern documents; traditional documents must use section columns.'
  ) {
    super(message);
    this.name = 'DocsColumnUnsupportedDocumentFlavorError';
  }
}

// ============================================================================
// Shared Types
// ============================================================================

export interface IDocsBlockOffsetRange {
  startOffset: number;
  endOffset: number;
  segmentId: string;
}

export interface IDocsCalloutBorderStyle {
  color: string;
  opacity?: number;
  style?: DashStyleType | number;
  width: number;
}

export interface IDocsCalloutConfig {
  icon: string;
  showIcon: boolean;
  backgroundColor: string;
  borderColor: string;
  borderOpacity: number;
  borderStyle: DashStyleType | number;
  borderWidth: number;
  borderRadius: number;
  paddingTop: number;
  paddingRight: number;
  paddingBottom: number;
  paddingLeft: number;
  textColor?: string;
}

export interface IDocsCalloutStyle {
  backgroundColor: string;
  border: IDocsCalloutBorderStyle;
  textColor?: string;
}

export interface IDocsCalloutInfo {
  id: string;
  blockId: string;
  range: IDocsBlockOffsetRange;
  text: string;
  config: IDocsCalloutConfig;
  style: IDocsCalloutStyle;
}

export interface IDocsQuoteStyle {
  lineColor: string;
  textColor?: string;
}

export interface IDocsQuoteInfo {
  id: string;
  blockId: string;
  range: IDocsBlockOffsetRange;
  text: string;
  style: IDocsQuoteStyle;
}

export interface IDocsCodeConfig {
  language: string;
  lineNumbers: boolean;
  wrap: boolean;
  tabSize: number;
}

export interface IDocsCodeInfo {
  id: string;
  blockId: string;
  range: IDocsBlockOffsetRange;
  text: string;
  config: IDocsCodeConfig;
}

export interface IDocsColumnOffsetRange {
  columnId: string;
  columnIndex: number;
  startOffset: number;
  endOffset: number;
  contentStartOffset: number;
  contentEndOffset: number;
}

export interface IDocsColumnGroupOffsetRange {
  columnGroupId: string;
  startOffset: number;
  endOffset: number;
  columns: IDocsColumnOffsetRange[];
}

export interface IDocsColumnContentRange {
  startOffset: number;
  endOffset: number;
  segmentId: string;
}

export interface IDocsColumnDescription {
  id: string;
  columnGroupId: string;
  columnCount: number;
  gap: number;
  widthRatios: number[];
  range: IDocsColumnGroupOffsetRange | null;
  columns: Array<{
    id: string;
    index: number;
    widthRatio: number;
    text: string;
  }>;
}

export interface IDocsListOperationOptions {
  mode?: DocsListSelectionMode | 'list' | 'level' | 'item';
}

export interface IDocsListStartNumberOptions extends IDocsListOperationOptions {
  restart?: boolean;
}

export interface IDocsListItemInfo {
  listId: string;
  segmentId: string;
  paragraphId?: string;
  paragraphStartIndex: number;
  startOffset: number;
  endOffset: number;
  nestingLevel: number;
  glyphType?: ListGlyphType;
  glyphSymbol?: string;
  glyphFormat?: string;
  startNumber: number;
  isOrdered: boolean;
  isUnordered: boolean;
  marker: string;
  text: string;
}

export interface IDocsListInfo {
  id: string;
  listId: string;
  segmentId: string;
  itemCount: number;
  hasOrderedItems: boolean;
  hasUnorderedItems: boolean;
  isMixed: boolean;
  items: IDocsListItemInfo[];
}

export interface IDocsTableCellRange {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

export interface IDocsTableCellContentRange {
  startOffset: number;
  endOffset: number;
  segmentId: string;
}

export interface IDocsTableBorderOptions {
  preset?: DocsTableBorderPreset | string;
  color?: string;
  width?: number;
  dashStyle?: DashStyleType | number;
  border?: {
    color?: { rgb?: string };
    width?: { v?: number; u?: NumberUnitType };
    dashStyle?: DashStyleType | number;
  };
}

export interface IDocsTableStyle {
  backgroundColor?: string;
  border?: IDocsTableBorderOptions;
}

export interface IDocsTableColumnTypeConfig {
  type: DocsTableColumnType | string;
  format?: string;
  options?: string[];
}

export interface IDocsTableMetadata {
  headerRowCount: number;
  hasTitleRow: boolean;
  columnTypes: Record<number, IDocsTableColumnTypeConfig>;
}

export interface IDocsTableOffsetRange {
  tableId: string;
  segmentId: string;
  startOffset: number;
  endOffset: number;
  rows: Array<{
    rowIndex: number;
    startOffset: number;
    endOffset: number;
    cells: Array<{
      rowIndex: number;
      columnIndex: number;
      startOffset: number;
      endOffset: number;
      contentStartOffset: number;
      contentEndOffset: number;
    }>;
  }>;
}

export interface IDocsTableInfo {
  id: string;
  tableId: string;
  segmentId: string;
  rowCount: number;
  columnCount: number;
  headerRowCount: number;
  hasTitleRow: boolean;
  metadata: IDocsTableMetadata;
  source: ITable;
}

export interface IDocsTableDescription {
  id: string;
  tableId: string;
  segmentId: string;
  rowCount: number;
  columnCount: number;
  headerRowCount: number;
  hasTitleRow: boolean;
  sampleRows: string[][];
}

export interface IDocsTableInsertOptions {
  tableId?: string;
  segmentId?: string;
  position?: DocsTableInsertTablePosition | 'end' | 'selection' | 'offset';
  offset?: number;
  values?: string[][];
  headerRowCount?: number;
  hasTitleRow?: boolean;
  columnWidths?: number[];
  defaultCellMargin?: ITableCellMargin;
}

// ============================================================================
// Resource Names & Active Table Selection Store
// ============================================================================

const CALLOUT_CONFIG_RESOURCE = 'DOCS_CALLOUT_PLUGIN';
const QUOTE_CONFIG_RESOURCE = 'DOCS_QUOTE_PLUGIN';
const CODE_CONFIG_RESOURCE = 'DOCS_CODE_PLUGIN';
const TABLE_META_RESOURCE = 'DOCS_TABLE_META_PLUGIN';

export interface IDocsActiveTableSelectionState {
  tableId: string;
  segmentId: string;
  range: IDocsTableCellRange;
  kind: DocsTableSelectionKind | string;
}

const activeTableSelectionByDocModel = new WeakMap<
  DocumentDataModel,
  IDocsActiveTableSelectionState | null
>();

export function setActiveTableSelectionState(
  docModel: DocumentDataModel,
  state: IDocsActiveTableSelectionState | null
): void {
  activeTableSelectionByDocModel.set(docModel, state);
}

export function getActiveTableSelectionState(
  docModel: DocumentDataModel
): IDocsActiveTableSelectionState | null {
  return activeTableSelectionByDocModel.get(docModel) ?? null;
}

// ============================================================================
// JSON Resource Helpers on `IDocumentData.resources`
// ============================================================================

export function readJsonResourceMap<T>(
  snapshot: Partial<IDocumentData> | undefined,
  resourceName: string
): Record<string, T> {
  const entry = snapshot?.resources?.find((r) => r.name === resourceName);
  if (!entry?.data) return {};
  try {
    const parsed = JSON.parse(entry.data);
    return parsed && typeof parsed === 'object' ? (parsed as Record<string, T>) : {};
  } catch {
    return {};
  }
}

export function writeJsonResourceMap<T>(
  snapshot: IDocumentData,
  resourceName: string,
  map: Record<string, T>
): void {
  if (!snapshot.resources) snapshot.resources = [];
  const data = JSON.stringify(map);
  const idx = snapshot.resources.findIndex((r) => r.name === resourceName);
  if (idx >= 0) {
    snapshot.resources[idx] = { ...snapshot.resources[idx]!, name: resourceName, data };
  } else {
    snapshot.resources.push({ id: `res_${generateRandomId(6)}`, name: resourceName, data });
  }
}

// ============================================================================
// Segment Body Resolution & Undoable Snapshot Commit
// ============================================================================

export interface ISegmentContainerView {
  body: IDocumentBody;
  getLists: () => Record<string, any>;
  setLists: (lists: Record<string, any>) => void;
  getTableSource: () => Record<string, ITable>;
  setTableSource: (tables: Record<string, ITable>) => void;
}

export function resolveSegmentContainer(
  snapshot: IDocumentData,
  segmentId = ''
): ISegmentContainerView | null {
  if (!segmentId) {
    if (!snapshot.body) return null;
    return {
      body: snapshot.body,
      getLists: () => ({ ...(snapshot.lists ?? {}) }),
      setLists: (lists) => {
        snapshot.lists = lists;
      },
      getTableSource: () => ({ ...(snapshot.tableSource ?? {}) }),
      setTableSource: (tables) => {
        snapshot.tableSource = tables;
      },
    };
  }
  const hdr = snapshot.headers?.[segmentId];
  if (hdr?.body) {
    return {
      body: hdr.body,
      getLists: () => ({ ...(snapshot.lists ?? {}), ...(hdr.lists ?? {}) }),
      setLists: (lists) => {
        hdr.lists = lists;
        snapshot.lists = { ...(snapshot.lists ?? {}), ...lists };
      },
      getTableSource: () => ({ ...(snapshot.tableSource ?? {}), ...(hdr.tableSource ?? {}) }),
      setTableSource: (tables) => {
        hdr.tableSource = tables;
        snapshot.tableSource = { ...(snapshot.tableSource ?? {}), ...tables };
      },
    };
  }
  const ftr = snapshot.footers?.[segmentId];
  if (ftr?.body) {
    return {
      body: ftr.body,
      getLists: () => ({ ...(snapshot.lists ?? {}), ...(ftr.lists ?? {}) }),
      setLists: (lists) => {
        ftr.lists = lists;
        snapshot.lists = { ...(snapshot.lists ?? {}), ...lists };
      },
      getTableSource: () => ({ ...(snapshot.tableSource ?? {}), ...(ftr.tableSource ?? {}) }),
      setTableSource: (tables) => {
        ftr.tableSource = tables;
        snapshot.tableSource = { ...(snapshot.tableSource ?? {}), ...tables };
      },
    };
  }
  const note = snapshot.notes?.[segmentId];
  if (note?.body) {
    return {
      body: note.body,
      getLists: () => ({ ...(snapshot.lists ?? {}), ...(note.lists ?? {}) }),
      setLists: (lists) => {
        note.lists = lists;
        snapshot.lists = { ...(snapshot.lists ?? {}), ...lists };
      },
      getTableSource: () => ({ ...(snapshot.tableSource ?? {}), ...(note.tableSource ?? {}) }),
      setTableSource: (tables) => {
        note.tableSource = tables;
        snapshot.tableSource = { ...(snapshot.tableSource ?? {}), ...tables };
      },
    };
  }
  return null;
}

export function writeSegmentBody(
  snapshot: IDocumentData,
  segmentId: string,
  nextBody: IDocumentBody
): boolean {
  if (!segmentId) {
    snapshot.body = nextBody;
    return true;
  }
  if (snapshot.headers?.[segmentId]) {
    snapshot.headers[segmentId]!.body = nextBody;
    return true;
  }
  if (snapshot.footers?.[segmentId]) {
    snapshot.footers[segmentId]!.body = nextBody;
    return true;
  }
  if (snapshot.notes?.[segmentId]) {
    snapshot.notes[segmentId]!.body = nextBody;
    return true;
  }
  return false;
}

export function resolveInjectorFromDocOrCommand(
  docModel: DocumentDataModel,
  commandService: ICommandService,
  explicitInjector?: Injector
): Injector | null {
  if (explicitInjector) return explicitInjector;
  const anyCmd = commandService as any;
  if (anyCmd?._injector) return anyCmd._injector as Injector;
  const anyDoc = docModel as any;
  if (anyDoc?._injector) return anyDoc._injector as Injector;
  return null;
}

export function commitFacadeSnapshotMutation<T = boolean>(
  docModel: DocumentDataModel,
  commandService: ICommandService,
  explicitInjector: Injector | undefined,
  mutator: (
    workingSnap: IDocumentData,
    workingMeta: IDocTemplateMetadata
  ) => { snapshot: IDocumentData; result: T; cursorOffset?: number } | null
): { ok: boolean; result: T | null } {
  const injector = resolveInjectorFromDocOrCommand(docModel, commandService, explicitInjector);
  const unitId = docModel.getUnitId();

  if (injector) {
    ensureDocsExtCoreBootstrapped(injector);
    const sdtService = injector.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view' || docModel.getSnapshot().disabled) {
      return { ok: false, result: null };
    }
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const outcome = mutator(workingSnap, Tools.deepClone(prevMeta));
    if (!outcome || !outcome.snapshot.body) {
      return { ok: false, result: null };
    }
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      injector as unknown as IAccessor,
      docModel,
      prevSnap,
      prevMeta,
      outcome.snapshot,
      outcome.cursorOffset
    );
    return { ok, result: ok ? outcome.result : null };
  }

  // Minimal fallback when no Injector reference is reachable
  if (docModel.getSnapshot().disabled) {
    return { ok: false, result: null };
  }
  const prevSnap = Tools.deepClone(docModel.getSnapshot());
  const prevMeta = readDocTemplateMetadataFromSnapshot(prevSnap);
  const outcome = mutator(Tools.deepClone(prevSnap), Tools.deepClone(prevMeta));
  if (!outcome || !outcome.snapshot.body) {
    return { ok: false, result: null };
  }
  Object.assign(docModel.getSnapshot(), Tools.deepClone(outcome.snapshot));
  return { ok: true, result: outcome.result };
}

export function stripStructuralControlChars(raw: string): string {
  return raw
    .replace(/\r\n$/g, '')
    .replace(/\r$/g, '')
    .replace(/\n$/g, '')
    .replace(/\r/g, '\n')
    .replace(/[\u0000-\u0009\u000B\u000C\u000E-\u001F]/g, '');
}

// ============================================================================
// 1. Block Ranges: Callout, Quote, Code
// ============================================================================

export const DEFAULT_CALLOUT_CONFIG: IDocsCalloutConfig = {
  icon: '!',
  showIcon: true,
  backgroundColor: '#F3F5FF',
  borderColor: '#2C53F1',
  borderOpacity: 1,
  borderStyle: DashStyleType.SOLID,
  borderWidth: 1,
  borderRadius: 8,
  paddingTop: 12,
  paddingRight: 16,
  paddingBottom: 12,
  paddingLeft: 16,
};

export const DEFAULT_QUOTE_STYLE: IDocsQuoteStyle = {
  lineColor: '#CBD5E1',
  textColor: '#4E5565',
};

export const DEFAULT_CODE_CONFIG: IDocsCodeConfig = {
  language: 'plaintext',
  lineNumbers: true,
  wrap: false,
  tabSize: 2,
};

export interface IResolvedBlockEntity {
  blockId: string;
  blockType: DocumentBlockRangeType;
  segmentId: string;
  startIndex: number;
  endIndex: number;
  isNativeBlockRange: boolean;
  text: string;
}

function listAllSegmentsInSnapshot(
  snapshot: Partial<IDocumentData> | undefined
): Array<{ segmentId: string; body: IDocumentBody }> {
  const out: Array<{ segmentId: string; body: IDocumentBody }> = [];
  if (snapshot?.body) {
    out.push({ segmentId: '', body: snapshot.body });
  }
  for (const [hid, hdr] of Object.entries(snapshot?.headers ?? {})) {
    if (hdr?.body) out.push({ segmentId: hid, body: hdr.body });
  }
  for (const [fid, ftr] of Object.entries(snapshot?.footers ?? {})) {
    if (ftr?.body) out.push({ segmentId: fid, body: ftr.body });
  }
  for (const [nid, note] of Object.entries(snapshot?.notes ?? {})) {
    if (note?.body) out.push({ segmentId: nid, body: note.body });
  }
  return out;
}

export function listResolvedBlockEntities(
  snapshot: Partial<IDocumentData> | undefined,
  blockType: DocumentBlockRangeType
): IResolvedBlockEntity[] {
  if (!snapshot) return [];
  const seen = new Set<string>();
  const out: IResolvedBlockEntity[] = [];

  for (const { segmentId, body } of listAllSegmentsInSnapshot(snapshot)) {
    for (const br of body.blockRanges ?? []) {
      if (br.blockType !== blockType) continue;
      seen.add(br.blockId);
      const rawSlice = body.dataStream.slice(br.startIndex, br.endIndex + 1);
      out.push({
        blockId: br.blockId,
        blockType,
        segmentId,
        startIndex: br.startIndex,
        endIndex: br.endIndex,
        isNativeBlockRange: true,
        text: stripStructuralControlChars(rawSlice),
      });
    }
  }

  // Also include legacy customRange-backed Callout / Quote / Code blocks from FEnterpriseDoc
  if (blockType === DocumentBlockRangeType.CALLOUT) {
    for (const c of listDocCallouts(snapshot)) {
      if (seen.has(c.id)) continue;
      out.push({
        blockId: c.id,
        blockType,
        segmentId: '',
        startIndex: c.startIndex ?? 0,
        endIndex: c.endIndex ?? 0,
        isNativeBlockRange: false,
        text: c.text ?? '',
      });
    }
  } else if (blockType === DocumentBlockRangeType.QUOTE) {
    for (const q of listDocQuotes(snapshot)) {
      if (seen.has(q.id)) continue;
      out.push({
        blockId: q.id,
        blockType,
        segmentId: '',
        startIndex: q.startIndex ?? 0,
        endIndex: q.endIndex ?? 0,
        isNativeBlockRange: false,
        text: q.text ?? '',
      });
    }
  } else if (blockType === DocumentBlockRangeType.CODE) {
    for (const cb of listDocCodeBlocks(snapshot)) {
      if (seen.has(cb.id)) continue;
      out.push({
        blockId: cb.id,
        blockType,
        segmentId: '',
        startIndex: cb.startIndex,
        endIndex: Math.max(cb.startIndex, cb.endIndex - 1),
        isNativeBlockRange: false,
        text: cb.code ?? '',
      });
    }
  }

  return out.sort((a, b) => a.startIndex - b.startIndex);
}

export function applyBlockPaginationStylesToParagraphs(
  paragraphs: IParagraph[],
  rangeStart: number,
  rangeEnd: number
): IParagraph[] {
  const inBlockIndices: number[] = [];
  paragraphs.forEach((p, idx) => {
    if (p.startIndex >= rangeStart && p.startIndex <= rangeEnd) {
      inBlockIndices.push(idx);
    }
  });
  if (inBlockIndices.length === 0) return paragraphs;

  return paragraphs.map((p, idx) => {
    const posInBlock = inBlockIndices.indexOf(idx);
    if (posInBlock < 0) return p;
    const isLast = posInBlock === inBlockIndices.length - 1;
    return {
      ...p,
      paragraphStyle: {
        ...(p.paragraphStyle ?? {}),
        keepLines: BooleanNumber.TRUE,
        widowControl: BooleanNumber.TRUE,
        ...(inBlockIndices.length > 1
          ? { keepNext: isLast ? BooleanNumber.FALSE : BooleanNumber.TRUE }
          : { keepNext: BooleanNumber.FALSE }),
      },
    };
  });
}

function shiftBodyIndicesFromOffset(
  body: IDocumentBody,
  atOffset: number,
  delta: number
): void {
  if (delta === 0) return;
  if (body.paragraphs) {
    body.paragraphs = body.paragraphs.map((p) =>
      p.startIndex >= atOffset ? { ...p, startIndex: p.startIndex + delta } : p
    );
  }
  if (body.sectionBreaks) {
    body.sectionBreaks = body.sectionBreaks.map((s) =>
      s.startIndex >= atOffset ? { ...s, startIndex: s.startIndex + delta } : s
    );
  }
  if (body.customBlocks) {
    body.customBlocks = body.customBlocks.map((b) =>
      b.startIndex >= atOffset ? { ...b, startIndex: b.startIndex + delta } : b
    );
  }
  if (body.tables) {
    body.tables = body.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex >= atOffset ? t.startIndex + delta : t.startIndex,
      endIndex: t.endIndex >= atOffset ? t.endIndex + delta : t.endIndex,
    }));
  }
  if (body.columnGroups) {
    body.columnGroups = body.columnGroups.map((cg) => ({
      ...cg,
      startIndex: cg.startIndex >= atOffset ? cg.startIndex + delta : cg.startIndex,
      endIndex: cg.endIndex >= atOffset ? cg.endIndex + delta : cg.endIndex,
    }));
  }
  if (body.blockRanges) {
    body.blockRanges = body.blockRanges.map((br) => ({
      ...br,
      startIndex: br.startIndex >= atOffset ? br.startIndex + delta : br.startIndex,
      endIndex: br.endIndex >= atOffset ? br.endIndex + delta : br.endIndex,
    }));
  }
  if (body.customRanges) {
    body.customRanges = body.customRanges.map((cr) => ({
      ...cr,
      startIndex: cr.startIndex >= atOffset ? cr.startIndex + delta : cr.startIndex,
      endIndex: cr.endIndex >= atOffset ? cr.endIndex + delta : cr.endIndex,
    }));
  }
  if (body.customDecorations) {
    body.customDecorations = body.customDecorations.map((cd) => ({
      ...cd,
      startIndex: cd.startIndex >= atOffset ? cd.startIndex + delta : cd.startIndex,
      endIndex: cd.endIndex >= atOffset ? cd.endIndex + delta : cd.endIndex,
    }));
  }
  if (body.textRuns) {
    body.textRuns = body.textRuns
      .map((tr) => ({
        ...tr,
        st: tr.st >= atOffset ? tr.st + delta : tr.st,
        ed: tr.ed > atOffset ? tr.ed + delta : tr.ed,
      }))
      .filter((tr) => tr.ed > tr.st);
  }
}

export function wrapParagraphSpanWithBlockRangeInSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    blockType: DocumentBlockRangeType;
    blockId?: string;
    segmentId?: string;
    paragraphId?: string;
    startOffset?: number;
    endOffset?: number;
    initialText?: string;
    calloutConfig?: Partial<IDocsCalloutConfig>;
    quoteStyle?: Partial<IDocsQuoteStyle>;
    codeConfig?: Partial<IDocsCodeConfig>;
  }
): { snapshot: IDocumentData; blockId: string } | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const segmentId = params.segmentId ?? '';
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  let body = Tools.deepClone(seg.body);
  const blockId =
    params.blockId ||
    `${
      params.blockType === DocumentBlockRangeType.CALLOUT
        ? 'callout'
        : params.blockType === DocumentBlockRangeType.QUOTE
          ? 'quote'
          : 'code'
    }_${generateRandomId(6)}`;

  let targetParas: IParagraph[] = [];
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  if (params.paragraphId) {
    const hit = sortedParas.find((p) => p.paragraphId === params.paragraphId);
    if (!hit) return null;
    targetParas = [hit];
  } else if (typeof params.startOffset === 'number') {
    const st = params.startOffset;
    const ed = typeof params.endOffset === 'number' ? Math.max(st, params.endOffset) : st;
    targetParas = sortedParas.filter((p) => {
      const pStart = getParagraphContentStartOffset(body, p);
      const pEnd = p.startIndex;
      return st === ed ? st >= pStart && st <= pEnd : pEnd >= st && pStart <= ed;
    });
  }

  // If no existing paragraph matched (or caller passed initialText / empty options), insert a new paragraph at end or startOffset
  if (targetParas.length === 0) {
    const preBreakToken =
      body.dataStream.length >= 2 ? body.dataStream[body.dataStream.length - 2] : '';
    const endsAfterBlockToken =
      preBreakToken === DataStreamTreeTokenType.BLOCK_END ||
      preBreakToken === DataStreamTreeTokenType.TABLE_END ||
      preBreakToken === DataStreamTreeTokenType.COLUMN_END;
    const insAt =
      typeof params.startOffset === 'number'
        ? Math.min(Math.max(0, params.startOffset), Math.max(0, body.dataStream.length - 1))
        : endsAfterBlockToken
          ? Math.max(0, body.dataStream.length - 1)
          : Math.max(0, body.dataStream.length - 2);
    const textContent = (params.initialText ?? '').replace(/\r\n/g, '\r').replace(/\n/g, '\r');
    const needsLeadingCr =
      insAt > 0 &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.PARAGRAPH &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.TABLE_CELL_START &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.TABLE_END &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.COLUMN_START &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.COLUMN_END &&
      body.dataStream[insAt - 1] !== DataStreamTreeTokenType.BLOCK_END;
    const chunk = needsLeadingCr
      ? `${DataStreamTreeTokenType.PARAGRAPH}${textContent}`
      : `${textContent}${DataStreamTreeTokenType.PARAGRAPH}`;
    body = spliceMultiParagraphBodySpan(body, insAt, insAt - 1, chunk);
    const paraStartSearch = needsLeadingCr ? insAt + 1 : insAt;
    const paraEndSearch = paraStartSearch + textContent.length;
    const refreshedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
    targetParas = refreshedParas.filter(
      (p) => p.startIndex >= paraStartSearch && p.startIndex <= paraEndSearch
    );
    if (targetParas.length === 0 && refreshedParas.length > 0) {
      targetParas = [refreshedParas[refreshedParas.length - 1]!];
    }
  }

  if (targetParas.length === 0) return null;

  const firstPara = targetParas[0]!;
  const lastPara = targetParas[targetParas.length - 1]!;
  const firstContentStart = getParagraphContentStartOffset(body, firstPara);

  // Reject wrapping paragraphs that are already wrapped inside another overlapping blockRange
  const existingOverlap = (body.blockRanges ?? []).some(
    (br) => !(lastPara.startIndex < br.startIndex || firstContentStart > br.endIndex)
  );
  if (existingOverlap) return null;

  // Insert BLOCK_START at `firstContentStart`, then BLOCK_END right after `lastPara.startIndex` (+1 after first shift!)
  body.dataStream =
    body.dataStream.slice(0, firstContentStart) +
    DataStreamTreeTokenType.BLOCK_START +
    body.dataStream.slice(firstContentStart);
  shiftBodyIndicesFromOffset(body, firstContentStart, 1);

  const afterLastParaCr = lastPara.startIndex + 2; // +1 for BLOCK_START shift, +1 to place after `\r`
  body.dataStream =
    body.dataStream.slice(0, afterLastParaCr) +
    DataStreamTreeTokenType.BLOCK_END +
    body.dataStream.slice(afterLastParaCr);
  shiftBodyIndicesFromOffset(body, afterLastParaCr, 1);

  const blockStartIndex = firstContentStart;
  const blockEndIndex = afterLastParaCr;

  if (!body.blockRanges) body.blockRanges = [];
  const blockEntry: IDocumentBlockRange = {
    blockId,
    blockType: params.blockType,
    startIndex: blockStartIndex,
    endIndex: blockEndIndex,
  };
  body.blockRanges.push(blockEntry);
  body.blockRanges.sort((a, b) => a.startIndex - b.startIndex);

  if (body.paragraphs) {
    body.paragraphs = applyBlockPaginationStylesToParagraphs(
      body.paragraphs,
      blockStartIndex,
      blockEndIndex
    );
  }

  writeSegmentBody(nextSnap, segmentId, body);

  // Persist visual config in snapshot resources + sync metadata for exporters
  const plainText = stripStructuralControlChars(
    body.dataStream.slice(blockStartIndex, blockEndIndex + 1)
  );
  const meta = readDocTemplateMetadataFromSnapshot(nextSnap);

  if (params.blockType === DocumentBlockRangeType.CALLOUT) {
    const map = readJsonResourceMap<IDocsCalloutConfig>(nextSnap, CALLOUT_CONFIG_RESOURCE);
    const mergedCfg: IDocsCalloutConfig = {
      ...DEFAULT_CALLOUT_CONFIG,
      ...(params.calloutConfig ?? {}),
    };
    map[blockId] = mergedCfg;
    writeJsonResourceMap(nextSnap, CALLOUT_CONFIG_RESOURCE, map);
    if (mergedCfg.textColor && !segmentId) {
      nextSnap.body = applyTextStyleToBodySpan(
        nextSnap.body!,
        blockStartIndex + 1,
        blockEndIndex,
        { cl: { rgb: mergedCfg.textColor } }
      );
    }
    const calloutMeta: IDocCalloutBlock = {
      id: blockId,
      preset: 'info',
      title: mergedCfg.showIcon ? mergedCfg.icon : '',
      text: plainText,
      backgroundColor: mergedCfg.backgroundColor,
      borderColor: mergedCfg.borderColor,
      textColor: mergedCfg.textColor || '#1B1C1F',
      startIndex: blockStartIndex,
      endIndex: blockEndIndex,
    };
    writeDocTemplateMetadataToSnapshot(nextSnap, {
      ...meta,
      callouts: [...(meta.callouts ?? []).filter((c) => c.id !== blockId), calloutMeta],
    });
  } else if (params.blockType === DocumentBlockRangeType.QUOTE) {
    const map = readJsonResourceMap<IDocsQuoteStyle>(nextSnap, QUOTE_CONFIG_RESOURCE);
    const mergedStyle: IDocsQuoteStyle = {
      ...DEFAULT_QUOTE_STYLE,
      ...(params.quoteStyle ?? {}),
    };
    map[blockId] = mergedStyle;
    writeJsonResourceMap(nextSnap, QUOTE_CONFIG_RESOURCE, map);
    if (params.quoteStyle?.textColor && !segmentId) {
      nextSnap.body = applyTextStyleToBodySpan(
        nextSnap.body!,
        blockStartIndex + 1,
        blockEndIndex,
        { cl: { rgb: params.quoteStyle.textColor } }
      );
    }
    const quoteMeta: IDocQuoteBlock = {
      id: blockId,
      text: plainText,
      borderColor: mergedStyle.lineColor,
      startIndex: blockStartIndex,
      endIndex: blockEndIndex,
    };
    writeDocTemplateMetadataToSnapshot(nextSnap, {
      ...meta,
      quotes: [...(meta.quotes ?? []).filter((q) => q.id !== blockId), quoteMeta],
    });
  } else if (params.blockType === DocumentBlockRangeType.CODE) {
    const map = readJsonResourceMap<IDocsCodeConfig>(nextSnap, CODE_CONFIG_RESOURCE);
    const mergedCfg: IDocsCodeConfig = {
      ...DEFAULT_CODE_CONFIG,
      ...(params.codeConfig ?? {}),
    };
    map[blockId] = mergedCfg;
    writeJsonResourceMap(nextSnap, CODE_CONFIG_RESOURCE, map);
    const codeMeta: IDocEmbeddedCodeBlockEntry = {
      id: blockId,
      language: mergedCfg.language,
      code: plainText,
      startIndex: blockStartIndex,
      endIndex: blockEndIndex + 1,
    };
    writeDocTemplateMetadataToSnapshot(nextSnap, {
      ...meta,
      codeBlocks: [...(meta.codeBlocks ?? []).filter((c) => c.id !== blockId), codeMeta],
    });
  }

  return { snapshot: nextSnap, blockId };
}

export function unwrapBlockEntityInSnapshot(
  sourceSnapshot: IDocumentData,
  blockId: string,
  blockType: DocumentBlockRangeType
): IDocumentData | null {
  const resolved = listResolvedBlockEntities(sourceSnapshot, blockType).find(
    (b) => b.blockId === blockId
  );
  if (!resolved) return null;

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, resolved.segmentId);
  if (!seg) return null;
  let body = Tools.deepClone(seg.body);

  if (resolved.isNativeBlockRange) {
    const br = (body.blockRanges ?? []).find((b) => b.blockId === blockId);
    if (!br) return null;
    // Remove BLOCK_END first (higher index), then BLOCK_START (lower index)
    if (body.dataStream[br.endIndex] === DataStreamTreeTokenType.BLOCK_END) {
      body.dataStream =
        body.dataStream.slice(0, br.endIndex) + body.dataStream.slice(br.endIndex + 1);
      shiftBodyIndicesFromOffset(body, br.endIndex + 1, -1);
    }
    if (body.dataStream[br.startIndex] === DataStreamTreeTokenType.BLOCK_START) {
      body.dataStream =
        body.dataStream.slice(0, br.startIndex) + body.dataStream.slice(br.startIndex + 1);
      shiftBodyIndicesFromOffset(body, br.startIndex + 1, -1);
    }
    body.blockRanges = (body.blockRanges ?? []).filter((b) => b.blockId !== blockId);
  } else {
    // Legacy customRange-backed block: keep inner text, drop customRange formatting marker
    body.customRanges = (body.customRanges ?? []).filter((r) => r.rangeId !== blockId);
  }

  writeSegmentBody(nextSnap, resolved.segmentId, body);
  pruneBlockMetadata(nextSnap, blockId, blockType);
  return nextSnap;
}

export function removeBlockEntityFromSnapshot(
  sourceSnapshot: IDocumentData,
  blockId: string,
  blockType: DocumentBlockRangeType
): IDocumentData | null {
  const resolved = listResolvedBlockEntities(sourceSnapshot, blockType).find(
    (b) => b.blockId === blockId
  );
  if (!resolved) return null;

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, resolved.segmentId);
  if (!seg) return null;
  let body = Tools.deepClone(seg.body);

  if (resolved.isNativeBlockRange) {
    const br = (body.blockRanges ?? []).find((b) => b.blockId === blockId);
    if (!br) return null;
    const totalParas = (body.paragraphs ?? []).length;
    const blockParas = (body.paragraphs ?? []).filter(
      (p) => p.startIndex >= br.startIndex && p.startIndex <= br.endIndex
    ).length;

    if (totalParas <= blockParas) {
      // Never delete the very last paragraph in a body/cell/segment; leave an empty `\r`
      body = spliceMultiParagraphBodySpan(
        body,
        br.startIndex,
        br.endIndex,
        DataStreamTreeTokenType.PARAGRAPH
      );
    } else {
      body = spliceMultiParagraphBodySpan(body, br.startIndex, br.endIndex, '');
    }
    body.blockRanges = (body.blockRanges ?? []).filter((b) => b.blockId !== blockId);
  } else {
    const cr = (body.customRanges ?? []).find((r) => r.rangeId === blockId);
    if (cr) {
      let rmStart = cr.startIndex;
      let rmEnd = cr.endIndex;
      if (
        (body.paragraphs ?? []).length > 1 &&
        body.dataStream[rmEnd + 1] === DataStreamTreeTokenType.PARAGRAPH
      ) {
        rmEnd += 1;
      }
      body = spliceMultiParagraphBodySpan(body, rmStart, rmEnd, '');
      body.customRanges = (body.customRanges ?? []).filter((r) => r.rangeId !== blockId);
    }
  }

  writeSegmentBody(nextSnap, resolved.segmentId, body);
  pruneBlockMetadata(nextSnap, blockId, blockType);
  return nextSnap;
}

function pruneBlockMetadata(
  snapshot: IDocumentData,
  blockId: string,
  blockType: DocumentBlockRangeType
): void {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (blockType === DocumentBlockRangeType.CALLOUT) {
    const map = readJsonResourceMap<IDocsCalloutConfig>(snapshot, CALLOUT_CONFIG_RESOURCE);
    delete map[blockId];
    writeJsonResourceMap(snapshot, CALLOUT_CONFIG_RESOURCE, map);
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...meta,
      callouts: (meta.callouts ?? []).filter((c) => c.id !== blockId),
    });
  } else if (blockType === DocumentBlockRangeType.QUOTE) {
    const map = readJsonResourceMap<IDocsQuoteStyle>(snapshot, QUOTE_CONFIG_RESOURCE);
    delete map[blockId];
    writeJsonResourceMap(snapshot, QUOTE_CONFIG_RESOURCE, map);
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...meta,
      quotes: (meta.quotes ?? []).filter((q) => q.id !== blockId),
    });
  } else if (blockType === DocumentBlockRangeType.CODE) {
    const map = readJsonResourceMap<IDocsCodeConfig>(snapshot, CODE_CONFIG_RESOURCE);
    delete map[blockId];
    writeJsonResourceMap(snapshot, CODE_CONFIG_RESOURCE, map);
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...meta,
      codeBlocks: (meta.codeBlocks ?? []).filter((c) => c.id !== blockId),
    });
  }
}

export function getCalloutConfigForBlock(
  snapshot: Partial<IDocumentData> | undefined,
  blockId: string
): IDocsCalloutConfig {
  const map = readJsonResourceMap<IDocsCalloutConfig>(snapshot, CALLOUT_CONFIG_RESOURCE);
  if (map[blockId]) {
    return { ...DEFAULT_CALLOUT_CONFIG, ...map[blockId] };
  }
  const legacy = listDocCallouts(snapshot).find((c) => c.id === blockId);
  if (legacy) {
    const theme = resolveCalloutPresetTheme(legacy.preset, legacy);
    return {
      ...DEFAULT_CALLOUT_CONFIG,
      icon: legacy.title || theme.defaultLabel || '!',
      backgroundColor: legacy.backgroundColor || theme.backgroundColor,
      borderColor: legacy.borderColor || theme.borderColor,
      textColor: legacy.textColor || theme.textColor,
    };
  }
  return { ...DEFAULT_CALLOUT_CONFIG };
}

export function updateCalloutConfigInSnapshot(
  sourceSnapshot: IDocumentData,
  blockId: string,
  patch: Partial<IDocsCalloutConfig>,
  options?: { resetTextColor?: boolean }
): IDocumentData | null {
  const resolved = listResolvedBlockEntities(sourceSnapshot, DocumentBlockRangeType.CALLOUT).find(
    (b) => b.blockId === blockId
  );
  if (!resolved) return null;

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const current = getCalloutConfigForBlock(nextSnap, blockId);
  const merged: IDocsCalloutConfig = {
    ...current,
    ...patch,
  };
  if (options?.resetTextColor) {
    delete merged.textColor;
  }

  const map = readJsonResourceMap<IDocsCalloutConfig>(nextSnap, CALLOUT_CONFIG_RESOURCE);
  map[blockId] = merged;
  writeJsonResourceMap(nextSnap, CALLOUT_CONFIG_RESOURCE, map);

  const seg = resolveSegmentContainer(nextSnap, resolved.segmentId);
  if (seg) {
    let body = Tools.deepClone(seg.body);
    if (options?.resetTextColor) {
      const innerStart = resolved.isNativeBlockRange ? resolved.startIndex + 1 : resolved.startIndex;
      const innerEnd = resolved.isNativeBlockRange ? resolved.endIndex : resolved.endIndex + 1;
      body.textRuns = (body.textRuns ?? []).map((tr) => {
        if (tr.ed <= innerStart || tr.st >= innerEnd) return tr;
        const nextTs = { ...(tr.ts ?? {}) };
        delete nextTs.cl;
        return { ...tr, ts: nextTs };
      });
      writeSegmentBody(nextSnap, resolved.segmentId, body);
    } else if (patch.textColor) {
      const innerStart = resolved.isNativeBlockRange ? resolved.startIndex + 1 : resolved.startIndex;
      const innerEnd = resolved.isNativeBlockRange ? resolved.endIndex : resolved.endIndex + 1;
      body = applyTextStyleToBodySpan(body, innerStart, innerEnd, {
        cl: { rgb: patch.textColor },
      });
      writeSegmentBody(nextSnap, resolved.segmentId, body);
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnap);
  const existingMeta = (meta.callouts ?? []).find((c) => c.id === blockId);
  const nextMetaEntry: IDocCalloutBlock = {
    id: blockId,
    preset: existingMeta?.preset ?? 'info',
    title: merged.showIcon ? merged.icon : '',
    text: resolved.text,
    backgroundColor: merged.backgroundColor,
    borderColor: merged.borderColor,
    ...(merged.textColor ? { textColor: merged.textColor } : {}),
    startIndex: resolved.startIndex,
    endIndex: resolved.endIndex,
  };
  writeDocTemplateMetadataToSnapshot(nextSnap, {
    ...meta,
    callouts: [...(meta.callouts ?? []).filter((c) => c.id !== blockId), nextMetaEntry],
  });

  // Also update legacy customRange properties if present
  const cr = nextSnap.body?.customRanges?.find((r) => r.rangeId === blockId);
  if (cr?.properties && (cr.properties as any).yudaoBlockKind === 'callout') {
    const nextDisplay = formatCalloutDisplayText(nextMetaEntry);
    nextSnap.body = spliceDocumentBodySpan(nextSnap.body!, cr.startIndex, cr.endIndex, nextDisplay, {
      targetRangeId: blockId,
      updatedRangeProperties: {
        ...(cr.properties ?? {}),
        callout: Tools.deepClone(nextMetaEntry),
      },
      textStyle: {
        ...(merged.textColor ? { cl: { rgb: merged.textColor } } : {}),
        bg: { rgb: merged.backgroundColor },
        fs: 10.5,
      },
    });
  }

  return nextSnap;
}

export function getQuoteStyleForBlock(
  snapshot: Partial<IDocumentData> | undefined,
  blockId: string
): IDocsQuoteStyle {
  const map = readJsonResourceMap<IDocsQuoteStyle>(snapshot, QUOTE_CONFIG_RESOURCE);
  if (map[blockId]) {
    return { ...DEFAULT_QUOTE_STYLE, ...map[blockId] };
  }
  const legacy = listDocQuotes(snapshot).find((q) => q.id === blockId);
  if (legacy) {
    return {
      lineColor: legacy.borderColor || DEFAULT_QUOTE_STYLE.lineColor,
      textColor: DEFAULT_QUOTE_STYLE.textColor,
    };
  }
  return { ...DEFAULT_QUOTE_STYLE };
}

export function updateQuoteStyleInSnapshot(
  sourceSnapshot: IDocumentData,
  blockId: string,
  stylePatch: Partial<IDocsQuoteStyle>
): IDocumentData | null {
  const resolved = listResolvedBlockEntities(sourceSnapshot, DocumentBlockRangeType.QUOTE).find(
    (b) => b.blockId === blockId
  );
  if (!resolved) return null;

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const current = getQuoteStyleForBlock(nextSnap, blockId);
  const merged: IDocsQuoteStyle = {
    ...current,
    ...(stylePatch.lineColor !== undefined ? { lineColor: stylePatch.lineColor } : {}),
    ...(stylePatch.textColor !== undefined ? { textColor: stylePatch.textColor } : {}),
  };
  const map = readJsonResourceMap<IDocsQuoteStyle>(nextSnap, QUOTE_CONFIG_RESOURCE);
  map[blockId] = merged;
  writeJsonResourceMap(nextSnap, QUOTE_CONFIG_RESOURCE, map);

  if (stylePatch.textColor) {
    const seg = resolveSegmentContainer(nextSnap, resolved.segmentId);
    if (seg) {
      const innerStart = resolved.isNativeBlockRange ? resolved.startIndex + 1 : resolved.startIndex;
      const innerEnd = resolved.isNativeBlockRange ? resolved.endIndex : resolved.endIndex + 1;
      const nextBody = applyTextStyleToBodySpan(seg.body, innerStart, innerEnd, {
        cl: { rgb: stylePatch.textColor },
      });
      writeSegmentBody(nextSnap, resolved.segmentId, nextBody);
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnap);
  const existing = (meta.quotes ?? []).find((q) => q.id === blockId);
  const nextQuote: IDocQuoteBlock = {
    id: blockId,
    text: resolved.text,
    citation: existing?.citation,
    borderColor: merged.lineColor,
    startIndex: resolved.startIndex,
    endIndex: resolved.endIndex,
  };
  writeDocTemplateMetadataToSnapshot(nextSnap, {
    ...meta,
    quotes: [...(meta.quotes ?? []).filter((q) => q.id !== blockId), nextQuote],
  });

  const cr = nextSnap.body?.customRanges?.find((r) => r.rangeId === blockId);
  if (cr?.properties && (cr.properties as any).yudaoBlockKind === 'quote') {
    const nextDisplay = formatQuoteDisplayText(nextQuote);
    nextSnap.body = spliceDocumentBodySpan(nextSnap.body!, cr.startIndex, cr.endIndex, nextDisplay, {
      targetRangeId: blockId,
      updatedRangeProperties: {
        ...(cr.properties ?? {}),
        quote: Tools.deepClone(nextQuote),
      },
      textStyle: {
        cl: { rgb: merged.textColor || '#4E5565' },
        it: 1,
        fs: 10.5,
      },
    });
  }

  return nextSnap;
}

export function getCodeConfigForBlock(
  snapshot: Partial<IDocumentData> | undefined,
  blockId: string
): IDocsCodeConfig {
  const map = readJsonResourceMap<IDocsCodeConfig>(snapshot, CODE_CONFIG_RESOURCE);
  if (map[blockId]) {
    return { ...DEFAULT_CODE_CONFIG, ...map[blockId] };
  }
  const legacy = listDocCodeBlocks(snapshot).find((cb) => cb.id === blockId);
  if (legacy) {
    return {
      ...DEFAULT_CODE_CONFIG,
      language: legacy.language || 'typescript',
    };
  }
  return { ...DEFAULT_CODE_CONFIG };
}

export function updateCodeConfigInSnapshot(
  sourceSnapshot: IDocumentData,
  blockId: string,
  patch: Partial<IDocsCodeConfig>
): IDocumentData | null {
  const resolved = listResolvedBlockEntities(sourceSnapshot, DocumentBlockRangeType.CODE).find(
    (b) => b.blockId === blockId
  );
  if (!resolved) return null;

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const current = getCodeConfigForBlock(nextSnap, blockId);
  const merged: IDocsCodeConfig = {
    ...current,
    ...patch,
  };
  const map = readJsonResourceMap<IDocsCodeConfig>(nextSnap, CODE_CONFIG_RESOURCE);
  map[blockId] = merged;
  writeJsonResourceMap(nextSnap, CODE_CONFIG_RESOURCE, map);

  const meta = readDocTemplateMetadataFromSnapshot(nextSnap);
  writeDocTemplateMetadataToSnapshot(nextSnap, {
    ...meta,
    codeBlocks: (meta.codeBlocks ?? []).map((cb) =>
      cb.id === blockId ? { ...cb, language: merged.language } : cb
    ),
  });
  return nextSnap;
}

// ============================================================================
// 2. Column Groups & Columns (`ICustomColumnGroup` in `body.columnGroups`)
// ============================================================================

export function parseColumnGroupOffsetRange(
  body: IDocumentBody | undefined,
  group: ICustomColumnGroup
): IDocsColumnGroupOffsetRange | null {
  if (!body) return null;
  const stream = body.dataStream;
  const columns: IDocsColumnOffsetRange[] = [];
  let cursor = group.startIndex;
  const limit = Math.min(stream.length - 1, group.endIndex);

  let colIdx = 0;
  while (cursor <= limit) {
    const colStart = stream.indexOf(DataStreamTreeTokenType.COLUMN_START, cursor);
    if (colStart < 0 || colStart > limit) break;
    const colEnd = stream.indexOf(DataStreamTreeTokenType.COLUMN_END, colStart + 1);
    if (colEnd < 0 || colEnd > limit) break;

    let contentEnd = colEnd;
    if (contentEnd > colStart + 1 && stream[contentEnd - 1] === DataStreamTreeTokenType.SECTION_BREAK) {
      contentEnd -= 1;
    }
    if (contentEnd > colStart + 1 && stream[contentEnd - 1] === DataStreamTreeTokenType.PARAGRAPH) {
      contentEnd -= 1;
    }

    const colCfg = group.columns?.[colIdx];
    columns.push({
      columnId: colCfg?.columnId || `col_${colIdx}`,
      columnIndex: colIdx,
      startOffset: colStart,
      endOffset: colEnd + 1,
      contentStartOffset: colStart + 1,
      contentEndOffset: Math.max(colStart + 1, contentEnd),
    });
    colIdx++;
    cursor = colEnd + 1;
  }

  return {
    columnGroupId: group.columnGroupId,
    startOffset: group.startIndex,
    endOffset: group.endIndex + 1,
    columns,
  };
}

export function insertColumnGroupIntoBodySnapshot(
  sourceSnapshot: IDocumentData,
  columnCount: number,
  options?: {
    columnGroupId?: string;
    columnIds?: string[];
    offset?: number;
    gap?: number;
    widthRatios?: number[];
  }
): { snapshot: IDocumentData; columnGroupId: string } | null {
  if (!Number.isFinite(columnCount) || columnCount > 5) return null;
  const count = Math.max(2, Math.floor(columnCount));
  if (options?.widthRatios) {
    if (
      options.widthRatios.length !== count ||
      options.widthRatios.some((r) => !Number.isFinite(r) || r <= 0)
    ) {
      return null;
    }
  }

  const nextSnap = Tools.deepClone(sourceSnapshot);
  const body = nextSnap.body;
  if (!body) return null;

  const endBeforeTrailingSectionBreak = Math.max(0, body.dataStream.length - 1);
  const insertAt =
    typeof options?.offset === 'number'
      ? Math.min(Math.max(0, options.offset), endBeforeTrailingSectionBreak)
      : endBeforeTrailingSectionBreak;

  const columnGroupId = options?.columnGroupId || `cg_${generateRandomId(6)}`;
  const gap = typeof options?.gap === 'number' && options.gap >= 0 ? options.gap : 24;
  const ratios = options?.widthRatios ? [...options.widthRatios] : Array.from({ length: count }, () => 1);

  let groupStream: string = DataStreamTreeTokenType.COLUMN_GROUP_START;
  const insertedParas: IParagraph[] = [];
  const insertedSections: ISectionBreak[] = [];
  const colSpecs: ICustomColumnGroup['columns'] = [];

  for (let i = 0; i < count; i++) {
    const colId = options?.columnIds?.[i] || `col_${generateRandomId(6)}`;
    colSpecs.push({
      columnId: colId,
      widthRatio: ratios[i]!,
    });
    groupStream += DataStreamTreeTokenType.COLUMN_START;
    const pIdx = insertAt + groupStream.length;
    groupStream += DataStreamTreeTokenType.PARAGRAPH;
    insertedParas.push({
      startIndex: pIdx,
      paragraphId: `p_col_${generateRandomId(6)}`,
    });
    const sIdx = insertAt + groupStream.length;
    groupStream += DataStreamTreeTokenType.SECTION_BREAK;
    insertedSections.push({
      startIndex: sIdx,
      sectionId: `s_col_${generateRandomId(6)}`,
    });
    groupStream += DataStreamTreeTokenType.COLUMN_END;
  }
  groupStream += DataStreamTreeTokenType.COLUMN_GROUP_END;

  const delta = groupStream.length;
  shiftBodyIndicesFromOffset(body, insertAt, delta);
  body.dataStream =
    body.dataStream.slice(0, insertAt) + groupStream + body.dataStream.slice(insertAt);

  body.paragraphs = [...(body.paragraphs ?? []), ...insertedParas].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  body.sectionBreaks = [...(body.sectionBreaks ?? []), ...insertedSections].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  if (!body.columnGroups) body.columnGroups = [];
  body.columnGroups.push({
    columnGroupId,
    startIndex: insertAt,
    endIndex: insertAt + delta - 1,
    gap: { v: gap, u: NumberUnitType.POINT },
    columns: colSpecs,
  });
  body.columnGroups.sort((a, b) => a.startIndex - b.startIndex);

  return { snapshot: nextSnap, columnGroupId };
}

export function addColumnToGroupInSnapshot(
  sourceSnapshot: IDocumentData,
  columnGroupId: string,
  targetColumnId: string,
  position: DocsColumnPositionEnum | 'left' | 'right',
  newColumnId?: string
): { snapshot: IDocumentData; columnId: string } | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const body = nextSnap.body;
  const cg = body?.columnGroups?.find((g) => g.columnGroupId === columnGroupId);
  const cgCols = cg?.columns ?? [];
  if (!body || !cg || cgCols.length >= 5) return null;

  const parsed = parseColumnGroupOffsetRange(body, cg);
  if (!parsed) return null;
  const targetIdx = cgCols.findIndex((c) => c.columnId === targetColumnId);
  const targetColRange = parsed.columns[targetIdx];
  if (targetIdx < 0 || !targetColRange) return null;

  const isRight = String(position) === DocsColumnPositionEnum.RIGHT;
  const insertOffset = isRight ? targetColRange.endOffset : targetColRange.startOffset;
  const colId = newColumnId || `col_${generateRandomId(6)}`;

  const colChunk = `${DataStreamTreeTokenType.COLUMN_START}${DataStreamTreeTokenType.PARAGRAPH}${DataStreamTreeTokenType.SECTION_BREAK}${DataStreamTreeTokenType.COLUMN_END}`;
  const pPos = insertOffset + 1;
  const sPos = insertOffset + 2;

  // Shift body structures after `insertOffset`; note `cg.startIndex < insertOffset <= cg.endIndex`, so `cg.endIndex` shifts by +4!
  shiftBodyIndicesFromOffset(body, insertOffset, colChunk.length);
  body.dataStream =
    body.dataStream.slice(0, insertOffset) + colChunk + body.dataStream.slice(insertOffset);

  body.paragraphs = [
    ...(body.paragraphs ?? []),
    { startIndex: pPos, paragraphId: `p_col_${generateRandomId(6)}` },
  ].sort((a, b) => a.startIndex - b.startIndex);
  body.sectionBreaks = [
    ...(body.sectionBreaks ?? []),
    { startIndex: sPos, sectionId: `s_col_${generateRandomId(6)}` },
  ].sort((a, b) => a.startIndex - b.startIndex);

  const updatedCg = body.columnGroups!.find((g) => g.columnGroupId === columnGroupId)!;
  const insertSpecIdx = isRight ? targetIdx + 1 : targetIdx;
  if (!updatedCg.columns) updatedCg.columns = [];
  updatedCg.columns.splice(insertSpecIdx, 0, {
    columnId: colId,
    widthRatio: 1,
  });

  return { snapshot: nextSnap, columnId: colId };
}

export function deleteColumnFromGroupInSnapshot(
  sourceSnapshot: IDocumentData,
  columnGroupId: string,
  columnId: string
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const body = nextSnap.body;
  const cg = body?.columnGroups?.find((g) => g.columnGroupId === columnGroupId);
  const cgCols = cg?.columns ?? [];
  if (!body || !cg || cgCols.length <= 2) return null;

  const parsed = parseColumnGroupOffsetRange(body, cg);
  const colIdx = cgCols.findIndex((c) => c.columnId === columnId);
  const colRange = parsed?.columns[colIdx];
  if (colIdx < 0 || !colRange) return null;

  const rmStart = colRange.startOffset;
  const rmEndInclusive = colRange.endOffset - 1;
  const rmLen = rmEndInclusive - rmStart + 1;

  body.dataStream =
    body.dataStream.slice(0, rmStart) + body.dataStream.slice(rmEndInclusive + 1);
  body.paragraphs = (body.paragraphs ?? [])
    .filter((p) => p.startIndex < rmStart || p.startIndex > rmEndInclusive)
    .map((p) => (p.startIndex > rmEndInclusive ? { ...p, startIndex: p.startIndex - rmLen } : p));
  body.sectionBreaks = (body.sectionBreaks ?? [])
    .filter((s) => s.startIndex < rmStart || s.startIndex > rmEndInclusive)
    .map((s) => (s.startIndex > rmEndInclusive ? { ...s, startIndex: s.startIndex - rmLen } : s));
  body.customBlocks = (body.customBlocks ?? [])
    .filter((b) => b.startIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) => (b.startIndex > rmEndInclusive ? { ...b, startIndex: b.startIndex - rmLen } : b));
  body.tables = (body.tables ?? [])
    .filter((t) => t.endIndex < rmStart || t.startIndex > rmEndInclusive)
    .map((t) =>
      t.startIndex > rmEndInclusive
        ? { ...t, startIndex: t.startIndex - rmLen, endIndex: t.endIndex - rmLen }
        : t
    );
  body.blockRanges = (body.blockRanges ?? [])
    .filter((b) => b.endIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) =>
      b.startIndex > rmEndInclusive
        ? { ...b, startIndex: b.startIndex - rmLen, endIndex: b.endIndex - rmLen }
        : b
    );
  body.customRanges = (body.customRanges ?? [])
    .filter((r) => r.endIndex < rmStart || r.startIndex > rmEndInclusive)
    .map((r) =>
      r.startIndex > rmEndInclusive
        ? { ...r, startIndex: r.startIndex - rmLen, endIndex: r.endIndex - rmLen }
        : r
    );
  body.textRuns = (body.textRuns ?? [])
    .flatMap((tr) => {
      if (tr.ed <= rmStart) return [tr];
      if (tr.st >= rmEndInclusive + 1) {
        return [{ ...tr, st: tr.st - rmLen, ed: tr.ed - rmLen }];
      }
      const parts: ITextRun[] = [];
      if (tr.st < rmStart) parts.push({ ...tr, ed: rmStart });
      if (tr.ed > rmEndInclusive + 1) {
        parts.push({ ...tr, st: rmStart, ed: tr.ed - rmLen });
      }
      return parts;
    })
    .filter((tr) => tr.ed > tr.st);

  body.columnGroups = (body.columnGroups ?? []).map((g) => {
    if (g.columnGroupId === columnGroupId) {
      return {
        ...g,
        endIndex: g.endIndex - rmLen,
        columns: (g.columns ?? []).filter((c) => c.columnId !== columnId),
      };
    }
    if (g.startIndex > rmEndInclusive) {
      return { ...g, startIndex: g.startIndex - rmLen, endIndex: g.endIndex - rmLen };
    }
    return g;
  });

  return nextSnap;
}

export function removeColumnGroupFromBodySnapshot(
  sourceSnapshot: IDocumentData,
  columnGroupId: string
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const body = nextSnap.body;
  const cg = body?.columnGroups?.find((g) => g.columnGroupId === columnGroupId);
  if (!body || !cg) return null;

  const rmStart = cg.startIndex;
  const rmEndInclusive = cg.endIndex;
  const rmLen = rmEndInclusive - rmStart + 1;

  body.dataStream =
    body.dataStream.slice(0, rmStart) + body.dataStream.slice(rmEndInclusive + 1);
  body.paragraphs = (body.paragraphs ?? [])
    .filter((p) => p.startIndex < rmStart || p.startIndex > rmEndInclusive)
    .map((p) => (p.startIndex > rmEndInclusive ? { ...p, startIndex: p.startIndex - rmLen } : p));
  body.sectionBreaks = (body.sectionBreaks ?? [])
    .filter((s) => s.startIndex < rmStart || s.startIndex > rmEndInclusive)
    .map((s) => (s.startIndex > rmEndInclusive ? { ...s, startIndex: s.startIndex - rmLen } : s));
  body.customBlocks = (body.customBlocks ?? [])
    .filter((b) => b.startIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) => (b.startIndex > rmEndInclusive ? { ...b, startIndex: b.startIndex - rmLen } : b));
  body.tables = (body.tables ?? [])
    .filter((t) => t.endIndex < rmStart || t.startIndex > rmEndInclusive)
    .map((t) =>
      t.startIndex > rmEndInclusive
        ? { ...t, startIndex: t.startIndex - rmLen, endIndex: t.endIndex - rmLen }
        : t
    );
  body.blockRanges = (body.blockRanges ?? [])
    .filter((b) => b.endIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) =>
      b.startIndex > rmEndInclusive
        ? { ...b, startIndex: b.startIndex - rmLen, endIndex: b.endIndex - rmLen }
        : b
    );
  body.customRanges = (body.customRanges ?? [])
    .filter((r) => r.endIndex < rmStart || r.startIndex > rmEndInclusive)
    .map((r) =>
      r.startIndex > rmEndInclusive
        ? { ...r, startIndex: r.startIndex - rmLen, endIndex: r.endIndex - rmLen }
        : r
    );
  body.textRuns = (body.textRuns ?? [])
    .flatMap((tr) => {
      if (tr.ed <= rmStart) return [tr];
      if (tr.st >= rmEndInclusive + 1) {
        return [{ ...tr, st: tr.st - rmLen, ed: tr.ed - rmLen }];
      }
      const parts: ITextRun[] = [];
      if (tr.st < rmStart) parts.push({ ...tr, ed: rmStart });
      if (tr.ed > rmEndInclusive + 1) {
        parts.push({ ...tr, st: rmStart, ed: tr.ed - rmLen });
      }
      return parts;
    })
    .filter((tr) => tr.ed > tr.st);

  body.columnGroups = (body.columnGroups ?? [])
    .filter((g) => g.columnGroupId !== columnGroupId)
    .map((g) =>
      g.startIndex > rmEndInclusive
        ? { ...g, startIndex: g.startIndex - rmLen, endIndex: g.endIndex - rmLen }
        : g
    );

  // Ensure document body still has at least one paragraph before final `\n`
  if (!body.paragraphs || body.paragraphs.length === 0) {
    const insAt = Math.max(0, body.dataStream.length - 1);
    body.dataStream =
      body.dataStream.slice(0, insAt) +
      DataStreamTreeTokenType.PARAGRAPH +
      body.dataStream.slice(insAt);
    shiftBodyIndicesFromOffset(body, insAt, 1);
    body.paragraphs = [{ startIndex: insAt, paragraphId: `p_${generateRandomId(6)}` }];
  }

  return nextSnap;
}

// ============================================================================
// 3. Lists & List Items (`FDocumentList` & `FDocumentListItem`)
// ============================================================================

const DEFAULT_BULLET_SYMBOLS = ['\u2022', '\u25E6', '\u25AA'];

export function buildPresetNestingLevels(
  listType: string | PresetListType = PresetListType.BULLET_LIST
): Array<Record<string, any>> {
  const isOrder =
    String(listType).includes('ORDER_LIST') ||
    String(listType).toLowerCase().includes('order') ||
    String(listType).toLowerCase().includes('decimal');
  const isCheck = String(listType).includes('CHECK_LIST');

  return Array.from({ length: 9 }, (_, lvl) => {
    if (isCheck) {
      return {
        bulletAlignment: 0,
        glyphFormat: ' %1',
        glyphSymbol: '\u2610',
        startNumber: 0,
        paragraphProperties: { hanging: { v: 18 }, indentStart: { v: (lvl + 1) * 18 } },
      };
    }
    if (!isOrder) {
      return {
        bulletAlignment: 0,
        glyphFormat: ' %1',
        glyphSymbol: DEFAULT_BULLET_SYMBOLS[lvl % DEFAULT_BULLET_SYMBOLS.length],
        startNumber: 0,
        paragraphProperties: { hanging: { v: 18 }, indentStart: { v: (lvl + 1) * 18 } },
      };
    }
    const orderedGlyphs = [
      ListGlyphType.DECIMAL,
      ListGlyphType.LOWER_LETTER,
      ListGlyphType.LOWER_ROMAN,
    ];
    const gt = orderedGlyphs[lvl % orderedGlyphs.length]!;
    return {
      bulletAlignment: 0,
      glyphFormat: `%${lvl + 1}.`,
      glyphType: gt,
      startNumber: 1,
      paragraphProperties: { hanging: { v: 18 }, indentStart: { v: (lvl + 1) * 18 } },
    };
  });
}

function formatSingleOrderedToken(seq: number, glyphType: ListGlyphType): string {
  const safe = Math.max(1, Math.floor(seq));
  switch (glyphType) {
    case ListGlyphType.DECIMAL_ZERO:
      return safe < 10 ? `0${safe}` : String(safe);
    case ListGlyphType.UPPER_LETTER: {
      let n = safe;
      let out = '';
      while (n > 0) {
        out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
        n = Math.floor((n - 1) / 26);
      }
      return out;
    }
    case ListGlyphType.LOWER_LETTER: {
      let n = safe;
      let out = '';
      while (n > 0) {
        out = String.fromCharCode(97 + ((n - 1) % 26)) + out;
        n = Math.floor((n - 1) / 26);
      }
      return out;
    }
    case ListGlyphType.UPPER_ROMAN:
    case ListGlyphType.LOWER_ROMAN: {
      const pairs: Array<[number, string]> = [
        [1000, 'M'],
        [900, 'CM'],
        [500, 'D'],
        [400, 'CD'],
        [100, 'C'],
        [90, 'XC'],
        [50, 'L'],
        [40, 'XL'],
        [10, 'X'],
        [9, 'IX'],
        [5, 'V'],
        [4, 'IV'],
        [1, 'I'],
      ];
      let rem = safe;
      let out = '';
      for (const [val, sym] of pairs) {
        while (rem >= val) {
          out += sym;
          rem -= val;
        }
      }
      return glyphType === ListGlyphType.LOWER_ROMAN ? out.toLowerCase() : out;
    }
    default:
      return String(safe);
  }
}

export function resolveSegmentListItems(
  snapshot: IDocumentData,
  segmentId = ''
): IDocsListItemInfo[] {
  const seg = resolveSegmentContainer(snapshot, segmentId);
  if (!seg) return [];
  const body = seg.body;
  const listsMap = seg.getLists();
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const countersByList = new Map<string, number[]>();
  const out: IDocsListItemInfo[] = [];

  for (const p of sortedParas) {
    if (!p.bullet?.listId) continue;
    const listId = p.bullet.listId;
    const listTypeKey = p.bullet.listType || listId;
    const lvl = Math.max(0, Math.min(8, Number(p.bullet.nestingLevel ?? 0)));

    const listData =
      listsMap[listTypeKey] ??
      listsMap[listId] ?? {
        listType: listTypeKey,
        nestingLevel: buildPresetNestingLevels(listTypeKey),
      };
    const levelDef =
      listData.nestingLevel?.[lvl] ?? buildPresetNestingLevels(listTypeKey)[lvl]!;

    const customLevelOverride = (p.bullet as Record<string, any>).customNestingLevel as
      | Record<string, any>
      | undefined;
    const effGlyphType: ListGlyphType | undefined =
      customLevelOverride?.glyphType !== undefined
        ? customLevelOverride.glyphType
        : levelDef.glyphType;
    const effGlyphSymbol: string | undefined =
      customLevelOverride?.glyphSymbol !== undefined
        ? customLevelOverride.glyphSymbol
        : levelDef.glyphSymbol;
    const effGlyphFormat: string =
      customLevelOverride?.glyphFormat ?? levelDef.glyphFormat ?? (effGlyphType ? `%${lvl + 1}.` : ' %1');
    const effStartNumber: number =
      typeof customLevelOverride?.startNumber === 'number'
        ? customLevelOverride.startNumber
        : typeof levelDef.startNumber === 'number'
          ? levelDef.startNumber
          : effGlyphType
            ? 1
            : 0;

    const isOrdered =
      effGlyphType !== undefined &&
      effGlyphType !== ListGlyphType.BULLET &&
      effGlyphType !== ListGlyphType.NONE &&
      !effGlyphSymbol;
    const isUnordered = !isOrdered;

    let counters = countersByList.get(listId);
    if (!counters) {
      counters = new Array<number>(9).fill(0);
      countersByList.set(listId, counters);
    }
    if (typeof customLevelOverride?.restartNumber === 'number') {
      counters[lvl] = customLevelOverride.restartNumber;
    } else if (counters[lvl] === 0) {
      counters[lvl] = Math.max(1, effStartNumber || 1);
    } else {
      counters[lvl] = counters[lvl]! + 1;
    }
    for (let d = lvl + 1; d < 9; d++) {
      counters[d] = 0;
    }

    let marker: string;
    if (isOrdered && effGlyphType !== undefined) {
      const token = formatSingleOrderedToken(counters[lvl]!, effGlyphType);
      marker = effGlyphFormat.includes('%')
        ? effGlyphFormat.replace(/%\d+/g, token).trim()
        : `${token}.`;
    } else {
      marker = effGlyphSymbol || DEFAULT_BULLET_SYMBOLS[lvl % DEFAULT_BULLET_SYMBOLS.length]!;
    }

    const contentStart = getParagraphContentStartOffset(body, p);
    const contentEnd = p.startIndex;
    const text = stripStructuralControlChars(body.dataStream.slice(contentStart, contentEnd));

    out.push({
      listId,
      segmentId,
      paragraphId: p.paragraphId,
      paragraphStartIndex: p.startIndex,
      startOffset: contentStart,
      endOffset: contentEnd,
      nestingLevel: lvl,
      ...(effGlyphType !== undefined ? { glyphType: effGlyphType } : {}),
      ...(effGlyphSymbol !== undefined ? { glyphSymbol: effGlyphSymbol } : {}),
      glyphFormat: effGlyphFormat,
      startNumber: effStartNumber,
      isOrdered,
      isUnordered,
      marker,
      text,
    });
  }

  return out;
}

export function applyListToParagraphsInSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    segmentId?: string;
    paragraphId?: string;
    startOffset?: number;
    endOffset?: number;
    listId?: string;
    listType?: PresetListType | string;
    nestingLevel?: number;
  }
): { snapshot: IDocumentData; listId: string } | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const segmentId = params.segmentId ?? '';
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  const body = Tools.deepClone(seg.body);
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  if (sortedParas.length === 0) return null;

  const listType = params.listType ?? PresetListType.BULLET_LIST;
  const listId = params.listId || `list_${generateRandomId(6)}`;
  const lvl = Math.max(0, Math.min(8, Math.floor(params.nestingLevel ?? 0)));

  let matched = 0;
  for (const p of sortedParas) {
    const pStart = getParagraphContentStartOffset(body, p);
    const pEnd = p.startIndex;
    const hit = params.paragraphId
      ? p.paragraphId === params.paragraphId
      : typeof params.startOffset === 'number'
        ? (params.endOffset ?? params.startOffset) === params.startOffset
          ? params.startOffset >= pStart && params.startOffset <= pEnd
          : pEnd >= params.startOffset &&
            pStart <= Math.max(params.startOffset, params.endOffset ?? params.startOffset)
        : false;
    if (!hit) continue;
    if (!p.paragraphId) p.paragraphId = `p_${generateRandomId(6)}`;
    p.bullet = {
      listId,
      listType: listId,
      nestingLevel: lvl,
      textStyle: p.bullet?.textStyle ?? {},
    };
    matched++;
  }

  if (matched === 0 && !params.paragraphId && params.startOffset === undefined) {
    const last = sortedParas[sortedParas.length - 1]!;
    if (!last.paragraphId) last.paragraphId = `p_${generateRandomId(6)}`;
    last.bullet = {
      listId,
      listType: listId,
      nestingLevel: lvl,
      textStyle: {},
    };
    matched = 1;
  }
  if (matched === 0) return null;

  body.paragraphs = sortedParas;
  writeSegmentBody(nextSnap, segmentId, body);

  const listsMap = seg.getLists();
  if (!listsMap[listId]) {
    listsMap[listId] = {
      listType: listId,
      nestingLevel: buildPresetNestingLevels(listType),
    };
  }
  seg.setLists(listsMap);

  return { snapshot: nextSnap, listId };
}

export function mutateListItemsInSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    segmentId: string;
    listId: string;
    anchorParagraphStartIndex?: number;
    anchorLevel?: number;
    mode: DocsListSelectionMode | 'list' | 'level' | 'item';
    action:
      | { kind: 'promote' }
      | { kind: 'demote' }
      | { kind: 'glyphType'; glyphType: ListGlyphType }
      | { kind: 'glyphSymbol'; symbol: string }
      | { kind: 'prefixSuffix'; prefix: string; suffix: string }
      | { kind: 'startNumber'; startNumber: number }
      | { kind: 'continueNumbering' };
  }
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, params.segmentId);
  if (!seg) return null;

  const body = Tools.deepClone(seg.body);
  const listsMap = seg.getLists();
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  const modeStr = String(params.mode);
  const targetParas = sortedParas.filter((p) => {
    if (p.bullet?.listId !== params.listId) return false;
    if (modeStr === DocsListSelectionMode.Item) {
      return p.startIndex === params.anchorParagraphStartIndex;
    }
    if (modeStr === DocsListSelectionMode.Level) {
      return Number(p.bullet?.nestingLevel ?? 0) === (params.anchorLevel ?? 0);
    }
    return true;
  });
  if (targetParas.length === 0) return null;

  if (!listsMap[params.listId]) {
    const sampleType = targetParas[0]!.bullet?.listType || PresetListType.BULLET_LIST;
    listsMap[params.listId] = {
      listType: params.listId,
      nestingLevel: buildPresetNestingLevels(sampleType),
    };
  }
  const listDef = Tools.deepClone(listsMap[params.listId]!);

  const act = params.action;
  if (act.kind === 'promote' || act.kind === 'demote') {
    const delta = act.kind === 'demote' ? 1 : -1;
    for (const p of targetParas) {
      const cur = Number(p.bullet!.nestingLevel ?? 0);
      const nextLvl = Math.max(0, Math.min(8, cur + delta));
      p.bullet = { ...p.bullet!, nestingLevel: nextLvl };
    }
  } else if (act.kind === 'continueNumbering') {
    const anchor = sortedParas.find((p) => p.startIndex === params.anchorParagraphStartIndex);
    if (!anchor?.bullet) return null;
    const anchorIdx = sortedParas.indexOf(anchor);
    const curLvl = Number(anchor.bullet.nestingLevel ?? 0);
    let prevListId: string | undefined;
    for (let i = anchorIdx - 1; i >= 0; i--) {
      const cand = sortedParas[i]!;
      if (cand.bullet?.listId && Number(cand.bullet.nestingLevel ?? 0) === curLvl) {
        prevListId = cand.bullet.listId;
        break;
      }
    }
    if (!prevListId) return null;
    const oldListId = anchor.bullet.listId;
    for (let i = anchorIdx; i < sortedParas.length; i++) {
      const p = sortedParas[i]!;
      if (p.bullet?.listId === oldListId) {
        const nextBullet: Record<string, any> = {
          ...p.bullet,
          listId: prevListId,
          listType: prevListId,
        };
        if (nextBullet.customNestingLevel) {
          delete nextBullet.customNestingLevel.restartNumber;
        }
        p.bullet = nextBullet as any;
      }
    }
  } else if (modeStr === DocsListSelectionMode.Item) {
    for (const p of targetParas) {
      const lvl = Number(p.bullet!.nestingLevel ?? 0);
      const baseLvl = listDef.nestingLevel?.[lvl] ?? {};
      const prevCustom = ((p.bullet as any).customNestingLevel ?? {}) as Record<string, any>;
      const nextCustom: Record<string, any> = { ...baseLvl, ...prevCustom };
      if (act.kind === 'glyphType') {
        nextCustom.glyphType = act.glyphType;
        delete nextCustom.glyphSymbol;
        if (!nextCustom.glyphFormat || !nextCustom.glyphFormat.includes('%')) {
          nextCustom.glyphFormat = `%${lvl + 1}.`;
        }
      } else if (act.kind === 'glyphSymbol') {
        nextCustom.glyphSymbol = act.symbol;
        delete nextCustom.glyphType;
        nextCustom.glyphFormat = ' %1';
      } else if (act.kind === 'prefixSuffix') {
        const isOrd =
          nextCustom.glyphType !== undefined &&
          nextCustom.glyphType !== ListGlyphType.BULLET &&
          !nextCustom.glyphSymbol;
        if (isOrd) {
          nextCustom.glyphFormat = `${act.prefix}%${lvl + 1}${act.suffix}`;
        }
      } else if (act.kind === 'startNumber') {
        const isOrd =
          nextCustom.glyphType !== undefined &&
          nextCustom.glyphType !== ListGlyphType.BULLET &&
          !nextCustom.glyphSymbol;
        if (isOrd) {
          nextCustom.startNumber = act.startNumber;
          nextCustom.restartNumber = act.startNumber;
        }
      }
      (p.bullet as any).customNestingLevel = nextCustom;
    }
  } else {
    const levelsToTouch =
      modeStr === DocsListSelectionMode.Level
        ? [params.anchorLevel ?? 0]
        : [0, 1, 2, 3, 4, 5, 6, 7, 8];
    for (const lvl of levelsToTouch) {
      const lvlDef = listDef.nestingLevel[lvl];
      if (!lvlDef) continue;
      if (act.kind === 'glyphType') {
        lvlDef.glyphType = act.glyphType;
        delete lvlDef.glyphSymbol;
        if (!lvlDef.glyphFormat || !lvlDef.glyphFormat.includes('%')) {
          lvlDef.glyphFormat = `%${lvl + 1}.`;
        }
        if (!lvlDef.startNumber || lvlDef.startNumber < 1) {
          lvlDef.startNumber = 1;
        }
      } else if (act.kind === 'glyphSymbol') {
        lvlDef.glyphSymbol = act.symbol;
        delete lvlDef.glyphType;
        lvlDef.glyphFormat = ' %1';
      } else if (act.kind === 'prefixSuffix') {
        if (
          lvlDef.glyphType !== undefined &&
          lvlDef.glyphType !== ListGlyphType.BULLET &&
          !lvlDef.glyphSymbol
        ) {
          lvlDef.glyphFormat = `${act.prefix}%${lvl + 1}${act.suffix}`;
        }
      } else if (act.kind === 'startNumber') {
        if (
          lvlDef.glyphType !== undefined &&
          lvlDef.glyphType !== ListGlyphType.BULLET &&
          !lvlDef.glyphSymbol
        ) {
          lvlDef.startNumber = act.startNumber;
        }
      }
    }
    // Clear item-level overrides for affected paragraphs so list/level update takes effect cleanly
    for (const p of targetParas) {
      p.bullet = { ...p.bullet!, listType: params.listId };
      if ((p.bullet as any).customNestingLevel) {
        if (act.kind === 'startNumber' && p.startIndex === params.anchorParagraphStartIndex) {
          (p.bullet as any).customNestingLevel.restartNumber = act.startNumber;
        } else {
          delete (p.bullet as any).customNestingLevel;
        }
      }
    }
    listsMap[params.listId] = listDef;
    seg.setLists(listsMap);
  }

  body.paragraphs = sortedParas;
  writeSegmentBody(nextSnap, params.segmentId, body);
  return nextSnap;
}

// ============================================================================
// 4. Enhanced Tables (`FDocumentTable` & `FDocumentTableCell`)
// ============================================================================

export const BUILTIN_DEFAULT_CELL_MARGIN: ITableCellMargin = {
  top: { v: 4, u: NumberUnitType.POINT },
  bottom: { v: 4, u: NumberUnitType.POINT },
  start: { v: 8, u: NumberUnitType.POINT },
  end: { v: 8, u: NumberUnitType.POINT },
};

export interface IPersistedTableExtraMeta {
  headerRowCount?: number;
  hasTitleRow?: boolean;
  columnTypes?: Record<number, IDocsTableColumnTypeConfig>;
  defaultCellMarginOverride?: ITableCellMargin | null;
  cellMarginOverrides?: Record<string, ITableCellMargin>;
}

export function readTableExtraMeta(
  snapshot: Partial<IDocumentData> | undefined,
  tableId: string
): IPersistedTableExtraMeta {
  const map = readJsonResourceMap<IPersistedTableExtraMeta>(snapshot, TABLE_META_RESOURCE);
  return map[tableId] ? Tools.deepClone(map[tableId]!) : {};
}

export function writeTableExtraMeta(
  snapshot: IDocumentData,
  tableId: string,
  meta: IPersistedTableExtraMeta
): void {
  const map = readJsonResourceMap<IPersistedTableExtraMeta>(snapshot, TABLE_META_RESOURCE);
  map[tableId] = Tools.deepClone(meta);
  writeJsonResourceMap(snapshot, TABLE_META_RESOURCE, map);
}

export function insertTableIntoSegmentSnapshot(
  sourceSnapshot: IDocumentData,
  rows: number,
  columns: number,
  options?: IDocsTableInsertOptions,
  activeSelectionOffset?: number
): { snapshot: IDocumentData; tableId: string } | null {
  if (!Number.isFinite(rows) || !Number.isFinite(columns) || rows < 1 || columns < 1) {
    return null;
  }
  const rowCount = Math.floor(rows);
  const colCount = Math.floor(columns);
  const segmentId = options?.segmentId ?? '';
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  const body = Tools.deepClone(seg.body);
  const maxOff = Math.max(0, body.dataStream.length - 1);
  let insertAt = maxOff;
  const posStr = String(options?.position ?? '');
  if (
    posStr === DocsTableInsertTablePosition.Offset ||
    typeof options?.offset === 'number'
  ) {
    insertAt = Math.min(Math.max(0, options?.offset ?? maxOff), maxOff);
  } else if (posStr === DocsTableInsertTablePosition.Selection) {
    insertAt = Math.min(Math.max(0, activeSelectionOffset ?? maxOff), maxOff);
  }

  const tableId = options?.tableId || `tbl_${generateRandomId(6)}`;
  const hdrCount = Math.max(0, Math.min(rowCount, Math.floor(options?.headerRowCount ?? 0)));
  const hasTitleRow = Boolean(options?.hasTitleRow);
  const defaultMargin = options?.defaultCellMargin
    ? Tools.deepClone(options.defaultCellMargin)
    : Tools.deepClone(BUILTIN_DEFAULT_CELL_MARGIN);

  const defaultBorder = {
    color: { rgb: '#E3E5EA' },
    width: { v: 1, u: NumberUnitType.POINT },
  };

  let tblStream: string = DataStreamTreeTokenType.TABLE_START;
  const newParas: IParagraph[] = [];
  const newSections: ISectionBreak[] = [];
  const newRuns: ITextRun[] = [];
  const tableRows: ITableRow[] = [];

  for (let r = 0; r < rowCount; r++) {
    tblStream += DataStreamTreeTokenType.TABLE_ROW_START;
    const cellDefs: ITableCell[] = [];
    for (let c = 0; c < colCount; c++) {
      const rawVal = String(options?.values?.[r]?.[c] ?? '').replace(/[\r\n]/g, ' ');
      tblStream += DataStreamTreeTokenType.TABLE_CELL_START;
      const st = insertAt + tblStream.length;
      tblStream += rawVal;
      const ed = insertAt + tblStream.length;
      if ((r < hdrCount || (hasTitleRow && r === 0)) && ed > st) {
        newRuns.push({
          st,
          ed,
          ts: { bl: 1, cl: { rgb: '#1B1C1F' } },
        });
      }
      const pPos = insertAt + tblStream.length;
      tblStream += DataStreamTreeTokenType.PARAGRAPH;
      newParas.push({
        startIndex: pPos,
        paragraphId: `p_tc_${generateRandomId(6)}`,
      });
      const sPos = insertAt + tblStream.length;
      tblStream += DataStreamTreeTokenType.SECTION_BREAK;
      newSections.push({
        startIndex: sPos,
        sectionId: `s_tc_${generateRandomId(6)}`,
      });
      tblStream += DataStreamTreeTokenType.TABLE_CELL_END;

      cellDefs.push({
        margin: Tools.deepClone(defaultMargin),
        rowSpan: 1,
        columnSpan: 1,
        ...(r < hdrCount ? { backgroundColor: { rgb: '#F9FAFB' } } : {}),
        borderTop: Tools.deepClone(defaultBorder),
        borderBottom: Tools.deepClone(defaultBorder),
        borderLeft: Tools.deepClone(defaultBorder),
        borderRight: Tools.deepClone(defaultBorder),
      });
    }
    tblStream += DataStreamTreeTokenType.TABLE_ROW_END;
    tableRows.push({
      tableCells: cellDefs,
      trHeight: {
        val: { v: 24, u: NumberUnitType.POINT },
        hRule: TableRowHeightRule.AT_LEAST,
      },
      isFirstRow: r === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      repeatHeaderRow: r < hdrCount ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    });
  }
  tblStream += DataStreamTreeTokenType.TABLE_END;

  const delta = tblStream.length;
  shiftBodyIndicesFromOffset(body, insertAt, delta);
  body.dataStream =
    body.dataStream.slice(0, insertAt) + tblStream + body.dataStream.slice(insertAt);

  body.paragraphs = [...(body.paragraphs ?? []), ...newParas].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  body.sectionBreaks = [...(body.sectionBreaks ?? []), ...newSections].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  body.textRuns = [...(body.textRuns ?? []), ...newRuns].sort((a, b) => a.st - b.st || a.ed - b.ed);
  if (!body.tables) body.tables = [];
  body.tables.push({
    tableId,
    startIndex: insertAt,
    endIndex: insertAt + delta,
  });
  body.tables.sort((a, b) => a.startIndex - b.startIndex);
  writeSegmentBody(nextSnap, segmentId, body);

  const defaultColW = Math.floor(460 / colCount);
  const tableDef: ITable = {
    tableId,
    tableRows,
    tableColumns: Array.from({ length: colCount }, (_, c) => ({
      size: {
        width: {
          v: options?.columnWidths?.[c] ?? defaultColW,
          u: NumberUnitType.POINT,
        },
        type: 0 as any,
      },
    })),
    align: 0 as any,
    indent: { v: 0, u: NumberUnitType.POINT },
    textWrap: 0 as any,
    position: { positionH: {} as any, positionV: {} as any },
    size: {
      type: 0 as any,
      width: { v: 460, u: NumberUnitType.POINT },
    },
    dist: {
      distB: 4,
      distL: 4,
      distR: 4,
      distT: 4,
    },
    cellMargin: Tools.deepClone(defaultMargin),
  };

  const tableSource = seg.getTableSource();
  tableSource[tableId] = tableDef;
  seg.setTableSource(tableSource);

  writeTableExtraMeta(nextSnap, tableId, {
    headerRowCount: hdrCount,
    hasTitleRow,
    columnTypes: {},
    defaultCellMarginOverride: options?.defaultCellMargin
      ? Tools.deepClone(options.defaultCellMargin)
      : null,
    cellMarginOverrides: {},
  });

  if (!segmentId && hdrCount > 0) {
    const meta = readDocTemplateMetadataFromSnapshot(nextSnap);
    writeDocTemplateMetadataToSnapshot(nextSnap, {
      ...meta,
      tableRepeatHeaders: {
        ...(meta.tableRepeatHeaders ?? {}),
        [tableId]: hdrCount,
      },
    });
  }

  return { snapshot: nextSnap, tableId };
}

export function deleteTableFromSegmentSnapshot(
  sourceSnapshot: IDocumentData,
  tableId: string,
  segmentId = ''
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  const body = Tools.deepClone(seg.body);
  const tblRef = (body.tables ?? []).find((t) => t.tableId === tableId);
  if (!tblRef) return null;

  const rmStart = tblRef.startIndex;
  // `tblRef.endIndex` may be exclusive (at `TABLE_END + 1`) or inclusive (at `TABLE_END`)
  const rmEndInclusive =
    body.dataStream[tblRef.endIndex] === DataStreamTreeTokenType.TABLE_END
      ? tblRef.endIndex
      : tblRef.endIndex - 1;
  const rmLen = rmEndInclusive - rmStart + 1;

  body.dataStream =
    body.dataStream.slice(0, rmStart) + body.dataStream.slice(rmEndInclusive + 1);
  body.paragraphs = (body.paragraphs ?? [])
    .filter((p) => p.startIndex < rmStart || p.startIndex > rmEndInclusive)
    .map((p) => (p.startIndex > rmEndInclusive ? { ...p, startIndex: p.startIndex - rmLen } : p));
  body.sectionBreaks = (body.sectionBreaks ?? [])
    .filter((s) => s.startIndex < rmStart || s.startIndex > rmEndInclusive)
    .map((s) => (s.startIndex > rmEndInclusive ? { ...s, startIndex: s.startIndex - rmLen } : s));
  body.customBlocks = (body.customBlocks ?? [])
    .filter((b) => b.startIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) => (b.startIndex > rmEndInclusive ? { ...b, startIndex: b.startIndex - rmLen } : b));
  body.blockRanges = (body.blockRanges ?? [])
    .filter((b) => b.endIndex < rmStart || b.startIndex > rmEndInclusive)
    .map((b) =>
      b.startIndex > rmEndInclusive
        ? { ...b, startIndex: b.startIndex - rmLen, endIndex: b.endIndex - rmLen }
        : b
    );
  body.customRanges = (body.customRanges ?? [])
    .filter((r) => r.endIndex < rmStart || r.startIndex > rmEndInclusive)
    .map((r) =>
      r.startIndex > rmEndInclusive
        ? { ...r, startIndex: r.startIndex - rmLen, endIndex: r.endIndex - rmLen }
        : r
    );
  body.textRuns = (body.textRuns ?? [])
    .flatMap((tr) => {
      if (tr.ed <= rmStart) return [tr];
      if (tr.st >= rmEndInclusive + 1) {
        return [{ ...tr, st: tr.st - rmLen, ed: tr.ed - rmLen }];
      }
      const parts: ITextRun[] = [];
      if (tr.st < rmStart) parts.push({ ...tr, ed: rmStart });
      if (tr.ed > rmEndInclusive + 1) {
        parts.push({ ...tr, st: rmStart, ed: tr.ed - rmLen });
      }
      return parts;
    })
    .filter((tr) => tr.ed > tr.st);
  body.tables = (body.tables ?? [])
    .filter((t) => t.tableId !== tableId)
    .map((t) =>
      t.startIndex > rmEndInclusive
        ? { ...t, startIndex: t.startIndex - rmLen, endIndex: t.endIndex - rmLen }
        : t
    );
  if (body.columnGroups) {
    body.columnGroups = body.columnGroups.map((cg) => ({
      ...cg,
      startIndex: cg.startIndex > rmEndInclusive ? cg.startIndex - rmLen : cg.startIndex,
      endIndex: cg.endIndex >= rmEndInclusive ? cg.endIndex - rmLen : cg.endIndex,
    }));
  }

  writeSegmentBody(nextSnap, segmentId, body);
  const ts = seg.getTableSource();
  delete ts[tableId];
  seg.setTableSource(ts);
  return nextSnap;
}

/**
 * Runs a main-body table helper (`insertDocTableRowInSnapshot`, `deleteDocTableRowInSnapshot`, etc.)
 * against ANY `segmentId` by temporarily projecting that segment's `body` + `tableSource` onto a scratch snapshot.
 */
export function runTableSnapshotOperationOnSegment(
  sourceSnapshot: IDocumentData,
  segmentId: string,
  tableId: string,
  fn: (projectedSnap: IDocumentData, tableIndex: number) => IDocumentData | null
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  const tableIndex = (seg.body.tables ?? []).findIndex((t) => t.tableId === tableId);
  if (tableIndex < 0) return null;

  if (!segmentId) {
    return fn(nextSnap, tableIndex);
  }

  const scratch: IDocumentData = {
    ...Tools.deepClone(nextSnap),
    body: Tools.deepClone(seg.body),
    tableSource: seg.getTableSource(),
  };
  const mutated = fn(scratch, tableIndex);
  if (!mutated?.body) return null;
  writeSegmentBody(nextSnap, segmentId, mutated.body);
  seg.setTableSource(mutated.tableSource ?? {});
  if (mutated.resources) {
    nextSnap.resources = mutated.resources;
  }
  return nextSnap;
}

export function moveTableRowsInSegmentSnapshot(
  sourceSnapshot: IDocumentData,
  segmentId: string,
  tableId: string,
  startRow: number,
  count: number,
  targetRow: number,
  position: DocsTableRowInsertPosition | 'above' | 'below' = DocsTableRowInsertPosition.Above
): IDocumentData | null {
  return runTableSnapshotOperationOnSegment(sourceSnapshot, segmentId, tableId, (snap, tblIdx) => {
    const body = snap.body!;
    const tblRef = body.tables![tblIdx]!;
    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    const rowCount = parsedRows.length;
    const cnt = Math.max(1, Math.floor(count));
    if (
      startRow < 0 ||
      startRow + cnt > rowCount ||
      targetRow < 0 ||
      targetRow >= rowCount
    ) {
      return null;
    }

    const allIndices = Array.from({ length: rowCount }, (_, i) => i);
    const moving = allIndices.slice(startRow, startRow + cnt);
    if (moving.includes(targetRow)) {
      return Tools.deepClone(snap);
    }
    const remaining = allIndices.filter((i) => i < startRow || i >= startRow + cnt);
    const targetPosInRemaining = remaining.indexOf(targetRow);
    if (targetPosInRemaining < 0) return null;
    const isBelow = String(position) === DocsTableRowInsertPosition.Below;
    const insertIdx = isBelow ? targetPosInRemaining + 1 : targetPosInRemaining;
    const reordered = [
      ...remaining.slice(0, insertIdx),
      ...moving,
      ...remaining.slice(insertIdx),
    ];

    const regionStart = parsedRows[0]!.rowStart;
    const regionEndInclusive = parsedRows[rowCount - 1]!.rowEndInclusive;
    let rebuilt = '';
    const placements: Array<{ oldStart: number; oldEndInclusive: number; shift: number }> = [];
    let cursor = regionStart;
    for (const oldIdx of reordered) {
      const rSpan = parsedRows[oldIdx]!;
      const slice = body.dataStream.slice(rSpan.rowStart, rSpan.rowEndInclusive + 1);
      placements.push({
        oldStart: rSpan.rowStart,
        oldEndInclusive: rSpan.rowEndInclusive,
        shift: cursor - rSpan.rowStart,
      });
      rebuilt += slice;
      cursor += slice.length;
    }

    const remapOffset = (off: number): number => {
      for (const pl of placements) {
        if (off >= pl.oldStart && off <= pl.oldEndInclusive) {
          return off + pl.shift;
        }
      }
      return off;
    };

    const nextSnap = Tools.deepClone(snap);
    const nextBody = nextSnap.body!;
    nextBody.dataStream =
      body.dataStream.slice(0, regionStart) +
      rebuilt +
      body.dataStream.slice(regionEndInclusive + 1);
    nextBody.paragraphs = (body.paragraphs ?? [])
      .map((p) => ({ ...p, startIndex: remapOffset(p.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.sectionBreaks = (body.sectionBreaks ?? [])
      .map((s) => ({ ...s, startIndex: remapOffset(s.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.customBlocks = (body.customBlocks ?? [])
      .map((b) => ({ ...b, startIndex: remapOffset(b.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.customRanges = (body.customRanges ?? [])
      .map((r) => ({
        ...r,
        startIndex: remapOffset(r.startIndex),
        endIndex: remapOffset(r.endIndex),
      }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.blockRanges = (body.blockRanges ?? [])
      .map((br) => ({
        ...br,
        startIndex: remapOffset(br.startIndex),
        endIndex: remapOffset(br.endIndex),
      }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.textRuns = (body.textRuns ?? [])
      .map((tr) => {
        if (tr.ed <= regionStart || tr.st > regionEndInclusive) return tr;
        const nSt = remapOffset(tr.st);
        const nEd = remapOffset(tr.ed - 1) + 1;
        return nEd > nSt ? { ...tr, st: nSt, ed: nEd } : tr;
      })
      .sort((a, b) => a.st - b.st || a.ed - b.ed);

    const tblDef = nextSnap.tableSource?.[tableId];
    if (tblDef?.tableRows?.length === rowCount) {
      tblDef.tableRows = reordered.map((oldIdx, newIdx) => ({
        ...tblDef.tableRows[oldIdx]!,
        isFirstRow: newIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      }));
    }
    return nextSnap;
  });
}

export function moveTableColumnsInSegmentSnapshot(
  sourceSnapshot: IDocumentData,
  segmentId: string,
  tableId: string,
  startColumn: number,
  count: number,
  targetColumn: number,
  position: DocsTableColumnInsertPosition | 'left' | 'right' = DocsTableColumnInsertPosition.Left
): IDocumentData | null {
  return runTableSnapshotOperationOnSegment(sourceSnapshot, segmentId, tableId, (snap, tblIdx) => {
    const body = snap.body!;
    const tblRef = body.tables![tblIdx]!;
    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    const colCount = parsedRows[0]?.cells.length ?? 0;
    const cnt = Math.max(1, Math.floor(count));
    if (
      colCount === 0 ||
      startColumn < 0 ||
      startColumn + cnt > colCount ||
      targetColumn < 0 ||
      targetColumn >= colCount
    ) {
      return null;
    }

    const allCols = Array.from({ length: colCount }, (_, i) => i);
    const moving = allCols.slice(startColumn, startColumn + cnt);
    if (moving.includes(targetColumn)) {
      return Tools.deepClone(snap);
    }
    const remaining = allCols.filter((i) => i < startColumn || i >= startColumn + cnt);
    const targetIdx = remaining.indexOf(targetColumn);
    if (targetIdx < 0) return null;
    const isRight = String(position) === DocsTableColumnInsertPosition.Right;
    const insAt = isRight ? targetIdx + 1 : targetIdx;
    const reordered = [
      ...remaining.slice(0, insAt),
      ...moving,
      ...remaining.slice(insAt),
    ];

    const regionStart = parsedRows[0]!.rowStart;
    const regionEndInclusive = parsedRows[parsedRows.length - 1]!.rowEndInclusive;
    let rebuilt = '';
    const placements: Array<{ oldStart: number; oldEndInclusive: number; shift: number }> = [];
    let cursor = regionStart;

    for (const rSpan of parsedRows) {
      rebuilt += DataStreamTreeTokenType.TABLE_ROW_START;
      cursor += 1;
      for (const oldCol of reordered) {
        const cSpan = rSpan.cells[oldCol]!;
        const cellSlice = body.dataStream.slice(cSpan.cellStart, cSpan.cellEndInclusive + 1);
        placements.push({
          oldStart: cSpan.cellStart,
          oldEndInclusive: cSpan.cellEndInclusive,
          shift: cursor - cSpan.cellStart,
        });
        rebuilt += cellSlice;
        cursor += cellSlice.length;
      }
      rebuilt += DataStreamTreeTokenType.TABLE_ROW_END;
      cursor += 1;
    }

    const remapOffset = (off: number): number => {
      for (const pl of placements) {
        if (off >= pl.oldStart && off <= pl.oldEndInclusive) {
          return off + pl.shift;
        }
      }
      return off;
    };

    const nextSnap = Tools.deepClone(snap);
    const nextBody = nextSnap.body!;
    nextBody.dataStream =
      body.dataStream.slice(0, regionStart) +
      rebuilt +
      body.dataStream.slice(regionEndInclusive + 1);
    nextBody.paragraphs = (body.paragraphs ?? [])
      .map((p) => ({ ...p, startIndex: remapOffset(p.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.sectionBreaks = (body.sectionBreaks ?? [])
      .map((s) => ({ ...s, startIndex: remapOffset(s.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.customBlocks = (body.customBlocks ?? [])
      .map((b) => ({ ...b, startIndex: remapOffset(b.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.customRanges = (body.customRanges ?? [])
      .map((r) => ({
        ...r,
        startIndex: remapOffset(r.startIndex),
        endIndex: remapOffset(r.endIndex),
      }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.blockRanges = (body.blockRanges ?? [])
      .map((br) => ({
        ...br,
        startIndex: remapOffset(br.startIndex),
        endIndex: remapOffset(br.endIndex),
      }))
      .sort((a, b) => a.startIndex - b.startIndex);
    nextBody.textRuns = (body.textRuns ?? [])
      .map((tr) => {
        if (tr.ed <= regionStart || tr.st > regionEndInclusive) return tr;
        const nSt = remapOffset(tr.st);
        const nEd = remapOffset(tr.ed - 1) + 1;
        return nEd > nSt ? { ...tr, st: nSt, ed: nEd } : tr;
      })
      .sort((a, b) => a.st - b.st || a.ed - b.ed);

    const tblDef = nextSnap.tableSource?.[tableId];
    if (tblDef) {
      if (tblDef.tableColumns?.length === colCount) {
        tblDef.tableColumns = reordered.map((oldCol) => tblDef.tableColumns[oldCol]!);
      }
      if (tblDef.tableRows) {
        tblDef.tableRows = tblDef.tableRows.map((row) => ({
          ...row,
          tableCells:
            row.tableCells.length === colCount
              ? reordered.map((oldCol) => row.tableCells[oldCol]!)
              : row.tableCells,
        }));
      }
    }
    return nextSnap;
  });
}

export function moveTableToOffsetInSegmentSnapshot(
  sourceSnapshot: IDocumentData,
  segmentId: string,
  tableId: string,
  targetOffset: number
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;

  const body = Tools.deepClone(seg.body);
  const tblRef = (body.tables ?? []).find((t) => t.tableId === tableId);
  if (!tblRef) return null;

  const oldStart = tblRef.startIndex;
  const oldEndInclusive =
    body.dataStream[tblRef.endIndex] === DataStreamTreeTokenType.TABLE_END
      ? tblRef.endIndex
      : tblRef.endIndex - 1;
  const tblLen = oldEndInclusive - oldStart + 1;

  if (targetOffset >= oldStart && targetOffset <= oldEndInclusive + 1) {
    return nextSnap;
  }

  const maxOff = Math.max(0, body.dataStream.length - 2);
  const clampedTarget = Math.min(Math.max(0, targetOffset), maxOff);
  const insertAfterRemoval =
    clampedTarget > oldEndInclusive ? clampedTarget - tblLen : clampedTarget;
  const tableShift = insertAfterRemoval - oldStart;

  const tblSlice = body.dataStream.slice(oldStart, oldEndInclusive + 1);
  const withoutTbl =
    body.dataStream.slice(0, oldStart) + body.dataStream.slice(oldEndInclusive + 1);
  body.dataStream =
    withoutTbl.slice(0, insertAfterRemoval) + tblSlice + withoutTbl.slice(insertAfterRemoval);

  const remap = (pos: number): number => {
    if (pos >= oldStart && pos <= oldEndInclusive) {
      return pos + tableShift;
    }
    const afterRemove = pos > oldEndInclusive ? pos - tblLen : pos;
    return afterRemove >= insertAfterRemoval ? afterRemove + tblLen : afterRemove;
  };

  body.paragraphs = (body.paragraphs ?? [])
    .map((p) => ({ ...p, startIndex: remap(p.startIndex) }))
    .sort((a, b) => a.startIndex - b.startIndex);
  body.sectionBreaks = (body.sectionBreaks ?? [])
    .map((s) => ({ ...s, startIndex: remap(s.startIndex) }))
    .sort((a, b) => a.startIndex - b.startIndex);
  body.customBlocks = (body.customBlocks ?? [])
    .map((b) => ({ ...b, startIndex: remap(b.startIndex) }))
    .sort((a, b) => a.startIndex - b.startIndex);
  body.blockRanges = (body.blockRanges ?? [])
    .map((b) => ({ ...b, startIndex: remap(b.startIndex), endIndex: remap(b.endIndex) }))
    .sort((a, b) => a.startIndex - b.startIndex);
  body.customRanges = (body.customRanges ?? [])
    .map((r) => ({ ...r, startIndex: remap(r.startIndex), endIndex: remap(r.endIndex) }))
    .sort((a, b) => a.startIndex - b.startIndex);
  body.tables = (body.tables ?? [])
    .map((t) => {
      if (t.tableId === tableId) {
        const wasExclusive = t.endIndex > oldEndInclusive;
        return {
          ...t,
          startIndex: insertAfterRemoval,
          endIndex: insertAfterRemoval + tblLen - (wasExclusive ? 0 : 1),
        };
      }
      const nStart = remap(t.startIndex);
      const wasEx =
        body.dataStream[t.endIndex] !== DataStreamTreeTokenType.TABLE_END &&
        t.endIndex > t.startIndex;
      const nEndInc = remap(wasEx ? t.endIndex - 1 : t.endIndex);
      return { ...t, startIndex: nStart, endIndex: wasEx ? nEndInc + 1 : nEndInc };
    })
    .sort((a, b) => a.startIndex - b.startIndex);
  body.textRuns = (body.textRuns ?? [])
    .map((tr) => {
      const nSt = remap(tr.st);
      const nEd = remap(tr.ed - 1) + 1;
      return nEd > nSt ? { ...tr, st: nSt, ed: nEd } : tr;
    })
    .sort((a, b) => a.st - b.st || a.ed - b.ed);

  writeSegmentBody(nextSnap, segmentId, body);
  return nextSnap;
}

export function applyBorderOptionsToCellRangeInSnapshot(
  sourceSnapshot: IDocumentData,
  segmentId: string,
  tableId: string,
  range: IDocsTableCellRange,
  options: IDocsTableBorderOptions
): IDocumentData | null {
  const nextSnap = Tools.deepClone(sourceSnapshot);
  const seg = resolveSegmentContainer(nextSnap, segmentId);
  if (!seg) return null;
  const ts = seg.getTableSource();
  const tbl = ts[tableId];
  if (!tbl?.tableRows?.length) return null;

  const rowCount = tbl.tableRows.length;
  const colCount = tbl.tableRows[0]?.tableCells.length ?? 0;
  const r1 = Math.max(0, Math.min(range.startRow, range.endRow));
  const r2 = Math.min(rowCount - 1, Math.max(range.startRow, range.endRow));
  const c1 = Math.max(0, Math.min(range.startColumn, range.endColumn));
  const c2 = Math.min(colCount - 1, Math.max(range.startColumn, range.endColumn));
  if (r1 > r2 || c1 > c2) return null;

  const preset = String(options.preset ?? DocsTableBorderPreset.All).toLowerCase();
  const isNone = preset === 'none';
  const bdrVal = isNone
    ? { color: { rgb: '#FFFFFF' }, width: { v: 0, u: NumberUnitType.POINT } }
    : {
        color: { rgb: options.border?.color?.rgb ?? options.color ?? '#000000' },
        width: {
          v: options.border?.width?.v ?? options.width ?? 1,
          u: options.border?.width?.u ?? NumberUnitType.POINT,
        },
        ...(options.border?.dashStyle !== undefined || options.dashStyle !== undefined
          ? { dashStyle: options.border?.dashStyle ?? options.dashStyle }
          : {}),
      };

  for (let r = r1; r <= r2; r++) {
    const rowObj = tbl.tableRows[r]!;
    for (let c = c1; c <= c2; c++) {
      const cell = rowObj.tableCells[c];
      if (!cell) continue;
      const nextCell: Record<string, any> = { ...cell };
      if (isNone || preset === 'all') {
        nextCell.borderTop = Tools.deepClone(bdrVal);
        nextCell.borderBottom = Tools.deepClone(bdrVal);
        nextCell.borderLeft = Tools.deepClone(bdrVal);
        nextCell.borderRight = Tools.deepClone(bdrVal);
      } else if (preset === 'outer') {
        if (r === r1) nextCell.borderTop = Tools.deepClone(bdrVal);
        if (r === r2) nextCell.borderBottom = Tools.deepClone(bdrVal);
        if (c === c1) nextCell.borderLeft = Tools.deepClone(bdrVal);
        if (c === c2) nextCell.borderRight = Tools.deepClone(bdrVal);
      } else if (preset === 'inner') {
        if (r > r1) nextCell.borderTop = Tools.deepClone(bdrVal);
        if (r < r2) nextCell.borderBottom = Tools.deepClone(bdrVal);
        if (c > c1) nextCell.borderLeft = Tools.deepClone(bdrVal);
        if (c < c2) nextCell.borderRight = Tools.deepClone(bdrVal);
      } else if (preset === 'innerhorizontal') {
        if (r > r1) nextCell.borderTop = Tools.deepClone(bdrVal);
        if (r < r2) nextCell.borderBottom = Tools.deepClone(bdrVal);
      } else if (preset === 'innervertical') {
        if (c > c1) nextCell.borderLeft = Tools.deepClone(bdrVal);
        if (c < c2) nextCell.borderRight = Tools.deepClone(bdrVal);
      } else if (preset === 'top') {
        if (r === r1) nextCell.borderTop = Tools.deepClone(bdrVal);
      } else if (preset === 'bottom') {
        if (r === r2) nextCell.borderBottom = Tools.deepClone(bdrVal);
      } else if (preset === 'left') {
        if (c === c1) nextCell.borderLeft = Tools.deepClone(bdrVal);
      } else if (preset === 'right') {
        if (c === c2) nextCell.borderRight = Tools.deepClone(bdrVal);
      }
      rowObj.tableCells[c] = nextCell as ITableCell;
    }
  }

  ts[tableId] = tbl;
  seg.setTableSource(ts);
  return nextSnap;
}

// Re-export imported table helpers used by FDocumentTable
export {
  deleteDocNoteFromSnapshot,
  deleteDocTableColumnInSnapshot,
  deleteDocTableRowInSnapshot,
  insertDocNoteIntoSnapshot,
  insertDocTableColumnInSnapshot,
  insertDocTableRowInSnapshot,
  mergeDocTableCellsInSnapshot,
  resolveTableHeaderRowCount,
  setDocTableRepeatHeaderInSnapshot,
  sortDocTableByColumnInSnapshot,
  splitDocTableCellInSnapshot,
} from '@yudaocode/univer-docs';
export { DocumentFlavor };
export type { IDocumentNote, IEndnoteSettings, IFootnoteSettings, ITableRowSize };
