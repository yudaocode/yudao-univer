import {
  BaselineOffset,
  DocumentBlockRangeType,
  CustomRangeType,
  DataStreamTreeTokenType,
  DocumentFlavor,
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type IDocumentBody,
  type IDocumentData,
  type IDocumentNote,
  type IEndnoteSettings,
  type IFootnoteSettings,
  ListGlyphType,
  PresetListType,
  Tools,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import {
  FDocument,
  FDocumentParagraph,
  type FDocumentPermission as CoreFDocumentPermission,
  FDocumentTextRange,
  isParagraphFacade,
} from '@univerjs/docs/facade';
import {
  ensureDocsExtCoreBootstrapped,
  type IDocAuthorityCitation,
  type IDocConnectorData,
  type IDocEmbeddedChart,
  type IDocEmbeddedShape,
  type IDocInlineFormula,
  type IDocInsertLatexFormulaSpec,
  type IDocInsertTableOfAuthoritiesOptions,
  type IDocMarkAuthorityCitationOptions,
  InsertDocChartCommand,
  InsertDocLatexFormulaCommand,
  InsertDocLiveFormulaCommand,
  InsertDocShapeCommand,
  InsertDocTableOfAuthoritiesCommand,
  insertDocNoteIntoSnapshot,
  listDocAuthorityCitations,
  listDocInlineFormulas,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  MarkDocAuthorityCitationCommand,
  readDocTemplateMetadataFromSnapshot,
  RemoveDocAuthorityCitationCommand,
  renumberDocNotesInPlace,
  spliceDocumentBodySpan,
  spliceMultiParagraphBodySpan,
  UpdateDocTableOfAuthoritiesCommand,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import {
  FConnectorShape,
  FDocumentCallout,
  FDocumentChart,
  FDocumentChartBuilder,
  FDocumentCode,
  FDocumentColumn,
  FDocumentColumnGroup,
  FDocumentLatex,
  FDocumentList,
  FDocumentListItem,
  FDocumentObjectPermission,
  FDocumentPermission,
  FDocumentQuote,
  FDocumentTable,
  type IDocsCodeUpdateFacadeOptions,
  type IDocumentChartInfo,
  type IPersistedShapeExtra,
  isConnectorShapeSpec,
  FShape,
} from './f-doc-blocks';
import { FEnterpriseDoc } from './f-doc-ext';
import {
  ChartTypeString,
  DocShapeAnchorPosition,
  DocsChartInsertAnchorKind,
  DocsListSelectionMode,
  ShapeTypeEnum,
} from './f-doc-enums';
import {
  FDocumentFormula,
  type IDocFormulaExternalReference,
  type IDocFormulaNumberFormat,
  mergeLiveUniverSheetsIntoExternalContext,
} from './f-doc-formula';
import {
  applyListToParagraphsInSnapshot,
  commitFacadeSnapshotMutation,
  deleteDocNoteFromSnapshot,
  deleteTableFromSegmentSnapshot,
  DocsColumnUnsupportedDocumentFlavorError,
  getActiveTableSelectionState,
  type IDocsCalloutConfig,
  type IDocsCodeConfig,
  type IDocsListItemInfo,
  type IDocsQuoteStyle,
  type IDocsTableInsertOptions,
  insertColumnGroupIntoBodySnapshot,
  insertTableIntoSegmentSnapshot,
  listResolvedBlockEntities,
  mutateListItemsInSnapshot,
  readJsonResourceMap,
  removeColumnGroupFromBodySnapshot,
  resolveSegmentContainer,
  resolveSegmentListItems,
  stripStructuralControlChars,
  wrapParagraphSpanWithBlockRangeInSnapshot,
  writeJsonResourceMap,
  writeSegmentBody,
} from './f-doc-model-helpers';

// ============================================================================
// Public Facade Option & Query Interfaces
// ============================================================================

export interface IDocsCalloutInsertParagraphFacadeOptions {
  blockId?: string;
  config?: Partial<IDocsCalloutConfig>;
}

export interface IDocsCalloutInsertFacadeOptions extends IDocsCalloutInsertParagraphFacadeOptions {
  id?: string;
  startOffset?: number;
  endOffset?: number;
  offset?: number;
  segmentId?: string;
  preset?: 'info' | 'warning' | 'success' | 'danger' | 'neutral';
  title?: string;
  text?: string;
}

export interface IDocsCalloutFindQuery {
  blockId?: string;
  text?: string;
  segmentId?: string;
}

export interface IDocsQuoteInsertParagraphFacadeOptions {
  blockId?: string;
  style?: Partial<IDocsQuoteStyle>;
}

export interface IDocsQuoteInsertFacadeOptions extends IDocsQuoteInsertParagraphFacadeOptions {
  id?: string;
  startOffset?: number;
  endOffset?: number;
  offset?: number;
  segmentId?: string;
  text?: string;
  citation?: string;
  borderColor?: string;
}

export interface IDocsQuoteFindQuery {
  blockId?: string;
  text?: string;
  segmentId?: string;
}

export interface IDocsCodeInsertParagraphFacadeOptions {
  blockId?: string;
  config?: Partial<IDocsCodeConfig>;
}

export interface IDocsCodeInsertFacadeOptions extends IDocsCodeInsertParagraphFacadeOptions {
  id?: string;
  startOffset?: number;
  endOffset?: number;
  offset?: number;
  segmentId?: string;
  code?: string;
  text?: string;
  language?: string;
}

export interface IDocsCodeFindQuery {
  blockId?: string;
  text?: string;
  language?: string;
  segmentId?: string;
}

export interface IDocsColumnInsertFacadeOptions {
  columnGroupId?: string;
  columnIds?: string[];
  offset?: number;
  gap?: number;
  widthRatios?: number[];
}

export interface IDocsColumnFindQuery {
  columnGroupId?: string;
  text?: string;
}

export interface IDocsListInsertParagraphFacadeOptions {
  listId?: string;
  listType?: PresetListType | string;
  nestingLevel?: number;
}

export interface IDocsListInsertFacadeOptions extends IDocsListInsertParagraphFacadeOptions {
  startOffset?: number;
  endOffset?: number;
  segmentId?: string;
}

export interface IDocsListFindQuery {
  listId?: string;
  text?: string;
  nestingLevel?: number;
  isOrdered?: boolean;
  isUnordered?: boolean;
}

export interface IDocsTableFindQuery {
  tableId?: string;
  text?: string;
  headerText?: string;
  titleText?: string;
}

export interface IDocFormulaCreateFacadeOptions {
  id?: string;
  numberFormat?: IDocFormulaNumberFormat | string;
  externalReferences?: IDocFormulaExternalReference[];
  variables?: Record<string, unknown>;
}

export interface IDocFormulaInsertFacadeOptions extends IDocFormulaCreateFacadeOptions {
  formula: string;
  startOffset: number;
  endOffset?: number;
}

export interface IDocsLatexCreateFacadeOptions {
  id?: string;
  kind?: 'inline' | 'display';
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
}

export interface IDocsLatexFindQuery {
  rangeId?: string;
  latex?: string;
}

export interface IDocShapeCreateInput {
  id?: string;
  shapeType?: ShapeTypeEnum | string;
  name?: string;
  description?: string;
  isConnector?: boolean;
  adjustValues?: Record<string, number>;
  connectorData?: IDocConnectorData;
  placement?: {
    wrappingStyle?: number | string;
    anchor?: {
      paragraphId?: string;
      segmentId?: string;
      position?: DocShapeAnchorPosition | string;
      offset?: number;
    };
    position?: {
      horizontalOffset?: number;
      verticalOffset?: number;
    };
  };
  transform?: {
    width?: number;
    height?: number;
    rotation?: number;
  };
  shapeData?: {
    text?: string;
    isConnector?: boolean;
    adjustValues?: Record<string, number>;
    connectorData?: IDocConnectorData;
    fill?: {
      fillType?: string | number;
      color?: string;
      opacity?: number;
    };
    stroke?: {
      lineStrokeType?: string | number;
      color?: string;
      width?: number;
      dashType?: string | number;
    };
  };
}

// ============================================================================
// Internal Shared Helpers
// ============================================================================

function getCommandServiceFromDoc(doc: FDocument): ICommandService {
  const anyDoc = doc as any;
  return (anyDoc._commandService as ICommandService) ?? anyDoc._injector.get(ICommandService);
}

function normalizeLatexInput(raw: string): string | null {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (!trimmed || trimmed.startsWith('$') || trimmed.endsWith('$')) {
    return null;
  }
  return trimmed;
}

function buildNormalizedNoteBody(
  rawBody?: IDocumentBody,
  fallbackText = ''
): IDocumentBody {
  if (rawBody && typeof rawBody.dataStream === 'string' && rawBody.dataStream.length >= 2) {
    const cloned = Tools.deepClone(rawBody);
    if (!cloned.dataStream.endsWith('\r\n')) {
      if (cloned.dataStream.endsWith('\r')) {
        cloned.dataStream += DataStreamTreeTokenType.SECTION_BREAK;
      } else {
        cloned.dataStream += `${DataStreamTreeTokenType.PARAGRAPH}${DataStreamTreeTokenType.SECTION_BREAK}`;
      }
    }
    const paras: NonNullable<IDocumentBody['paragraphs']> = [];
    const existingByPos = new Map(
      (cloned.paragraphs ?? []).map((p) => [p.startIndex, p])
    );
    for (let i = 0; i < cloned.dataStream.length; i++) {
      if (cloned.dataStream[i] === DataStreamTreeTokenType.PARAGRAPH) {
        const prev = existingByPos.get(i);
        paras.push({
          ...(prev ?? {}),
          startIndex: i,
          paragraphId: prev?.paragraphId || `p_note_${generateRandomId(5)}`,
        });
      }
    }
    cloned.paragraphs = paras;
    if (!cloned.sectionBreaks || cloned.sectionBreaks.length === 0) {
      cloned.sectionBreaks = [
        {
          startIndex: cloned.dataStream.length - 1,
          sectionId: `s_note_${generateRandomId(5)}`,
        },
      ];
    }
    return cloned;
  }

  const clean = fallbackText.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = clean.split('\n');
  let dataStream = '';
  const paragraphs: NonNullable<IDocumentBody['paragraphs']> = [];
  for (const ln of lines) {
    dataStream += ln;
    const pPos = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    paragraphs.push({
      startIndex: pPos,
      paragraphId: `p_note_${generateRandomId(5)}`,
    });
  }
  const sPos = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;
  return {
    dataStream,
    paragraphs,
    sectionBreaks: [{ startIndex: sPos, sectionId: `s_note_${generateRandomId(5)}` }],
  };
}

function insertFormulaRangeHelper(
  doc: FDocument,
  formulaRaw: string,
  startOffset: number,
  endOffset: number,
  options?: IDocFormulaCreateFacadeOptions
): FDocumentFormula | null {
  const docModel = doc.getDocumentDataModel();
  const injector = (doc as any)._injector;
  const commandService = getCommandServiceFromDoc(doc);
  ensureDocsExtCoreBootstrapped(injector);

  const trimmed = (formulaRaw ?? '').trim();
  if (!trimmed) return null;
  const body = docModel.getSnapshot().body;
  if (!body) return null;
  const maxOff = Math.max(0, body.dataStream.length - 2);
  if (
    startOffset < 0 ||
    endOffset < startOffset ||
    endOffset > maxOff
  ) {
    return null;
  }

  // Reject crossing paragraph/structural boundaries when replacing a non-empty span
  if (endOffset > startOffset) {
    const slice = body.dataStream.slice(startOffset, endOffset);
    if (/[\r\n\u0010-\u001F]/.test(slice)) {
      return null;
    }
  }

  // Build externalUnits mapping from `options.externalReferences` if provided
  const externalUnits: Record<string, any> = {};
  if (options?.externalReferences?.length) {
    for (const ref of options.externalReferences) {
      if (!ref.qualifier || !ref.sourceUnitId) return null;
      externalUnits[ref.qualifier] = ref.sourceUnitId;
    }
  }

  const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(injector, {
    ...(Object.keys(externalUnits).length > 0 ? { externalUnits } : {}),
    ...(options?.variables ? { variables: options.variables } : {}),
  });

  // Check if formula references an unbound `[Qualifier]`
  const bracketMatches = trimmed.matchAll(/\[([^\]]+)\]/g);
  for (const m of bracketMatches) {
    const qualifier = m[1]!;
    const hasBinding =
      externalUnits[qualifier] !== undefined ||
      mergedCtx?.externalUnits?.[qualifier] !== undefined ||
      mergedCtx?.externalUnits?.[qualifier.toLowerCase()] !== undefined;
    if (!hasBinding) {
      return null;
    }
  }

  // If replacing a non-empty range, delete the range text first so `InsertDocLiveFormulaCommand` inserts cleanly at `startOffset`
  if (endOffset > startOffset) {
    doc.deleteRange({ startOffset, endOffset, segmentId: '' });
  }

  const pattern =
    typeof options?.numberFormat === 'string'
      ? options.numberFormat
      : options?.numberFormat?.pattern;
  const formulaId = options?.id || `lfml_${generateRandomId(6)}`;
  let createdId = formulaId;
  const ok = commandService.syncExecuteCommand(InsertDocLiveFormulaCommand.id, {
    unitId: doc.getId(),
    expression: trimmed,
    options: {
      id: formulaId,
      offset: startOffset,
      ...(pattern ? { numberFormat: pattern } : {}),
      externalContext: mergedCtx,
    },
    onInserted: (entry: IDocInlineFormula) => {
      createdId = entry.id;
    },
  });
  if (!ok) return null;

  // Persist `externalReferences` if provided
  if (options?.externalReferences?.length) {
    const liveCr = docModel
      .getSnapshot()
      .body?.customRanges?.find((r) => r.rangeId === createdId);
    if (liveCr?.properties && (liveCr.properties as any).spec) {
      (liveCr.properties as any).spec.externalReferences = Tools.deepClone(
        options.externalReferences
      );
    }
  }

  return new FDocumentFormula(createdId, docModel, injector, commandService);
}

function insertLatexRangeHelper(
  doc: FDocument,
  latexRaw: string,
  startOffset: number,
  endOffset: number,
  segmentId = '',
  options?: IDocsLatexCreateFacadeOptions
): FDocumentLatex | null {
  const latex = normalizeLatexInput(latexRaw);
  if (!latex) return null;

  const docModel = doc.getDocumentDataModel();
  const injector = (doc as any)._injector;
  const commandService = getCommandServiceFromDoc(doc);
  ensureDocsExtCoreBootstrapped(injector);

  const seg = resolveSegmentContainer(docModel.getSnapshot(), segmentId);
  if (!seg) return null;
  const maxOff = Math.max(0, seg.body.dataStream.length - 2);
  if (startOffset < 0 || endOffset < startOffset || endOffset > maxOff) {
    return null;
  }
  if (endOffset > startOffset) {
    const slice = seg.body.dataStream.slice(startOffset, endOffset);
    if (/[\r\n\u0010-\u001F]/.test(slice)) {
      return null;
    }
  }

  const id = options?.id || `latex_${generateRandomId(6)}`;
  const displayMode =
    options?.displayMode !== undefined ? options.displayMode : options?.kind === 'display';

  if (!segmentId) {
    if (endOffset > startOffset) {
      doc.deleteRange({ startOffset, endOffset, segmentId: '' });
    }
    const ok = commandService.syncExecuteCommand(InsertDocLatexFormulaCommand.id, {
      unitId: doc.getId(),
      offset: startOffset,
      spec: {
        id,
        latex,
        displayMode,
        fontSize: options?.fontSize,
        color: options?.color,
      },
    });
    if (!ok) return null;
    return new FDocumentLatex(id, docModel, commandService, injector, '');
  }

  // Header/footer/note segment LaTeX insertion via customRange
  const { ok } = commitFacadeSnapshotMutation(docModel, commandService, injector, (snap) => {
    const targetSeg = resolveSegmentContainer(snap, segmentId);
    if (!targetSeg) return null;
    const spec = {
      id,
      latex,
      displayMode,
      fontSize: options?.fontSize,
      color: options?.color,
    };
    const spliced = spliceDocumentBodySpan(
      targetSeg.body,
      startOffset,
      endOffset - 1,
      latex
    );
    if (!spliced.customRanges) spliced.customRanges = [];
    spliced.customRanges.push({
      rangeId: id,
      rangeType: CustomRangeType.CUSTOM,
      startIndex: startOffset,
      endIndex: startOffset + latex.length - 1,
      wholeEntity: true,
      properties: {
        yudaoBlockKind: 'latexFormula',
        blockId: id,
        spec,
      },
    });
    spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex);
    writeSegmentBody(snap, segmentId, spliced);
    return { snapshot: snap, result: true };
  });
  if (!ok) return null;
  return new FDocumentLatex(id, docModel, commandService, injector, segmentId);
}

// ============================================================================
// 1. FDocument Pro Mixin
// ============================================================================

export class FDocumentProMixin extends FDocument {
  private _cmd(): ICommandService {
    return getCommandServiceFromDoc(this);
  }

  private _rootModel(): DocumentDataModel {
    return this.getDocumentDataModel('');
  }

  override save(): IDocumentData {
    const liveSnap = this._rootModel().getSnapshot();
    let baseSaved: IDocumentData;
    try {
      const parentSave = Object.getPrototypeOf(FDocumentProMixin.prototype)?.save;
      baseSaved =
        typeof parentSave === 'function' && parentSave !== this.save
          ? (parentSave.call(this) as IDocumentData)
          : Tools.deepClone(liveSnap);
    } catch {
      baseSaved = Tools.deepClone(liveSnap);
    }
    if (liveSnap.resources?.length) {
      const existingNames = new Set((baseSaved.resources ?? []).map((r) => r.name));
      const mergedResources = [...(baseSaved.resources ?? [])];
      for (const r of liveSnap.resources) {
        if (!existingNames.has(r.name)) {
          mergedResources.push(Tools.deepClone(r));
          existingNames.add(r.name);
        }
      }
      baseSaved.resources = mergedResources;
    }
    return baseSaved;
  }

  override asEnterpriseDoc(): FEnterpriseDoc {
    ensureDocsExtCoreBootstrapped(this._injector);
    return new FEnterpriseDoc(this._rootModel(), this._injector, this._cmd());
  }

  override getPermission(): CoreFDocumentPermission {
    ensureDocsExtCoreBootstrapped(this._injector);
    return new FDocumentPermission(
      this._rootModel(),
      this._injector,
      this._cmd()
    ) as unknown as CoreFDocumentPermission;
  }

  getDocumentPermission(): FDocumentPermission {
    ensureDocsExtCoreBootstrapped(this._injector);
    return new FDocumentPermission(this._rootModel(), this._injector, this._cmd());
  }

  override getObjectPermission(objectId: string): FDocumentObjectPermission {
    ensureDocsExtCoreBootstrapped(this._injector);
    return new FDocumentObjectPermission(objectId, this._rootModel(), this._injector, this._cmd());
  }

  override markAuthorityCitation(options: IDocMarkAuthorityCitationOptions): IDocAuthorityCitation {
    return this.asEnterpriseDoc().markAuthorityCitation(options);
  }

  override getAuthorityCitations(): IDocAuthorityCitation[] {
    return listDocAuthorityCitations(this._rootModel().getSnapshot());
  }

  override removeAuthorityCitation(id: string): boolean {
    ensureDocsExtCoreBootstrapped(this._injector);
    return this._cmd().syncExecuteCommand(RemoveDocAuthorityCitationCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  override insertTableOfAuthorities(options?: IDocInsertTableOfAuthoritiesOptions): boolean {
    ensureDocsExtCoreBootstrapped(this._injector);
    return this._cmd().syncExecuteCommand(InsertDocTableOfAuthoritiesCommand.id, {
      unitId: this.getId(),
      options,
    });
  }

  override updateTableOfAuthorities(): boolean {
    ensureDocsExtCoreBootstrapped(this._injector);
    return this._cmd().syncExecuteCommand(UpdateDocTableOfAuthoritiesCommand.id, {
      unitId: this.getId(),
    });
  }

  // ---- Selection (`@univerjs/docs-ui/facade` parity in headless & UI) ----

  override setSelection(startOffset: number, endOffset: number): void {
    try {
      const selService = this._injector.get(DocSelectionManagerService);
      const unitId = this.getId();
      const selParam = { unitId, subUnitId: unitId, segmentId: '' };
      selService.replaceDocRanges([{ startOffset, endOffset }], selParam as any);
      if (selService.getActiveTextRange()?.startOffset !== startOffset) {
        selService.__TEST_ONLY_setCurrentSelection(selParam);
        selService.__TEST_ONLY_add([
          {
            startOffset,
            endOffset,
            collapsed: startOffset === endOffset,
            isActive: true,
          } as any,
        ]);
      }
    } catch {
      // Headless environment without DocSelectionManagerService
    }
  }

  // ---- Callouts ----

  override insertCallout(
    paragraphOrOptions?: FDocumentParagraph | IDocsCalloutInsertFacadeOptions,
    maybeOptions?: IDocsCalloutInsertParagraphFacadeOptions
  ): FDocumentCallout | null {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const isPara = isParagraphFacade(paragraphOrOptions);
    const para = isPara ? (paragraphOrOptions as FDocumentParagraph) : undefined;
    const opts: IDocsCalloutInsertFacadeOptions = (
      isPara ? maybeOptions : paragraphOrOptions
    ) ?? {};

    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const wrapped = wrapParagraphSpanWithBlockRangeInSnapshot(snap, {
          blockType: DocumentBlockRangeType.CALLOUT,
          blockId: opts.blockId || opts.id,
          segmentId: para ? para.getSegmentId() : opts.segmentId,
          paragraphId: para ? para.getId() : undefined,
          startOffset: opts.startOffset ?? opts.offset,
          endOffset: opts.endOffset,
          initialText: opts.text,
          calloutConfig: {
            ...(opts.title !== undefined ? { icon: opts.title } : {}),
            ...(opts.config ?? {}),
          },
        });
        return wrapped ? { snapshot: wrapped.snapshot, result: wrapped.blockId } : null;
      }
    );
    if (!ok || !result) return null;
    return new FDocumentCallout(result, docModel, cmd, this._injector);
  }

  override getCallouts(): FDocumentCallout[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CALLOUT).map(
      (b) => new FDocumentCallout(b.blockId, docModel, cmd, this._injector)
    );
  }

  override getCallout(blockId: string): FDocumentCallout | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.CALLOUT
    ).find((b) => b.blockId === blockId);
    if (!hit) return null;
    return new FDocumentCallout(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override getCalloutAt(offset: number): FDocumentCallout | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.CALLOUT
    ).find((b) => !b.segmentId && offset >= b.startIndex && offset <= b.endIndex);
    if (!hit) return null;
    return new FDocumentCallout(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override findCallouts(query: string | IDocsCalloutFindQuery): FDocumentCallout[] {
    const q: IDocsCalloutFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CALLOUT)
      .filter((b) => {
        if (q.blockId !== undefined && b.blockId !== q.blockId) return false;
        if (q.segmentId !== undefined && b.segmentId !== q.segmentId) return false;
        if (q.text !== undefined && !b.text.includes(q.text)) return false;
        return true;
      })
      .map((b) => new FDocumentCallout(b.blockId, docModel, cmd, this._injector));
  }

  override findCalloutByText(text: string): FDocumentCallout | null {
    return this.findCallouts({ text })[0] ?? null;
  }

  // ---- Quotes ----

  override insertQuote(
    paragraphOrOptions?: FDocumentParagraph | IDocsQuoteInsertFacadeOptions,
    maybeOptions?: IDocsQuoteInsertParagraphFacadeOptions
  ): FDocumentQuote | null {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const isPara = isParagraphFacade(paragraphOrOptions);
    const para = isPara ? (paragraphOrOptions as FDocumentParagraph) : undefined;
    const opts: IDocsQuoteInsertFacadeOptions = (
      isPara ? maybeOptions : paragraphOrOptions
    ) ?? {};

    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const wrapped = wrapParagraphSpanWithBlockRangeInSnapshot(snap, {
          blockType: DocumentBlockRangeType.QUOTE,
          blockId: opts.blockId || opts.id,
          segmentId: para ? para.getSegmentId() : opts.segmentId,
          paragraphId: para ? para.getId() : undefined,
          startOffset: opts.startOffset ?? opts.offset,
          endOffset: opts.endOffset,
          initialText: opts.text,
          quoteStyle: {
            ...(opts.borderColor !== undefined ? { lineColor: opts.borderColor } : {}),
            ...(opts.style ?? {}),
          },
        });
        return wrapped ? { snapshot: wrapped.snapshot, result: wrapped.blockId } : null;
      }
    );
    if (!ok || !result) return null;
    return new FDocumentQuote(result, docModel, cmd, this._injector);
  }

  override getQuotes(): FDocumentQuote[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.QUOTE).map(
      (b) => new FDocumentQuote(b.blockId, docModel, cmd, this._injector)
    );
  }

  override getQuote(blockId: string): FDocumentQuote | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.QUOTE
    ).find((b) => b.blockId === blockId);
    if (!hit) return null;
    return new FDocumentQuote(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override getQuoteAt(offset: number): FDocumentQuote | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.QUOTE
    ).find((b) => !b.segmentId && offset >= b.startIndex && offset <= b.endIndex);
    if (!hit) return null;
    return new FDocumentQuote(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override findQuotes(query: string | IDocsQuoteFindQuery): FDocumentQuote[] {
    const q: IDocsQuoteFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.QUOTE)
      .filter((b) => {
        if (q.blockId !== undefined && b.blockId !== q.blockId) return false;
        if (q.segmentId !== undefined && b.segmentId !== q.segmentId) return false;
        if (q.text !== undefined && !b.text.includes(q.text)) return false;
        return true;
      })
      .map((b) => new FDocumentQuote(b.blockId, docModel, cmd, this._injector));
  }

  override findQuoteByText(text: string): FDocumentQuote | null {
    return this.findQuotes({ text })[0] ?? null;
  }

  // ---- Code Blocks ----

  override insertCode(
    paragraphOrOptions?: FDocumentParagraph | IDocsCodeInsertFacadeOptions,
    maybeOptions?: IDocsCodeInsertParagraphFacadeOptions
  ): FDocumentCode | null {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const isPara = isParagraphFacade(paragraphOrOptions);
    const para = isPara ? (paragraphOrOptions as FDocumentParagraph) : undefined;
    const opts: IDocsCodeInsertFacadeOptions = (
      isPara ? maybeOptions : paragraphOrOptions
    ) ?? {};

    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const wrapped = wrapParagraphSpanWithBlockRangeInSnapshot(snap, {
          blockType: DocumentBlockRangeType.CODE,
          blockId: opts.blockId || opts.id,
          segmentId: para ? para.getSegmentId() : opts.segmentId,
          paragraphId: para ? para.getId() : undefined,
          startOffset: opts.startOffset ?? opts.offset,
          endOffset: opts.endOffset,
          initialText: opts.code ?? opts.text,
          codeConfig: {
            ...(opts.language !== undefined ? { language: opts.language } : {}),
            ...(opts.config ?? {}),
          },
        });
        return wrapped ? { snapshot: wrapped.snapshot, result: wrapped.blockId } : null;
      }
    );
    if (!ok || !result) return null;
    return new FDocumentCode(result, docModel, cmd, this._injector);
  }

  override getCodes(): FDocumentCode[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CODE).map(
      (b) => new FDocumentCode(b.blockId, docModel, cmd, this._injector)
    );
  }

  override getCode(blockId: string): FDocumentCode | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.CODE
    ).find((b) => b.blockId === blockId);
    if (!hit) return null;
    return new FDocumentCode(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override getCodeAt(offset: number): FDocumentCode | null {
    const hit = listResolvedBlockEntities(
      this._rootModel().getSnapshot(),
      DocumentBlockRangeType.CODE
    ).find((b) => !b.segmentId && offset >= b.startIndex && offset <= b.endIndex);
    if (!hit) return null;
    return new FDocumentCode(hit.blockId, this._rootModel(), this._cmd(), this._injector);
  }

  override findCodes(query: string | IDocsCodeFindQuery): FDocumentCode[] {
    const q: IDocsCodeFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CODE)
      .filter((b) => {
        if (q.blockId !== undefined && b.blockId !== q.blockId) return false;
        if (q.segmentId !== undefined && b.segmentId !== q.segmentId) return false;
        if (q.text !== undefined && !b.text.includes(q.text)) return false;
        if (q.language !== undefined) {
          const fc = new FDocumentCode(b.blockId, docModel, cmd, this._injector);
          if (fc.getConfig().language !== q.language) return false;
        }
        return true;
      })
      .map((b) => new FDocumentCode(b.blockId, docModel, cmd, this._injector));
  }

  override findCodeByText(text: string): FDocumentCode | null {
    return this.findCodes({ text })[0] ?? null;
  }

  override exitCode(): boolean {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    let cursorOff: number | undefined;
    try {
      cursorOff = this._injector.get(DocSelectionManagerService).getActiveTextRange()?.startOffset;
    } catch {
      // Headless fallback
    }
    const codes = listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CODE).filter(
      (b) => !b.segmentId
    );
    const activeCode =
      typeof cursorOff === 'number'
        ? codes.find((b) => cursorOff >= b.startIndex && cursorOff <= b.endIndex)
        : codes[codes.length - 1];
    if (!activeCode) return false;

    const afterBlock = activeCode.endIndex + 1;
    const { ok } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        if (!snap.body) return null;
        const insAt = Math.min(afterBlock, Math.max(0, snap.body.dataStream.length - 1));
        snap.body = spliceMultiParagraphBodySpan(
          snap.body,
          insAt,
          insAt - 1,
          DataStreamTreeTokenType.PARAGRAPH
        );
        return { snapshot: snap, result: true, cursorOffset: insAt };
      }
    );
    if (ok) {
      this.setSelection(afterBlock, afterBlock);
    }
    return ok;
  }

  override cancelEmptyCodeParagraph(): boolean {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    let cursorOff: number | undefined;
    try {
      cursorOff = this._injector.get(DocSelectionManagerService).getActiveTextRange()?.startOffset;
    } catch {
      // Headless fallback
    }
    const codes = listResolvedBlockEntities(docModel.getSnapshot(), DocumentBlockRangeType.CODE).filter(
      (b) => !b.segmentId
    );
    const targetCode =
      (typeof cursorOff === 'number'
        ? codes.find((b) => cursorOff >= b.startIndex && cursorOff <= b.endIndex)
        : undefined) ?? codes.find((b) => b.text.trim() === '');
    if (!targetCode) return false;
    if (targetCode.text.trim() === '') {
      const codeFacade = new FDocumentCode(targetCode.blockId, docModel, cmd, this._injector);
      return codeFacade.unwrap();
    }
    return false;
  }

  // ---- Column Groups ----

  override insertColumnGroup(
    columnCount: number,
    options?: IDocsColumnInsertFacadeOptions
  ): FDocumentColumnGroup | null {
    if (this.isTraditional()) {
      throw new DocsColumnUnsupportedDocumentFlavorError();
    }
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const created = insertColumnGroupIntoBodySnapshot(snap, columnCount, options);
        return created ? { snapshot: created.snapshot, result: created.columnGroupId } : null;
      }
    );
    if (!ok || !result) return null;
    return new FDocumentColumnGroup(result, docModel, cmd, this._injector, this);
  }

  override getColumnGroups(): FDocumentColumnGroup[] {
    if (this.isTraditional()) return [];
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const groups = docModel.getSnapshot().body?.columnGroups ?? [];
    return groups.map(
      (g) => new FDocumentColumnGroup(g.columnGroupId, docModel, cmd, this._injector, this)
    );
  }

  override getColumnGroup(columnGroupId: string): FDocumentColumnGroup | null {
    if (this.isTraditional()) return null;
    const docModel = this._rootModel();
    const hit = docModel
      .getSnapshot()
      .body?.columnGroups?.find((g) => g.columnGroupId === columnGroupId);
    if (!hit) return null;
    return new FDocumentColumnGroup(hit.columnGroupId, docModel, this._cmd(), this._injector, this);
  }

  override getColumnGroupAt(offset: number): FDocumentColumnGroup | null {
    if (this.isTraditional()) return null;
    const docModel = this._rootModel();
    const hit = docModel
      .getSnapshot()
      .body?.columnGroups?.find((g) => offset >= g.startIndex && offset <= g.endIndex);
    if (!hit) return null;
    return new FDocumentColumnGroup(hit.columnGroupId, docModel, this._cmd(), this._injector, this);
  }

  override findColumnGroups(query: string | IDocsColumnFindQuery): FDocumentColumnGroup[] {
    if (this.isTraditional()) return [];
    const q: IDocsColumnFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    return this.getColumnGroups().filter((group) => {
      if (q.columnGroupId !== undefined && group.getId() !== q.columnGroupId) return false;
      if (q.text !== undefined) {
        const hasText = group.getColumns().some((col) => col.getText().includes(q.text!));
        if (!hasText) return false;
      }
      return true;
    });
  }

  override findColumnGroupByText(text: string): FDocumentColumnGroup | null {
    return this.findColumnGroups({ text })[0] ?? null;
  }

  override deleteColumnGroup(columnGroupId: string): boolean {
    if (this.isTraditional()) {
      throw new DocsColumnUnsupportedDocumentFlavorError();
    }
    const group = this.getColumnGroup(columnGroupId);
    if (!group) return false;
    return group.remove();
  }

  // ---- Lists ----

  override insertList(
    paragraphOrOptions?: FDocumentParagraph | IDocsListInsertFacadeOptions,
    maybeOptions?: IDocsListInsertParagraphFacadeOptions
  ): FDocumentList | null {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const isPara = isParagraphFacade(paragraphOrOptions);
    const para = isPara ? (paragraphOrOptions as FDocumentParagraph) : undefined;
    const opts: IDocsListInsertFacadeOptions = (
      isPara ? maybeOptions : paragraphOrOptions
    ) ?? {};
    const segmentId = para ? para.getSegmentId() : (opts.segmentId ?? '');

    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const created = applyListToParagraphsInSnapshot(snap, {
          segmentId,
          paragraphId: para ? para.getId() : undefined,
          startOffset: opts.startOffset,
          endOffset: opts.endOffset,
          listId: opts.listId,
          listType: opts.listType ?? PresetListType.BULLET_LIST,
          nestingLevel: opts.nestingLevel,
        });
        return created ? { snapshot: created.snapshot, result: created.listId } : null;
      }
    );
    if (!ok || !result) return null;
    return new FDocumentList(result, segmentId, docModel, cmd, this._injector);
  }

  override setBullet(
    paragraph: FDocumentParagraph,
    options?: Omit<IDocsListInsertParagraphFacadeOptions, 'listType'>
  ): FDocumentList | null {
    return this.insertList(paragraph, {
      ...(options ?? {}),
      listType: PresetListType.BULLET_LIST,
    });
  }

  override setOrderedList(
    paragraph: FDocumentParagraph,
    options?: Omit<IDocsListInsertParagraphFacadeOptions, 'listType'>
  ): FDocumentList | null {
    return this.insertList(paragraph, {
      ...(options ?? {}),
      listType: PresetListType.ORDER_LIST,
    });
  }

  override getLists(segmentId = ''): FDocumentList[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const items = resolveSegmentListItems(docModel.getSnapshot(), segmentId);
    const seen = new Set<string>();
    const out: FDocumentList[] = [];
    for (const item of items) {
      if (seen.has(item.listId)) continue;
      seen.add(item.listId);
      out.push(new FDocumentList(item.listId, segmentId, docModel, cmd, this._injector));
    }
    return out;
  }

  override getList(listId: string, segmentId = ''): FDocumentList | null {
    const docModel = this._rootModel();
    const items = resolveSegmentListItems(docModel.getSnapshot(), segmentId);
    if (!items.some((i) => i.listId === listId)) return null;
    return new FDocumentList(listId, segmentId, docModel, this._cmd(), this._injector);
  }

  override getListItems(segmentId = ''): FDocumentListItem[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return resolveSegmentListItems(docModel.getSnapshot(), segmentId).map(
      (i) =>
        new FDocumentListItem(
          i.paragraphStartIndex,
          segmentId,
          docModel,
          cmd,
          this._injector,
          i.paragraphId
        )
    );
  }

  override getListItem(paragraphStartIndex: number, segmentId = ''): FDocumentListItem | null {
    const docModel = this._rootModel();
    const hit = resolveSegmentListItems(docModel.getSnapshot(), segmentId).find(
      (i) => i.paragraphStartIndex === paragraphStartIndex || i.startOffset === paragraphStartIndex
    );
    if (!hit) return null;
    return new FDocumentListItem(
      hit.paragraphStartIndex,
      segmentId,
      docModel,
      this._cmd(),
      this._injector,
      hit.paragraphId
    );
  }

  override getListItemAt(offset: number, segmentId = ''): FDocumentListItem | null {
    const docModel = this._rootModel();
    const hit = resolveSegmentListItems(docModel.getSnapshot(), segmentId).find(
      (i) => offset >= i.startOffset && offset <= i.paragraphStartIndex
    );
    if (!hit) return null;
    return new FDocumentListItem(
      hit.paragraphStartIndex,
      segmentId,
      docModel,
      this._cmd(),
      this._injector,
      hit.paragraphId
    );
  }

  override findListItems(
    query: string | IDocsListFindQuery,
    segmentId = ''
  ): FDocumentListItem[] {
    const q: IDocsListFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return resolveSegmentListItems(docModel.getSnapshot(), segmentId)
      .filter((i) => {
        if (q.listId !== undefined && i.listId !== q.listId) return false;
        if (q.nestingLevel !== undefined && i.nestingLevel !== q.nestingLevel) return false;
        if (q.isOrdered !== undefined && i.isOrdered !== q.isOrdered) return false;
        if (q.isUnordered !== undefined && i.isUnordered !== q.isUnordered) return false;
        if (q.text !== undefined && !i.text.includes(q.text)) return false;
        return true;
      })
      .map(
        (i) =>
          new FDocumentListItem(
            i.paragraphStartIndex,
            segmentId,
            docModel,
            cmd,
            this._injector,
            i.paragraphId
          )
      );
  }

  override findListItemByText(text: string, segmentId = ''): FDocumentListItem | null {
    return this.findListItems({ text }, segmentId)[0] ?? null;
  }

  override describeListItems(segmentId = ''): IDocsListItemInfo[] {
    return Tools.deepClone(resolveSegmentListItems(this._rootModel().getSnapshot(), segmentId));
  }

  override setListGlyphType(
    listIdOrParagraphId: string,
    glyphType: ListGlyphType | string,
    segmentId = ''
  ): boolean {
    const mappedGlyph: ListGlyphType =
      typeof glyphType === 'number'
        ? glyphType
        : glyphType === 'upperLetter'
          ? ListGlyphType.UPPER_LETTER
          : glyphType === 'lowerLetter'
            ? ListGlyphType.LOWER_LETTER
            : glyphType === 'upperRoman'
              ? ListGlyphType.UPPER_ROMAN
              : glyphType === 'lowerRoman'
                ? ListGlyphType.LOWER_ROMAN
                : glyphType === 'decimal'
                  ? ListGlyphType.DECIMAL
                  : ListGlyphType.BULLET;

    const directList = this.getList(listIdOrParagraphId, segmentId);
    if (directList) {
      return directList.setGlyphType(mappedGlyph);
    }
    const items = resolveSegmentListItems(this._rootModel().getSnapshot(), segmentId);
    const byPara = items.find((i) => i.paragraphId === listIdOrParagraphId);
    if (!byPara) return false;
    const itemFacade = new FDocumentListItem(
      byPara.paragraphStartIndex,
      segmentId,
      this._rootModel(),
      this._cmd(),
      this._injector,
      byPara.paragraphId
    );
    return itemFacade.setGlyphType(mappedGlyph, { mode: DocsListSelectionMode.Item });
  }

  override setListLevel(
    paragraphIdOrOffset: string | number,
    nestingLevel: number,
    segmentId = ''
  ): boolean {
    const docModel = this._rootModel();
    const items = resolveSegmentListItems(docModel.getSnapshot(), segmentId);
    const hit =
      typeof paragraphIdOrOffset === 'string'
        ? items.find((i) => i.paragraphId === paragraphIdOrOffset)
        : items.find(
            (i) => paragraphIdOrOffset >= i.startOffset && paragraphIdOrOffset <= i.paragraphStartIndex
          );
    if (!hit) return false;
    const clamped = Math.max(0, Math.min(8, Math.floor(nestingLevel)));
    const { ok } = commitFacadeSnapshotMutation(
      docModel,
      this._cmd(),
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, segmentId);
        if (!seg) return null;
        const body = Tools.deepClone(seg.body);
        body.paragraphs = (body.paragraphs ?? []).map((p) =>
          p.startIndex === hit.paragraphStartIndex && p.bullet
            ? { ...p, bullet: { ...p.bullet, nestingLevel: clamped } }
            : p
        );
        writeSegmentBody(snap, segmentId, body);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  // ---- Tables ----

  override insertTable(
    rows: number,
    columns: number,
    options?: IDocsTableInsertOptions
  ): FDocumentTable | null {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const segmentId = options?.segmentId ?? '';
    let activeOffset: number | undefined;
    try {
      activeOffset = this._injector.get(DocSelectionManagerService).getActiveTextRange()?.startOffset;
    } catch {
      // Headless fallback
    }

    const { ok, result } = commitFacadeSnapshotMutation(
      docModel,
      cmd,
      this._injector,
      (snap) => {
        const created = insertTableIntoSegmentSnapshot(
          snap,
          rows,
          columns,
          options,
          activeOffset
        );
        return created ? { snapshot: created.snapshot, result: created.tableId } : null;
      }
    );
    if (!ok || !result) return null;
    return this.getTable(result, segmentId);
  }

  override insertTableFromData(
    data: string[][],
    options?: IDocsTableInsertOptions
  ): FDocumentTable | null {
    if (!Array.isArray(data) || data.length === 0) return null;
    const rows = data.length;
    const cols = Math.max(1, ...data.map((r) => (Array.isArray(r) ? r.length : 0)));
    return this.insertTable(rows, cols, {
      ...(options ?? {}),
      values: data,
    });
  }

  override getTables(segmentId = ''): FDocumentTable[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const seg = resolveSegmentContainer(docModel.getSnapshot(), segmentId);
    if (!seg) return [];
    return (seg.body.tables ?? []).map(
      (t, idx) => new FDocumentTable(t.tableId, idx, docModel, cmd, this._injector, segmentId)
    );
  }

  override getTable(tableId: string, segmentId = ''): FDocumentTable | null {
    const docModel = this._rootModel();
    const seg = resolveSegmentContainer(docModel.getSnapshot(), segmentId);
    const idx = (seg?.body.tables ?? []).findIndex((t) => t.tableId === tableId);
    if (idx < 0) return null;
    return new FDocumentTable(tableId, idx, docModel, this._cmd(), this._injector, segmentId);
  }

  override getTableAt(index: number, segmentId = ''): FDocumentTable | null {
    const tables = this.getTables(segmentId);
    return index >= 0 && index < tables.length ? tables[index]! : null;
  }

  override getTableAtSelection(): FDocumentTable | null {
    const docModel = this._rootModel();
    const state = getActiveTableSelectionState(docModel);
    if (state) {
      return this.getTable(state.tableId, state.segmentId);
    }
    try {
      const activeRange = this._injector.get(DocSelectionManagerService).getActiveTextRange();
      if (activeRange && typeof activeRange.startOffset === 'number') {
        const segId = (activeRange as any).segmentId ?? '';
        const seg = resolveSegmentContainer(docModel.getSnapshot(), segId);
        const hitIdx = (seg?.body.tables ?? []).findIndex(
          (t) => activeRange.startOffset! >= t.startIndex && activeRange.startOffset! <= t.endIndex
        );
        if (hitIdx >= 0) {
          const hit = seg!.body.tables![hitIdx]!;
          return new FDocumentTable(
            hit.tableId,
            hitIdx,
            docModel,
            this._cmd(),
            this._injector,
            segId
          );
        }
      }
    } catch {
      // Headless fallback
    }
    return null;
  }

  override findTables(query: string | IDocsTableFindQuery, segmentId = ''): FDocumentTable[] {
    const q: IDocsTableFindQuery = typeof query === 'string' ? { text: query } : query ?? {};
    return this.getTables(segmentId).filter((tbl) => {
      if (q.tableId !== undefined && tbl.getId() !== q.tableId) return false;
      const rc = tbl.getRowCount();
      const cc = tbl.getColumnCount();
      if (q.text !== undefined) {
        let matched = false;
        for (let r = 0; r < rc && !matched; r++) {
          for (let c = 0; c < cc && !matched; c++) {
            if (tbl.getCellText(r, c).includes(q.text)) matched = true;
          }
        }
        if (!matched) return false;
      }
      if (q.titleText !== undefined) {
        if (!tbl.hasTitleRow() || !tbl.getCellText(0, 0).includes(q.titleText)) {
          return false;
        }
      }
      if (q.headerText !== undefined) {
        const hdrStart = tbl.hasTitleRow() ? 1 : 0;
        const hdrCount = Math.max(1, tbl.getHeaderRowCount());
        let hdrMatched = false;
        for (let r = hdrStart; r < Math.min(rc, hdrStart + hdrCount) && !hdrMatched; r++) {
          for (let c = 0; c < cc && !hdrMatched; c++) {
            if (tbl.getCellText(r, c).includes(q.headerText)) hdrMatched = true;
          }
        }
        if (!hdrMatched) return false;
      }
      return true;
    });
  }

  override findTableByText(text: string, segmentId = ''): FDocumentTable | null {
    return this.findTables({ text }, segmentId)[0] ?? null;
  }

  override deleteTable(tableId: string, segmentId = ''): boolean {
    const tbl = this.getTable(tableId, segmentId);
    if (!tbl) return false;
    return tbl.deleteTable();
  }

  // ---- Formulas (`FDocumentFormula`) ----

  override insertFormula(
    optionsOrFormula: IDocFormulaInsertFacadeOptions | string,
    startOffset = 0,
    endOffset?: number
  ): FDocumentFormula | null {
    if (typeof optionsOrFormula === 'string') {
      return insertFormulaRangeHelper(
        this,
        optionsOrFormula,
        startOffset,
        endOffset ?? startOffset
      );
    }
    const opts = optionsOrFormula;
    if (!opts || typeof opts.formula !== 'string') return null;
    const st = opts.startOffset ?? 0;
    const ed = opts.endOffset ?? st;
    return insertFormulaRangeHelper(this, opts.formula, st, ed, opts);
  }

  override getFormulas(): FDocumentFormula[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listDocInlineFormulas(docModel.getSnapshot()).map(
      (f) => new FDocumentFormula(f.id, docModel, this._injector, cmd)
    );
  }

  override getFormula(rangeId: string): FDocumentFormula | null {
    const docModel = this._rootModel();
    const hit = listDocInlineFormulas(docModel.getSnapshot()).find((f) => f.id === rangeId);
    if (!hit) return null;
    return new FDocumentFormula(hit.id, docModel, this._injector, this._cmd());
  }

  override getFormulaAt(offset: number): FDocumentFormula | null {
    const docModel = this._rootModel();
    const hit = listDocInlineFormulas(docModel.getSnapshot()).find(
      (f) => offset >= (f.startIndex ?? 0) && offset <= (f.endIndex ?? -1)
    );
    if (!hit) return null;
    return new FDocumentFormula(hit.id, docModel, this._injector, this._cmd());
  }

  override saveFormulaDisplayTextSnapshot(): IDocumentData {
    const detached = Tools.deepClone(this._rootModel().getSnapshot());
    if (detached.body) {
      const formulas = listDocInlineFormulas(detached).sort(
        (a, b) => (b.startIndex ?? 0) - (a.startIndex ?? 0)
      );
      let body = detached.body;
      for (const f of formulas) {
        const cr = (body.customRanges ?? []).find((r) => r.rangeId === f.id);
        if (!cr) continue;
        const cleanDisplay = (f.value ?? '').replace(/\uFFFC/g, '');
        body = spliceDocumentBodySpan(body, cr.startIndex, cr.endIndex, cleanDisplay);
        body.customRanges = (body.customRanges ?? []).filter((r) => r.rangeId !== f.id);
      }
      body.dataStream = body.dataStream.replace(/\uFFFC/g, '');
      detached.body = body;
    }
    if (detached.resources) {
      detached.resources = detached.resources.filter((r) => r.name !== 'DOCS_FORMULA_PLUGIN');
    }
    const meta = readDocTemplateMetadataFromSnapshot(detached);
    if (meta.inlineFormulas) {
      delete meta.inlineFormulas;
      writeDocTemplateMetadataToSnapshot(detached, meta);
    }
    return detached;
  }

  // ---- LaTeX Formulas (`FDocumentLatex`) ----

  override insertLatexFormula(
    specOrLatex: IDocInsertLatexFormulaSpec | string,
    offset?: number
  ): FDocumentLatex | null {
    const spec: IDocInsertLatexFormulaSpec =
      typeof specOrLatex === 'string' ? { latex: specOrLatex } : specOrLatex;
    if (!spec?.latex) return null;
    const body = this._rootModel().getSnapshot().body;
    const insOff =
      typeof offset === 'number' ? offset : Math.max(0, (body?.dataStream.length ?? 2) - 2);
    return insertLatexRangeHelper(this, spec.latex, insOff, insOff, '', {
      id: spec.id,
      displayMode: spec.displayMode,
      fontSize: spec.fontSize,
      color: spec.color,
    });
  }

  override insertLatexAtOffset(
    offset: number,
    latex: string,
    options?: IDocsLatexCreateFacadeOptions & { segmentId?: string }
  ): FDocumentLatex | null {
    return insertLatexRangeHelper(
      this,
      latex,
      offset,
      offset,
      options?.segmentId ?? '',
      options
    );
  }

  override insertLatexAtSelection(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    try {
      const sel = this._injector.get(DocSelectionManagerService).getActiveTextRange();
      if (!sel || typeof sel.startOffset !== 'number') return null;
      const st = sel.startOffset;
      const ed = typeof sel.endOffset === 'number' ? sel.endOffset : st;
      const segId = (sel as any).segmentId ?? '';
      return insertLatexRangeHelper(this, latex, st, ed, segId, options);
    } catch {
      return null;
    }
  }

  override getLatexFormulas(segmentId = ''): FDocumentLatex[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    const snap = docModel.getSnapshot();
    if (!segmentId) {
      const live = listLiveLatexFormulas(snap);
      return live.map((f) => new FDocumentLatex(f.id, docModel, cmd, this._injector, ''));
    }
    const seg = resolveSegmentContainer(snap, segmentId);
    if (!seg) return [];
    return (seg.body.customRanges ?? [])
      .filter((r) => (r.properties as any)?.yudaoBlockKind === 'latexFormula')
      .map((r) => new FDocumentLatex(r.rangeId, docModel, cmd, this._injector, segmentId));
  }

  override getLatexFormula(rangeId: string, segmentId = ''): FDocumentLatex | null {
    return this.getLatexFormulas(segmentId).find((f) => f.getId() === rangeId) ?? null;
  }

  override getLatexFormulaAt(offset: number, segmentId = ''): FDocumentLatex | null {
    return (
      this.getLatexFormulas(segmentId).find((f) => {
        const rng = f.getRange();
        return rng != null && offset >= rng.startOffset && offset < rng.endOffset;
      }) ?? null
    );
  }

  override findLatexFormulas(
    query: string | IDocsLatexFindQuery,
    segmentId = ''
  ): FDocumentLatex[] {
    const q: IDocsLatexFindQuery = typeof query === 'string' ? { latex: query } : query ?? {};
    return this.getLatexFormulas(segmentId).filter((f) => {
      if (q.rangeId !== undefined && f.getId() !== q.rangeId) return false;
      if (q.latex !== undefined && !f.getLatex().includes(q.latex)) return false;
      return true;
    });
  }

  override findLatexFormulaByText(latex: string, segmentId = ''): FDocumentLatex | null {
    return this.findLatexFormulas({ latex }, segmentId)[0] ?? null;
  }

  // ---- Footnotes & Endnotes ----

  private _insertNoteInternal(
    noteType: 'footnote' | 'endnote',
    offset: number,
    content?: Partial<Omit<IDocumentNote, 'noteId' | 'type'>> | string
  ): string | null {
    if (this.isModern()) return null;
    const docModel = this._rootModel();
    const body = docModel.getSnapshot().body;
    if (!body || !Number.isFinite(offset)) return null;
    const maxOff = Math.max(0, body.dataStream.length - 2);
    if (offset < 0 || offset > maxOff) return null;

    const noteContentObj =
      typeof content === 'string' ? { body: buildNormalizedNoteBody(undefined, content) } : content;
    const normalizedBody = buildNormalizedNoteBody(
      noteContentObj?.body,
      typeof content === 'string' ? content : ''
    );
    const plainText = stripStructuralControlChars(normalizedBody.dataStream).trim();
    const noteId = `${noteType === 'endnote' ? 'en' : 'fn'}_${generateRandomId(6)}`;

    const { ok } = commitFacadeSnapshotMutation(
      docModel,
      this._cmd(),
      this._injector,
      (snap) => {
        const inserted = insertDocNoteIntoSnapshot(snap, {
          noteType,
          text: plainText,
          offset: Math.floor(offset),
          id: noteId,
        });
        const nextSnap = inserted.snapshot;
        const notesBag = { ...(nextSnap.notes ?? {}) };
        const fullNote: IDocumentNote = {
          ...(noteContentObj ?? {}),
          noteId,
          type: noteType,
          body: Tools.deepClone(normalizedBody),
        };
        notesBag[noteId] = fullNote;
        nextSnap.notes = notesBag;

        if (fullNote.customMark) {
          const refRange = nextSnap.body?.customRanges?.find(
            (r: { properties?: Record<string, unknown> }) =>
              (r.properties as any)?.noteId === noteId
          );
          if (refRange && nextSnap.body) {
            nextSnap.body = spliceDocumentBodySpan(
              nextSnap.body,
              refRange.startIndex,
              refRange.endIndex,
              fullNote.customMark,
              {
                targetRangeId: refRange.rangeId,
                updatedRangeProperties: {
                  ...(refRange.properties ?? {}),
                  formattedMark: fullNote.customMark,
                },
                textStyle: {
                  fs: 9,
                  va: BaselineOffset.SUPERSCRIPT,
                  cl: { rgb: '#2C53F1' },
                },
              }
            );
          }
        } else {
          renumberDocNotesInPlace(nextSnap);
        }
        return { snapshot: nextSnap, result: noteId };
      }
    );
    return ok ? noteId : null;
  }

  override insertFootnote(
    offset: number,
    content?: Partial<Omit<IDocumentNote, 'noteId' | 'type'>> | string
  ): string | null {
    return this._insertNoteInternal('footnote', offset, content);
  }

  override insertEndnote(
    offset: number,
    content?: Partial<Omit<IDocumentNote, 'noteId' | 'type'>> | string
  ): string | null {
    return this._insertNoteInternal('endnote', offset, content);
  }

  private _getNotesByType(noteType: 'footnote' | 'endnote'): IDocumentNote[] {
    const snap = this._rootModel().getSnapshot();
    const targetRangeType =
      noteType === 'endnote' ? CustomRangeType.ENDNOTE : CustomRangeType.FOOTNOTE;
    const refs = [...(snap.body?.customRanges ?? [])]
      .filter((r) => r.rangeType === targetRangeType)
      .sort((a, b) => a.startIndex - b.startIndex);
    const notesBag = snap.notes ?? {};
    const out: IDocumentNote[] = [];

    for (const r of refs) {
      const nid = String((r.properties as any)?.noteId || r.rangeId);
      const stored = notesBag[nid];
      if (stored) {
        out.push(Tools.deepClone(stored));
      } else {
        const fallbackTxt = String((r.properties as any)?.noteText || '');
        out.push({
          noteId: nid,
          type: noteType,
          body: buildNormalizedNoteBody(undefined, fallbackTxt),
        });
      }
    }
    return out;
  }

  override getFootnotes(): IDocumentNote[] {
    return this._getNotesByType('footnote');
  }

  override getEndnotes(): IDocumentNote[] {
    return this._getNotesByType('endnote');
  }

  override deleteFootnote(noteId: string): boolean {
    if (!this.getFootnotes().some((n) => n.noteId === noteId)) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._rootModel(),
      this._cmd(),
      this._injector,
      (snap) => {
        const res = deleteDocNoteFromSnapshot(snap, noteId);
        return res.deleted ? { snapshot: res.snapshot, result: true } : null;
      }
    );
    return ok;
  }

  override deleteEndnote(noteId: string): boolean {
    if (!this.getEndnotes().some((n) => n.noteId === noteId)) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._rootModel(),
      this._cmd(),
      this._injector,
      (snap) => {
        const res = deleteDocNoteFromSnapshot(snap, noteId);
        return res.deleted ? { snapshot: res.snapshot, result: true } : null;
      }
    );
    return ok;
  }

  override getFootnoteSettings(sectionId?: string): IFootnoteSettings | undefined {
    const snap = this._rootModel().getSnapshot();
    if (sectionId) {
      const sec = snap.body?.sectionBreaks?.find((s) => s.sectionId === sectionId);
      const secProps = (sec as any)?.noteProperties?.footnote as IFootnoteSettings | undefined;
      return secProps ? Tools.deepClone(secProps) : undefined;
    }
    const docSettings = snap.noteSettings?.footnote;
    return docSettings ? Tools.deepClone(docSettings) : undefined;
  }

  override setFootnoteSettings(settings: IFootnoteSettings | null, sectionId?: string): boolean {
    const { ok } = commitFacadeSnapshotMutation(
      this._rootModel(),
      this._cmd(),
      this._injector,
      (snap) => {
        if (sectionId) {
          const sec = snap.body?.sectionBreaks?.find((s) => s.sectionId === sectionId);
          if (!sec) return null;
          const anySec = sec as Record<string, any>;
          if (settings === null) {
            if (anySec.noteProperties) {
              delete anySec.noteProperties.footnote;
            }
          } else {
            anySec.noteProperties = {
              ...(anySec.noteProperties ?? {}),
              footnote: Tools.deepClone(settings),
            };
          }
          return { snapshot: snap, result: true };
        }

        if (!snap.noteSettings) snap.noteSettings = {};
        if (settings === null) {
          delete snap.noteSettings.footnote;
        } else {
          snap.noteSettings.footnote = Tools.deepClone(settings);
        }

        // Sync exporter metadata (`YUDAO_DOCS_FOOTNOTES` / `meta.noteSettings`)
        const meta = readDocTemplateMetadataFromSnapshot(snap);
        const mappedRestart =
          settings?.restart === 'eachSect'
            ? 'eachSection'
            : settings?.restart === 'eachPage'
              ? 'eachPage'
              : 'continuous';
        const mappedFmt =
          settings?.numberFormat === 'lowerRoman'
            ? 'lowerRoman'
            : settings?.numberFormat === 'chicago' || settings?.numberFormat === 'circled'
              ? 'circled'
              : 'decimal';
        writeDocTemplateMetadataToSnapshot(snap, {
          ...meta,
          noteSettings: {
            ...(meta.noteSettings ?? {}),
            footnote: settings
              ? {
                  numberFormat: mappedFmt,
                  startAt: settings.startNumber ?? 1,
                  restartRule: mappedRestart,
                }
              : { numberFormat: 'decimal', startAt: 1, restartRule: 'continuous' },
          },
        });
        renumberDocNotesInPlace(snap);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  override getEndnoteSettings(sectionId?: string): IEndnoteSettings | undefined {
    const snap = this._rootModel().getSnapshot();
    if (sectionId) {
      const sec = snap.body?.sectionBreaks?.find((s) => s.sectionId === sectionId);
      const secProps = (sec as any)?.noteProperties?.endnote as IEndnoteSettings | undefined;
      return secProps ? Tools.deepClone(secProps) : undefined;
    }
    const docSettings = snap.noteSettings?.endnote;
    return docSettings ? Tools.deepClone(docSettings) : undefined;
  }

  override setEndnoteSettings(settings: IEndnoteSettings | null, sectionId?: string): boolean {
    const { ok } = commitFacadeSnapshotMutation(
      this._rootModel(),
      this._cmd(),
      this._injector,
      (snap) => {
        if (sectionId) {
          const sec = snap.body?.sectionBreaks?.find((s) => s.sectionId === sectionId);
          if (!sec) return null;
          const anySec = sec as Record<string, any>;
          if (settings === null) {
            if (anySec.noteProperties) {
              delete anySec.noteProperties.endnote;
            }
          } else {
            anySec.noteProperties = {
              ...(anySec.noteProperties ?? {}),
              endnote: Tools.deepClone(settings),
            };
          }
          return { snapshot: snap, result: true };
        }

        if (!snap.noteSettings) snap.noteSettings = {};
        if (settings === null) {
          delete snap.noteSettings.endnote;
        } else {
          snap.noteSettings.endnote = Tools.deepClone(settings);
        }

        const meta = readDocTemplateMetadataFromSnapshot(snap);
        const mappedRestart =
          settings?.restart === 'eachSect' ? 'eachSection' : 'continuous';
        const mappedFmt =
          settings?.numberFormat === 'lowerRoman' ? 'lowerRoman' : 'decimal';
        writeDocTemplateMetadataToSnapshot(snap, {
          ...meta,
          noteSettings: {
            ...(meta.noteSettings ?? {}),
            endnote: settings
              ? {
                  numberFormat: mappedFmt,
                  startAt: settings.startNumber ?? 1,
                  restartRule: mappedRestart,
                }
              : { numberFormat: 'decimal', startAt: 1, restartRule: 'continuous' },
          },
        });
        renumberDocNotesInPlace(snap);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  // ---- Shapes (`FShape` / `FConnectorShape`) ----

  override insertShape(input: IDocShapeCreateInput): FShape | FConnectorShape | null {
    if (!input) return null;
    ensureDocsExtCoreBootstrapped(this._injector);
    const docModel = this._rootModel();
    const cmd = this._cmd();

    const anchor = input.placement?.anchor;
    let insertOffset: number | undefined;
    if (anchor?.paragraphId) {
      const para = this.getParagraph(anchor.paragraphId, anchor.segmentId ?? '');
      if (!para) return null;
      const info = para.getInfo();
      if (anchor.position === DocShapeAnchorPosition.PARAGRAPH_END) {
        insertOffset = info.endOffset;
      } else if (anchor.position === DocShapeAnchorPosition.OFFSET && typeof anchor.offset === 'number') {
        insertOffset = Math.min(info.endOffset, info.startOffset + Math.max(0, anchor.offset));
      } else {
        insertOffset = info.startOffset;
      }
    }

    const rawType = String(input.shapeType ?? ShapeTypeEnum.Rect);
    const initAdjustValues = input.adjustValues ?? input.shapeData?.adjustValues;
    const initConnectorData = input.connectorData ?? input.shapeData?.connectorData;
    const isConnector = isConnectorShapeSpec(
      rawType,
      {
        isConnector: input.isConnector ?? input.shapeData?.isConnector,
        connectorData: initConnectorData,
      }
    );
    const id = input.id || `shape_${generateRandomId(6)}`;
    const spec: IDocEmbeddedShape = {
      id,
      presetShapeType: rawType,
      shape: isConnector
        ? 'line'
        : rawType.toLowerCase().includes('round')
          ? 'roundRect'
          : rawType.toLowerCase().includes('ellipse')
            ? 'ellipse'
            : rawType.toLowerCase().includes('diamond')
              ? 'diamond'
              : rawType.toLowerCase().includes('callout')
                ? 'calloutBox'
                : rawType.toLowerCase().includes('arrow')
                  ? 'arrowRight'
                  : 'rect',
      text: input.shapeData?.text,
      width: input.transform?.width ?? 180,
      height: input.transform?.height ?? 80,
      fillColor: input.shapeData?.fill?.color ?? '#EEF2FF',
      strokeColor: input.shapeData?.stroke?.color ?? '#2C53F1',
      strokeWidth: input.shapeData?.stroke?.width ?? 1.5,
      ...(isConnector ? { isConnector: true } : {}),
      ...(initAdjustValues ? { adjustValues: Tools.deepClone(initAdjustValues) } : {}),
      ...(initConnectorData
        ? {
            connectorData: Tools.deepClone(initConnectorData),
            ...(initConnectorData.startConnect !== undefined
              ? { startConnect: Tools.deepClone(initConnectorData.startConnect) }
              : {}),
            ...(initConnectorData.endConnect !== undefined
              ? { endConnect: Tools.deepClone(initConnectorData.endConnect) }
              : {}),
            ...(initConnectorData.startPoint
              ? { startPoint: Tools.deepClone(initConnectorData.startPoint) }
              : {}),
            ...(initConnectorData.endPoint
              ? { endPoint: Tools.deepClone(initConnectorData.endPoint) }
              : {}),
            ...(initConnectorData.startArrow
              ? { startArrow: Tools.deepClone(initConnectorData.startArrow) }
              : {}),
            ...(initConnectorData.endArrow
              ? { endArrow: Tools.deepClone(initConnectorData.endArrow) }
              : {}),
          }
        : {}),
    };

    const ok = cmd.syncExecuteCommand(InsertDocShapeCommand.id, {
      unitId: this.getId(),
      offset: insertOffset,
      spec,
    });
    if (!ok) return null;

    const shapeFacade = isConnector
      ? new FConnectorShape(id, docModel, cmd, this._injector)
      : new FShape(id, docModel, cmd, this._injector);

    const extra: Partial<IPersistedShapeExtra> = {
      shapeType: rawType,
      ...(isConnector ? { isConnector: true } : {}),
      ...(initAdjustValues ? { adjustValues: Tools.deepClone(initAdjustValues) } : {}),
      ...(initConnectorData ? { connectorData: Tools.deepClone(initConnectorData) } : {}),
      ...(input.name ? { name: input.name } : {}),
      ...(input.description ? { description: input.description } : {}),
      ...(input.transform?.rotation !== undefined ? { rotation: input.transform.rotation } : {}),
      ...(input.placement?.position?.horizontalOffset !== undefined
        ? { left: input.placement.position.horizontalOffset }
        : {}),
      ...(input.placement?.position?.verticalOffset !== undefined
        ? { top: input.placement.position.verticalOffset }
        : {}),
    };
    shapeFacade._patchExtra(extra);
    return shapeFacade;
  }

  override getShape(shapeId: string): FShape | FConnectorShape | null {
    const docModel = this._rootModel();
    const hit = listLiveDocShapes(docModel.getSnapshot()).find((s) => s.id === shapeId);
    if (!hit) return null;
    const extraMap = readJsonResourceMap<IPersistedShapeExtra>(
      docModel.getSnapshot(),
      'DOCS_SHAPE_EXTRA_PLUGIN'
    );
    const extra = extraMap[shapeId];
    const rawType = String(extra?.shapeType ?? hit.presetShapeType ?? hit.shape ?? hit.shapeType ?? '');
    const isConnector = isConnectorShapeSpec(rawType, hit, extra);
    return isConnector
      ? new FConnectorShape(shapeId, docModel, this._cmd(), this._injector)
      : new FShape(shapeId, docModel, this._cmd(), this._injector);
  }

  override getShapes(): Array<FShape | FConnectorShape> {
    const docModel = this._rootModel();
    return listLiveDocShapes(docModel.getSnapshot())
      .map((s) => this.getShape(s.id))
      .filter((x): x is FShape | FConnectorShape => x !== null);
  }

  // ---- Charts (`FDocumentChart` & `FDocumentChartBuilder`) ----

  override newChart<T extends ChartTypeString = ChartTypeString>(type?: T): FDocumentChartBuilder {
    return new FDocumentChartBuilder(type ?? ChartTypeString.Column);
  }

  override async insertChart(info: IDocumentChartInfo): Promise<FDocumentChart> {
    if (!info || !Array.isArray(info.labels) || !Array.isArray(info.series) || info.series.length === 0) {
      throw new Error('Invalid Document Chart info: data source and series are required.');
    }
    ensureDocsExtCoreBootstrapped(this._injector);
    const docModel = this._rootModel();
    const cmd = this._cmd();

    let offset: number | undefined;
    if (info.position) {
      if (
        info.position.kind === DocsChartInsertAnchorKind.BodyOffset &&
        typeof info.position.offset === 'number'
      ) {
        offset = info.position.offset;
      } else if (info.position.paragraphId) {
        const para = this.getParagraph(
          info.position.paragraphId,
          info.position.segmentId ?? ''
        );
        if (!para) {
          throw new Error(`Anchor paragraph ${info.position.paragraphId} not found.`);
        }
        offset =
          info.position.kind === DocsChartInsertAnchorKind.Paragraph
            ? para.getInfo().endOffset
            : para.getInfo().startOffset;
      }
    }

    const id = info.id || info.drawingId || `chart_${generateRandomId(6)}`;
    const mappedType: IDocEmbeddedChart['chartType'] =
      info.chartType === ChartTypeString.Bar
        ? 'bar'
        : info.chartType === ChartTypeString.Line
          ? 'line'
          : info.chartType === ChartTypeString.Area
            ? 'area'
            : info.chartType === ChartTypeString.Pie
              ? 'pie'
              : info.chartType === ChartTypeString.Donut ||
                  (info.chartType as string) === 'doughnut'
                ? 'doughnut'
                : info.chartType === ChartTypeString.Radar
                  ? 'radar'
                  : info.chartType === ChartTypeString.Scatter
                    ? 'scatter'
                    : 'column';

    const spec: IDocEmbeddedChart = {
      id,
      chartType: mappedType,
      title: info.title,
      labels: Tools.deepClone(info.labels),
      series: Tools.deepClone(info.series),
      width: info.width ?? 420,
      height: info.height ?? 240,
      showLegend: info.showLegend,
      ...( {
        subtitle: info.subtitle,
        theme: info.theme,
        source: info.source,
        layoutType: info.layoutType,
        left: info.left,
        top: info.top,
      } as any ),
    };

    const ok = cmd.syncExecuteCommand(InsertDocChartCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
    });
    if (!ok) {
      throw new Error('Failed to insert Document Chart.');
    }

    const fChart = new FDocumentChart(id, docModel, cmd, this._injector);
    if (typeof info.left === 'number' && typeof info.top === 'number') {
      fChart.setAbsolutePosition(info.left, info.top);
    }
    return fChart;
  }

  override getChart(chartIdOrDrawingId: string): FDocumentChart | null {
    const docModel = this._rootModel();
    const hit = listLiveDocCharts(docModel.getSnapshot()).find(
      (c) => c.id === chartIdOrDrawingId
    );
    if (!hit) return null;
    return new FDocumentChart(hit.id, docModel, this._cmd(), this._injector);
  }

  override getCharts(): FDocumentChart[] {
    const docModel = this._rootModel();
    const cmd = this._cmd();
    return listLiveDocCharts(docModel.getSnapshot()).map(
      (c) => new FDocumentChart(c.id, docModel, cmd, this._injector)
    );
  }
}

// ============================================================================
// 2. FDocumentParagraph Pro Mixin
// ============================================================================

export class FDocumentParagraphProMixin extends FDocumentParagraph {
  override appendFormula(
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null {
    if (this.getSegmentId() !== '') return null;
    try {
      const info = this.getInfo();
      return insertFormulaRangeHelper(
        this._document,
        formula,
        info.endOffset,
        info.endOffset,
        options
      );
    } catch {
      return null;
    }
  }

  override insertFormula(
    offset: number,
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null {
    if (this.getSegmentId() !== '' || !Number.isFinite(offset) || offset < 0) {
      return null;
    }
    try {
      const info = this.getInfo();
      const absOffset = info.startOffset + Math.floor(offset);
      if (absOffset > info.endOffset) return null;
      return insertFormulaRangeHelper(
        this._document,
        formula,
        absOffset,
        absOffset,
        options
      );
    } catch {
      return null;
    }
  }

  override appendLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    try {
      const info = this.getInfo();
      return insertLatexRangeHelper(
        this._document,
        latex,
        info.endOffset,
        info.endOffset,
        this.getSegmentId(),
        options
      );
    } catch {
      return null;
    }
  }

  override prependLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    try {
      const info = this.getInfo();
      return insertLatexRangeHelper(
        this._document,
        latex,
        info.startOffset,
        info.startOffset,
        this.getSegmentId(),
        options
      );
    } catch {
      return null;
    }
  }
}

// ============================================================================
// 3. FDocumentTextRange Pro Mixin
// ============================================================================

export class FDocumentTextRangeProMixin extends FDocumentTextRange {
  override replaceWithFormula(
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null {
    const range = this.getRange();
    if (range.segmentId && range.segmentId !== '') return null;
    return insertFormulaRangeHelper(
      this._document,
      formula,
      range.startOffset,
      range.endOffset,
      options
    );
  }

  override insertLatexBefore(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    const range = this.getRange();
    return insertLatexRangeHelper(
      this._document,
      latex,
      range.startOffset,
      range.startOffset,
      range.segmentId ?? '',
      options
    );
  }

  override insertLatexAfter(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    const range = this.getRange();
    return insertLatexRangeHelper(
      this._document,
      latex,
      range.endOffset,
      range.endOffset,
      range.segmentId ?? '',
      options
    );
  }

  override replaceWithLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null {
    const range = this.getRange();
    return insertLatexRangeHelper(
      this._document,
      latex,
      range.startOffset,
      range.endOffset,
      range.segmentId ?? '',
      options
    );
  }
}

FDocument.extend(FDocumentProMixin);

// Mix all non-conflicting `FEnterpriseDoc` convenience methods onto `FDocument.prototype`
// so `univerAPI.getActiveDocument()` exposes them directly while keeping `asEnterpriseDoc()` intact.
const enterpriseConvenienceMixinProto: Record<string, unknown> = {};
for (const methodName of Object.getOwnPropertyNames(FEnterpriseDoc.prototype)) {
  if (methodName === 'constructor' || methodName.startsWith('_')) continue;
  if (methodName in FDocument.prototype) continue;
  const descriptor = Object.getOwnPropertyDescriptor(FEnterpriseDoc.prototype, methodName);
  if (!descriptor || typeof descriptor.value !== 'function') continue;
  enterpriseConvenienceMixinProto[methodName] = function (this: FDocument, ...args: unknown[]) {
    const ent = this.asEnterpriseDoc();
    return (ent as unknown as Record<string, (...a: unknown[]) => unknown>)[methodName]!(...args);
  };
}
Object.assign(FDocument.prototype, enterpriseConvenienceMixinProto);

FDocumentParagraph.extend(FDocumentParagraphProMixin);
FDocumentTextRange.extend(FDocumentTextRangeProMixin);

export interface IFDocumentProMixinOwn {
  setSelection(startOffset: number, endOffset: number): void;
  asEnterpriseDoc(): FEnterpriseDoc;
  getObjectPermission(objectId: string): FDocumentObjectPermission;

  // Table of Authorities (`TA` / `TOA`)
  markAuthorityCitation(options: IDocMarkAuthorityCitationOptions): IDocAuthorityCitation;
  getAuthorityCitations(): IDocAuthorityCitation[];
  removeAuthorityCitation(id: string): boolean;
  insertTableOfAuthorities(options?: IDocInsertTableOfAuthoritiesOptions): boolean;
  updateTableOfAuthorities(): boolean;

  // Callout
  insertCallout(
    paragraph: FDocumentParagraph,
    options?: IDocsCalloutInsertParagraphFacadeOptions
  ): FDocumentCallout | null;
  insertCallout(options?: IDocsCalloutInsertFacadeOptions): FDocumentCallout | null;
  getCallout(blockId: string): FDocumentCallout | null;
  getCallouts(): FDocumentCallout[];
  getCalloutAt(offset: number): FDocumentCallout | null;
  findCallouts(query: string | IDocsCalloutFindQuery): FDocumentCallout[];
  findCalloutByText(text: string): FDocumentCallout | null;

  // Quote
  insertQuote(
    paragraph: FDocumentParagraph,
    options?: IDocsQuoteInsertParagraphFacadeOptions
  ): FDocumentQuote | null;
  insertQuote(options?: IDocsQuoteInsertFacadeOptions): FDocumentQuote | null;
  getQuote(blockId: string): FDocumentQuote | null;
  getQuotes(): FDocumentQuote[];
  getQuoteAt(offset: number): FDocumentQuote | null;
  findQuotes(query: string | IDocsQuoteFindQuery): FDocumentQuote[];
  findQuoteByText(text: string): FDocumentQuote | null;

  // Code
  insertCode(
    paragraph: FDocumentParagraph,
    options?: IDocsCodeInsertParagraphFacadeOptions
  ): FDocumentCode | null;
  insertCode(options?: IDocsCodeInsertFacadeOptions): FDocumentCode | null;
  getCode(blockId: string): FDocumentCode | null;
  getCodes(): FDocumentCode[];
  getCodeAt(offset: number): FDocumentCode | null;
  findCodes(query: string | IDocsCodeFindQuery): FDocumentCode[];
  findCodeByText(text: string): FDocumentCode | null;
  exitCode(): boolean;
  cancelEmptyCodeParagraph(): boolean;

  // Column Group
  insertColumnGroup(
    columnCount: number,
    options?: IDocsColumnInsertFacadeOptions
  ): FDocumentColumnGroup | null;
  getColumnGroup(columnGroupId: string): FDocumentColumnGroup | null;
  getColumnGroups(): FDocumentColumnGroup[];
  getColumnGroupAt(offset: number): FDocumentColumnGroup | null;
  findColumnGroups(query: string | IDocsColumnFindQuery): FDocumentColumnGroup[];
  findColumnGroupByText(text: string): FDocumentColumnGroup | null;
  deleteColumnGroup(columnGroupId: string): boolean;

  // List
  insertList(
    paragraph: FDocumentParagraph,
    options?: IDocsListInsertParagraphFacadeOptions
  ): FDocumentList | null;
  insertList(options?: IDocsListInsertFacadeOptions): FDocumentList | null;
  setBullet(
    paragraph: FDocumentParagraph,
    options?: Omit<IDocsListInsertParagraphFacadeOptions, 'listType'>
  ): FDocumentList | null;
  setOrderedList(
    paragraph: FDocumentParagraph,
    options?: Omit<IDocsListInsertParagraphFacadeOptions, 'listType'>
  ): FDocumentList | null;
  getLists(segmentId?: string): FDocumentList[];
  getList(listId: string, segmentId?: string): FDocumentList | null;
  getListItems(segmentId?: string): FDocumentListItem[];
  getListItem(paragraphStartIndex: number, segmentId?: string): FDocumentListItem | null;
  getListItemAt(offset: number, segmentId?: string): FDocumentListItem | null;
  findListItems(query: string | IDocsListFindQuery, segmentId?: string): FDocumentListItem[];
  findListItemByText(text: string, segmentId?: string): FDocumentListItem | null;
  describeListItems(segmentId?: string): IDocsListItemInfo[];
  setListGlyphType(
    listIdOrParagraphId: string,
    glyphType: ListGlyphType | string,
    segmentId?: string
  ): boolean;
  setListLevel(
    paragraphIdOrOffset: string | number,
    nestingLevel: number,
    segmentId?: string
  ): boolean;

  // Table
  insertTable(
    rows: number,
    columns: number,
    options?: IDocsTableInsertOptions
  ): FDocumentTable | null;
  insertTableFromData(
    data: string[][],
    options?: IDocsTableInsertOptions
  ): FDocumentTable | null;
  getTables(segmentId?: string): FDocumentTable[];
  getTable(tableId: string, segmentId?: string): FDocumentTable | null;
  getTableAt(index: number, segmentId?: string): FDocumentTable | null;
  getTableAtSelection(): FDocumentTable | null;
  findTables(query: string | IDocsTableFindQuery, segmentId?: string): FDocumentTable[];
  findTableByText(text: string, segmentId?: string): FDocumentTable | null;
  deleteTable(tableId: string, segmentId?: string): boolean;

  // Formula
  insertFormula(
    optionsOrFormula: IDocFormulaInsertFacadeOptions | string,
    startOffset?: number,
    endOffset?: number
  ): FDocumentFormula | null;
  getFormula(rangeId: string): FDocumentFormula | null;
  getFormulaAt(offset: number): FDocumentFormula | null;
  getFormulas(): FDocumentFormula[];
  saveFormulaDisplayTextSnapshot(): IDocumentData;

  // LaTeX
  insertLatexFormula(
    specOrLatex: IDocInsertLatexFormulaSpec | string,
    offset?: number
  ): FDocumentLatex | null;
  insertLatexAtOffset(
    offset: number,
    latex: string,
    options?: IDocsLatexCreateFacadeOptions & { segmentId?: string }
  ): FDocumentLatex | null;
  insertLatexAtSelection(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
  getLatexFormula(rangeId: string, segmentId?: string): FDocumentLatex | null;
  getLatexFormulas(segmentId?: string): FDocumentLatex[];
  getLatexFormulaAt(offset: number, segmentId?: string): FDocumentLatex | null;
  findLatexFormulas(
    query: string | IDocsLatexFindQuery,
    segmentId?: string
  ): FDocumentLatex[];
  findLatexFormulaByText(latex: string, segmentId?: string): FDocumentLatex | null;

  // Footnote & Endnote
  insertFootnote(
    offset: number,
    content?: Partial<Omit<IDocumentNote, 'noteId' | 'type'>> | string
  ): string | null;
  insertEndnote(
    offset: number,
    content?: Partial<Omit<IDocumentNote, 'noteId' | 'type'>> | string
  ): string | null;
  getFootnotes(): IDocumentNote[];
  getEndnotes(): IDocumentNote[];
  deleteFootnote(noteId: string): boolean;
  deleteEndnote(noteId: string): boolean;
  getFootnoteSettings(sectionId?: string): IFootnoteSettings | undefined;
  setFootnoteSettings(settings: IFootnoteSettings | null, sectionId?: string): boolean;
  getEndnoteSettings(sectionId?: string): IEndnoteSettings | undefined;
  setEndnoteSettings(settings: IEndnoteSettings | null, sectionId?: string): boolean;

  // Shape & Chart
  insertShape(input: IDocShapeCreateInput): FShape | FConnectorShape | null;
  getShape(shapeId: string): FShape | FConnectorShape | null;
  getShapes(): Array<FShape | FConnectorShape>;
  newChart<T extends ChartTypeString = ChartTypeString>(type?: T): FDocumentChartBuilder;
  insertChart(info: IDocumentChartInfo): Promise<FDocumentChart>;
  getChart(chartIdOrDrawingId: string): FDocumentChart | null;
  getCharts(): FDocumentChart[];
}

type ConflictingEnterpriseDocKeys =
  | keyof IFDocumentProMixinOwn
  | 'getId'
  | 'getTitle'
  | 'getPermission'
  | 'insertSectionBreak'
  | 'save'
  | 'appendText'
  | 'insertText'
  | 'replaceText'
  | 'getComments'
  | 'addComment'
  | 'replyComment'
  | 'resolveComment'
  | 'deleteComment';

export type IFDocumentProMixin = IFDocumentProMixinOwn &
  Pick<FEnterpriseDoc, Exclude<keyof FEnterpriseDoc, ConflictingEnterpriseDocKeys>>;

export interface IFDocumentParagraphProMixin {
  appendFormula(
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null;
  insertFormula(
    offset: number,
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null;
  appendLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
  prependLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
}

export interface IFDocumentTextRangeProMixin {
  replaceWithFormula(
    formula: string,
    options?: IDocFormulaCreateFacadeOptions
  ): FDocumentFormula | null;
  insertLatexBefore(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
  insertLatexAfter(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
  replaceWithLatex(
    latex: string,
    options?: IDocsLatexCreateFacadeOptions
  ): FDocumentLatex | null;
}

export type IFDocsPermissionProMixin = Omit<
  Pick<FDocumentPermission, keyof FDocumentPermission>,
  'setReadOnly'
>;

declare module '@univerjs/docs/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FDocument extends IFDocumentProMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FDocumentPermission extends IFDocsPermissionProMixin {
    setReadOnly(ro: boolean): boolean;
    getPoint(action: string | number): boolean;
    setPoint(action: string | number, value: boolean): Promise<void>;
  }
  // eslint-disable-next-line ts/naming-convention
  interface FDocumentParagraph extends IFDocumentParagraphProMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FDocumentTextRange extends IFDocumentTextRangeProMixin {}
}

export {
  FDocumentColumn,
  type IDocsCodeUpdateFacadeOptions,
};
