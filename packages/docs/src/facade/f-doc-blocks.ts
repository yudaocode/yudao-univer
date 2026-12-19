import {
  DocumentBlockRangeType,
  BooleanNumber,
  DataStreamTreeTokenType,
  DocumentFlavor,
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type ICustomColumnGroup,
  type IDocumentBody,
  type IDocumentData,
  Injector,
  type ITable,
  type ITableCellMargin,
  type ITableRowSize,
  type ITextStyle,
  type ListGlyphType,
  NumberUnitType,
  TableRowHeightRule,
  Tools,
} from '@univerjs/core';
import type {
  FDocument,
  FDocumentParagraph,
  FDocumentTextRange,
} from '@univerjs/docs/facade';
import { DocSelectionManagerService } from '@univerjs/docs';
import {
  AddDocCommentCommand,
  applyTextStyleToBodySpan,
  DeleteDocColumnGroupCommand,
  DeleteDocTableColumnCommand,
  DeleteDocTableRowCommand,
  type DocCalloutPreset,
  type DocEmbeddedChartType,
  type DocEmbeddedShapeKind,
  evaluateLiveDocFormula,
  formatExcelTextPattern,
  getColumnGroupConfigFromSnapshot,
  getDocTableCellProperties,
  type IDocCalloutBlock,
  type IDocColumnGroupConfig,
  type IDocColumnGroupOptions,
  type IDocCommentThread,
  type IDocEmbeddedChart,
  type IDocEmbeddedCodeBlockEntry,
  type IDocEmbeddedShape,
  type IDocInsertCalloutSpec,
  type IDocInsertQuoteSpec,
  type IDocLatexFormulaSpec,
  type IDocQuoteBlock,
  type IDocTableSummary,
  InsertDocTableColumnCommand,
  InsertDocTableRowCommand,
  listDocCallouts,
  listDocCodeBlocks,
  listDocCommentsFromSnapshot,
  listDocQuotes,
  listDocTables,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  parseTableRowsInStream,
  RemoveDocCalloutCommand,
  RemoveDocChartCommand,
  RemoveDocCodeBlockCommand,
  RemoveDocLatexFormulaCommand,
  RemoveDocQuoteCommand,
  RemoveDocShapeCommand,
  renderDocChartSvg,
  renderDocChartToSvgDataUri,
  renderLatexToSvg,
  SetDocTableCellFormulaCommand,
  SetDocTableRepeatHeaderCommand,
  SortDocTableCommand,
  spliceDocumentBodySpan,
  spliceMultiParagraphBodySpan,
  UpdateDocCalloutCommand,
  UpdateDocChartCommand,
  UpdateDocCodeBlockCommand,
  UpdateDocColumnGroupCommand,
  UpdateDocLatexFormulaCommand,
  UpdateDocQuoteCommand,
  UpdateDocShapeCommand,
} from '@yudaocode/univer-docs';
import {
  ChartTypeString,
  DashStyleType,
  DocsChartInsertAnchorKind,
  DocsChartLayoutType,
  type DocsColumnPositionEnum,
  DocsListSelectionMode,
  DocsTableBorderPreset,
  DocsTableColumnInsertPosition,
  DocsTableRowInsertPosition,
  DocsTableSelectionKind,
  DocsTableSortDirection,
  buildDocFormulaShapeResult,
  fireDocsProEvent,
  FormulaShapeResultStatus,
  type IFormulaShapeResult,
  type IShapeRef,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeTypeEnum,
} from './f-doc-enums';
import { mergeLiveUniverSheetsIntoExternalContext } from './f-doc-formula';
import type {
  IDocConnectorArrowSpec,
  IDocConnectorData,
  IDocConnectorEndpointBinding,
  IDocConnectorPoint,
  IDocShapeAdjustHandle,
  IDocShapeConnectionSite,
} from '../types/doc-sdt';
import {
  FDocumentObjectPermission,
  FDocumentPermission,
  isDocObjectLockedForEdit,
} from './f-doc-permission';
import {
  addColumnToGroupInSnapshot,
  applyBorderOptionsToCellRangeInSnapshot,
  BUILTIN_DEFAULT_CELL_MARGIN,
  commitFacadeSnapshotMutation,
  deleteColumnFromGroupInSnapshot,
  deleteDocTableColumnInSnapshot,
  deleteDocTableRowInSnapshot,
  deleteTableFromSegmentSnapshot,
  DocsColumnUnsupportedDocumentFlavorError,
  getCalloutConfigForBlock,
  getCodeConfigForBlock,
  getQuoteStyleForBlock,
  type IDocsBlockOffsetRange,
  type IDocsCalloutBorderStyle,
  type IDocsCalloutConfig,
  type IDocsCalloutInfo,
  type IDocsCalloutStyle,
  type IDocsCodeConfig,
  type IDocsCodeInfo,
  type IDocsColumnContentRange,
  type IDocsColumnDescription,
  type IDocsColumnGroupOffsetRange,
  type IDocsColumnOffsetRange,
  type IDocsListInfo,
  type IDocsListItemInfo,
  type IDocsListOperationOptions,
  type IDocsListStartNumberOptions,
  type IDocsQuoteInfo,
  type IDocsQuoteStyle,
  type IDocsTableBorderOptions,
  type IDocsTableCellContentRange,
  type IDocsTableCellRange,
  type IDocsTableColumnTypeConfig,
  type IDocsTableDescription,
  type IDocsTableInfo,
  type IDocsTableMetadata,
  type IDocsTableOffsetRange,
  type IDocsTableStyle,
  insertDocTableColumnInSnapshot,
  insertDocTableRowInSnapshot,
  listResolvedBlockEntities,
  mergeDocTableCellsInSnapshot,
  moveTableColumnsInSegmentSnapshot,
  moveTableRowsInSegmentSnapshot,
  moveTableToOffsetInSegmentSnapshot,
  mutateListItemsInSnapshot,
  parseColumnGroupOffsetRange,
  readJsonResourceMap,
  readTableExtraMeta,
  removeBlockEntityFromSnapshot,
  removeColumnGroupFromBodySnapshot,
  resolveSegmentContainer,
  resolveSegmentListItems,
  resolveTableHeaderRowCount,
  runTableSnapshotOperationOnSegment,
  setActiveTableSelectionState,
  setDocTableRepeatHeaderInSnapshot,
  sortDocTableByColumnInSnapshot,
  splitDocTableCellInSnapshot,
  stripStructuralControlChars,
  unwrapBlockEntityInSnapshot,
  updateCalloutConfigInSnapshot,
  updateCodeConfigInSnapshot,
  updateQuoteStyleInSnapshot,
  writeJsonResourceMap,
  writeSegmentBody,
  writeTableExtraMeta,
} from './f-doc-model-helpers';

export { DocsColumnUnsupportedDocumentFlavorError };

// ============================================================================
// 1. FDocumentCallout
// ============================================================================

export class FDocumentCallout {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector
  ) {}

  private _isReadOnlyLocked(): boolean {
    return isDocObjectLockedForEdit(
      this._docModel,
      this._commandService,
      this._injector,
      this._id
    );
  }

  private _resolveLegacy(): IDocCalloutBlock | undefined {
    return listDocCallouts(this._docModel.getSnapshot()).find((c) => c.id === this._id);
  }

  private _resolveEntity() {
    return listResolvedBlockEntities(this._docModel.getSnapshot(), DocumentBlockRangeType.CALLOUT).find(
      (b) => b.blockId === this._id
    );
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocCalloutBlock | null {
    const hit = this._resolveLegacy();
    if (hit) return Tools.deepClone(hit);
    const ent = this._resolveEntity();
    if (!ent) return null;
    const cfg = this.getConfig();
    return {
      id: this._id,
      preset: 'info',
      title: cfg.showIcon ? cfg.icon : '',
      text: ent.text,
      backgroundColor: cfg.backgroundColor,
      borderColor: cfg.borderColor,
      textColor: cfg.textColor || '#1B1C1F',
      startIndex: ent.startIndex,
      endIndex: ent.endIndex,
    };
  }

  getType(): DocCalloutPreset {
    return this._resolveLegacy()?.preset ?? 'info';
  }

  getTitle(): string {
    const leg = this._resolveLegacy();
    if (leg?.title !== undefined) return leg.title;
    const cfg = this.getConfig();
    return cfg.showIcon ? cfg.icon : '';
  }

  getText(): string {
    const ent = this._resolveEntity();
    if (ent) return ent.text;
    return this._resolveLegacy()?.text ?? '';
  }

  getRange(): IDocsBlockOffsetRange | null {
    const ent = this._resolveEntity();
    if (!ent) return null;
    return {
      startOffset: ent.startIndex,
      endOffset: ent.endIndex + 1,
      segmentId: ent.segmentId,
    };
  }

  getConfig(): IDocsCalloutConfig {
    return getCalloutConfigForBlock(this._docModel.getSnapshot(), this._id);
  }

  getStyle(): IDocsCalloutStyle {
    const cfg = this.getConfig();
    const ent = this._resolveEntity();
    let effectiveTextColor = cfg.textColor;
    if (!effectiveTextColor && ent) {
      const seg = resolveSegmentContainer(this._docModel.getSnapshot(), ent.segmentId);
      const run = seg?.body.textRuns?.find(
        (r) => r.ed > ent.startIndex && r.st <= ent.endIndex && r.ts?.cl?.rgb
      );
      if (run?.ts?.cl?.rgb) {
        effectiveTextColor = run.ts.cl.rgb;
      }
    }
    return {
      backgroundColor: cfg.backgroundColor,
      border: {
        color: cfg.borderColor,
        opacity: cfg.borderOpacity,
        style: cfg.borderStyle,
        width: cfg.borderWidth,
      },
      ...(effectiveTextColor ? { textColor: effectiveTextColor } : {}),
    };
  }

  describe(): IDocsCalloutInfo | null {
    const range = this.getRange();
    if (!range) return null;
    return {
      id: this._id,
      blockId: this._id,
      range,
      text: this.getText(),
      config: this.getConfig(),
      style: this.getStyle(),
    };
  }

  updateConfig(config: Partial<IDocsCalloutConfig>): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = updateCalloutConfigInSnapshot(snap, this._id, config);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setIcon(icon: string): boolean {
    return this.updateConfig({ icon, showIcon: true });
  }

  setIconVisible(showIcon: boolean): boolean {
    return this.updateConfig({ showIcon });
  }

  setBackgroundColor(backgroundColor: string): boolean {
    return this.updateConfig({ backgroundColor });
  }

  setBorder(border: Partial<IDocsCalloutBorderStyle>): boolean {
    return this.updateConfig({
      ...(border.color !== undefined ? { borderColor: border.color } : {}),
      ...(border.opacity !== undefined ? { borderOpacity: border.opacity } : {}),
      ...(border.style !== undefined ? { borderStyle: border.style } : {}),
      ...(border.width !== undefined ? { borderWidth: border.width } : {}),
    });
  }

  setTextColor(value: string): boolean {
    return this.updateConfig({ textColor: value });
  }

  resetTextColor(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = updateCalloutConfigInSnapshot(snap, this._id, {}, { resetTextColor: true });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  unwrap(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = unwrapBlockEntityInSnapshot(snap, this._id, DocumentBlockRangeType.CALLOUT);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  remove(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      const { ok } = commitFacadeSnapshotMutation(
        this._docModel,
        this._commandService,
        this._injector,
        (snap) => {
          const next = removeBlockEntityFromSnapshot(snap, this._id, DocumentBlockRangeType.CALLOUT);
          return next ? { snapshot: next, result: true } : null;
        }
      );
      return ok;
    }
    return this.delete();
  }

  setTitle(title: string): boolean {
    return this.update({ title });
  }

  update(patch: Partial<IDocInsertCalloutSpec>): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      return this.updateConfig({
        ...(patch.title !== undefined ? { icon: patch.title } : {}),
        ...(patch.backgroundColor !== undefined ? { backgroundColor: patch.backgroundColor } : {}),
        ...(patch.borderColor !== undefined ? { borderColor: patch.borderColor } : {}),
        ...(patch.textColor !== undefined ? { textColor: patch.textColor } : {}),
      });
    }
    return this._commandService.syncExecuteCommand(UpdateDocCalloutCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      return this.remove();
    }
    return this._commandService.syncExecuteCommand(RemoveDocCalloutCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

// ============================================================================
// 2. FDocumentQuote
// ============================================================================

export class FDocumentQuote {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector
  ) {}

  private _isReadOnlyLocked(): boolean {
    return isDocObjectLockedForEdit(
      this._docModel,
      this._commandService,
      this._injector,
      this._id
    );
  }

  private _resolveLegacy(): IDocQuoteBlock | undefined {
    return listDocQuotes(this._docModel.getSnapshot()).find((q) => q.id === this._id);
  }

  private _resolveEntity() {
    return listResolvedBlockEntities(this._docModel.getSnapshot(), DocumentBlockRangeType.QUOTE).find(
      (b) => b.blockId === this._id
    );
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocQuoteBlock | null {
    const hit = this._resolveLegacy();
    if (hit) return Tools.deepClone(hit);
    const ent = this._resolveEntity();
    if (!ent) return null;
    const style = this.getStyle();
    return {
      id: this._id,
      text: ent.text,
      borderColor: style.lineColor,
      startIndex: ent.startIndex,
      endIndex: ent.endIndex,
    };
  }

  getText(): string {
    const ent = this._resolveEntity();
    if (ent) return ent.text;
    return this._resolveLegacy()?.text ?? '';
  }

  getCitation(): string | undefined {
    return this._resolveLegacy()?.citation;
  }

  getRange(): IDocsBlockOffsetRange | null {
    const ent = this._resolveEntity();
    if (!ent) return null;
    return {
      startOffset: ent.startIndex,
      endOffset: ent.endIndex + 1,
      segmentId: ent.segmentId,
    };
  }

  getStyle(): IDocsQuoteStyle {
    return getQuoteStyleForBlock(this._docModel.getSnapshot(), this._id);
  }

  describe(): IDocsQuoteInfo | null {
    const range = this.getRange();
    if (!range) return null;
    return {
      id: this._id,
      blockId: this._id,
      range,
      text: this.getText(),
      style: this.getStyle(),
    };
  }

  setStyle(style: Partial<IDocsQuoteStyle>): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = updateQuoteStyleInSnapshot(snap, this._id, style);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setLineColor(lineColor: string): boolean {
    return this.setStyle({ lineColor });
  }

  setTextColor(textColor: string): boolean {
    return this.setStyle({ textColor });
  }

  unwrap(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = unwrapBlockEntityInSnapshot(snap, this._id, DocumentBlockRangeType.QUOTE);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  remove(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      const { ok } = commitFacadeSnapshotMutation(
        this._docModel,
        this._commandService,
        this._injector,
        (snap) => {
          const next = removeBlockEntityFromSnapshot(snap, this._id, DocumentBlockRangeType.QUOTE);
          return next ? { snapshot: next, result: true } : null;
        }
      );
      return ok;
    }
    return this.delete();
  }

  update(patch: Partial<IDocInsertQuoteSpec>): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange && patch.borderColor) {
      return this.setLineColor(patch.borderColor);
    }
    return this._commandService.syncExecuteCommand(UpdateDocQuoteCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      return this.remove();
    }
    return this._commandService.syncExecuteCommand(RemoveDocQuoteCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

// ============================================================================
// 3. FDocumentCode
// ============================================================================

export interface IDocsCodeUpdateFacadeOptions {
  config?: Partial<IDocsCodeConfig>;
  language?: string;
  lineNumbers?: boolean;
  wrap?: boolean;
  tabSize?: number;
}

export class FDocumentCode {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector
  ) {}

  private _isReadOnlyLocked(): boolean {
    return isDocObjectLockedForEdit(
      this._docModel,
      this._commandService,
      this._injector,
      this._id
    );
  }

  private _resolveLegacy(): IDocEmbeddedCodeBlockEntry | undefined {
    return listDocCodeBlocks(this._docModel.getSnapshot()).find((cb) => cb.id === this._id);
  }

  private _resolveEntity() {
    return listResolvedBlockEntities(this._docModel.getSnapshot(), DocumentBlockRangeType.CODE).find(
      (b) => b.blockId === this._id
    );
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocEmbeddedCodeBlockEntry | null {
    const hit = this._resolveLegacy();
    if (hit) return Tools.deepClone(hit);
    const ent = this._resolveEntity();
    if (!ent) return null;
    return {
      id: this._id,
      language: this.getConfig().language,
      code: ent.text,
      startIndex: ent.startIndex,
      endIndex: ent.endIndex + 1,
    };
  }

  getLanguage(): string {
    return this.getConfig().language;
  }

  getCode(): string {
    return this.getText();
  }

  getText(): string {
    const ent = this._resolveEntity();
    if (ent) return ent.text;
    return this._resolveLegacy()?.code ?? '';
  }

  getRange(): IDocsBlockOffsetRange | null {
    const ent = this._resolveEntity();
    if (!ent) return null;
    return {
      startOffset: ent.startIndex,
      endOffset: ent.endIndex + 1,
      segmentId: ent.segmentId,
    };
  }

  getConfig(): IDocsCodeConfig {
    return getCodeConfigForBlock(this._docModel.getSnapshot(), this._id);
  }

  describe(): IDocsCodeInfo | null {
    const range = this.getRange();
    if (!range) return null;
    return {
      id: this._id,
      blockId: this._id,
      range,
      text: this.getText(),
      config: this.getConfig(),
    };
  }

  updateConfig(options: IDocsCodeUpdateFacadeOptions): boolean {
    if (this._isReadOnlyLocked()) return false;
    const patch: Partial<IDocsCodeConfig> = {
      ...(options.config ?? {}),
      ...(options.language !== undefined ? { language: options.language } : {}),
      ...(options.lineNumbers !== undefined ? { lineNumbers: options.lineNumbers } : {}),
      ...(options.wrap !== undefined ? { wrap: options.wrap } : {}),
      ...(options.tabSize !== undefined ? { tabSize: options.tabSize } : {}),
    };
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = updateCodeConfigInSnapshot(snap, this._id, patch);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  unwrap(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = unwrapBlockEntityInSnapshot(snap, this._id, DocumentBlockRangeType.CODE);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  remove(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      const { ok } = commitFacadeSnapshotMutation(
        this._docModel,
        this._commandService,
        this._injector,
        (snap) => {
          const next = removeBlockEntityFromSnapshot(snap, this._id, DocumentBlockRangeType.CODE);
          return next ? { snapshot: next, result: true } : null;
        }
      );
      return ok;
    }
    return this.delete();
  }

  update(patch: { language?: string; code?: string }): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange && patch.code === undefined && patch.language !== undefined) {
      return this.updateConfig({ language: patch.language });
    }
    return this._commandService.syncExecuteCommand(UpdateDocCodeBlockCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      language: patch.language,
      code: patch.code,
    });
  }

  delete(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const ent = this._resolveEntity();
    if (ent?.isNativeBlockRange) {
      return this.remove();
    }
    return this._commandService.syncExecuteCommand(RemoveDocCodeBlockCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

// ============================================================================
// 4. FDocumentColumn & FDocumentColumnGroup
// ============================================================================

export class FDocumentColumn {
  constructor(
    private readonly _columnGroupId: string,
    private readonly _columnId: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector,
    private readonly _fDocument?: FDocument
  ) {}

  private _isTraditional(): boolean {
    return (
      this._docModel.getSnapshot().documentStyle?.documentFlavor === DocumentFlavor.TRADITIONAL
    );
  }

  private _assertModernWritable(): void {
    if (this._isTraditional()) {
      throw new DocsColumnUnsupportedDocumentFlavorError();
    }
  }

  private _resolveRange(): IDocsColumnOffsetRange | null {
    if (this._isTraditional()) return null;
    const body = this._docModel.getSnapshot().body;
    const cg = body?.columnGroups?.find((g) => g.columnGroupId === this._columnGroupId);
    if (!body || !cg) return null;
    const parsed = parseColumnGroupOffsetRange(body, cg);
    if (!parsed) return null;
    return parsed.columns.find((c) => c.columnId === this._columnId) ?? null;
  }

  getId(): string {
    return this._columnId;
  }

  getColumnGroupId(): string {
    return this._columnGroupId;
  }

  getIndex(): number {
    return this._resolveRange()?.columnIndex ?? -1;
  }

  getRange(): IDocsColumnOffsetRange | null {
    const r = this._resolveRange();
    return r ? Tools.deepClone(r) : null;
  }

  getContentRange(): IDocsColumnContentRange | null {
    const r = this._resolveRange();
    if (!r) return null;
    return {
      startOffset: r.contentStartOffset,
      endOffset: r.contentEndOffset,
      segmentId: '',
    };
  }

  getInsertOffset(): number | null {
    const r = this._resolveRange();
    if (!r) return null;
    return r.contentEndOffset;
  }

  getText(): string {
    const cr = this.getContentRange();
    if (!cr) return '';
    const stream = this._docModel.getSnapshot().body?.dataStream ?? '';
    return stripStructuralControlChars(stream.slice(cr.startOffset, cr.endOffset));
  }

  getTextRange(): FDocumentTextRange | null {
    const cr = this.getContentRange();
    if (!cr || !this._fDocument) return null;
    return this._fDocument.getTextRange(cr.startOffset, cr.endOffset, '');
  }

  getParagraphs(): FDocumentParagraph[] {
    const r = this._resolveRange();
    if (!r || !this._fDocument) return [];
    const body = this._docModel.getSnapshot().body;
    if (!body?.paragraphs) return [];
    const inCol = [...body.paragraphs]
      .filter((p) => p.startIndex >= r.startOffset && p.startIndex < r.endOffset)
      .sort((a, b) => a.startIndex - b.startIndex);
    const out: FDocumentParagraph[] = [];
    for (const p of inCol) {
      if (!p.paragraphId) continue;
      const fp = this._fDocument.getParagraph(p.paragraphId, '');
      if (fp) out.push(fp);
    }
    return out;
  }

  setText(text: string): boolean {
    this._assertModernWritable();
    const cr = this.getContentRange();
    if (!cr) return false;
    const normalized = (text ?? '').replace(/\r\n/g, '\r').replace(/\n/g, '\r');
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        if (!snap.body) return null;
        snap.body = spliceMultiParagraphBodySpan(
          snap.body,
          cr.startOffset,
          cr.endOffset - 1,
          normalized
        );
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setTextStyle(style: ITextStyle): boolean {
    this._assertModernWritable();
    const cr = this.getContentRange();
    if (!cr || cr.endOffset <= cr.startOffset) return false;
    if (this._fDocument) {
      return this._fDocument.getTextRange(cr.startOffset, cr.endOffset, '').setTextStyle(style);
    }
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        if (!snap.body) return null;
        snap.body = applyTextStyleToBodySpan(snap.body, cr.startOffset, cr.endOffset, style);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  insertParagraph(index: number, text = ''): FDocumentParagraph {
    this._assertModernWritable();
    const r = this._resolveRange();
    if (!r || !this._fDocument) {
      throw new Error(`Column ${this._columnId} not found.`);
    }
    const body = this._docModel.getSnapshot().body!;
    const colParas = [...(body.paragraphs ?? [])]
      .filter((p) => p.startIndex >= r.startOffset && p.startIndex < r.endOffset)
      .sort((a, b) => a.startIndex - b.startIndex);
    if (index < 0 || index > colParas.length) {
      throw new RangeError(`Column paragraph index ${index} out of bounds 0..${colParas.length}.`);
    }

    const cleanText = text.replace(/\r\n/g, ' ').replace(/[\r\n]/g, ' ');
    let insertAt: number;
    if (index === 0) {
      insertAt = r.contentStartOffset;
    } else if (index < colParas.length) {
      insertAt = colParas[index - 1]!.startIndex + 1;
    } else {
      // Appending after the last paragraph inside the column (before trailing `\n\u0014`)
      insertAt =
        colParas.length > 0 ? colParas[colParas.length - 1]!.startIndex + 1 : r.contentStartOffset;
    }

    const newParaId = `p_col_${generateRandomId(6)}`;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        if (!snap.body) return null;
        const chunk = `${cleanText}${DataStreamTreeTokenType.PARAGRAPH}`;
        const nextBody = spliceMultiParagraphBodySpan(snap.body, insertAt, insertAt - 1, chunk);
        const targetCr = insertAt + cleanText.length;
        nextBody.paragraphs = (nextBody.paragraphs ?? []).map((p) =>
          p.startIndex === targetCr ? { ...p, paragraphId: newParaId } : p
        );
        snap.body = nextBody;
        return { snapshot: snap, result: true };
      }
    );
    if (!ok) {
      throw new Error('Failed to insert paragraph into column.');
    }
    const created = this._fDocument.getParagraph(newParaId, '');
    if (!created) {
      throw new Error('Inserted column paragraph could not be resolved.');
    }
    return created;
  }

  appendParagraph(text = ''): FDocumentParagraph {
    const count = this.getParagraphs().length;
    return this.insertParagraph(count, text);
  }
}

export class FDocumentColumnGroup {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector,
    private readonly _fDocument?: FDocument
  ) {}

  private _isTraditional(): boolean {
    return (
      this._docModel.getSnapshot().documentStyle?.documentFlavor === DocumentFlavor.TRADITIONAL
    );
  }

  private _assertModernWritable(): void {
    if (this._isTraditional()) {
      throw new DocsColumnUnsupportedDocumentFlavorError();
    }
  }

  private _resolveNativeGroup(): ICustomColumnGroup | undefined {
    if (this._isTraditional()) return undefined;
    return this._docModel
      .getSnapshot()
      .body?.columnGroups?.find((g) => g.columnGroupId === this._id);
  }

  private _resolveLegacy(): IDocColumnGroupConfig | undefined {
    return getColumnGroupConfigFromSnapshot(this._docModel.getSnapshot());
  }

  getId(): string {
    return this._id;
  }

  getConfig(): ICustomColumnGroup | undefined {
    const cg = this._resolveNativeGroup();
    return cg ? Tools.deepClone(cg) : undefined;
  }

  getData(): IDocColumnGroupConfig | null {
    const cg = this._resolveNativeGroup();
    if (cg) {
      const cols = cg.columns ?? [];
      const rawGap = typeof cg.gap === 'number' ? cg.gap : (cg.gap?.v ?? 24);
      return {
        columnCount: Math.min(5, Math.max(2, cols.length)) as 2 | 3 | 4 | 5,
        widthRatios: cols.map((c) => c.widthRatio),
        gapPt: rawGap,
        separatorLine: false,
        equalWidth: cols.every((c) => c.widthRatio === cols[0]?.widthRatio),
      };
    }
    const cfg = this._resolveLegacy();
    return cfg ? Tools.deepClone(cfg) : null;
  }

  getColumnCount(): number {
    if (this._isTraditional()) return 0;
    const cg = this._resolveNativeGroup();
    if (cg) return (cg.columns ?? []).length;
    return this._resolveLegacy()?.columnCount ?? 0;
  }

  getRange(): IDocsColumnGroupOffsetRange | null {
    const cg = this._resolveNativeGroup();
    if (!cg) return null;
    return parseColumnGroupOffsetRange(this._docModel.getSnapshot().body, cg);
  }

  getWidthRatios(): number[] {
    const cg = this._resolveNativeGroup();
    if (cg) return (cg.columns ?? []).map((c) => c.widthRatio);
    return [...(this._resolveLegacy()?.widthRatios ?? [])];
  }

  getColumns(): FDocumentColumn[] {
    const cg = this._resolveNativeGroup();
    if (!cg) return [];
    return (cg.columns ?? []).map(
      (c) =>
        new FDocumentColumn(
          this._id,
          c.columnId,
          this._docModel,
          this._commandService,
          this._injector,
          this._fDocument
        )
    );
  }

  getColumn(indexOrId: number | string): FDocumentColumn | null {
    const cg = this._resolveNativeGroup();
    if (!cg) return null;
    const cols = cg.columns ?? [];
    const colSpec =
      typeof indexOrId === 'number'
        ? cols[indexOrId]
        : cols.find((c) => c.columnId === indexOrId);
    if (!colSpec) return null;
    return new FDocumentColumn(
      this._id,
      colSpec.columnId,
      this._docModel,
      this._commandService,
      this._injector,
      this._fDocument
    );
  }

  getParagraphs(): FDocumentParagraph[] {
    return this.getColumns().flatMap((col) => col.getParagraphs());
  }

  describe(): IDocsColumnDescription {
    const cg = this._resolveNativeGroup();
    const cgCols = cg?.columns ?? [];
    const cols = this.getColumns();
    const rawGap = typeof cg?.gap === 'number' ? cg.gap : (cg?.gap?.v ?? 24);
    return {
      id: this._id,
      columnGroupId: this._id,
      columnCount: cgCols.length,
      gap: rawGap,
      widthRatios: this.getWidthRatios(),
      range: this.getRange(),
      columns: cols.map((col, idx) => ({
        id: col.getId(),
        index: idx,
        widthRatio: cgCols[idx]?.widthRatio ?? 1,
        text: col.getText(),
      })),
    };
  }

  addColumn(
    targetColumnId: string,
    position: DocsColumnPositionEnum | 'left' | 'right',
    columnId?: string
  ): FDocumentColumn | null {
    this._assertModernWritable();
    const { ok, result } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const added = addColumnToGroupInSnapshot(
          snap,
          this._id,
          targetColumnId,
          position,
          columnId
        );
        return added ? { snapshot: added.snapshot, result: added.columnId } : null;
      }
    );
    if (!ok || !result) return null;
    return this.getColumn(result);
  }

  deleteColumn(columnId: string): boolean {
    this._assertModernWritable();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = deleteColumnFromGroupInSnapshot(snap, this._id, columnId);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setWidthRatios(widthRatios: number[]): boolean {
    this._assertModernWritable();
    const cg = this._resolveNativeGroup();
    if (!cg) {
      return this.update({ widthRatios });
    }
    if (
      !Array.isArray(widthRatios) ||
      widthRatios.length !== (cg.columns ?? []).length ||
      widthRatios.some((r) => !Number.isFinite(r) || r <= 0)
    ) {
      return false;
    }
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const target = snap.body?.columnGroups?.find((g) => g.columnGroupId === this._id);
        if (!target) return null;
        target.columns = (target.columns ?? []).map((c, idx) => ({
          ...c,
          widthRatio: widthRatios[idx]!,
        }));
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  remove(): boolean {
    this._assertModernWritable();
    const cg = this._resolveNativeGroup();
    if (cg) {
      const { ok } = commitFacadeSnapshotMutation(
        this._docModel,
        this._commandService,
        this._injector,
        (snap) => {
          const next = removeColumnGroupFromBodySnapshot(snap, this._id);
          return next ? { snapshot: next, result: true } : null;
        }
      );
      return ok;
    }
    return this.delete();
  }

  update(options: Partial<IDocColumnGroupConfig> & IDocColumnGroupOptions): boolean {
    const cg = this._resolveNativeGroup();
    if (cg && options.widthRatios) {
      return this.setWidthRatios(options.widthRatios);
    }
    return this._commandService.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
      unitId: this._docModel.getUnitId(),
      patch: options,
    });
  }

  delete(): boolean {
    if (this._resolveNativeGroup()) {
      return this.remove();
    }
    return this._commandService.syncExecuteCommand(DeleteDocColumnGroupCommand.id, {
      unitId: this._docModel.getUnitId(),
    });
  }
}

// ============================================================================
// 5. FDocumentList & FDocumentListItem
// ============================================================================

export class FDocumentListItem {
  constructor(
    private readonly _paragraphStartIndex: number,
    private readonly _segmentId: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector,
    private readonly _paragraphId?: string
  ) {}

  private _resolve(): IDocsListItemInfo | null {
    const items = resolveSegmentListItems(this._docModel.getSnapshot(), this._segmentId);
    if (this._paragraphId) {
      const byId = items.find((i) => i.paragraphId === this._paragraphId);
      if (byId) return byId;
    }
    return items.find((i) => i.paragraphStartIndex === this._paragraphStartIndex) ?? null;
  }

  getParagraphStartIndex(): number {
    return this._resolve()?.paragraphStartIndex ?? this._paragraphStartIndex;
  }

  getSegmentId(): string {
    return this._segmentId;
  }

  getText(): string {
    return this._resolve()?.text ?? '';
  }

  describe(): IDocsListItemInfo | null {
    const info = this._resolve();
    return info ? Tools.deepClone(info) : null;
  }

  isOrdered(): boolean {
    return Boolean(this._resolve()?.isOrdered);
  }

  isUnordered(): boolean {
    const info = this._resolve();
    return info ? info.isUnordered : false;
  }

  promote(options?: IDocsListOperationOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'promote' },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  demote(options?: IDocsListOperationOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'demote' },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  continueNumbering(): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: DocsListSelectionMode.Item,
          action: { kind: 'continueNumbering' },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  select(mode: DocsListSelectionMode | 'list' | 'level' | 'item' = DocsListSelectionMode.Item): boolean {
    const info = this._resolve();
    if (!info) return false;
    const allItems = resolveSegmentListItems(this._docModel.getSnapshot(), this._segmentId).filter(
      (i) => i.listId === info.listId
    );
    const modeStr = String(mode);
    const matched =
      modeStr === DocsListSelectionMode.Item
        ? [info]
        : modeStr === DocsListSelectionMode.Level
          ? allItems.filter((i) => i.nestingLevel === info.nestingLevel)
          : allItems;
    if (matched.length === 0) return false;
    const startOffset = matched[0]!.startOffset;
    const endOffset = matched[matched.length - 1]!.endOffset;

    if (this._injector) {
      try {
        const selService = this._injector.get(DocSelectionManagerService);
        const selParam = {
          unitId: this._docModel.getUnitId(),
          subUnitId: this._segmentId || this._docModel.getUnitId(),
          segmentId: this._segmentId,
        };
        selService.replaceDocRanges([{ startOffset, endOffset }], selParam as any);
      } catch {
        // Headless fallback
      }
    }
    return true;
  }

  setGlyphType(glyphType: ListGlyphType, options?: IDocsListOperationOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'glyphType', glyphType },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setGlyphSymbol(symbol: string, options?: IDocsListOperationOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'glyphSymbol', symbol },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setPrefixSuffix(prefix: string, suffix: string, options?: IDocsListOperationOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'prefixSuffix', prefix, suffix },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setStartNumber(startNumber: number, options?: IDocsListStartNumberOptions): boolean {
    const info = this._resolve();
    if (!info) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = mutateListItemsInSnapshot(snap, {
          segmentId: this._segmentId,
          listId: info.listId,
          anchorParagraphStartIndex: info.paragraphStartIndex,
          anchorLevel: info.nestingLevel,
          mode: options?.mode ?? DocsListSelectionMode.List,
          action: { kind: 'startNumber', startNumber },
        });
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }
}

export class FDocumentList {
  constructor(
    private readonly _listId: string,
    private readonly _segmentId: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector
  ) {}

  private _resolveItems(): IDocsListItemInfo[] {
    return resolveSegmentListItems(this._docModel.getSnapshot(), this._segmentId).filter(
      (i) => i.listId === this._listId
    );
  }

  getId(): string {
    return this._listId;
  }

  getSegmentId(): string {
    return this._segmentId;
  }

  getItems(): FDocumentListItem[] {
    return this._resolveItems().map(
      (item) =>
        new FDocumentListItem(
          item.paragraphStartIndex,
          this._segmentId,
          this._docModel,
          this._commandService,
          this._injector,
          item.paragraphId
        )
    );
  }

  hasOrderedItems(): boolean {
    return this._resolveItems().some((i) => i.isOrdered);
  }

  hasUnorderedItems(): boolean {
    return this._resolveItems().some((i) => i.isUnordered);
  }

  isMixed(): boolean {
    return this.hasOrderedItems() && this.hasUnorderedItems();
  }

  describe(): IDocsListInfo {
    const items = this._resolveItems();
    const hasOrdered = items.some((i) => i.isOrdered);
    const hasUnordered = items.some((i) => i.isUnordered);
    return {
      id: this._listId,
      listId: this._listId,
      segmentId: this._segmentId,
      itemCount: items.length,
      hasOrderedItems: hasOrdered,
      hasUnorderedItems: hasUnordered,
      isMixed: hasOrdered && hasUnordered,
      items: Tools.deepClone(items),
    };
  }

  promote(): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.promote({ mode: DocsListSelectionMode.List });
  }

  demote(): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.demote({ mode: DocsListSelectionMode.List });
  }

  setGlyphType(glyphType: ListGlyphType): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.setGlyphType(glyphType, { mode: DocsListSelectionMode.List });
  }

  setGlyphSymbol(symbol: string): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.setGlyphSymbol(symbol, { mode: DocsListSelectionMode.List });
  }

  setPrefixSuffix(prefix: string, suffix: string): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.setPrefixSuffix(prefix, suffix, { mode: DocsListSelectionMode.List });
  }

  setStartNumber(startNumber: number): boolean {
    const first = this.getItems()[0];
    if (!first) return false;
    return first.setStartNumber(startNumber, { mode: DocsListSelectionMode.List });
  }
}

// ============================================================================
// 6. FDocumentTableCell & FDocumentTable
// ============================================================================

export class FDocumentTableCell {
  constructor(
    private readonly _table: FDocumentTable,
    private readonly _row: number,
    private readonly _col: number,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  getRow(): number {
    return this._row;
  }

  getRowIndex(): number {
    return this._row;
  }

  getColumn(): number {
    return this._col;
  }

  getColumnIndex(): number {
    return this._col;
  }

  getTable(): FDocumentTable {
    return this._table;
  }

  getContentRange(): IDocsTableCellContentRange | null {
    return this._table.getCellContentRange(this._row, this._col);
  }

  getInsertOffset(): number | null {
    return this._table.getCellInsertOffset(this._row, this._col);
  }

  getText(): string {
    return this._table.getCellText(this._row, this._col);
  }

  setText(text: string): boolean {
    return this._table.setCellText(this._row, this._col, text);
  }

  setBackgroundColor(color: string): boolean {
    return this._table.setCellBackground(
      {
        startRow: this._row,
        endRow: this._row,
        startColumn: this._col,
        endColumn: this._col,
      },
      color
    );
  }

  setBorder(border: IDocsTableBorderOptions): boolean {
    return this._table.setBorder(
      {
        startRow: this._row,
        endRow: this._row,
        startColumn: this._col,
        endColumn: this._col,
      },
      border
    );
  }

  getMargin(): ITableCellMargin | null {
    return this._table.getCellMargin(this._row, this._col);
  }

  getMarginOverride(): ITableCellMargin | null {
    return this._table.getCellMarginOverride(this._row, this._col);
  }

  setMargin(margin: ITableCellMargin): boolean {
    return this._table.setCellMargin(
      {
        startRow: this._row,
        endRow: this._row,
        startColumn: this._col,
        endColumn: this._col,
      },
      margin
    );
  }

  clearMarginOverride(): boolean {
    return this._table.setCellMargin(
      {
        startRow: this._row,
        endRow: this._row,
        startColumn: this._col,
        endColumn: this._col,
      },
      null
    );
  }

  mergeTo(rowSpan: number, columnSpan: number): boolean {
    if (rowSpan < 1 || columnSpan < 1) return false;
    return this._table.mergeCells({
      startRow: this._row,
      endRow: this._row + Math.floor(rowSpan) - 1,
      startColumn: this._col,
      endColumn: this._col + Math.floor(columnSpan) - 1,
    });
  }

  unmerge(): boolean {
    return this._table.unmergeCells({
      startRow: this._row,
      endRow: this._row,
      startColumn: this._col,
      endColumn: this._col,
    });
  }

  getFormula(): string | undefined {
    const snap = this._docModel.getSnapshot();
    const tableId = this._table.getId();
    const fromProps = getDocTableCellProperties(snap, tableId, this._row, this._col)?.formula;
    if (fromProps) {
      return fromProps;
    }

    const seg = resolveSegmentContainer(snap, this._table.getSegmentId());
    const body = seg?.body;
    const tblRef =
      body?.tables?.find((t) => t.tableId === tableId) ??
      body?.tables?.[this._table.getTableIndex()];
    if (!body || !tblRef) return undefined;

    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    const cellSpan = parsedRows[this._row]?.cells?.[this._col];
    if (!cellSpan) return undefined;

    for (const cr of body.customRanges ?? []) {
      if (cr.startIndex >= cellSpan.contentStart && cr.endIndex < cellSpan.textEndExclusive) {
        const props = cr.properties as Record<string, unknown> | undefined;
        if (props?.yudaoBlockKind === 'tableFormulaField') {
          const rawFormula = String(
            props.yudaoTableFormula ?? props.fieldInstr ?? ''
          ).trim();
          if (rawFormula) {
            return rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
          }
        }
      }
    }
    return undefined;
  }

  setFormula(expr: string): boolean {
    if (this._table._isReadOnlyLocked()) return false;
    const targetTable = this._table.getId() || this._table.getTableIndex();
    return this._commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndexOrId: targetTable,
      rowIndex: this._row,
      colIndex: this._col,
      formula: expr,
    });
  }
}

export class FDocumentTable {
  constructor(
    private readonly _tableId: string,
    private readonly _fallbackIndex: number,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector,
    private readonly _segmentId = ''
  ) {}

  /** @internal */
  _isReadOnlyLocked(): boolean {
    const id = this.getId();
    return isDocObjectLockedForEdit(this._docModel, this._commandService, this._injector, id);
  }

  private _resolveSegmentTable(): {
    index: number;
    tableId: string;
    startIndex: number;
    endIndex: number;
    body: IDocumentBody;
    source?: ITable;
    parsedRows: ReturnType<typeof parseTableRowsInStream>;
  } | null {
    const snap = this._docModel.getSnapshot();
    const seg = resolveSegmentContainer(snap, this._segmentId);
    if (!seg) return null;
    const tables = seg.body.tables ?? [];
    let idx = this._tableId ? tables.findIndex((t) => t.tableId === this._tableId) : -1;
    if (idx < 0 && this._fallbackIndex >= 0 && this._fallbackIndex < tables.length && !this._tableId) {
      idx = this._fallbackIndex;
    } else if (idx < 0 && !this._segmentId && this._fallbackIndex >= 0 && tables[this._fallbackIndex] && !this._tableId) {
      idx = this._fallbackIndex;
    }
    if (idx < 0) return null;
    const tblRef = tables[idx]!;
    const parsedRows = parseTableRowsInStream(
      seg.body.dataStream,
      tblRef.startIndex,
      tblRef.endIndex
    );
    const source = seg.getTableSource()[tblRef.tableId];
    return {
      index: idx,
      tableId: tblRef.tableId,
      startIndex: tblRef.startIndex,
      endIndex: tblRef.endIndex,
      body: seg.body,
      source,
      parsedRows,
    };
  }

  getId(): string {
    return this._resolveSegmentTable()?.tableId ?? this._tableId;
  }

  getSegmentId(): string {
    return this._segmentId;
  }

  getTableIndex(): number {
    return this._resolveSegmentTable()?.index ?? this._fallbackIndex;
  }

  getData(): IDocTableSummary | null {
    if (!this._segmentId) {
      const tables = listDocTables(this._docModel.getSnapshot());
      const byId = this._tableId ? tables.find((t) => t.tableId === this._tableId) : undefined;
      const resolved = byId ?? (!this._tableId ? tables[this._fallbackIndex] : undefined);
      if (resolved) return Tools.deepClone(resolved);
    }
    const segTbl = this._resolveSegmentTable();
    if (!segTbl) return null;
    const rowCount = segTbl.parsedRows.length;
    const colCount = segTbl.parsedRows[0]?.cells.length ?? 0;
    const hdrCount = this.getHeaderRowCount();
    return {
      tableId: segTbl.tableId,
      rowCount,
      colCount,
      repeatHeaderRow: hdrCount > 0,
      headerRowCount: hdrCount,
      startIndex: segTbl.startIndex,
      endIndex: segTbl.endIndex,
      rows: segTbl.parsedRows.map((r, rIdx) => ({
        rowIndex: rIdx,
        cellTexts: r.cells.map((c) => stripStructuralControlChars(c.rawText)),
      })),
    };
  }

  getSource(): ITable | undefined {
    const resolved = this._resolveSegmentTable();
    return resolved?.source ? Tools.deepClone(resolved.source) : undefined;
  }

  getRowCount(): number {
    return this._resolveSegmentTable()?.parsedRows.length ?? 0;
  }

  getColumnCount(): number {
    return this._resolveSegmentTable()?.parsedRows[0]?.cells.length ?? 0;
  }

  getHeaderRowCount(): number {
    const resolved = this._resolveSegmentTable();
    if (!resolved) return 0;
    const extra = readTableExtraMeta(this._docModel.getSnapshot(), resolved.tableId);
    if (typeof extra.headerRowCount === 'number') {
      return extra.headerRowCount;
    }
    if (!this._segmentId) {
      return resolveTableHeaderRowCount(this._docModel.getSnapshot(), resolved.tableId);
    }
    let count = 0;
    for (const r of resolved.source?.tableRows ?? []) {
      if (r.repeatHeaderRow === BooleanNumber.TRUE) count++;
      else break;
    }
    return count;
  }

  hasTitleRow(): boolean {
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const extra = readTableExtraMeta(this._docModel.getSnapshot(), resolved.tableId);
    return Boolean(extra.hasTitleRow);
  }

  getMetadata(): IDocsTableMetadata | undefined {
    const resolved = this._resolveSegmentTable();
    if (!resolved) return undefined;
    const extra = readTableExtraMeta(this._docModel.getSnapshot(), resolved.tableId);
    return {
      headerRowCount: this.getHeaderRowCount(),
      hasTitleRow: Boolean(extra.hasTitleRow),
      columnTypes: Tools.deepClone(extra.columnTypes ?? {}),
    };
  }

  getInfo(): IDocsTableInfo {
    const resolved = this._resolveSegmentTable();
    const id = resolved?.tableId ?? this._tableId;
    return {
      id,
      tableId: id,
      segmentId: this._segmentId,
      rowCount: this.getRowCount(),
      columnCount: this.getColumnCount(),
      headerRowCount: this.getHeaderRowCount(),
      hasTitleRow: this.hasTitleRow(),
      metadata: this.getMetadata() ?? {
        headerRowCount: 0,
        hasTitleRow: false,
        columnTypes: {},
      },
      source: this.getSource() ?? ({ tableId: id, tableRows: [], tableColumns: [] } as any),
    };
  }

  describe(): IDocsTableDescription {
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    const sampleRows: string[][] = [];
    for (let r = 0; r < Math.min(rowCount, 5); r++) {
      const rowCells: string[] = [];
      for (let c = 0; c < colCount; c++) {
        rowCells.push(this.getCellText(r, c));
      }
      sampleRows.push(rowCells);
    }
    const id = this.getId();
    return {
      id,
      tableId: id,
      segmentId: this._segmentId,
      rowCount,
      columnCount: colCount,
      headerRowCount: this.getHeaderRowCount(),
      hasTitleRow: this.hasTitleRow(),
      sampleRows,
    };
  }

  getRange(): IDocsTableOffsetRange | null {
    const resolved = this._resolveSegmentTable();
    if (!resolved) return null;
    const endExclusive =
      resolved.body.dataStream[resolved.endIndex] === DataStreamTreeTokenType.TABLE_END
        ? resolved.endIndex + 1
        : resolved.endIndex;
    return {
      tableId: resolved.tableId,
      segmentId: this._segmentId,
      startOffset: resolved.startIndex,
      endOffset: endExclusive,
      rows: resolved.parsedRows.map((r, rIdx) => ({
        rowIndex: rIdx,
        startOffset: r.rowStart,
        endOffset: r.rowEndInclusive + 1,
        cells: r.cells.map((c, cIdx) => ({
          rowIndex: rIdx,
          columnIndex: cIdx,
          startOffset: c.cellStart,
          endOffset: c.cellEndInclusive + 1,
          contentStartOffset: c.contentStart,
          contentEndOffset: c.textEndExclusive,
        })),
      })),
    };
  }

  getTableRange(): IDocsTableCellRange {
    const rows = this.getRowCount();
    const cols = this.getColumnCount();
    if (rows <= 0 || cols <= 0) {
      return null as unknown as IDocsTableCellRange;
    }
    return {
      startRow: 0,
      endRow: rows - 1,
      startColumn: 0,
      endColumn: cols - 1,
    };
  }

  getRowRange(row: number): IDocsTableCellRange {
    return this.getRowsRange(row, 1);
  }

  getRowsRange(startRow: number, count = 1): IDocsTableCellRange {
    const rows = this.getRowCount();
    const cols = this.getColumnCount();
    const cnt = Math.max(1, Math.floor(count));
    if (startRow < 0 || startRow >= rows || cols <= 0) {
      return null as unknown as IDocsTableCellRange;
    }
    return {
      startRow,
      endRow: Math.min(rows - 1, startRow + cnt - 1),
      startColumn: 0,
      endColumn: cols - 1,
    };
  }

  getColumnRange(column: number): IDocsTableCellRange {
    return this.getColumnsRange(column, 1);
  }

  getColumnsRange(startColumn: number, count = 1): IDocsTableCellRange {
    const rows = this.getRowCount();
    const cols = this.getColumnCount();
    const cnt = Math.max(1, Math.floor(count));
    if (startColumn < 0 || startColumn >= cols || rows <= 0) {
      return null as unknown as IDocsTableCellRange;
    }
    return {
      startRow: 0,
      endRow: rows - 1,
      startColumn,
      endColumn: Math.min(cols - 1, startColumn + cnt - 1),
    };
  }

  getCellRange(row: number, column: number): IDocsTableCellRange {
    const rows = this.getRowCount();
    const cols = this.getColumnCount();
    if (row < 0 || row >= rows || column < 0 || column >= cols) {
      return null as unknown as IDocsTableCellRange;
    }
    return {
      startRow: row,
      endRow: row,
      startColumn: column,
      endColumn: column,
    };
  }

  getCell(row: number, col: number): FDocumentTableCell {
    const resolved = this._resolveSegmentTable();
    if (
      !resolved ||
      row < 0 ||
      col < 0 ||
      row >= resolved.parsedRows.length ||
      col >= (resolved.parsedRows[0]?.cells.length ?? 0)
    ) {
      return null as unknown as FDocumentTableCell;
    }
    return new FDocumentTableCell(this, row, col, this._docModel, this._commandService);
  }

  getCellContentRange(row: number, column: number): IDocsTableCellContentRange | null {
    const resolved = this._resolveSegmentTable();
    const cellSpan = resolved?.parsedRows[row]?.cells[column];
    if (!cellSpan) return null;
    return {
      startOffset: cellSpan.contentStart,
      endOffset: cellSpan.textEndExclusive,
      segmentId: this._segmentId,
    };
  }

  getCellInsertOffset(row: number, column: number): number | null {
    const cr = this.getCellContentRange(row, column);
    return cr ? cr.endOffset : null;
  }

  getCellText(row: number, column: number): string {
    const resolved = this._resolveSegmentTable();
    const cellSpan = resolved?.parsedRows[row]?.cells[column];
    if (!cellSpan) return '';
    return stripStructuralControlChars(cellSpan.rawText);
  }

  setCellText(row: number, column: number, text: string): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    const cellSpan = resolved?.parsedRows[row]?.cells[column];
    if (!resolved || !cellSpan) return false;

    const clean = (text ?? '').replace(/\r\n/g, '\r').replace(/\n/g, '\r');
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        if (!seg) return null;
        const nextBody = spliceMultiParagraphBodySpan(
          seg.body,
          cellSpan.contentStart,
          cellSpan.textEndExclusive - 1,
          clean
        );
        writeSegmentBody(snap, this._segmentId, nextBody);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  // ---- Row & Column Insert / Delete / Move ----

  appendRow(): boolean {
    const rc = this.getRowCount();
    if (rc <= 0) return false;
    return this.insertRowAfter(rc - 1);
  }

  insertRowBefore(row: number): boolean {
    return this.insertRowsBefore(row, 1);
  }

  insertRowAfter(row: number): boolean {
    return this.insertRowsAfter(row, 1);
  }

  insertRowsBefore(row: number, count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const rc = this.getRowCount();
    if (cnt < 1 || row < 0 || row >= rc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            insertDocTableRowInSnapshot(s, idx, row + i, 'above')
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  insertRowsAfter(row: number, count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const rc = this.getRowCount();
    if (cnt < 1 || row < 0 || row >= rc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            insertDocTableRowInSnapshot(s, idx, row + i, 'below')
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  insertRow(atRow?: number, position?: 'above' | 'below'): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const rowCount = resolved.parsedRows.length;
    let rowIndex: number;
    let effectivePos: 'above' | 'below';

    if (atRow === undefined) {
      rowIndex = Math.max(0, rowCount - 1);
      effectivePos = position ?? 'below';
    } else if (position !== undefined) {
      rowIndex = atRow;
      effectivePos = position;
    } else if (atRow >= rowCount) {
      rowIndex = Math.max(0, rowCount - 1);
      effectivePos = 'below';
    } else {
      rowIndex = Math.max(0, atRow);
      effectivePos = 'above';
    }

    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(InsertDocTableRowCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        rowIndex,
        position: effectivePos,
      });
    }
    return effectivePos === 'above'
      ? this.insertRowBefore(rowIndex)
      : this.insertRowAfter(rowIndex);
  }

  deleteRow(row: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(DeleteDocTableRowCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        rowIndex: row,
      });
    }
    return this.deleteRows(row, 1);
  }

  deleteRows(startRow: number, count = 1): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const rc = this.getRowCount();
    if (cnt < 1 || startRow < 0 || startRow + cnt > rc) return false;
    if (cnt === rc) {
      return this.deleteTable();
    }
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            deleteDocTableRowInSnapshot(s, idx, startRow)
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  appendColumn(): boolean {
    const cc = this.getColumnCount();
    if (cc <= 0) return false;
    return this.insertColumnAfter(cc - 1);
  }

  insertColumnBefore(column: number): boolean {
    return this.insertColumnsBefore(column, 1);
  }

  insertColumnAfter(column: number): boolean {
    return this.insertColumnsAfter(column, 1);
  }

  insertColumnsBefore(column: number, count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const cc = this.getColumnCount();
    if (cnt < 1 || column < 0 || column >= cc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            insertDocTableColumnInSnapshot(s, idx, column + i, 'left')
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  insertColumnsAfter(column: number, count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const cc = this.getColumnCount();
    if (cnt < 1 || column < 0 || column >= cc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            insertDocTableColumnInSnapshot(s, idx, column + i, 'right')
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  insertColumn(atCol?: number, position?: 'left' | 'right'): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const colCount = resolved.parsedRows[0]?.cells.length ?? 0;
    let colIndex: number;
    let effectivePos: 'left' | 'right';

    if (atCol === undefined) {
      colIndex = Math.max(0, colCount - 1);
      effectivePos = position ?? 'right';
    } else if (position !== undefined) {
      colIndex = atCol;
      effectivePos = position;
    } else if (atCol >= colCount) {
      colIndex = Math.max(0, colCount - 1);
      effectivePos = 'right';
    } else {
      colIndex = Math.max(0, atCol);
      effectivePos = 'left';
    }

    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(InsertDocTableColumnCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        colIndex,
        position: effectivePos,
      });
    }
    return effectivePos === 'left'
      ? this.insertColumnBefore(colIndex)
      : this.insertColumnAfter(colIndex);
  }

  deleteColumn(col: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(DeleteDocTableColumnCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        colIndex: col,
      });
    }
    return this.deleteColumns(col, 1);
  }

  deleteColumns(startColumn: number, count = 1): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cnt = Math.floor(count);
    const cc = this.getColumnCount();
    if (cnt < 1 || startColumn < 0 || startColumn + cnt > cc) return false;
    if (cnt === cc) {
      return this.deleteTable();
    }
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        for (let i = 0; i < cnt && cur; i++) {
          cur = runTableSnapshotOperationOnSegment(cur, this._segmentId, tableId, (s, idx) =>
            deleteDocTableColumnInSnapshot(s, idx, startColumn)
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  deleteTable(): boolean {
    if (this._isReadOnlyLocked()) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = deleteTableFromSegmentSnapshot(snap, tableId, this._segmentId);
        return next ? { snapshot: next, result: true } : null;
      }
    );
    if (ok) {
      setActiveTableSelectionState(this._docModel, null);
    }
    return ok;
  }

  moveRow(
    row: number,
    targetRow: number,
    position: DocsTableRowInsertPosition | 'above' | 'below' = DocsTableRowInsertPosition.Above
  ): boolean {
    return this.moveRows(row, 1, targetRow, position);
  }

  moveRows(
    startRow: number,
    count: number,
    targetRow: number,
    position: DocsTableRowInsertPosition | 'above' | 'below' = DocsTableRowInsertPosition.Above
  ): boolean {
    if (this._isReadOnlyLocked()) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = moveTableRowsInSegmentSnapshot(
          snap,
          this._segmentId,
          tableId,
          startRow,
          count,
          targetRow,
          position
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  moveColumn(
    column: number,
    targetColumn: number,
    position: DocsTableColumnInsertPosition | 'left' | 'right' = DocsTableColumnInsertPosition.Left
  ): boolean {
    return this.moveColumns(column, 1, targetColumn, position);
  }

  moveColumns(
    startColumn: number,
    count: number,
    targetColumn: number,
    position: DocsTableColumnInsertPosition | 'left' | 'right' = DocsTableColumnInsertPosition.Left
  ): boolean {
    if (this._isReadOnlyLocked()) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = moveTableColumnsInSegmentSnapshot(
          snap,
          this._segmentId,
          tableId,
          startColumn,
          count,
          targetColumn,
          position
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  moveTableBy(deltaX: number, deltaY: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!Number.isFinite(deltaX) || !Number.isFinite(deltaY)) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        if (!seg) return null;
        const ts = seg.getTableSource();
        const tbl = ts[tableId];
        if (!tbl) return null;
        const curIndent = tbl.indent?.v ?? 0;
        const prevPos = ((tbl as Record<string, any>).floatingPosition ?? { x: curIndent, y: 0 }) as {
          x: number;
          y: number;
        };
        const nextX = prevPos.x + deltaX;
        const nextY = prevPos.y + deltaY;
        ts[tableId] = {
          ...tbl,
          indent: { v: nextX, u: NumberUnitType.POINT },
          floatingPosition: { x: nextX, y: nextY },
        } as any;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  moveTableToOffset(offset: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!Number.isFinite(offset) || offset < 0) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = moveTableToOffsetInSegmentSnapshot(
          snap,
          this._segmentId,
          tableId,
          Math.floor(offset)
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  // ---- Merge / Unmerge ----

  mergeCells(range: IDocsTableCellRange): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!range) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = runTableSnapshotOperationOnSegment(
          snap,
          this._segmentId,
          tableId,
          (s, idx) =>
            mergeDocTableCellsInSnapshot(
              s,
              idx,
              range.startRow,
              range.startColumn,
              range.endRow,
              range.endColumn
            )
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  unmergeCells(range: IDocsTableCellRange): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!range) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = runTableSnapshotOperationOnSegment(
          snap,
          this._segmentId,
          tableId,
          (s, idx) => splitDocTableCellInSnapshot(s, idx, range.startRow, range.startColumn)
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  // ---- Sizing, Distribution, Header Rows, Title Row, Column Types ----

  distributeColumns(startColumn = 0, count?: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const totalCols = this.getColumnCount();
    const effCount = count ?? totalCols - startColumn;
    if (startColumn < 0 || effCount < 1 || startColumn + effCount > totalCols) return false;

    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl) return null;
        if (!tbl.tableColumns || tbl.tableColumns.length < totalCols) {
          tbl.tableColumns = Array.from({ length: totalCols }, (_, c) => ({
            size: {
              width: {
                v: tbl.tableColumns?.[c]?.size?.width?.v ?? Math.floor(460 / totalCols),
                u: NumberUnitType.POINT,
              },
              type: 0 as any,
            },
          }));
        }
        let sumW = 0;
        for (let c = startColumn; c < startColumn + effCount; c++) {
          sumW += tbl.tableColumns[c]?.size?.width?.v ?? Math.floor(460 / totalCols);
        }
        const avgW = Number((sumW / effCount).toFixed(2));
        for (let c = startColumn; c < startColumn + effCount; c++) {
          tbl.tableColumns[c] = {
            ...(tbl.tableColumns[c] ?? {}),
            size: { width: { v: avgW, u: NumberUnitType.POINT }, type: 0 as any },
          };
        }
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  distributeRows(startRow = 0, count?: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const totalRows = this.getRowCount();
    const effCount = count ?? totalRows - startRow;
    if (startRow < 0 || effCount < 1 || startRow + effCount > totalRows) return false;

    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl?.tableRows) return null;
        let sumH = 0;
        for (let r = startRow; r < startRow + effCount; r++) {
          sumH += tbl.tableRows[r]?.trHeight?.val?.v ?? 24;
        }
        const avgH = Number((sumH / effCount).toFixed(2));
        for (let r = startRow; r < startRow + effCount; r++) {
          if (!tbl.tableRows[r]) continue;
          tbl.tableRows[r] = {
            ...tbl.tableRows[r]!,
            trHeight: {
              val: { v: avgH, u: NumberUnitType.POINT },
              hRule: tbl.tableRows[r]!.trHeight?.hRule ?? TableRowHeightRule.AT_LEAST,
            },
          };
        }
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  getRowHeight(row: number): ITableRowSize | null {
    const src = this.getSource();
    const rowObj = src?.tableRows?.[row];
    if (!rowObj) return null;
    return rowObj.trHeight
      ? Tools.deepClone(rowObj.trHeight)
      : {
          val: { v: 24, u: NumberUnitType.POINT },
          hRule: TableRowHeightRule.AT_LEAST,
        };
  }

  setRowHeight(
    row: number,
    height: number,
    hRule: TableRowHeightRule = TableRowHeightRule.AT_LEAST
  ): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!Number.isFinite(height) || height <= 0) return false;
    const rc = this.getRowCount();
    if (row < 0 || row >= rc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl?.tableRows?.[row]) return null;
        tbl.tableRows[row] = {
          ...tbl.tableRows[row]!,
          trHeight: {
            val: { v: height, u: NumberUnitType.POINT },
            hRule,
          },
        };
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setColumnWidth(column: number, width: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!Number.isFinite(width) || width <= 0) return false;
    const cc = this.getColumnCount();
    if (column < 0 || column >= cc) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl) return null;
        if (!tbl.tableColumns || tbl.tableColumns.length < cc) {
          tbl.tableColumns = Array.from({ length: cc }, (_, c) => ({
            size: {
              width: {
                v: tbl.tableColumns?.[c]?.size?.width?.v ?? Math.floor(460 / cc),
                u: NumberUnitType.POINT,
              },
              type: 0 as any,
            },
          }));
        }
        tbl.tableColumns[column] = {
          ...(tbl.tableColumns[column] ?? {}),
          size: { width: { v: width, u: NumberUnitType.POINT }, type: 0 as any },
        };
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setColumnType(column: number, config: IDocsTableColumnTypeConfig): boolean {
    if (this._isReadOnlyLocked()) return false;
    const cc = this.getColumnCount();
    if (column < 0 || column >= cc || !config?.type) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const extra = readTableExtraMeta(snap, tableId);
        extra.columnTypes = {
          ...(extra.columnTypes ?? {}),
          [column]: Tools.deepClone(config),
        };
        writeTableExtraMeta(snap, tableId, extra);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setHeaderRowCount(count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const rc = this.getRowCount();
    if (!Number.isFinite(count) || count < 0 || count > rc) return false;
    const clamped = Math.floor(count);
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = runTableSnapshotOperationOnSegment(
          snap,
          this._segmentId,
          tableId,
          (s, idx) => setDocTableRepeatHeaderInSnapshot(s, idx, clamped)
        );
        if (!next) return null;
        const extra = readTableExtraMeta(next, tableId);
        extra.headerRowCount = clamped;
        writeTableExtraMeta(next, tableId, extra);
        return { snapshot: next, result: true };
      }
    );
    return ok;
  }

  pinHeaderRows(count: number): boolean {
    return this.setHeaderRowCount(count);
  }

  setRepeatHeader(count: number): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(SetDocTableRepeatHeaderCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        headerRowCount: count,
      });
    }
    return this.setHeaderRowCount(count);
  }

  insertTitleRow(): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (this.hasTitleRow()) return false;
    const cc = this.getColumnCount();
    if (cc <= 0) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let next = runTableSnapshotOperationOnSegment(
          snap,
          this._segmentId,
          tableId,
          (s, idx) => insertDocTableRowInSnapshot(s, idx, 0, 'above')
        );
        if (!next) return null;
        if (cc > 1) {
          next = runTableSnapshotOperationOnSegment(
            next,
            this._segmentId,
            tableId,
            (s, idx) => mergeDocTableCellsInSnapshot(s, idx, 0, 0, 0, cc - 1)
          );
          if (!next) return null;
        }
        const extra = readTableExtraMeta(next, tableId);
        extra.hasTitleRow = true;
        writeTableExtraMeta(next, tableId, extra);
        return { snapshot: next, result: true };
      }
    );
    return ok;
  }

  // ---- Margins, Borders, Backgrounds, Styles ----

  getDefaultCellMarginOverride(): ITableCellMargin | null {
    const resolved = this._resolveSegmentTable();
    if (!resolved) return null;
    const extra = readTableExtraMeta(this._docModel.getSnapshot(), resolved.tableId);
    if (extra.defaultCellMarginOverride !== undefined) {
      return extra.defaultCellMarginOverride
        ? Tools.deepClone(extra.defaultCellMarginOverride)
        : null;
    }
    return null;
  }

  getDefaultCellMargin(): ITableCellMargin {
    const override = this.getDefaultCellMarginOverride();
    if (override) return override;
    const srcMargin = this.getSource()?.cellMargin;
    if (srcMargin) return Tools.deepClone(srcMargin);
    return Tools.deepClone(BUILTIN_DEFAULT_CELL_MARGIN);
  }

  setDefaultCellMargin(margin: ITableCellMargin | null): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl) return null;

        const extra = readTableExtraMeta(snap, tableId);
        extra.defaultCellMarginOverride = margin ? Tools.deepClone(margin) : null;
        writeTableExtraMeta(snap, tableId, extra);

        const effDefault = margin
          ? Tools.deepClone(margin)
          : Tools.deepClone(BUILTIN_DEFAULT_CELL_MARGIN);
        tbl.cellMargin = Tools.deepClone(effDefault);

        const cellOverrides = extra.cellMarginOverrides ?? {};
        tbl.tableRows = (tbl.tableRows ?? []).map((row, r) => ({
          ...row,
          tableCells: row.tableCells.map((cell, c) => {
            const key = `${r}:${c}`;
            return {
              ...cell,
              margin: cellOverrides[key]
                ? Tools.deepClone(cellOverrides[key]!)
                : Tools.deepClone(effDefault),
            };
          }),
        }));
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  getCellMarginOverride(row: number, column: number): ITableCellMargin | null {
    const resolved = this._resolveSegmentTable();
    if (
      !resolved ||
      row < 0 ||
      column < 0 ||
      row >= resolved.parsedRows.length ||
      column >= (resolved.parsedRows[0]?.cells.length ?? 0)
    ) {
      return null;
    }
    const extra = readTableExtraMeta(this._docModel.getSnapshot(), resolved.tableId);
    const ov = extra.cellMarginOverrides?.[`${row}:${column}`];
    return ov ? Tools.deepClone(ov) : null;
  }

  getCellMargin(row: number, column: number): ITableCellMargin | null {
    const resolved = this._resolveSegmentTable();
    if (
      !resolved ||
      row < 0 ||
      column < 0 ||
      row >= resolved.parsedRows.length ||
      column >= (resolved.parsedRows[0]?.cells.length ?? 0)
    ) {
      return null;
    }
    const ov = this.getCellMarginOverride(row, column);
    if (ov) return ov;
    const cellMargin = resolved.source?.tableRows?.[row]?.tableCells?.[column]?.margin;
    if (cellMargin) return Tools.deepClone(cellMargin);
    return this.getDefaultCellMargin();
  }

  setCellMargin(range: IDocsTableCellRange, margin: ITableCellMargin | null): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved || !range) return false;
    const rc = this.getRowCount();
    const cc = this.getColumnCount();
    const r1 = Math.max(0, Math.min(range.startRow, range.endRow));
    const r2 = Math.min(rc - 1, Math.max(range.startRow, range.endRow));
    const c1 = Math.max(0, Math.min(range.startColumn, range.endColumn));
    const c2 = Math.min(cc - 1, Math.max(range.startColumn, range.endColumn));
    if (r1 > r2 || c1 > c2) return false;

    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl?.tableRows) return null;

        const extra = readTableExtraMeta(snap, tableId);
        const cellOverrides = { ...(extra.cellMarginOverrides ?? {}) };
        const fallbackDefault =
          extra.defaultCellMarginOverride ?? tbl.cellMargin ?? BUILTIN_DEFAULT_CELL_MARGIN;

        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const key = `${r}:${c}`;
            if (margin) {
              cellOverrides[key] = Tools.deepClone(margin);
            } else {
              delete cellOverrides[key];
            }
            if (tbl.tableRows[r]?.tableCells?.[c]) {
              tbl.tableRows[r]!.tableCells[c] = {
                ...tbl.tableRows[r]!.tableCells[c]!,
                margin: margin ? Tools.deepClone(margin) : Tools.deepClone(fallbackDefault),
              };
            }
          }
        }
        extra.cellMarginOverrides = cellOverrides;
        writeTableExtraMeta(snap, tableId, extra);
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setCellBackground(range: IDocsTableCellRange, color: string): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved || !range) return false;
    const rc = this.getRowCount();
    const cc = this.getColumnCount();
    const r1 = Math.max(0, Math.min(range.startRow, range.endRow));
    const r2 = Math.min(rc - 1, Math.max(range.startRow, range.endRow));
    const c1 = Math.max(0, Math.min(range.startColumn, range.endColumn));
    const c2 = Math.min(cc - 1, Math.max(range.startColumn, range.endColumn));
    if (r1 > r2 || c1 > c2) return false;

    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        const ts = seg?.getTableSource();
        const tbl = ts?.[tableId];
        if (!seg || !ts || !tbl?.tableRows) return null;
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            if (tbl.tableRows[r]?.tableCells?.[c]) {
              tbl.tableRows[r]!.tableCells[c] = {
                ...tbl.tableRows[r]!.tableCells[c]!,
                backgroundColor: { rgb: color },
              };
            }
          }
        }
        ts[tableId] = tbl;
        seg.setTableSource(ts);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  setBorder(range: IDocsTableCellRange, options: IDocsTableBorderOptions): boolean {
    if (this._isReadOnlyLocked()) return false;
    if (!range || !options) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = applyBorderOptionsToCellRangeInSnapshot(
          snap,
          this._segmentId,
          tableId,
          range,
          options
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }

  setTableBackground(color: string): boolean {
    const tr = this.getTableRange();
    if (!tr) return false;
    return this.setCellBackground(tr, color);
  }

  setTableBorder(border: IDocsTableBorderOptions): boolean {
    const tr = this.getTableRange();
    if (!tr) return false;
    return this.setBorder(tr, border);
  }

  setTableStyle(style: IDocsTableStyle): boolean {
    if (this._isReadOnlyLocked()) return false;
    const tr = this.getTableRange();
    if (!tr || !style) return false;
    const tableId = this.getId();
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        let cur: IDocumentData | null = snap;
        if (style.backgroundColor !== undefined) {
          const seg = resolveSegmentContainer(cur, this._segmentId);
          const ts = seg?.getTableSource();
          const tbl = ts?.[tableId];
          if (!seg || !ts || !tbl?.tableRows) return null;
          for (let r = tr.startRow; r <= tr.endRow; r++) {
            for (let c = tr.startColumn; c <= tr.endColumn; c++) {
              if (tbl.tableRows[r]?.tableCells?.[c]) {
                tbl.tableRows[r]!.tableCells[c] = {
                  ...tbl.tableRows[r]!.tableCells[c]!,
                  backgroundColor: { rgb: style.backgroundColor },
                };
              }
            }
          }
          ts[tableId] = tbl;
          seg.setTableSource(ts);
        }
        if (style.border) {
          cur = applyBorderOptionsToCellRangeInSnapshot(
            cur,
            this._segmentId,
            tableId,
            tr,
            style.border
          );
        }
        return cur ? { snapshot: cur, result: true } : null;
      }
    );
    return ok;
  }

  // ---- Selection ----

  selectRange(
    range: IDocsTableCellRange,
    kind: DocsTableSelectionKind | string = DocsTableSelectionKind.Range
  ): boolean {
    const resolved = this._resolveSegmentTable();
    if (!resolved || !range) return false;
    const rc = resolved.parsedRows.length;
    const cc = resolved.parsedRows[0]?.cells.length ?? 0;
    if (
      range.startRow < 0 ||
      range.endRow >= rc ||
      range.startColumn < 0 ||
      range.endColumn >= cc ||
      range.startRow > range.endRow ||
      range.startColumn > range.endColumn
    ) {
      return false;
    }
    setActiveTableSelectionState(this._docModel, {
      tableId: resolved.tableId,
      segmentId: this._segmentId,
      range: Tools.deepClone(range),
      kind,
    });
    const firstCell = resolved.parsedRows[range.startRow]?.cells[range.startColumn];
    const lastCell = resolved.parsedRows[range.endRow]?.cells[range.endColumn];
    if (this._injector && firstCell && lastCell) {
      try {
        const selService = this._injector.get(DocSelectionManagerService);
        selService.replaceDocRanges(
          [{ startOffset: firstCell.contentStart, endOffset: lastCell.textEndExclusive }],
          {
            unitId: this._docModel.getUnitId(),
            subUnitId: this._segmentId || this._docModel.getUnitId(),
            segmentId: this._segmentId,
          } as any
        );
      } catch {
        // Headless fallback
      }
    }
    return true;
  }

  selectCell(row: number, column: number): boolean {
    return this.selectRange(
      { startRow: row, endRow: row, startColumn: column, endColumn: column },
      DocsTableSelectionKind.Cell
    );
  }

  selectRow(row: number): boolean {
    return this.selectRows(row, 1);
  }

  selectRows(startRow: number, count = 1): boolean {
    const rng = this.getRowsRange(startRow, count);
    if (!rng) return false;
    return this.selectRange(rng, DocsTableSelectionKind.Row);
  }

  selectColumn(column: number): boolean {
    return this.selectColumns(column, 1);
  }

  selectColumns(startColumn: number, count = 1): boolean {
    const rng = this.getColumnsRange(startColumn, count);
    if (!rng) return false;
    return this.selectRange(rng, DocsTableSelectionKind.Column);
  }

  selectTable(): boolean {
    const rng = this.getTableRange();
    if (!rng) return false;
    return this.selectRange(rng, DocsTableSelectionKind.Table);
  }

  // ---- Sorting ----

  sortByColumn(
    col: number,
    asc: boolean | DocsTableSortDirection | 'asc' | 'desc' = true,
    headerRowCount?: number
  ): boolean {
    if (this._isReadOnlyLocked()) return false;
    const resolved = this._resolveSegmentTable();
    if (!resolved) return false;
    const direction: 'asc' | 'desc' =
      typeof asc === 'string'
        ? asc === 'desc'
          ? 'desc'
          : 'asc'
        : asc === false
          ? 'desc'
          : 'asc';
    const effHeaderRows =
      headerRowCount !== undefined
        ? headerRowCount
        : this.getHeaderRowCount() + (this.hasTitleRow() ? 1 : 0);

    if (!this._segmentId) {
      return this._commandService.syncExecuteCommand(SortDocTableCommand.id, {
        unitId: this._docModel.getUnitId(),
        tableIndex: resolved.index,
        columnIndex: col,
        direction,
        headerRowCount: headerRowCount !== undefined ? headerRowCount : Math.max(0, effHeaderRows),
      });
    }

    const tableId = resolved.tableId;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const next = runTableSnapshotOperationOnSegment(
          snap,
          this._segmentId,
          tableId,
          (s, idx) => sortDocTableByColumnInSnapshot(s, idx, col, direction, Math.max(0, effHeaderRows))
        );
        return next ? { snapshot: next, result: true } : null;
      }
    );
    return ok;
  }
}

// ============================================================================
// 7. FDocumentLatex
// ============================================================================

export interface IDocsLatexFormulaConfig {
  latex: string;
  kind: 'inline' | 'display';
  displayMode: boolean;
  fontSize?: number;
  color?: string;
}

export interface IDocsLatexInfo {
  id: string;
  rangeId: string;
  latex: string;
  range: IDocsBlockOffsetRange;
  config: IDocsLatexFormulaConfig;
}

export class FDocumentLatex {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector,
    private readonly _segmentId = ''
  ) {}

  private _resolveRangeEntry(): {
    spec: IDocLatexFormulaSpec;
    startOffset: number;
    endOffset: number;
  } | null {
    const snap = this._docModel.getSnapshot();
    const seg = resolveSegmentContainer(snap, this._segmentId);
    if (!seg) return null;

    // Check customRanges on the target segment first (supports both main body and headers/footers)
    for (const r of seg.body.customRanges ?? []) {
      const props = r.properties as Record<string, any> | undefined;
      if (
        (r.rangeId === this._id || props?.blockId === this._id) &&
        (props?.yudaoBlockKind === 'latexFormula' || props?.latex !== undefined)
      ) {
        const rawSpec = (props.spec ?? props) as Partial<IDocLatexFormulaSpec>;
        return {
          spec: {
            id: this._id,
            latex: String(rawSpec.latex ?? ''),
            displayMode: Boolean(rawSpec.displayMode),
            fontSize: rawSpec.fontSize,
            color: rawSpec.color,
          },
          startOffset: r.startIndex,
          endOffset: r.endIndex + 1,
        };
      }
    }

    if (!this._segmentId) {
      const live = listLiveLatexFormulas(snap).find((f) => f.id === this._id);
      if (live) {
        const blk = snap.body?.customBlocks?.find((b) => b.blockId === this._id);
        const st = blk?.startIndex ?? 0;
        return {
          spec: Tools.deepClone(live),
          startOffset: st,
          endOffset: st + 1,
        };
      }
    }
    return null;
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocLatexFormulaSpec | null {
    const hit = this._resolveRangeEntry();
    return hit ? Tools.deepClone(hit.spec) : null;
  }

  getLatex(): string {
    return this._resolveRangeEntry()?.spec.latex ?? '';
  }

  getRange(): IDocsBlockOffsetRange | null {
    const hit = this._resolveRangeEntry();
    if (!hit) return null;
    return {
      startOffset: hit.startOffset,
      endOffset: hit.endOffset,
      segmentId: this._segmentId,
    };
  }

  getConfig(): IDocsLatexFormulaConfig {
    const spec = this._resolveRangeEntry()?.spec;
    const displayMode = Boolean(spec?.displayMode);
    return {
      latex: spec?.latex ?? '',
      kind: displayMode ? 'display' : 'inline',
      displayMode,
      ...(spec?.fontSize !== undefined ? { fontSize: spec.fontSize } : {}),
      ...(spec?.color !== undefined ? { color: spec.color } : {}),
    };
  }

  describe(): IDocsLatexInfo | null {
    const hit = this._resolveRangeEntry();
    if (!hit) return null;
    return {
      id: this._id,
      rangeId: this._id,
      latex: hit.spec.latex,
      range: {
        startOffset: hit.startOffset,
        endOffset: hit.endOffset,
        segmentId: this._segmentId,
      },
      config: this.getConfig(),
    };
  }

  toSvg(): string {
    const spec = this._resolveRangeEntry()?.spec;
    if (!spec) return '';
    return renderLatexToSvg(spec.latex, {
      displayMode: spec.displayMode,
      fontSize: spec.fontSize,
      color: spec.color,
    });
  }

  setLatex(latex: string): boolean {
    return this.update({ latex });
  }

  update(patch: Partial<IDocLatexFormulaSpec> & { kind?: 'inline' | 'display' }): boolean {
    if (!patch || (patch.latex !== undefined && !String(patch.latex).trim())) {
      return false;
    }
    const normalizedPatch: Partial<IDocLatexFormulaSpec> = {
      ...patch,
      ...(patch.kind !== undefined ? { displayMode: patch.kind === 'display' } : {}),
    };

    if (!this._segmentId && listLiveLatexFormulas(this._docModel.getSnapshot()).some((f) => f.id === this._id)) {
      return this._commandService.syncExecuteCommand(UpdateDocLatexFormulaCommand.id, {
        unitId: this._docModel.getUnitId(),
        id: this._id,
        patch: normalizedPatch,
      });
    }

    // Segment-scoped customRange LaTeX update
    const hit = this._resolveRangeEntry();
    if (!hit) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        if (!seg) return null;
        const cr = seg.body.customRanges?.find((r) => r.rangeId === this._id);
        if (!cr) return null;
        const nextSpec: IDocLatexFormulaSpec = {
          ...hit.spec,
          ...normalizedPatch,
          id: this._id,
        };
        const nextBody = spliceDocumentBodySpan(
          seg.body,
          cr.startIndex,
          cr.endIndex,
          nextSpec.latex,
          {
            targetRangeId: this._id,
            updatedRangeProperties: {
              ...(cr.properties ?? {}),
              yudaoBlockKind: 'latexFormula',
              blockId: this._id,
              spec: Tools.deepClone(nextSpec),
            },
          }
        );
        writeSegmentBody(snap, this._segmentId, nextBody);
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  replaceWithText(text: string): boolean {
    const hit = this._resolveRangeEntry();
    if (!hit) return false;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const seg = resolveSegmentContainer(snap, this._segmentId);
        if (!seg) return null;
        let body = Tools.deepClone(seg.body);
        const start = hit.startOffset;
        const endInc = Math.max(start, hit.endOffset - 1);
        body = spliceDocumentBodySpan(body, start, endInc, text ?? '');
        body.customRanges = (body.customRanges ?? []).filter(
          (r) =>
            r.rangeId !== this._id &&
            r.rangeId !== `drw_meta_${this._id}` &&
            (r.properties as any)?.blockId !== this._id
        );
        body.customBlocks = (body.customBlocks ?? []).filter((b) => b.blockId !== this._id);
        writeSegmentBody(snap, this._segmentId, body);
        if (!this._segmentId && snap.drawings?.[this._id]) {
          delete snap.drawings[this._id];
          snap.drawingsOrder = (snap.drawingsOrder ?? []).filter((id) => id !== this._id);
        }
        return { snapshot: snap, result: true };
      }
    );
    return ok;
  }

  remove(): boolean {
    if (!this._segmentId && listLiveLatexFormulas(this._docModel.getSnapshot()).some((f) => f.id === this._id)) {
      return this.delete();
    }
    return this.replaceWithText('');
  }

  delete(): boolean {
    if (!this._segmentId && listLiveLatexFormulas(this._docModel.getSnapshot()).some((f) => f.id === this._id)) {
      return this._commandService.syncExecuteCommand(RemoveDocLatexFormulaCommand.id, {
        unitId: this._docModel.getUnitId(),
        id: this._id,
      });
    }
    return this.replaceWithText('');
  }
}

// ============================================================================
// 8. FDocumentChart & FDocumentChartBuilder
// ============================================================================

export interface IDocumentChartAnchor {
  kind: DocsChartInsertAnchorKind | string;
  offset?: number;
  paragraphId?: string;
  segmentId?: string;
}

export interface IDocumentChartInfo {
  id?: string;
  drawingId?: string;
  chartType: ChartTypeString | DocEmbeddedChartType;
  title?: string;
  subtitle?: string;
  theme?: string;
  source?: Array<Array<string | number>> | string;
  labels: string[];
  series: Array<{ name: string; values: number[]; color?: string }>;
  layoutType: DocsChartLayoutType | string;
  position?: IDocumentChartAnchor;
  left?: number;
  top?: number;
  width: number;
  height: number;
  lineStyle?: { width?: number; color?: string };
  showLegend?: boolean;
}

function parseTabularSourceToLabelsAndSeries(
  source: Array<Array<string | number>> | string | undefined
): {
  labels: string[];
  series: Array<{ name: string; values: number[] }>;
} {
  if (!Array.isArray(source) || source.length === 0) {
    return {
      labels: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'Series 1', values: [10, 20, 30] }],
    };
  }
  if (source.length === 1) {
    const row = source[0]!;
    return {
      labels: row.map((_, idx) => `Item ${idx + 1}`),
      series: [{ name: 'Series 1', values: row.map((v) => Number(v) || 0) }],
    };
  }
  const header = source[0]!;
  const bodyRows = source.slice(1);
  const labels = bodyRows.map((r, idx) => String(r[0] ?? `Row ${idx + 1}`));
  const seriesCount = Math.max(1, header.length - 1);
  const series: Array<{ name: string; values: number[] }> = [];
  for (let s = 0; s < seriesCount; s++) {
    series.push({
      name: String(header[s + 1] ?? `Series ${s + 1}`),
      values: bodyRows.map((r) => Number(r[s + 1]) || 0),
    });
  }
  return { labels, series };
}

export class FDocumentChartBuilder {
  private _info: IDocumentChartInfo;

  constructor(chartType: ChartTypeString | DocEmbeddedChartType = ChartTypeString.Column, seed?: Partial<IDocumentChartInfo>) {
    this._info = {
      chartType,
      labels: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'Series 1', values: [10, 20, 30] }],
      layoutType: DocsChartLayoutType.INLINE,
      width: 420,
      height: 240,
      showLegend: true,
      ...(seed ? Tools.deepClone(seed) : {}),
    };
    this._info.chartType = chartType;
  }

  setSource(source: Array<Array<string | number>> | string): this {
    this._info.source = Tools.deepClone(source);
    if (Array.isArray(source)) {
      const parsed = parseTabularSourceToLabelsAndSeries(source);
      this._info.labels = parsed.labels;
      this._info.series = parsed.series;
    }
    return this;
  }

  setPosition(position: IDocumentChartAnchor): this {
    this._info.position = Tools.deepClone(position);
    return this;
  }

  setInline(): this {
    this._info.layoutType = DocsChartLayoutType.INLINE;
    return this;
  }

  setFloating(): this {
    this._info.layoutType = DocsChartLayoutType.WRAP_SQUARE;
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._info.left = left;
    this._info.top = top;
    return this;
  }

  setSize(width: number, height: number): this {
    this._info.width = width;
    this._info.height = height;
    return this;
  }

  setTitle(title: string): this {
    this._info.title = title;
    return this;
  }

  setSubtitle(subtitle: string): this {
    this._info.subtitle = subtitle;
    return this;
  }

  setTheme(theme: string): this {
    this._info.theme = theme;
    return this;
  }

  setLineStyle(lineStyle: { width?: number; color?: string }): this {
    this._info.lineStyle = Tools.deepClone(lineStyle);
    return this;
  }

  setLegend(showLegend: boolean): this {
    this._info.showLegend = showLegend;
    return this;
  }

  build(): IDocumentChartInfo {
    return Tools.deepClone(this._info);
  }
}

export interface IFacadeThreadCommentInfo {
  id: string;
  threadId: string;
  unitId?: string;
  subUnitId?: string;
  drawingId?: string;
  text: string;
  body?: IDocumentBody;
  author?: string;
  personId?: string;
  dT?: string;
  createdAt?: string;
  resolved?: boolean;
  attachments?: string[];
  anchorKind?: string | null;
  anchor?: {
    kind: string;
    elementId: string;
    pageId?: string;
  } | null;
  relativeUserIds?: string[];
  children?: IFacadeThreadCommentInfo[];
}

const ELEMENT_COMMENTS_RESOURCE = 'DOCS_ELEMENT_COMMENTS_PLUGIN';

export class FDocumentChart {
  readonly unitId: string;

  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService,
    private readonly _injector?: Injector
  ) {
    this.unitId = _docModel.getUnitId();
  }

  private _resolve(): (IDocEmbeddedChart & { id: string }) | undefined {
    return listLiveDocCharts(this._docModel.getSnapshot()).find((c) => c.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getDrawingId(): string {
    return this._id;
  }

  getData(): (IDocEmbeddedChart & { id: string }) | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getInfo(): IDocumentChartInfo | null {
    const spec = this._resolve();
    if (!spec) return null;
    const drw = (this._docModel.getSnapshot().drawings as Record<string, any> | undefined)?.[this._id];
    const extra = (spec as Record<string, any>);
    return {
      id: this._id,
      drawingId: this._id,
      chartType: spec.chartType,
      title: spec.title,
      subtitle: extra.subtitle,
      theme: extra.theme,
      source: extra.source,
      labels: Tools.deepClone(spec.labels ?? spec.categories ?? []),
      series: Tools.deepClone(spec.series),
      layoutType: extra.layoutType ?? DocsChartLayoutType.INLINE,
      left: drw?.docTransform?.positionH?.posOffset ?? extra.left ?? 0,
      top: drw?.docTransform?.positionV?.posOffset ?? extra.top ?? 0,
      width: drw?.docTransform?.size?.width ?? spec.width ?? 420,
      height: drw?.docTransform?.size?.height ?? spec.height ?? 240,
      showLegend: spec.showLegend ?? true,
    };
  }

  getChartType(): DocEmbeddedChartType {
    return this._resolve()?.chartType ?? 'column';
  }

  getTitle(): string {
    return this._resolve()?.title ?? '';
  }

  setTitle(title: string): this {
    this.update({ title });
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const drw = (snap.drawings as Record<string, any> | undefined)?.[this._id];
        if (drw) {
          drw.docTransform = {
            ...(drw.docTransform ?? {}),
            positionH: { ...(drw.docTransform?.positionH ?? {}), posOffset: left },
            positionV: { ...(drw.docTransform?.positionV ?? {}), posOffset: top },
          };
          drw.transform = { ...(drw.transform ?? {}), left, top };
        }
        return { snapshot: snap, result: true };
      }
    );
    this.update({ left, top } as any);
    return this;
  }

  setSize(width: number, height: number): this {
    this.update({ width, height });
    return this;
  }

  async setDataSource(source: Array<Array<string | number>> | string): Promise<boolean> {
    if (Array.isArray(source)) {
      const parsed = parseTabularSourceToLabelsAndSeries(source);
      return this.update({
        labels: parsed.labels,
        series: parsed.series,
        ...( { source: Tools.deepClone(source) } as any ),
      });
    }
    return this.update({ ...( { source } as any ) });
  }

  toBuilder(type?: ChartTypeString | DocEmbeddedChartType): FDocumentChartBuilder {
    const info = this.getInfo();
    return new FDocumentChartBuilder(type ?? info?.chartType ?? ChartTypeString.Column, info ?? undefined);
  }

  toSvg(): string {
    const spec = this._resolve();
    if (!spec) return '';
    return renderDocChartSvg(spec);
  }

  async exportImage(): Promise<string> {
    const spec = this._resolve();
    if (!spec) return '';
    return renderDocChartToSvgDataUri(spec).dataUri;
  }

  update(patch: Partial<IDocEmbeddedChart> | IDocumentChartInfo): boolean {
    if (isDocObjectLockedForEdit(this._docModel, this._commandService, this._injector, this._id)) {
      return false;
    }
    const asInfo = patch as Partial<IDocumentChartInfo>;
    const normalized: Partial<IDocEmbeddedChart> = {
      ...(patch as Partial<IDocEmbeddedChart>),
      ...(asInfo.chartType !== undefined ? { chartType: asInfo.chartType as DocEmbeddedChartType } : {}),
    };
    return this._commandService.syncExecuteCommand(UpdateDocChartCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch: normalized,
    });
  }

  async createCommentAsync(
    content: string | IDocumentBody,
    options?: { id?: string; author?: string; createdAt?: string }
  ): Promise<boolean> {
    const text =
      typeof content === 'string'
        ? content.trim()
        : stripStructuralControlChars(content?.dataStream ?? '').trim();
    if (!text) {
      throw new Error('Chart comment content must not be empty.');
    }
    const cmtId = options?.id || `cmt_chart_${generateRandomId(6)}`;
    const { ok } = commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const map = readJsonResourceMap<IFacadeThreadCommentInfo[]>(snap, ELEMENT_COMMENTS_RESOURCE);
        const list = [...(map[this._id] ?? [])];
        list.push({
          id: cmtId,
          threadId: cmtId,
          drawingId: this._id,
          text,
          author: options?.author || 'Reviewer',
          createdAt: options?.createdAt || new Date().toISOString(),
          resolved: false,
        });
        map[this._id] = list;
        writeJsonResourceMap(snap, ELEMENT_COMMENTS_RESOURCE, map);
        return { snapshot: snap, result: true };
      }
    );
    // Also mirror into document comments when possible
    const blk = this._docModel.getSnapshot().body?.customBlocks?.find((b) => b.blockId === this._id);
    if (blk) {
      this._commandService.syncExecuteCommand(AddDocCommentCommand.id, {
        unitId: this._docModel.getUnitId(),
        spec: {
          id: cmtId,
          content: text,
          author: options?.author,
          startOffset: blk.startIndex,
          endOffset: blk.startIndex + 1,
        },
      });
    }
    return ok;
  }

  getComments(): IFacadeThreadCommentInfo[] {
    const map = readJsonResourceMap<IFacadeThreadCommentInfo[]>(
      this._docModel.getSnapshot(),
      ELEMENT_COMMENTS_RESOURCE
    );
    if (map[this._id]?.length) {
      return Tools.deepClone(map[this._id]!);
    }
    const blk = this._docModel.getSnapshot().body?.customBlocks?.find((b) => b.blockId === this._id);
    if (!blk) return [];
    return listDocCommentsFromSnapshot(this._docModel.getSnapshot())
      .filter((c: IDocCommentThread) => c.startIndex === blk.startIndex)
      .map((c: IDocCommentThread) => ({
        id: c.id,
        threadId: c.id,
        drawingId: this._id,
        text: c.content,
        author: c.author,
        createdAt: c.createdAt,
        resolved: c.resolved,
      }));
  }

  async listCommentsAsync(): Promise<IFacadeThreadCommentInfo[]> {
    return this.getComments();
  }

  remove(): boolean {
    return this.delete();
  }

  delete(): boolean {
    if (isDocObjectLockedForEdit(this._docModel, this._commandService, this._injector, this._id)) {
      return false;
    }
    return this._commandService.syncExecuteCommand(RemoveDocChartCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

// ============================================================================
// 9. FShape, FConnectorShape, FShapeText
// ============================================================================

const SHAPE_EXTRA_RESOURCE = 'DOCS_SHAPE_EXTRA_PLUGIN';

export interface IPersistedShapeExtra {
  name?: string;
  description?: string;
  shapeType?: ShapeTypeEnum | string;
  selectable?: boolean;
  rotation?: number;
  left?: number;
  top?: number;
  opacity?: number;
  textStyle?: ITextStyle;
  formula?: {
    formula: string;
    externalReferences?: Array<Record<string, unknown>>;
    numberFormat?: string | null;
  };
  formulaNumberFormat?: string | null;
  formulaResult?: IFormulaShapeResult;
  customGeometry?: Record<string, unknown> | null;
  isConnector?: boolean;
  adjustValues?: Record<string, number>;
  connectorData?: IDocConnectorData;
}

const CONNECTOR_SHAPE_TYPE_NAMES = new Set<string>([
  'line',
  'lineinv',
  'connector',
  'straightconnector1',
  'bentconnector2',
  'bentconnector3',
  'bentconnector4',
  'bentconnector5',
  'curvedconnector2',
  'curvedconnector3',
  'curvedconnector4',
  'curvedconnector5',
]);

export function isConnectorShapeSpec(
  rawType?: string,
  spec?: Partial<IDocEmbeddedShape>,
  extra?: Partial<IPersistedShapeExtra>
): boolean {
  if (spec?.isConnector === true || extra?.isConnector === true) {
    return true;
  }
  if (
    spec?.connectorData !== undefined ||
    extra?.connectorData !== undefined ||
    spec?.startConnect !== undefined ||
    spec?.endConnect !== undefined
  ) {
    return true;
  }
  const candidates = [rawType, extra?.shapeType, spec?.presetShapeType, spec?.shapeType, spec?.shape];
  for (const c of candidates) {
    if (!c) continue;
    const lower = String(c).trim().toLowerCase();
    if (CONNECTOR_SHAPE_TYPE_NAMES.has(lower) || lower.includes('connector')) {
      return true;
    }
  }
  return false;
}

function mapShapeTypeToEmbeddedKind(rawType: string | undefined): DocEmbeddedShapeKind {
  const lower = String(rawType || 'rect').toLowerCase();
  if (CONNECTOR_SHAPE_TYPE_NAMES.has(lower) || lower.includes('connector') || lower === 'line') {
    return 'line';
  }
  if (lower.includes('round')) return 'roundRect';
  if (lower.includes('ellipse') || lower.includes('circle') || lower.includes('oval')) return 'ellipse';
  if (lower.includes('diamond')) return 'diamond';
  if (lower.includes('callout')) return 'calloutBox';
  if (lower.includes('arrow')) return 'arrowRight';
  return 'rect';
}

function computePresetShapeAdjustHandles(
  presetType: string,
  bounds: { left: number; top: number; width: number; height: number },
  adjustValues: Record<string, number>
): IDocShapeAdjustHandle[] {
  const lower = String(presetType || 'rect').trim().toLowerCase();
  const { left, top, width, height } = bounds;
  const minSide = Math.min(width, height);
  const handles: IDocShapeAdjustHandle[] = [];

  const pushHandle = (
    name: string,
    defaultValue: number,
    min: number,
    max: number,
    type: 'xy' | 'polar',
    computePos: (val: number) => { x: number; y: number },
    refs?: Pick<IDocShapeAdjustHandle, 'gdRefX' | 'gdRefY' | 'gdRefAng' | 'gdRefR'>
  ) => {
    const rawVal = adjustValues[name];
    const value = typeof rawVal === 'number' && Number.isFinite(rawVal) ? rawVal : defaultValue;
    const pos = computePos(value);
    handles.push({
      name,
      type,
      value,
      min,
      max,
      x: Number(pos.x.toFixed(2)),
      y: Number(pos.y.toFixed(2)),
      ...(refs ?? {}),
    });
  };

  if (
    lower === 'roundrect' ||
    lower === 'round1rect' ||
    lower === 'snip1rect' ||
    lower === 'plaque' ||
    lower === 'foldedcorner' ||
    lower === 'bevel' ||
    lower === 'frame'
  ) {
    pushHandle(
      'adj',
      16667,
      0,
      50000,
      'xy',
      (v) => ({
        x: left + (Math.max(0, Math.min(50000, v)) / 100000) * minSide,
        y: top,
      }),
      { gdRefX: 'adj' }
    );
  } else if (
    lower === 'round2samerect' ||
    lower === 'round2diagrect' ||
    lower === 'sniproundrect' ||
    lower === 'snip2samerect' ||
    lower === 'snip2diagrect' ||
    lower === 'halfframe'
  ) {
    pushHandle(
      'adj1',
      16667,
      0,
      50000,
      'xy',
      (v) => ({ x: left + (v / 100000) * minSide, y: top }),
      { gdRefX: 'adj1' }
    );
    pushHandle(
      'adj2',
      16667,
      0,
      50000,
      'xy',
      (v) => ({ x: left + width - (v / 100000) * minSide, y: top }),
      { gdRefX: 'adj2' }
    );
  } else if (lower.includes('callout')) {
    pushHandle(
      'adj1',
      -20833,
      -100000,
      100000,
      'xy',
      (v) => ({ x: left + width / 2 + (v / 100000) * width, y: top + height + 12 }),
      { gdRefX: 'adj1', gdRefY: 'adj2' }
    );
    pushHandle(
      'adj2',
      62500,
      -100000,
      100000,
      'xy',
      (v) => ({ x: left + width / 2, y: top + height / 2 + (v / 100000) * height }),
      { gdRefY: 'adj2' }
    );
    if (lower.includes('round')) {
      pushHandle(
        'adj3',
        16667,
        0,
        50000,
        'xy',
        (v) => ({ x: left + (v / 100000) * minSide, y: top }),
        { gdRefX: 'adj3' }
      );
    }
  } else if (lower === 'chevron' || lower === 'homeplate' || lower === 'pentagon') {
    pushHandle(
      'adj',
      50000,
      0,
      100000,
      'xy',
      (v) => ({ x: left + width - (v / 100000) * minSide, y: top }),
      { gdRefX: 'adj' }
    );
  } else if (lower.includes('arrow')) {
    pushHandle(
      'adj1',
      50000,
      0,
      100000,
      'xy',
      (v) => ({ x: left, y: top + ((100000 - v) / 200000) * height }),
      { gdRefY: 'adj1' }
    );
    pushHandle(
      'adj2',
      50000,
      0,
      100000,
      'xy',
      (v) => ({ x: left + width - (v / 100000) * minSide, y: top }),
      { gdRefX: 'adj2' }
    );
  } else if (lower === 'donut') {
    pushHandle(
      'adj',
      25000,
      0,
      50000,
      'polar',
      (v) => ({ x: left + (v / 100000) * minSide, y: top + height / 2 }),
      { gdRefR: 'adj' }
    );
  } else if (
    lower === 'arc' ||
    lower === 'pie' ||
    lower === 'piewedge' ||
    lower === 'chord' ||
    lower === 'blockarc'
  ) {
    const cx = left + width / 2;
    const cy = top + height / 2;
    const rx = width / 2;
    const ry = height / 2;
    const toAngleRad = (v: number) => ((Math.abs(v) > 360 ? v / 60000 : v) * Math.PI) / 180;
    pushHandle(
      'adj1',
      270,
      0,
      360,
      'polar',
      (v) => ({ x: cx + rx * Math.cos(toAngleRad(v)), y: cy + ry * Math.sin(toAngleRad(v)) }),
      { gdRefAng: 'adj1' }
    );
    pushHandle(
      'adj2',
      0,
      0,
      360,
      'polar',
      (v) => ({ x: cx + rx * Math.cos(toAngleRad(v)), y: cy + ry * Math.sin(toAngleRad(v)) }),
      { gdRefAng: 'adj2' }
    );
    if (lower === 'blockarc') {
      pushHandle(
        'adj3',
        25000,
        0,
        50000,
        'polar',
        (v) => ({ x: left + (v / 100000) * minSide, y: cy }),
        { gdRefR: 'adj3' }
      );
    }
  } else if (lower === 'bentconnector3' || lower === 'curvedconnector3') {
    pushHandle(
      'adj1',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + (v / 100000) * width, y: top + height / 2 }),
      { gdRefX: 'adj1' }
    );
  } else if (lower === 'bentconnector4' || lower === 'curvedconnector4') {
    pushHandle(
      'adj1',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + (v / 100000) * width, y: top + height / 2 }),
      { gdRefX: 'adj1' }
    );
    pushHandle(
      'adj2',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + width / 2, y: top + (v / 100000) * height }),
      { gdRefY: 'adj2' }
    );
  } else if (lower === 'bentconnector5' || lower === 'curvedconnector5') {
    pushHandle(
      'adj1',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + (v / 100000) * width, y: top + height / 3 }),
      { gdRefX: 'adj1' }
    );
    pushHandle(
      'adj2',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + width / 2, y: top + (v / 100000) * height }),
      { gdRefY: 'adj2' }
    );
    pushHandle(
      'adj3',
      50000,
      -100000,
      200000,
      'xy',
      (v) => ({ x: left + (v / 100000) * width, y: top + (2 * height) / 3 }),
      { gdRefX: 'adj3' }
    );
  } else if (
    lower === 'triangle' ||
    lower === 'parallelogram' ||
    lower === 'trapezoid' ||
    lower === 'hexagon' ||
    lower === 'octagon' ||
    lower === 'plus' ||
    lower === 'can' ||
    lower === 'cube' ||
    lower === 'moon' ||
    lower === 'sun' ||
    lower === 'smileyface' ||
    lower === 'wave' ||
    lower === 'doublewave' ||
    lower === 'leftbrace' ||
    lower === 'rightbrace' ||
    lower === 'leftbracket' ||
    lower === 'rightbracket' ||
    lower.startsWith('star')
  ) {
    pushHandle(
      'adj',
      25000,
      0,
      100000,
      'xy',
      (v) => ({ x: left + (v / 100000) * width, y: top }),
      { gdRefX: 'adj' }
    );
  }

  const seen = new Set(handles.map((h) => h.name));
  for (const [k, v] of Object.entries(adjustValues)) {
    if (seen.has(k) || typeof v !== 'number' || !Number.isFinite(v)) continue;
    handles.push({
      name: k,
      type: 'xy',
      value: v,
      min: -100000,
      max: 100000,
      x: Number((left + width / 2).toFixed(2)),
      y: Number((top + height / 2).toFixed(2)),
      gdRefX: k,
    });
  }

  return handles;
}

export class FShapeText {
  constructor(private readonly _shape: FShape) {}

  getText(): string {
    return this._shape._getSpec()?.text ?? '';
  }

  setText(text: string): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchShape({ text });
    return this;
  }

  setColor(color: string): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchShape({ textColor: color });
    this._shape._patchExtra({
      textStyle: { ...(this._shape._getExtra().textStyle ?? {}), cl: { rgb: color } },
    });
    return this;
  }

  setFontSize(size: number): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchExtra({
      textStyle: { ...(this._shape._getExtra().textStyle ?? {}), fs: size },
    });
    return this;
  }

  setBold(bold: boolean): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchExtra({
      textStyle: {
        ...(this._shape._getExtra().textStyle ?? {}),
        bl: bold ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      },
    });
    return this;
  }

  setItalic(italic: boolean): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchExtra({
      textStyle: {
        ...(this._shape._getExtra().textStyle ?? {}),
        it: italic ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      },
    });
    return this;
  }

  setTextStyle(style: ITextStyle): this {
    if (this._shape._isReadOnlyLocked()) return this;
    this._shape._patchExtra({
      textStyle: { ...(this._shape._getExtra().textStyle ?? {}), ...Tools.deepClone(style) },
    });
    if (style.cl?.rgb) {
      this._shape._patchShape({ textColor: style.cl.rgb });
    }
    return this;
  }

  getRichText(): { getText: () => string; copy: () => { setText: (t: string) => any; getText: () => string } } {
    const current = this.getText();
    return {
      getText: () => current,
      copy: () => {
        let draft = current;
        const builder = {
          setText: (t: string) => {
            draft = t;
            return builder;
          },
          getText: () => draft,
        };
        return builder;
      },
    };
  }

  setRichText(richText: { getText?: () => string; toPlainText?: () => string } | string): this {
    const next =
      typeof richText === 'string'
        ? richText
        : richText?.getText?.() ?? richText?.toPlainText?.() ?? '';
    return this.setText(next);
  }
}

export class FShape {
  constructor(
    protected readonly _id: string,
    protected readonly _docModel: DocumentDataModel,
    protected readonly _commandService: ICommandService,
    protected readonly _injector?: Injector
  ) {}

  /** @internal */
  _isReadOnlyLocked(): boolean {
    return isDocObjectLockedForEdit(
      this._docModel,
      this._commandService,
      this._injector,
      this._id
    );
  }

  /** @internal */
  _getSpec(): (IDocEmbeddedShape & { id: string }) | undefined {
    return listLiveDocShapes(this._docModel.getSnapshot()).find((s) => s.id === this._id);
  }

  /** @internal */
  _getExtra(): IPersistedShapeExtra {
    const map = readJsonResourceMap<IPersistedShapeExtra>(
      this._docModel.getSnapshot(),
      SHAPE_EXTRA_RESOURCE
    );
    return map[this._id] ? Tools.deepClone(map[this._id]!) : {};
  }

  /** @internal */
  _patchExtra(patch: Partial<IPersistedShapeExtra>): void {
    if (this._isReadOnlyLocked()) return;
    commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const map = readJsonResourceMap<IPersistedShapeExtra>(snap, SHAPE_EXTRA_RESOURCE);
        map[this._id] = { ...(map[this._id] ?? {}), ...Tools.deepClone(patch) };
        writeJsonResourceMap(snap, SHAPE_EXTRA_RESOURCE, map);
        return { snapshot: snap, result: true };
      }
    );
  }

  /** @internal */
  _patchShape(patch: Partial<IDocEmbeddedShape>): boolean {
    if (this._isReadOnlyLocked()) return false;
    return this._commandService.syncExecuteCommand(UpdateDocShapeCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  getId(): string {
    return this._id;
  }

  getDrawingId(): string {
    return this._id;
  }

  getShapeType(): string {
    const extra = this._getExtra();
    const spec = this._getSpec();
    return String(
      extra.shapeType ?? spec?.presetShapeType ?? spec?.shape ?? spec?.shapeType ?? ShapeTypeEnum.Rect
    );
  }

  setShapeType(shapeType: ShapeTypeEnum | string): this {
    if (this._isReadOnlyLocked()) return this;
    const raw = String(shapeType);
    const isConn = isConnectorShapeSpec(raw);
    this._patchExtra({ shapeType: raw, ...(isConn ? { isConnector: true } : {}) });
    this._patchShape({
      presetShapeType: raw,
      shape: mapShapeTypeToEmbeddedKind(raw),
      ...(isConn ? { isConnector: true } : {}),
    });
    return this;
  }

  isConnectorShape(): boolean {
    return isConnectorShapeSpec(this.getShapeType(), this._getSpec(), this._getExtra());
  }

  asConnectorShape(): FConnectorShape | null {
    if (this instanceof FConnectorShape) {
      return this;
    }
    if (!this.isConnectorShape()) {
      return null;
    }
    return new FConnectorShape(this._id, this._docModel, this._commandService, this._injector);
  }

  getName(): string {
    return this._getExtra().name ?? this._id;
  }

  setName(name: string): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchExtra({ name });
    return this;
  }

  getDescription(): string {
    return this._getExtra().description ?? '';
  }

  setDescription(description: string): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchExtra({ description });
    return this;
  }

  getText(): FShapeText {
    return new FShapeText(this);
  }

  getSnapshot(): Record<string, unknown> {
    const spec = this._getSpec();
    const extra = this._getExtra();
    const drw = (this._docModel.getSnapshot().drawings as Record<string, any> | undefined)?.[this._id];
    return Tools.deepClone({
      id: this._id,
      shapeType: this.getShapeType(),
      ...(spec ?? {}),
      ...extra,
      drawing: drw ?? null,
    });
  }

  setSolidFill(color: string, opacity = 1): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchShape({ fillColor: color });
    this._patchExtra({ opacity });
    return this;
  }

  setNoFill(): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchShape({ fillColor: 'none' });
    return this;
  }

  setStroke(stroke: {
    color?: string;
    width?: number;
    lineStrokeType?: string | number;
    dashType?: string | number;
    capType?: string | number;
    lineJoinType?: string | number;
  }): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchShape({
      ...(stroke.color !== undefined ? { strokeColor: stroke.color } : {}),
      ...(stroke.width !== undefined ? { strokeWidth: stroke.width } : {}),
    });
    return this;
  }

  setSize(width: number, height: number): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchShape({ width, height });
    return this;
  }

  getSize(): { width: number; height: number } {
    const spec = this._getSpec();
    return {
      width: spec?.width ?? 180,
      height: spec?.height ?? 80,
    };
  }

  setRotation(rotation: number): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchExtra({ rotation });
    commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const drw = (snap.drawings as Record<string, any> | undefined)?.[this._id];
        if (drw) {
          drw.docTransform = { ...(drw.docTransform ?? {}), angle: rotation };
          drw.transform = { ...(drw.transform ?? {}), angle: rotation };
        }
        return { snapshot: snap, result: true };
      }
    );
    return this;
  }

  getRotation(): number {
    return this._getExtra().rotation ?? 0;
  }

  setAbsolutePosition(left: number, top: number): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchExtra({ left, top });
    commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const drw = (snap.drawings as Record<string, any> | undefined)?.[this._id];
        if (drw) {
          drw.docTransform = {
            ...(drw.docTransform ?? {}),
            positionH: { ...(drw.docTransform?.positionH ?? {}), posOffset: left },
            positionV: { ...(drw.docTransform?.positionV ?? {}), posOffset: top },
          };
          drw.transform = { ...(drw.transform ?? {}), left, top };
        }
        return { snapshot: snap, result: true };
      }
    );
    return this;
  }

  getPosition(): { left: number; top: number } {
    const extra = this._getExtra();
    if (extra.left !== undefined || extra.top !== undefined) {
      return { left: extra.left ?? 0, top: extra.top ?? 0 };
    }
    const drw = (this._docModel.getSnapshot().drawings as Record<string, any> | undefined)?.[this._id];
    const left = drw?.docTransform?.positionH?.posOffset ?? drw?.transform?.left ?? 0;
    const top = drw?.docTransform?.positionV?.posOffset ?? drw?.transform?.top ?? 0;
    return { left: Number(left) || 0, top: Number(top) || 0 };
  }

  setSelectable(selectable: boolean): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchExtra({ selectable });
    return this;
  }

  isSelectable(): boolean {
    return this._getExtra().selectable !== false;
  }

  private _reorderDrawing(mode: 'forward' | 'front' | 'backward' | 'back'): this {
    if (this._isReadOnlyLocked()) return this;
    commitFacadeSnapshotMutation(
      this._docModel,
      this._commandService,
      this._injector,
      (snap) => {
        const order = [...(snap.drawingsOrder ?? [])];
        const idx = order.indexOf(this._id);
        if (idx < 0) return { snapshot: snap, result: true };
        order.splice(idx, 1);
        if (mode === 'front') order.push(this._id);
        else if (mode === 'back') order.unshift(this._id);
        else if (mode === 'forward') order.splice(Math.min(order.length, idx + 1), 0, this._id);
        else order.splice(Math.max(0, idx - 1), 0, this._id);
        snap.drawingsOrder = order;
        return { snapshot: snap, result: true };
      }
    );
    return this;
  }

  bringForward(): this {
    return this._reorderDrawing('forward');
  }

  bringToFront(): this {
    return this._reorderDrawing('front');
  }

  sendBackward(): this {
    return this._reorderDrawing('backward');
  }

  sendToBack(): this {
    return this._reorderDrawing('back');
  }

  getAdjustValues(): Record<string, number> {
    const spec = this._getSpec();
    const extra = this._getExtra();
    return {
      ...(extra.adjustValues ?? {}),
      ...(spec?.adjustValues ?? {}),
    };
  }

  setAdjustValue(name: string, value: number): this {
    if (!name || !Number.isFinite(value) || this._isReadOnlyLocked()) {
      return this;
    }
    return this.setAdjustValues({ [name]: value });
  }

  setAdjustValues(values: Record<string, number>): this {
    if (!values || typeof values !== 'object' || this._isReadOnlyLocked()) {
      return this;
    }
    const next: Record<string, number> = { ...this.getAdjustValues() };
    for (const [k, v] of Object.entries(values)) {
      if (typeof v === 'number' && Number.isFinite(v)) {
        next[k] = v;
      }
    }
    this._patchShape({ adjustValues: next });
    this._patchExtra({ adjustValues: next });
    return this;
  }

  resetAdjustValues(): this {
    if (this._isReadOnlyLocked()) return this;
    this._patchShape({ adjustValues: {} });
    this._patchExtra({ adjustValues: {} });
    return this;
  }

  getAdjustHandles(): IDocShapeAdjustHandle[] {
    const pos = this.getPosition();
    const size = this.getSize();
    return computePresetShapeAdjustHandles(
      this.getShapeType(),
      { left: pos.left, top: pos.top, width: size.width, height: size.height },
      this.getAdjustValues()
    );
  }

  getConnectionSites(includeCorners = false): IDocShapeConnectionSite[] {
    const { left, top } = this.getPosition();
    const { width, height } = this.getSize();
    const lower = this.getShapeType().toLowerCase();
    const cardinal: IDocShapeConnectionSite[] = [
      { index: 0, side: 'top', x: left + width / 2, y: top, angle: -90 },
      { index: 1, side: 'right', x: left + width, y: top + height / 2, angle: 0 },
      { index: 2, side: 'bottom', x: left + width / 2, y: top + height, angle: 90 },
      { index: 3, side: 'left', x: left, y: top + height / 2, angle: 180 },
    ];
    if (includeCorners || lower === 'octagon' || lower === 'star8') {
      return [
        ...cardinal,
        { index: 4, side: 'topLeft', x: left, y: top, angle: -135 },
        { index: 5, side: 'topRight', x: left + width, y: top, angle: -45 },
        { index: 6, side: 'bottomRight', x: left + width, y: top + height, angle: 45 },
        { index: 7, side: 'bottomLeft', x: left, y: top + height, angle: 135 },
      ];
    }
    return cardinal;
  }

  getCustomGeometry(): Record<string, unknown> | null {
    return this._getExtra().customGeometry ?? null;
  }

  isFormulaShape(): boolean {
    const f = this._getExtra().formula;
    return Boolean(f && typeof f.formula === 'string' && f.formula.trim().length > 0);
  }

  getShapeRef(): IShapeRef {
    const unitId = this._docModel.getUnitId();
    return {
      unitId,
      subUnitId: unitId,
      shapeId: this._id,
      hostType: 'doc',
    };
  }

  getFormulaResult(): IFormulaShapeResult {
    const extra = this._getExtra();
    if (extra.formulaResult) {
      return Tools.deepClone(extra.formulaResult);
    }
    if (!extra.formula?.formula) {
      return {
        status: FormulaShapeResultStatus.EMPTY,
        value: null,
        displayText: '',
      };
    }
    return this._computeFormulaShapeResult(
      extra.formula.formula,
      extra.formulaNumberFormat ?? extra.formula.numberFormat ?? null
    );
  }

  private _computeFormulaShapeResult(
    cleanExpr: string,
    numberFormat: string | null | undefined
  ): IFormulaShapeResult {
    const extCtx = this._injector
      ? mergeLiveUniverSheetsIntoExternalContext(this._injector)
      : undefined;
    const evaluated = evaluateLiveDocFormula(this._docModel.getSnapshot(), cleanExpr, extCtx);
    const rawStr = String(evaluated.evaluatedString ?? '');
    const isErr = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|ERROR!|CALC!)/i.test(
      rawStr.trim()
    );
    const displayText =
      !isErr && numberFormat && String(numberFormat).trim().length > 0
        ? formatExcelTextPattern(evaluated.rawValue ?? rawStr, String(numberFormat))
        : rawStr;
    return buildDocFormulaShapeResult(displayText, evaluated.rawValue, isErr);
  }

  private _emitFormulaResultChangeIfNeeded(
    previousResult: IFormulaShapeResult,
    nextResult: IFormulaShapeResult,
    formulaText: string
  ): void {
    if (
      previousResult.status === nextResult.status &&
      previousResult.displayText === nextResult.displayText &&
      previousResult.value === nextResult.value
    ) {
      return;
    }
    const shapeRef = this.getShapeRef();
    fireDocsProEvent(this._injector, 'FormulaShapeResultChanged', {
      shape: this,
      shapeRef,
      result: Tools.deepClone(nextResult),
      previousResult: Tools.deepClone(previousResult),
      unitId: shapeRef.unitId,
      subUnitId: shapeRef.subUnitId,
      shapeId: shapeRef.shapeId,
      formula: formulaText,
      displayText: nextResult.displayText,
      previousDisplayText: previousResult.displayText,
    });
  }

  setFormula(spec: {
    formula: string;
    externalReferences?: Array<Record<string, unknown>>;
    numberFormat?: string | null;
  }): this {
    if (this._isReadOnlyLocked()) return this;
    const previousResult = this.getFormulaResult();
    const rawTrimmed = String(spec?.formula ?? '').trim();
    if (!rawTrimmed) {
      return this.clearFormula();
    }
    const cleanExpr = rawTrimmed.startsWith('=') ? rawTrimmed : `=${rawTrimmed}`;
    const extra = this._getExtra();
    const effectiveFormat =
      spec.numberFormat !== undefined
        ? spec.numberFormat
        : (extra.formulaNumberFormat ?? extra.formula?.numberFormat ?? null);
    const nextResult = this._computeFormulaShapeResult(cleanExpr, effectiveFormat);
    this._patchExtra({
      formula: {
        ...Tools.deepClone(spec),
        formula: cleanExpr,
        ...(effectiveFormat !== undefined ? { numberFormat: effectiveFormat } : {}),
      },
      formulaNumberFormat: effectiveFormat,
      formulaResult: Tools.deepClone(nextResult),
    });
    this._patchShape({ text: nextResult.displayText });
    this._emitFormulaResultChangeIfNeeded(previousResult, nextResult, cleanExpr);
    return this;
  }

  setFormulaNumberFormat(numberFormat: string | null): this {
    if (this._isReadOnlyLocked()) return this;
    const extra = this._getExtra();
    const previousResult = this.getFormulaResult();
    const fmt = numberFormat && numberFormat.trim().length > 0 ? numberFormat.trim() : null;
    if (!extra.formula?.formula) {
      this._patchExtra({ formulaNumberFormat: fmt });
      return this;
    }
    const nextResult = this._computeFormulaShapeResult(extra.formula.formula, fmt);
    this._patchExtra({
      formula: { ...extra.formula, numberFormat: fmt },
      formulaNumberFormat: fmt,
      formulaResult: Tools.deepClone(nextResult),
    });
    this._patchShape({ text: nextResult.displayText });
    this._emitFormulaResultChangeIfNeeded(previousResult, nextResult, extra.formula.formula);
    return this;
  }

  getFormulaNumberFormat(): string | null {
    const extra = this._getExtra();
    return extra.formulaNumberFormat ?? extra.formula?.numberFormat ?? null;
  }

  clearFormula(): this {
    if (this._isReadOnlyLocked()) return this;
    const previousResult = this.getFormulaResult();
    const emptyResult: IFormulaShapeResult = {
      status: FormulaShapeResultStatus.EMPTY,
      value: null,
      displayText: '',
    };
    this._patchExtra({
      formula: undefined,
      formulaResult: emptyResult,
    });
    this._patchShape({ text: '' });
    this._emitFormulaResultChangeIfNeeded(previousResult, emptyResult, '');
    return this;
  }

  /** @internal */
  _recalculateFormulaIfBound(): void {
    const extra = this._getExtra();
    if (!extra.formula?.formula) return;
    const previousResult = this.getFormulaResult();
    const fmt = extra.formulaNumberFormat ?? extra.formula.numberFormat ?? null;
    const nextResult = this._computeFormulaShapeResult(extra.formula.formula, fmt);
    if (
      previousResult.status !== nextResult.status ||
      previousResult.displayText !== nextResult.displayText ||
      previousResult.value !== nextResult.value
    ) {
      this._patchExtra({ formulaResult: Tools.deepClone(nextResult) });
      this._patchShape({ text: nextResult.displayText });
      this._emitFormulaResultChangeIfNeeded(previousResult, nextResult, extra.formula.formula);
    }
  }

  getFormula(): { formula: string; externalReferences?: Array<Record<string, unknown>> } | null {
    return this._getExtra().formula ?? null;
  }

  async createCommentAsync(
    content: string | IDocumentBody,
    options?: { id?: string; author?: string; createdAt?: string }
  ): Promise<boolean> {
    const chartProxy = new FDocumentChart(
      this._id,
      this._docModel,
      this._commandService,
      this._injector
    );
    return chartProxy.createCommentAsync(content, options);
  }

  getComments(): IFacadeThreadCommentInfo[] {
    const chartProxy = new FDocumentChart(
      this._id,
      this._docModel,
      this._commandService,
      this._injector
    );
    return chartProxy.getComments();
  }

  async listCommentsAsync(): Promise<IFacadeThreadCommentInfo[]> {
    return this.getComments();
  }

  remove(): boolean {
    if (this._isReadOnlyLocked()) return false;
    return this._commandService.syncExecuteCommand(RemoveDocShapeCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FConnectorShape extends FShape {
  override isConnectorShape(): boolean {
    return true;
  }

  override asConnectorShape(): FConnectorShape {
    return this;
  }

  private _readConnectorData(): IDocConnectorData {
    const spec = this._getSpec();
    const extra = this._getExtra();
    const fromSpec = spec?.connectorData ?? {};
    const fromExtra = extra.connectorData ?? {};
    return {
      startConnect:
        spec?.startConnect !== undefined
          ? spec.startConnect
          : fromSpec.startConnect !== undefined
            ? fromSpec.startConnect
            : fromExtra.startConnect ?? null,
      endConnect:
        spec?.endConnect !== undefined
          ? spec.endConnect
          : fromSpec.endConnect !== undefined
            ? fromSpec.endConnect
            : fromExtra.endConnect ?? null,
      startPoint: spec?.startPoint ?? fromSpec.startPoint ?? fromExtra.startPoint,
      endPoint: spec?.endPoint ?? fromSpec.endPoint ?? fromExtra.endPoint,
      startArrow: spec?.startArrow ?? fromSpec.startArrow ?? fromExtra.startArrow,
      endArrow: spec?.endArrow ?? fromSpec.endArrow ?? fromExtra.endArrow,
    };
  }

  private _writeConnectorData(nextData: IDocConnectorData): void {
    if (this._isReadOnlyLocked()) return;
    const cloned = Tools.deepClone(nextData);
    this._patchShape({
      isConnector: true,
      connectorData: cloned,
      startConnect: cloned.startConnect ?? null,
      endConnect: cloned.endConnect ?? null,
      ...(cloned.startPoint ? { startPoint: cloned.startPoint } : {}),
      ...(cloned.endPoint ? { endPoint: cloned.endPoint } : {}),
      ...(cloned.startArrow ? { startArrow: cloned.startArrow } : {}),
      ...(cloned.endArrow ? { endArrow: cloned.endArrow } : {}),
    });
    this._patchExtra({
      isConnector: true,
      connectorData: cloned,
    });
  }

  private _resolveTargetSitePoint(shapeId: string, siteIndex: number): IDocConnectorPoint | null {
    const exists = listLiveDocShapes(this._docModel.getSnapshot()).some((s) => s.id === shapeId);
    if (!exists) return null;
    const target = new FShape(shapeId, this._docModel, this._commandService, this._injector);
    const sites = target.getConnectionSites(siteIndex >= 4);
    if (sites.length === 0) return null;
    const clampedIdx = ((siteIndex % sites.length) + sites.length) % sites.length;
    const site = sites[clampedIdx]!;
    return { x: site.x, y: site.y };
  }

  private _syncBoundsFromEndpoints(start: IDocConnectorPoint, end: IDocConnectorPoint): void {
    const minX = Math.min(start.x, end.x);
    const minY = Math.min(start.y, end.y);
    const w = Math.max(4, Math.abs(end.x - start.x));
    const h = Math.max(4, Math.abs(end.y - start.y));
    this.setAbsolutePosition(minX, minY);
    this.setSize(w, h);
  }

  bindStart(targetShapeOrId: FShape | string, siteIndex = 0): this {
    if (this._isReadOnlyLocked()) return this;
    const shapeId = typeof targetShapeOrId === 'string' ? targetShapeOrId : targetShapeOrId.getId();
    const idx = Number.isInteger(siteIndex) ? siteIndex : 0;
    const cur = this._readConnectorData();
    const resolvedPoint = this._resolveTargetSitePoint(shapeId, idx) ?? cur.startPoint ?? this.getStartPoint();
    const endPt = cur.endPoint ?? this.getEndPoint();
    this._writeConnectorData({
      ...cur,
      startConnect: { shapeId, siteIndex: idx },
      startPoint: resolvedPoint,
    });
    this._syncBoundsFromEndpoints(resolvedPoint, endPt);
    return this;
  }

  bindEnd(targetShapeOrId: FShape | string, siteIndex = 2): this {
    if (this._isReadOnlyLocked()) return this;
    const shapeId = typeof targetShapeOrId === 'string' ? targetShapeOrId : targetShapeOrId.getId();
    const idx = Number.isInteger(siteIndex) ? siteIndex : 2;
    const cur = this._readConnectorData();
    const startPt = cur.startPoint ?? this.getStartPoint();
    const resolvedPoint = this._resolveTargetSitePoint(shapeId, idx) ?? cur.endPoint ?? this.getEndPoint();
    this._writeConnectorData({
      ...cur,
      endConnect: { shapeId, siteIndex: idx },
      endPoint: resolvedPoint,
    });
    this._syncBoundsFromEndpoints(startPt, resolvedPoint);
    return this;
  }

  unbindStart(): this {
    if (this._isReadOnlyLocked()) return this;
    const cur = this._readConnectorData();
    const preservedStart = this.getStartPoint();
    this._writeConnectorData({
      ...cur,
      startConnect: null,
      startPoint: preservedStart,
    });
    return this;
  }

  unbindEnd(): this {
    if (this._isReadOnlyLocked()) return this;
    const cur = this._readConnectorData();
    const preservedEnd = this.getEndPoint();
    this._writeConnectorData({
      ...cur,
      endConnect: null,
      endPoint: preservedEnd,
    });
    return this;
  }

  getStartConnect(): IDocConnectorEndpointBinding | null {
    const conn = this._readConnectorData().startConnect;
    return conn ? Tools.deepClone(conn) : null;
  }

  getEndConnect(): IDocConnectorEndpointBinding | null {
    const conn = this._readConnectorData().endConnect;
    return conn ? Tools.deepClone(conn) : null;
  }

  setStartPoint(point: IDocConnectorPoint): this;
  setStartPoint(x: number, y: number): this;
  setStartPoint(pointOrX: IDocConnectorPoint | number, maybeY?: number): this {
    if (this._isReadOnlyLocked()) return this;
    const pt: IDocConnectorPoint =
      typeof pointOrX === 'number'
        ? { x: pointOrX, y: Number(maybeY ?? 0) }
        : { x: Number(pointOrX.x) || 0, y: Number(pointOrX.y) || 0 };
    const cur = this._readConnectorData();
    const endPt = cur.endPoint ?? this.getEndPoint();
    this._writeConnectorData({
      ...cur,
      startConnect: null,
      startPoint: pt,
      endPoint: endPt,
    });
    this._syncBoundsFromEndpoints(pt, endPt);
    return this;
  }

  setEndPoint(point: IDocConnectorPoint): this;
  setEndPoint(x: number, y: number): this;
  setEndPoint(pointOrX: IDocConnectorPoint | number, maybeY?: number): this {
    if (this._isReadOnlyLocked()) return this;
    const pt: IDocConnectorPoint =
      typeof pointOrX === 'number'
        ? { x: pointOrX, y: Number(maybeY ?? 0) }
        : { x: Number(pointOrX.x) || 0, y: Number(pointOrX.y) || 0 };
    const cur = this._readConnectorData();
    const startPt = cur.startPoint ?? this.getStartPoint();
    this._writeConnectorData({
      ...cur,
      endConnect: null,
      startPoint: startPt,
      endPoint: pt,
    });
    this._syncBoundsFromEndpoints(startPt, pt);
    return this;
  }

  getStartPoint(): IDocConnectorPoint {
    const cur = this._readConnectorData();
    if (cur.startConnect) {
      const liveSite = this._resolveTargetSitePoint(
        cur.startConnect.shapeId,
        cur.startConnect.siteIndex
      );
      if (liveSite) return liveSite;
    }
    if (cur.startPoint) {
      return { x: cur.startPoint.x, y: cur.startPoint.y };
    }
    const pos = this.getPosition();
    return { x: pos.left, y: pos.top };
  }

  getEndPoint(): IDocConnectorPoint {
    const cur = this._readConnectorData();
    if (cur.endConnect) {
      const liveSite = this._resolveTargetSitePoint(
        cur.endConnect.shapeId,
        cur.endConnect.siteIndex
      );
      if (liveSite) return liveSite;
    }
    if (cur.endPoint) {
      return { x: cur.endPoint.x, y: cur.endPoint.y };
    }
    const pos = this.getPosition();
    const size = this.getSize();
    return { x: pos.left + size.width, y: pos.top + size.height };
  }

  setStartArrow(
    arrowType: ShapeArrowTypeEnum | number | string,
    size: ShapeArrowSizeEnum | number | string = ShapeArrowSizeEnum.Medium
  ): this {
    if (this._isReadOnlyLocked()) return this;
    const cur = this._readConnectorData();
    this._writeConnectorData({
      ...cur,
      startArrow: { type: arrowType, size },
    });
    return this;
  }

  setEndArrow(
    arrowType: ShapeArrowTypeEnum | number | string,
    size: ShapeArrowSizeEnum | number | string = ShapeArrowSizeEnum.Medium
  ): this {
    if (this._isReadOnlyLocked()) return this;
    const cur = this._readConnectorData();
    this._writeConnectorData({
      ...cur,
      endArrow: { type: arrowType, size },
    });
    return this;
  }

  getStartArrow(): IDocConnectorArrowSpec {
    const cur = this._readConnectorData();
    return cur.startArrow
      ? Tools.deepClone(cur.startArrow)
      : { type: ShapeArrowTypeEnum.None };
  }

  getEndArrow(): IDocConnectorArrowSpec {
    const cur = this._readConnectorData();
    return cur.endArrow
      ? Tools.deepClone(cur.endArrow)
      : { type: ShapeArrowTypeEnum.None };
  }
}

export { FDocumentObjectPermission, FDocumentPermission };

export { DashStyleType, DocsTableBorderPreset };
export type {
  IDocsBlockOffsetRange,
  IDocsCalloutBorderStyle,
  IDocsCalloutConfig,
  IDocsCalloutInfo,
  IDocsCalloutStyle,
  IDocsCodeConfig,
  IDocsCodeInfo,
  IDocsColumnContentRange,
  IDocsColumnDescription,
  IDocsColumnGroupOffsetRange,
  IDocsColumnOffsetRange,
  IDocsListInfo,
  IDocsListItemInfo,
  IDocsListOperationOptions,
  IDocsListStartNumberOptions,
  IDocsQuoteInfo,
  IDocsQuoteStyle,
  IDocsTableBorderOptions,
  IDocsTableCellContentRange,
  IDocsTableCellRange,
  IDocsTableColumnTypeConfig,
  IDocsTableDescription,
  IDocsTableInfo,
  IDocsTableMetadata,
  IDocsTableOffsetRange,
  IDocsTableStyle,
};
