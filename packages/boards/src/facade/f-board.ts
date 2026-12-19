import {
  generateRandomId,
  ICommandService,
  type IDocumentData,
  type ImageSourceType,
  Inject,
  Injector,
  RedoCommand,
  Tools,
  UndoCommand,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  ApplyBoardTemplateCommand,
  AssignBoardBreakoutFrameCommand,
  type BoardAlignmentMode,
  type BoardBackgroundImageFit,
  BoardBackgroundType,
  type BoardChartType,
  BoardConnectorRouting,
  BoardConnectorRoutingMode,
  BoardConnectorSite,
  BoardContainerKind,
  type BoardElementOrderPlacement,
  type BoardElementType,
  type BoardERDCardinality,
  BoardERDRelationType,
  type BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutAlignment,
  BoardFacadeLayeredLayoutDirection,
  type BoardFacadeNextAvailableBoundsPlacement,
  BoardInkTool,
  BoardInteractionMode,
  type BoardMindMapBranchLineType,
  type BoardMindMapNodeSide,
  type BoardMindMapStructureKind,
  type BoardSceneTemplateId,
  BoardSequenceMessageType,
  type BoardSwimlaneOrientation,
  type BoardTableDiagramPreset,
  BoardUMLClassRelationType,
  type BoardUnitModel,
  captureBoardScreenshot,
  CastBoardSessionVoteCommand,
  ChartTypeString,
  computeBoardBounds,
  computeBoardConnectorPath,
  computeBoardVotingLeaderboard,
  createBoardConnectorElement,
  createBoardContainerElement,
  createBoardSwimlaneElement,
  createBoardTextBoxShapeElement,
  DeleteBoardElementsCommand,
  EndBoardVotingSessionCommand,
  exportBoardPrintHtml,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  extractConnectorLabelText,
  extractElementPlainText,
  getBoardResourceItem,
  getMindmapDescendantIds,
  GroupBoardElementsInFrameCommand,
  type IBoardBackgroundData,
  type IBoardBreakoutGroup,
  type IBoardCommentPin,
  type IBoardConnectorElement,
  type IBoardConnectorLabel,
  type IBoardConnectorLabelStyle,
  type IBoardConnectorMarkerSpec,
  type IBoardConnectorStyle,
  type IBoardContainerElement,
  type IBoardContainerPadding,
  type IBoardData,
  type IBoardElement,
  type IBoardElementDescriptor,
  type IBoardElementFindResult,
  type IBoardElementGeometry,
  type IBoardElementLayoutInfo,
  type IBoardElementTransform,
  type IBoardFacadeAddElementsOptions,
  type IBoardFacadeFindElementsOptions,
  type IBoardFrameElement,
  type IBoardImageElement,
  type IBoardInkElement,
  type IBoardInkFacadeInsertOptions,
  IBoardIoService,
  type IBoardLatexElement,
  type IBoardLayoutAnalysis,
  type IBoardLayoutIssue,
  type IBoardLayoutPlan,
  type IBoardLayoutPlanAction,
  type IBoardMindmapElement,
  type IBoardProConnectorEndpoint,
  type IBoardRenderedLayoutInspectionOptions,
  type IBoardScreenshotOptions,
  type IBoardScreenshotResult,
  IBoardSelectionService,
  type IBoardSettings,
  type IBoardShapeData,
  type IBoardSwimlaneLane,
  type IBoardTextElement,
  type IBoardTextStyle,
  type IBoardThemeData,
  type IBoardUnitData,
  type IBoardViewport,
  type IBoardViewportPoint,
  type IBoardVotingLeaderboardEntry,
  type ICreateBoardContainerElementOptions,
  type ICreateBoardSwimlaneElementOptions,
  type ICreateBoardSwimlaneLaneInput,
  type IExportBoardMermaidOptions,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardPrintHtmlOptions,
  type IExportBoardSvgOptions,
  type IImportCsvStickiesOptions,
  type IImportDocTilerOptions,
  importCsvToBoardStickies,
  ImportDocumentPagesToBoardCommand,
  ImportMermaidToBoardCommand,
  InsertBoardResourceCommand,
  isContainerLikeElement,
  LayoutBoardMindmapCommand,
  normalizeBoardSearchText,
  normalizeConnectorLabel,
  ReplaceBoardSnapshotCommand,
  resolveContainerAtPoint as resolveBoardContainerAtPoint,
  resolveDropTargetAtPoint as resolveBoardDropTargetAtPoint,
  RevealPrivateBrainstormCommand,
  SetBoardFrameConcealedCommand,
  SetBoardFramePresenterNotesCommand,
  SetBoardViewportCommand,
  ShapeTypeEnum,
  StartBoardVotingSessionCommand,
  StartPrivateBrainstormCommand,
  StopPrivateBrainstormCommand,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
  VoteBoardStickyCommand,
} from '@yudaocode/univer-boards';
import {
  FBoardChart,
  FBoardChartBuilder,
  FBoardElementPermission,
  FBoardMindMap,
  FBoardPage,
  FBoardPermission,
  FBoardTable,
  type IBoardChartBuildSpec,
} from './f-board-entities';
import { FConnectorShape, FShape } from './f-board-shape';

export interface IBoardProRect {
  left: number;
  top: number;
  width: number;
  height: number;
  right: number;
  bottom: number;
}

function toProRect(left: number, top: number, width: number, height: number): IBoardProRect {
  return {
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  };
}

export class FBoard extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    @Inject(Injector) protected readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  // ==========================================================================
  // 1. Identity, Pages, Snapshot, Undo/Redo, Exchange
  // ==========================================================================

  get id(): string {
    return this._model.getUnitId();
  }

  getId(): string {
    return this._model.getUnitId();
  }

  getName(): string {
    return this._model.getName();
  }

  setName(name: string): this {
    this._model.setName(name);
    return this;
  }

  getModel(): BoardUnitModel {
    return this._model;
  }

  getSnapshot(): IBoardUnitData {
    return this._model.getSnapshot();
  }

  getData(): IBoardData {
    return this._model.save();
  }

  save(): IBoardUnitData {
    return this._model.save();
  }

  getActivePageId(): string {
    const snap = this._model.getSnapshot();
    return snap.activePageId ?? snap.pageOrder?.[0] ?? `${this.getId()}-page-1`;
  }

  getActivePage(): FBoardPage | null {
    const pageId = this.getActivePageId();
    return new FBoardPage(this._model, pageId);
  }

  getPage(pageId: string): FBoardPage | null {
    const snap = this._model.getSnapshot();
    if (!snap.pages?.[pageId]) return null;
    return new FBoardPage(this._model, pageId);
  }

  getPages(): FBoardPage[] {
    const snap = this._model.getSnapshot();
    const order = snap.pageOrder?.length ? snap.pageOrder : [this.getActivePageId()];
    return order.map((pid) => new FBoardPage(this._model, pid));
  }

  setActivePage(pageId: string): boolean {
    const snap = this._model.save();
    if (!snap.pages?.[pageId]) return false;
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch: { activePageId: pageId },
    });
  }

  async undo(): Promise<boolean> {
    return Boolean(await this._commandService.executeCommand(UndoCommand.id));
  }

  async redo(): Promise<boolean> {
    return Boolean(await this._commandService.executeCommand(RedoCommand.id));
  }

  beginExport(): {
    toSvg: (options?: IExportBoardSvgOptions) => string;
    toPdf: (options?: IExportBoardPdfOptions) => Promise<Uint8Array>;
    toPptx: (options?: IExportBoardPptxOptions) => Uint8Array;
    toMermaid: (options?: IExportBoardMermaidOptions) => string;
    toCsv: () => string;
    toSnapshot: () => IBoardData;
  } {
    return {
      toSvg: (options) => this.exportSvg(options),
      toPdf: (options) => this.exportPdf(options),
      toPptx: (options) => this.exportPptx(options),
      toMermaid: (options) => this.toMermaid(options),
      toCsv: () => this.exportCsv(),
      toSnapshot: () => this.getData(),
    };
  }

  beginImport(): {
    fromMermaid: (
      mermaidCode: string,
      options?: { originX?: number; originY?: number; replaceExisting?: boolean }
    ) => Promise<boolean>;
    fromSnapshot: (snapshot: IBoardUnitData) => boolean;
    fromCsv: (csvText: string, options?: IImportCsvStickiesOptions) => boolean;
  } {
    return {
      fromMermaid: (mermaidCode, options) => this.insertMermaidAsync(mermaidCode, options),
      fromSnapshot: (snapshot) => this.replaceSnapshot(snapshot),
      fromCsv: (csvText, options) => this.importCsvStickies(csvText, options),
    };
  }

  async insertMermaidAsync(
    mermaidCode: string,
    options?: { originX?: number; originY?: number; replaceExisting?: boolean }
  ): Promise<boolean> {
    return this.importMermaid(mermaidCode, options);
  }

  // ==========================================================================
  // 2. Element CRUD, Query, Preflight & Metadata
  // ==========================================================================

  addElement(
    element: Partial<IBoardElement> & { type: BoardElementType },
    options?: IBoardFacadeAddElementsOptions
  ): boolean {
    return this.addElements([element], options);
  }

  addElements(
    elements: Array<Partial<IBoardElement> & { type: BoardElementType }>,
    options?: IBoardFacadeAddElementsOptions
  ): boolean {
    return this._commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: this.getId(),
      elements,
      ...(options?.select !== undefined ? { selectAdded: options.select } : {}),
      ...(options?.placement ? { placement: options.placement } : {}),
    });
  }

  getElement(elementId: string): IBoardElement | null {
    const el = this._model.getElement(elementId);
    return el ? Tools.deepClone(el) : null;
  }

  getElementById(id: string): IBoardElement | undefined {
    const el = this._model.getElement(id);
    return el ? Tools.deepClone(el) : undefined;
  }

  getElements(): Record<string, IBoardElement> {
    const ordered: Record<string, IBoardElement> = {};
    for (const el of this._model.getElementsOrdered()) {
      ordered[el.id] = Tools.deepClone(el);
    }
    return ordered;
  }

  getElementsOrdered(): IBoardElement[] {
    return Tools.deepClone(this._model.getElementsOrdered());
  }

  getElementsByIds(elementIds: readonly string[]): Record<string, IBoardElement> {
    const result: Record<string, IBoardElement> = {};
    for (const id of elementIds) {
      const el = this._model.getElement(id);
      if (el) {
        result[id] = Tools.deepClone(el);
      }
    }
    return result;
  }

  getElementOrder(): string[] {
    return this._model.getElementOrder();
  }

  getElementIdsInOrder(elementIds?: readonly string[]): string[] {
    const orderedIds = this._model.getElementsOrdered().map((e) => e.id);
    if (!elementIds) return orderedIds;
    const filterSet = new Set(elementIds);
    return orderedIds.filter((id) => filterSet.has(id));
  }

  getFrames(): IBoardFrameElement[] {
    return Tools.deepClone(this._model.getFramesOrdered());
  }

  findElements(options?: IBoardFacadeFindElementsOptions): IBoardElement[] {
    const all = this._model.getElementsOrdered();
    if (!options) return Tools.deepClone(all);

    const rawTypes = options.elementType ?? options.type;
    const allowedTypes = rawTypes
      ? new Set(Array.isArray(rawTypes) ? rawTypes : [rawTypes])
      : null;

    return all
      .filter((el) => {
        if (options.includeHidden === false && el.hidden) return false;
        if (options.includeLocked === false && el.locked) return false;
        if (allowedTypes && !allowedTypes.has(el.type)) return false;
        if (options.parentId !== undefined) {
          if (options.parentId === null) {
            if (el.parentId) return false;
          } else if (el.parentId !== options.parentId) {
            return false;
          }
        }
        if (options.laneId !== undefined && el.laneId !== options.laneId) {
          return false;
        }
        if (options.name !== undefined) {
          const elName = el.name ?? '';
          if (typeof options.name === 'string' && elName !== options.name) return false;
          if (options.name instanceof RegExp && !options.name.test(elName)) return false;
        }
        if (options.text !== undefined) {
          const plain = extractElementPlainText(el);
          if (typeof options.text === 'string' && !plain.includes(options.text)) {
            return false;
          }
          if (options.text instanceof RegExp && !options.text.test(plain)) return false;
        }
        if (options.predicate && !options.predicate(el)) return false;
        return true;
      })
      .map((el) => Tools.deepClone(el));
  }

  findElementsByText(
    query: string | RegExp,
    options?: { caseSensitive?: boolean; includeHidden?: boolean }
  ): IBoardElementFindResult[] {
    if (typeof query === 'string' && normalizeBoardSearchText(query).length === 0) {
      return [];
    }
    const regex =
      query instanceof RegExp
        ? new RegExp(query.source, query.flags.replace(/g/g, ''))
        : new RegExp(
            normalizeBoardSearchText(query).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
            options?.caseSensitive ? '' : 'i'
          );
    const activePageId = this.getActivePageId();
    const results: IBoardElementFindResult[] = [];
    for (const el of this._model.getElementsOrdered()) {
      if (!(options?.includeHidden ?? false) && el.hidden) continue;
      const normalized = normalizeBoardSearchText(extractElementPlainText(el));
      if (!normalized) continue;
      const match = regex.exec(normalized);
      if (!match) continue;
      const bounds = this.getElementBounds(el.id) ?? toProRect(el.x, el.y, el.width, el.height);
      results.push({
        id: el.id,
        elementId: el.id,
        pageId: activePageId,
        type: el.type,
        text: normalized,
        matchedText: match[0],
        matchIndex: match.index,
        ...(el.name ? { name: el.name } : {}),
        bounds,
        element: Tools.deepClone(el),
      });
    }
    return results;
  }

  describeElement(elementId: string): IBoardElementDescriptor | null {
    const ordered = this._model.getElementsOrdered();
    const zIndex = ordered.findIndex((e) => e.id === elementId);
    if (zIndex === -1) return null;
    const el = ordered[zIndex];
    const bounds = this.getElementBounds(elementId)!;
    const text = extractElementPlainText(el);
    return {
      id: el.id,
      type: el.type,
      ...(el.name ? { name: el.name } : {}),
      ...(el.parentId ? { parentId: el.parentId } : {}),
      ...(el.laneId ? { laneId: el.laneId } : {}),
      zIndex,
      visible: !el.hidden && el.visible !== false,
      locked: Boolean(el.locked),
      selectable: el.selectable !== false,
      bounds,
      center: {
        x: bounds.left + bounds.width / 2,
        y: bounds.top + bounds.height / 2,
      },
      rotation: el.rotation ?? el.transform?.rotation ?? 0,
      ...(text ? { text } : {}),
      ...(el.type === 'container' && el.containerData?.kind
        ? { containerKind: el.containerData.kind }
        : {}),
    };
  }

  describeElements(): IBoardElementDescriptor[] {
    return this._model
      .getElementsOrdered()
      .map((el) => this.describeElement(el.id))
      .filter((d): d is IBoardElementDescriptor => Boolean(d));
  }

  describeElementsByIds(elementIds: readonly string[]): Record<string, IBoardElementDescriptor> {
    const out: Record<string, IBoardElementDescriptor> = {};
    for (const id of elementIds) {
      const desc = this.describeElement(id);
      if (desc) out[id] = desc;
    }
    return out;
  }

  checkElementIds(elementIds: readonly string[]): {
    valid: boolean;
    existingIds: string[];
    missingIds: string[];
  } {
    const existingIds: string[] = [];
    const missingIds: string[] = [];
    for (const id of elementIds) {
      if (this._model.getElement(id)) {
        existingIds.push(id);
      } else {
        missingIds.push(id);
      }
    }
    return {
      valid: missingIds.length === 0,
      existingIds,
      missingIds,
    };
  }

  checkElementIdTypes(
    elementIds: readonly string[],
    expectedTypes: BoardElementType | readonly BoardElementType[]
  ): {
    valid: boolean;
    matchedIds: string[];
    mismatchedIds: string[];
    missingIds: string[];
  } {
    const allowed = new Set(Array.isArray(expectedTypes) ? expectedTypes : [expectedTypes]);
    const matchedIds: string[] = [];
    const mismatchedIds: string[] = [];
    const missingIds: string[] = [];
    for (const id of elementIds) {
      const el = this._model.getElement(id);
      if (!el) {
        missingIds.push(id);
      } else if (allowed.has(el.type)) {
        matchedIds.push(id);
      } else {
        mismatchedIds.push(id);
      }
    }
    return {
      valid: missingIds.length === 0 && mismatchedIds.length === 0,
      matchedIds,
      mismatchedIds,
      missingIds,
    };
  }

  getElementMetadata(elementId: string): Record<string, unknown> | null {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    const meta = el.custom ?? el.metadata ?? null;
    return meta ? Tools.deepClone(meta) : null;
  }

  getElementsMetadataByIds(
    elementIds: readonly string[]
  ): Record<string, Record<string, unknown> | null> {
    const result: Record<string, Record<string, unknown> | null> = {};
    for (const id of elementIds) {
      if (this._model.getElement(id)) {
        result[id] = this.getElementMetadata(id);
      }
    }
    return result;
  }

  setElementMetadata(
    elementId: string,
    metadata: Record<string, unknown> | null,
    options?: { merge?: boolean }
  ): boolean {
    const el = this._model.getElement(elementId);
    if (!el) return false;
    const prev = el.custom ?? el.metadata ?? {};
    const nextMeta =
      metadata === null
        ? null
        : options?.merge
          ? { ...prev, ...metadata }
          : { ...metadata };
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: [
        {
          id: elementId,
          patch: {
            custom: nextMeta,
            metadata: nextMeta ?? {},
          },
        },
      ],
    });
  }

  setElementsMetadata(
    updates:
      | Record<string, Record<string, unknown> | null>
      | Array<{ id: string; metadata: Record<string, unknown> | null }>,
    options?: { merge?: boolean }
  ): boolean {
    const entries = Array.isArray(updates)
      ? updates
      : Object.entries(updates).map(([id, metadata]) => ({ id, metadata }));
    const cmdUpdates: Array<{ id: string; patch: Record<string, unknown> }> = [];
    for (const entry of entries) {
      const el = this._model.getElement(entry.id);
      if (!el) continue;
      const prev = el.custom ?? el.metadata ?? {};
      const nextMeta =
        entry.metadata === null
          ? null
          : options?.merge
            ? { ...prev, ...entry.metadata }
            : { ...entry.metadata };
      cmdUpdates.push({
        id: entry.id,
        patch: {
          custom: nextMeta,
          metadata: nextMeta ?? {},
        },
      });
    }
    if (cmdUpdates.length === 0) return false;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: cmdUpdates,
    });
  }

  updateElement(
    idOrPayload:
      | string
      | { id?: string; element: IBoardElement }
      | (Partial<IBoardElement> & { id: string }),
    patch?: ({ element: IBoardElement } | (Partial<IBoardElement> & Record<string, unknown>))
  ): boolean {
    if (typeof idOrPayload === 'string') {
      if (!patch) return false;
      if ('element' in patch && patch.element && typeof patch.element === 'object' && 'type' in patch.element) {
        return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId: this.getId(),
          updates: [{ id: idOrPayload, element: patch.element as IBoardElement }],
        });
      }
      return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: this.getId(),
        updates: [{ id: idOrPayload, patch: patch as Partial<IBoardElement> & Record<string, unknown> }],
      });
    }
    if ('element' in idOrPayload && idOrPayload.element) {
      const targetId = idOrPayload.id ?? idOrPayload.element.id;
      return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: this.getId(),
        updates: [{ id: targetId, element: idOrPayload.element }],
      });
    }
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: [{ id: idOrPayload.id, patch: idOrPayload }],
    });
  }

  removeElement(elementId: string): boolean {
    return this.deleteElements([elementId]);
  }

  removeElements(elementIds: readonly string[]): boolean {
    return this.deleteElements([...elementIds]);
  }

  deleteElements(elementIds: string[]): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this.getId(),
      elementIds,
    });
  }

  // ==========================================================================
  // 3. Geometry, Transform, Z-Order & Auto-Layout Engine
  // ==========================================================================

  getElementBounds(elementId: string): IBoardProRect | null {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    if (el.type === 'connector') {
      const routed = computeBoardConnectorPath(el, this._model.getElementsMap());
      return toProRect(
        routed.bounds.x,
        routed.bounds.y,
        routed.bounds.width,
        routed.bounds.height
      );
    }
    return toProRect(el.x, el.y, el.width, el.height);
  }

  getElementsBoundsByIds(elementIds: readonly string[]): Record<string, IBoardProRect> {
    const out: Record<string, IBoardProRect> = {};
    for (const id of elementIds) {
      const b = this.getElementBounds(id);
      if (b) out[id] = b;
    }
    return out;
  }

  getElementCenter(elementId: string): { x: number; y: number } | null {
    const b = this.getElementBounds(elementId);
    if (!b) return null;
    return {
      x: b.left + b.width / 2,
      y: b.top + b.height / 2,
    };
  }

  getElementsCentersByIds(
    elementIds: readonly string[]
  ): Record<string, { x: number; y: number }> {
    const out: Record<string, { x: number; y: number }> = {};
    for (const id of elementIds) {
      const c = this.getElementCenter(id);
      if (c) out[id] = c;
    }
    return out;
  }

  getElementGeometry(elementId: string): IBoardElementGeometry | null {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    const bounds = this.getElementBounds(elementId)!;
    const tf = el.transform;
    const localLeft = tf?.left ?? el.x;
    const localTop = tf?.top ?? el.y;
    const cx = bounds.left + bounds.width / 2;
    const cy = bounds.top + bounds.height / 2;
    return {
      id: el.id,
      type: el.type,
      bounds,
      localBounds: toProRect(localLeft, localTop, el.width, el.height),
      center: { x: cx, y: cy },
      rotation: el.rotation ?? tf?.rotation ?? 0,
      ...(el.parentId ? { parentId: el.parentId } : {}),
      ...(el.laneId ? { laneId: el.laneId } : {}),
      connectionSites: [
        { siteId: BoardConnectorSite.Top, x: cx, y: bounds.top },
        { siteId: BoardConnectorSite.Right, x: bounds.right, y: cy },
        { siteId: BoardConnectorSite.Bottom, x: cx, y: bounds.bottom },
        { siteId: BoardConnectorSite.Left, x: bounds.left, y: cy },
      ],
    };
  }

  getElementsGeometry(): IBoardElementGeometry[] {
    return this._model
      .getElementsOrdered()
      .map((el) => this.getElementGeometry(el.id))
      .filter((g): g is IBoardElementGeometry => Boolean(g));
  }

  getElementsGeometryByIds(
    elementIds: readonly string[]
  ): Record<string, IBoardElementGeometry> {
    const out: Record<string, IBoardElementGeometry> = {};
    for (const id of elementIds) {
      const g = this.getElementGeometry(id);
      if (g) out[id] = g;
    }
    return out;
  }

  getElementsBoundingRect(): IBoardProRect | null {
    const ids = this._model
      .getElementsOrdered()
      .filter((el) => !el.hidden)
      .map((el) => el.id);
    return this.getElementsBoundingRectByIds(ids);
  }

  getElementsBoundingRectByIds(elementIds: readonly string[]): IBoardProRect | null {
    const boundsList = elementIds
      .map((id) => this.getElementBounds(id))
      .filter((b): b is IBoardProRect => Boolean(b));
    if (boundsList.length === 0) return null;
    const minLeft = Math.min(...boundsList.map((b) => b.left));
    const minTop = Math.min(...boundsList.map((b) => b.top));
    const maxRight = Math.max(...boundsList.map((b) => b.right));
    const maxBottom = Math.max(...boundsList.map((b) => b.bottom));
    return toProRect(minLeft, minTop, maxRight - minLeft, maxBottom - minTop);
  }

  getElementLayout(elementId: string): IBoardElementLayoutInfo | null {
    const ordered = this._model.getElementsOrdered();
    const zIndex = ordered.findIndex((e) => e.id === elementId);
    if (zIndex === -1) return null;
    const el = ordered[zIndex];
    const bounds = this.getElementBounds(elementId)!;
    return {
      id: el.id,
      type: el.type,
      bounds,
      localTransform: {
        left: el.transform?.left ?? el.x,
        top: el.transform?.top ?? el.y,
        width: el.width,
        height: el.height,
        rotation: el.rotation ?? el.transform?.rotation ?? 0,
      },
      ...(el.parentId ? { parentId: el.parentId } : {}),
      ...(el.laneId ? { laneId: el.laneId } : {}),
      zIndex,
    };
  }

  getNextAvailableBounds(options?: {
    width?: number;
    height?: number;
    placement?: BoardFacadeNextAvailableBoundsPlacement | 'right' | 'below';
    gap?: number;
    anchorElementId?: string;
    parentId?: string;
  }): IBoardProRect {
    const width = options?.width ?? 200;
    const height = options?.height ?? 120;
    const gap = options?.gap ?? 32;
    const placement = options?.placement ?? 'right';

    if (options?.anchorElementId) {
      const anchor = this.getElementBounds(options.anchorElementId);
      if (anchor) {
        return placement === 'below'
          ? toProRect(anchor.left, anchor.bottom + gap, width, height)
          : toProRect(anchor.right + gap, anchor.top, width, height);
      }
    }

    const candidates = options?.parentId
      ? this.getContainerChildren(options.parentId).map((c) => c.id)
      : this._model.getElementsOrdered().map((e) => e.id);
    const allRect = this.getElementsBoundingRectByIds(candidates);
    if (!allRect) {
      if (options?.parentId) {
        const parentBounds = this.getElementBounds(options.parentId);
        if (parentBounds) {
          return toProRect(parentBounds.left + 24, parentBounds.top + 48, width, height);
        }
      }
      return toProRect(80, 80, width, height);
    }

    return placement === 'below'
      ? toProRect(allRect.left, allRect.bottom + gap, width, height)
      : toProRect(allRect.right + gap, allRect.top, width, height);
  }

  setElementTransform(elementId: string, transform: Partial<IBoardElementTransform>): boolean {
    const el = this._model.getElement(elementId);
    if (!el) return false;
    const nextTransform: IBoardElementTransform = {
      left: el.transform?.left ?? el.x,
      top: el.transform?.top ?? el.y,
      width: el.width,
      height: el.height,
      rotation: el.rotation ?? el.transform?.rotation ?? 0,
      ...(el.transform ?? {}),
      ...transform,
    };
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: [{ id: elementId, patch: { transform: nextTransform } }],
    });
  }

  setElementsTransform(
    updates:
      | Record<string, Partial<IBoardElementTransform>>
      | Array<{ id: string; transform: Partial<IBoardElementTransform> }>
  ): boolean {
    const list = Array.isArray(updates)
      ? updates
      : Object.entries(updates).map(([id, transform]) => ({ id, transform }));
    const cmdUpdates: Array<{ id: string; patch: { transform: IBoardElementTransform } }> = [];
    for (const item of list) {
      const el = this._model.getElement(item.id);
      if (!el) continue;
      cmdUpdates.push({
        id: item.id,
        patch: {
          transform: {
            left: el.transform?.left ?? el.x,
            top: el.transform?.top ?? el.y,
            width: el.width,
            height: el.height,
            rotation: el.rotation ?? el.transform?.rotation ?? 0,
            ...(el.transform ?? {}),
            ...item.transform,
          },
        },
      });
    }
    if (cmdUpdates.length === 0) return false;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: cmdUpdates,
    });
  }

  translateElement(
    elementId: string,
    deltaOrX: { dx?: number; dy?: number; x?: number; y?: number } | number,
    deltaY?: number
  ): boolean {
    if (typeof deltaOrX === 'object' && deltaOrX !== null) {
      return this.translateElements([elementId], deltaOrX);
    }
    return this.translateElements([elementId], deltaOrX, deltaY ?? 0);
  }

  translateElements(
    elementIds: readonly string[],
    deltaOrX: { dx?: number; dy?: number; x?: number; y?: number } | number,
    maybeDeltaY?: number
  ): boolean {
    const deltaX =
      typeof deltaOrX === 'object' && deltaOrX !== null
        ? (deltaOrX.dx ?? deltaOrX.x ?? 0)
        : deltaOrX;
    const deltaY =
      typeof deltaOrX === 'object' && deltaOrX !== null
        ? (deltaOrX.dy ?? deltaOrX.y ?? 0)
        : (maybeDeltaY ?? 0);
    // Filter out descendants whose ancestor is already in `elementIds` so they don't shift twice
    const selectedSet = new Set(elementIds);
    const rootMoveIds = elementIds.filter((id) => {
      const chain = this._model.getElementParentChainIds(id);
      return !chain.some((pid) => selectedSet.has(pid));
    });

    const cmdUpdates: Array<{ id: string; patch: { transform: IBoardElementTransform } }> = [];
    for (const id of rootMoveIds) {
      const el = this._model.getElement(id);
      if (!el) continue;
      const curLeft = el.transform?.left ?? el.x;
      const curTop = el.transform?.top ?? el.y;
      cmdUpdates.push({
        id,
        patch: {
          transform: {
            ...(el.transform ?? {}),
            left: curLeft + deltaX,
            top: curTop + deltaY,
            width: el.width,
            height: el.height,
            rotation: el.rotation ?? el.transform?.rotation ?? 0,
          },
        },
      });
    }
    if (cmdUpdates.length === 0) return false;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: cmdUpdates,
    });
  }

  alignElements(
    elementIds: readonly string[],
    alignment: BoardFacadeElementAlignment | BoardAlignmentMode
  ): boolean;
  alignElements(alignment: BoardAlignmentMode, elementIds?: string[]): boolean;
  alignElements(
    first: readonly string[] | BoardAlignmentMode,
    second?: BoardFacadeElementAlignment | BoardAlignmentMode | string[]
  ): boolean {
    if (Array.isArray(first)) {
      return this._commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
        unitId: this.getId(),
        alignment: (second as BoardAlignmentMode) ?? 'left',
        elementIds: [...first],
      });
    }
    return this._commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
      unitId: this.getId(),
      alignment: first as BoardAlignmentMode,
      elementIds: second as string[] | undefined,
    });
  }

  distributeElements(
    elementIds: readonly string[],
    distribution: BoardFacadeElementDistribution | 'horizontal' | 'vertical'
  ): boolean {
    const mode: BoardAlignmentMode =
      distribution === BoardFacadeElementDistribution.Vertical
        ? 'distribute-v'
        : 'distribute-h';
    return this._commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
      unitId: this.getId(),
      alignment: mode,
      elementIds: [...elementIds],
    });
  }

  arrangeElements(
    elementIds: readonly string[],
    options?: {
      mode?: 'grid' | 'circle' | 'layers' | 'row' | 'column';
      columns?: number;
      gapX?: number;
      gapY?: number;
      originX?: number;
      originY?: number;
      radius?: number;
    }
  ): boolean {
    const mode = options?.mode ?? 'grid';
    if (mode === 'circle') {
      return this.arrangeElementsInCircle(elementIds, {
        centerX: options?.originX,
        centerY: options?.originY,
        radius: options?.radius,
      });
    }
    if (mode === 'layers') {
      return this.arrangeElementsInLayers(elementIds, {
        left: options?.originX,
        top: options?.originY,
      });
    }
    const columns =
      mode === 'row'
        ? Math.max(1, elementIds.length)
        : mode === 'column'
          ? 1
          : options?.columns;
    return this.arrangeElementsInGrid(elementIds, {
      columns,
      gapX: options?.gapX,
      gapY: options?.gapY,
      left: options?.originX,
      top: options?.originY,
    });
  }

  arrangeElementsInGrid(
    elementIds: readonly string[],
    options?: {
      columns?: number;
      gapX?: number;
      gapY?: number;
      left?: number;
      top?: number;
    }
  ): boolean {
    const targets = elementIds
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el && el.type !== 'connector'));
    if (targets.length === 0) return false;

    const cols = Math.max(1, options?.columns ?? Math.ceil(Math.sqrt(targets.length)));
    const gapX = options?.gapX ?? 32;
    const gapY = options?.gapY ?? 32;
    const startX = options?.left ?? Math.min(...targets.map((t) => t.x));
    const startY = options?.top ?? Math.min(...targets.map((t) => t.y));

    const maxColWidths: number[] = Array.from({ length: cols }, () => 0);
    const maxRowHeights: number[] = [];
    targets.forEach((el, idx) => {
      const col = idx % cols;
      const row = Math.floor(idx / cols);
      maxColWidths[col] = Math.max(maxColWidths[col], el.width);
      maxRowHeights[row] = Math.max(maxRowHeights[row] ?? 0, el.height);
    });

    const colOffsets: number[] = [];
    let accX = startX;
    for (let c = 0; c < cols; c += 1) {
      colOffsets.push(accX);
      accX += maxColWidths[c] + gapX;
    }
    const rowOffsets: number[] = [];
    let accY = startY;
    for (let r = 0; r < maxRowHeights.length; r += 1) {
      rowOffsets.push(accY);
      accY += maxRowHeights[r] + gapY;
    }

    const updates = targets.map((el, idx) => {
      const col = idx % cols;
      const row = Math.floor(idx / cols);
      return {
        id: el.id,
        patch: {
          x: Math.round(colOffsets[col]),
          y: Math.round(rowOffsets[row]),
        },
      };
    });

    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  arrangeElementsInCircle(
    elementIds: readonly string[],
    options?: {
      centerX?: number;
      centerY?: number;
      radius?: number;
      startAngleDeg?: number;
    }
  ): boolean {
    const targets = elementIds
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el && el.type !== 'connector'));
    if (targets.length === 0) return false;

    const bbox = this.getElementsBoundingRectByIds(targets.map((t) => t.id));
    const cx = options?.centerX ?? (bbox ? bbox.left + bbox.width / 2 : 400);
    const cy = options?.centerY ?? (bbox ? bbox.top + bbox.height / 2 : 320);
    const radius = options?.radius ?? Math.max(140, targets.length * 42);
    const startRad = ((options?.startAngleDeg ?? -90) * Math.PI) / 180;

    const updates = targets.map((el, idx) => {
      const angle = startRad + (idx * Math.PI * 2) / targets.length;
      return {
        id: el.id,
        patch: {
          x: Math.round(cx + Math.cos(angle) * radius - el.width / 2),
          y: Math.round(cy + Math.sin(angle) * radius - el.height / 2),
        },
      };
    });

    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  arrangeElementsInLayers(
    layersOrIds: ReadonlyArray<readonly string[]> | readonly string[],
    options?: {
      direction?: BoardFacadeLayeredLayoutDirection | 'vertical' | 'horizontal';
      alignment?: BoardFacadeLayeredLayoutAlignment | 'start' | 'center' | 'end';
      layerGap?: number;
      nodeGap?: number;
      left?: number;
      top?: number;
      connectMode?: BoardFacadeLayeredConnectionMode;
    }
  ): boolean {
    let layers: string[][];
    if (layersOrIds.length > 0 && Array.isArray(layersOrIds[0])) {
      layers = (layersOrIds as ReadonlyArray<readonly string[]>).map((l) => [...l]);
    } else {
      const flatIds = [...(layersOrIds as readonly string[])];
      // Topological layering from existing connectors among `flatIds`
      const idSet = new Set(flatIds);
      const inDegree = new Map<string, number>();
      const adj = new Map<string, string[]>();
      for (const id of flatIds) {
        inDegree.set(id, 0);
        adj.set(id, []);
      }
      for (const el of this._model.getElementsOrdered()) {
        if (el.type !== 'connector') continue;
        const u = el.from?.elementId;
        const v = el.to?.elementId;
        if (u && v && idSet.has(u) && idSet.has(v) && u !== v) {
          adj.get(u)!.push(v);
          inDegree.set(v, (inDegree.get(v) ?? 0) + 1);
        }
      }
      layers = [];
      const visited = new Set<string>();
      let frontier = flatIds.filter((id) => (inDegree.get(id) ?? 0) === 0);
      if (frontier.length === 0 && flatIds.length > 0) {
        frontier = [flatIds[0]];
      }
      while (frontier.length > 0) {
        layers.push(frontier);
        const nextFrontier: string[] = [];
        for (const u of frontier) {
          visited.add(u);
          for (const v of adj.get(u) ?? []) {
            if (visited.has(v)) continue;
            const deg = (inDegree.get(v) ?? 1) - 1;
            inDegree.set(v, deg);
            if (deg <= 0 && !nextFrontier.includes(v)) {
              nextFrontier.push(v);
            }
          }
        }
        frontier = nextFrontier;
      }
      const unvisited = flatIds.filter((id) => !visited.has(id));
      if (unvisited.length > 0) layers.push(unvisited);
    }

    const validLayers = layers
      .map((layer) =>
        layer
          .map((id) => this._model.getElement(id))
          .filter((el): el is IBoardElement => Boolean(el && el.type !== 'connector'))
      )
      .filter((layer) => layer.length > 0);
    if (validLayers.length === 0) return false;

    const direction = options?.direction ?? BoardFacadeLayeredLayoutDirection.Vertical;
    const alignment = options?.alignment ?? BoardFacadeLayeredLayoutAlignment.Center;
    const layerGap = options?.layerGap ?? 80;
    const nodeGap = options?.nodeGap ?? 36;
    const allNodes = validLayers.flat();
    const baseLeft = options?.left ?? Math.min(...allNodes.map((n) => n.x));
    const baseTop = options?.top ?? Math.min(...allNodes.map((n) => n.y));

    const updates: Array<{ id: string; patch: { x: number; y: number } }> = [];

    if (direction === BoardFacadeLayeredLayoutDirection.Vertical) {
      const layerWidths = validLayers.map(
        (layer) =>
          layer.reduce((s, n) => s + n.width, 0) + Math.max(0, layer.length - 1) * nodeGap
      );
      const maxSpan = Math.max(...layerWidths);
      let cursorY = baseTop;
      validLayers.forEach((layer, lIdx) => {
        const lw = layerWidths[lIdx];
        let cursorX =
          alignment === BoardFacadeLayeredLayoutAlignment.Start
            ? baseLeft
            : alignment === BoardFacadeLayeredLayoutAlignment.End
              ? baseLeft + (maxSpan - lw)
              : baseLeft + (maxSpan - lw) / 2;
        let maxH = 0;
        for (const node of layer) {
          updates.push({ id: node.id, patch: { x: Math.round(cursorX), y: Math.round(cursorY) } });
          cursorX += node.width + nodeGap;
          maxH = Math.max(maxH, node.height);
        }
        cursorY += maxH + layerGap;
      });
    } else {
      const layerHeights = validLayers.map(
        (layer) =>
          layer.reduce((s, n) => s + n.height, 0) + Math.max(0, layer.length - 1) * nodeGap
      );
      const maxSpan = Math.max(...layerHeights);
      let cursorX = baseLeft;
      validLayers.forEach((layer, lIdx) => {
        const lh = layerHeights[lIdx];
        let cursorY =
          alignment === BoardFacadeLayeredLayoutAlignment.Start
            ? baseTop
            : alignment === BoardFacadeLayeredLayoutAlignment.End
              ? baseTop + (maxSpan - lh)
              : baseTop + (maxSpan - lh) / 2;
        let maxW = 0;
        for (const node of layer) {
          updates.push({ id: node.id, patch: { x: Math.round(cursorX), y: Math.round(cursorY) } });
          cursorY += node.height + nodeGap;
          maxW = Math.max(maxW, node.width);
        }
        cursorX += maxW + layerGap;
      });
    }

    const ok = this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });

    if (ok && options?.connectMode && validLayers.length >= 2) {
      const newConnectors: Array<Partial<IBoardElement> & { type: 'connector' }> = [];
      for (let i = 0; i < validLayers.length - 1; i += 1) {
        const curr = validLayers[i];
        const next = validLayers[i + 1];
        if (options.connectMode === BoardFacadeLayeredConnectionMode.Pairwise) {
          const count = Math.min(curr.length, next.length);
          for (let k = 0; k < count; k += 1) {
            newConnectors.push(
              createBoardConnectorElement({
                start: {
                  kind: 'shapeSite',
                  shapeId: curr[k].id,
                  connectionSiteId:
                    direction === 'horizontal'
                      ? BoardConnectorSite.Right
                      : BoardConnectorSite.Bottom,
                },
                end: {
                  kind: 'shapeSite',
                  shapeId: next[k].id,
                  connectionSiteId:
                    direction === 'horizontal' ? BoardConnectorSite.Left : BoardConnectorSite.Top,
                },
              })
            );
          }
        } else if (options.connectMode === BoardFacadeLayeredConnectionMode.Fan) {
          const hub = curr[0];
          for (const target of next) {
            newConnectors.push(
              createBoardConnectorElement({
                start: {
                  kind: 'shapeSite',
                  shapeId: hub.id,
                  connectionSiteId:
                    direction === 'horizontal'
                      ? BoardConnectorSite.Right
                      : BoardConnectorSite.Bottom,
                },
                end: {
                  kind: 'shapeSite',
                  shapeId: target.id,
                  connectionSiteId:
                    direction === 'horizontal' ? BoardConnectorSite.Left : BoardConnectorSite.Top,
                },
              })
            );
          }
        } else if (options.connectMode === BoardFacadeLayeredConnectionMode.Complete) {
          for (const u of curr) {
            for (const v of next) {
              newConnectors.push(
                createBoardConnectorElement({
                  start: {
                    kind: 'shapeSite',
                    shapeId: u.id,
                    connectionSiteId:
                      direction === 'horizontal'
                        ? BoardConnectorSite.Right
                        : BoardConnectorSite.Bottom,
                  },
                  end: {
                    kind: 'shapeSite',
                    shapeId: v.id,
                    connectionSiteId:
                      direction === 'horizontal' ? BoardConnectorSite.Left : BoardConnectorSite.Top,
                  },
                })
              );
            }
          }
        }
      }
      if (newConnectors.length > 0) {
        this.addElements(newConnectors, { select: false });
      }
    }

    return ok;
  }

  fitElementsIntoBounds(
    elementIds: readonly string[],
    bounds: { left: number; top: number; width: number; height: number },
    options?: { padding?: number; scaleDimensions?: boolean }
  ): boolean {
    const targets = elementIds
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el && el.type !== 'connector'));
    if (targets.length === 0) return false;

    const pad = options?.padding ?? 16;
    const innerLeft = bounds.left + pad;
    const innerTop = bounds.top + pad;
    const innerW = Math.max(40, bounds.width - pad * 2);
    const innerH = Math.max(40, bounds.height - pad * 2);

    const srcRect = this.getElementsBoundingRectByIds(targets.map((t) => t.id));
    if (!srcRect) return false;

    const scale = Math.min(
      innerW / Math.max(1, srcRect.width),
      innerH / Math.max(1, srcRect.height)
    );
    const scaleDims = options?.scaleDimensions !== false;

    const updates = targets.map((el) => {
      const nx = innerLeft + (el.x - srcRect.left) * scale;
      const ny = innerTop + (el.y - srcRect.top) * scale;
      const nw = scaleDims ? Math.max(24, el.width * scale) : el.width;
      const nh = scaleDims ? Math.max(20, el.height * scale) : el.height;
      return {
        id: el.id,
        patch: {
          x: Math.round(nx),
          y: Math.round(ny),
          width: Math.round(nw),
          height: Math.round(nh),
        },
      };
    });

    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  reorderElements(
    elementIds: readonly string[],
    placement: BoardElementOrderPlacement | 'front' | 'forward' | 'backward' | 'back'
  ): boolean {
    const currentOrder = this._model.getElementOrder();
    const targetSet = new Set(elementIds.filter((id) => Boolean(this._model.getElement(id))));
    if (targetSet.size === 0) return false;

    let nextOrder = [...currentOrder];
    if (placement === 'front') {
      const moving = nextOrder.filter((id) => targetSet.has(id));
      nextOrder = [...nextOrder.filter((id) => !targetSet.has(id)), ...moving];
    } else if (placement === 'back') {
      const moving = nextOrder.filter((id) => targetSet.has(id));
      nextOrder = [...moving, ...nextOrder.filter((id) => !targetSet.has(id))];
    } else if (placement === 'forward') {
      for (let i = nextOrder.length - 2; i >= 0; i -= 1) {
        if (targetSet.has(nextOrder[i]) && !targetSet.has(nextOrder[i + 1])) {
          const tmp = nextOrder[i];
          nextOrder[i] = nextOrder[i + 1];
          nextOrder[i + 1] = tmp;
        }
      }
    } else if (placement === 'backward') {
      for (let i = 1; i < nextOrder.length; i += 1) {
        if (targetSet.has(nextOrder[i]) && !targetSet.has(nextOrder[i - 1])) {
          const tmp = nextOrder[i];
          nextOrder[i] = nextOrder[i - 1];
          nextOrder[i - 1] = tmp;
        }
      }
    }

    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch: { elementOrder: nextOrder },
    });
  }

  bringElementsForward(elementIds: readonly string[]): boolean {
    return this.reorderElements(elementIds, 'forward');
  }

  bringElementsToFront(elementIds: readonly string[]): boolean {
    return this.reorderElements(elementIds, 'front');
  }

  sendElementsBackward(elementIds: readonly string[]): boolean {
    return this.reorderElements(elementIds, 'backward');
  }

  sendElementsToBack(elementIds: readonly string[]): boolean {
    return this.reorderElements(elementIds, 'back');
  }

  analyzeModelLayout(elementIds?: readonly string[]): IBoardLayoutAnalysis {
    const candidates = (
      elementIds
        ? elementIds.map((id) => this._model.getElement(id))
        : this._model.getElementsOrdered()
    ).filter(
      (el): el is IBoardElement =>
        Boolean(el && !el.hidden && el.type !== 'connector' && el.type !== 'ink')
    );

    const boundingRect = this.getElementsBoundingRectByIds(candidates.map((c) => c.id));
    const overlaps: Array<{ firstId: string; secondId: string; area: number }> = [];
    const outOfContainerIds: string[] = [];
    const issues: IBoardLayoutIssue[] = [];

    // Check overlaps among sibling non-container leaf nodes
    for (let i = 0; i < candidates.length; i += 1) {
      const a = candidates[i];
      if (a.parentId) {
        const parent = this._model.getElement(a.parentId);
        if (parent && isContainerLikeElement(parent)) {
          if (
            a.x < parent.x - 1 ||
            a.y < parent.y - 1 ||
            a.x + a.width > parent.x + parent.width + 1 ||
            a.y + a.height > parent.y + parent.height + 1
          ) {
            outOfContainerIds.push(a.id);
            issues.push({
              kind: 'outOfContainer',
              elementIds: [a.id, parent.id],
              severity: 'warning',
              message: `Element ${a.id} extends outside parent container ${parent.id}.`,
            });
          }
        }
      }

      if (isContainerLikeElement(a)) continue;
      for (let j = i + 1; j < candidates.length; j += 1) {
        const b = candidates[j];
        if (isContainerLikeElement(b)) continue;
        if ((a.parentId ?? '') !== (b.parentId ?? '')) continue;
        const ix = Math.max(0, Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x));
        const iy = Math.max(0, Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y));
        const area = ix * iy;
        if (area > 4) {
          overlaps.push({ firstId: a.id, secondId: b.id, area });
          issues.push({
            kind: 'overlap',
            elementIds: [a.id, b.id],
            severity: 'warning',
            message: `Elements ${a.id} and ${b.id} overlap by ${Math.round(area)} sq px.`,
          });
        }
      }
    }

    return {
      elementCount: candidates.length,
      boundingRect,
      overlaps,
      outOfContainerIds,
      issues,
    };
  }

  analyzeRenderedLayout(
    focusPaddingOrElementIds?: number | readonly string[],
    inspection?: IBoardRenderedLayoutInspectionOptions
  ): IBoardLayoutAnalysis | false {
    const snap = this._model.getSnapshot();
    const activePageId = this.getActivePageId();
    if (!snap.pages || !snap.pages[activePageId]) {
      return false;
    }
    const elementIds = Array.isArray(focusPaddingOrElementIds)
      ? focusPaddingOrElementIds
      : inspection?.elementIds;
    const focusPadding =
      typeof focusPaddingOrElementIds === 'number' ? focusPaddingOrElementIds : 0;
    const base = this.analyzeModelLayout(elementIds);
    const boundingRect =
      base.boundingRect && focusPadding !== 0
        ? toProRect(
            base.boundingRect.left - focusPadding,
            base.boundingRect.top - focusPadding,
            Math.max(1, base.boundingRect.width + focusPadding * 2),
            Math.max(1, base.boundingRect.height + focusPadding * 2)
          )
        : base.boundingRect;
    return {
      ...base,
      boundingRect,
      rendered: false,
    };
  }

  analyzeLayout(elementIds?: readonly string[]): IBoardLayoutAnalysis {
    return this.analyzeModelLayout(elementIds);
  }

  planLayout(
    elementIds?: readonly string[],
    options?: {
      strategy?: 'grid' | 'circle' | 'layers' | 'tidy';
      gapX?: number;
      gapY?: number;
      columns?: number;
    }
  ): IBoardLayoutPlan {
    const strategy = options?.strategy ?? 'grid';
    const targets = (
      elementIds
        ? elementIds.map((id) => this._model.getElement(id))
        : this._model
            .getElementsOrdered()
            .filter((el) => !isContainerLikeElement(el) && el.type !== 'connector' && !el.parentId)
    ).filter((el): el is IBoardElement => Boolean(el && el.type !== 'connector'));

    if (targets.length === 0) {
      return { strategy, actions: [], boundingRect: null };
    }

    const cols = Math.max(1, options?.columns ?? Math.ceil(Math.sqrt(targets.length)));
    const gapX = options?.gapX ?? 36;
    const gapY = options?.gapY ?? 36;
    const startX = Math.min(...targets.map((t) => t.x));
    const startY = Math.min(...targets.map((t) => t.y));

    const actions: IBoardLayoutPlanAction[] = [];
    if (strategy === 'circle') {
      const radius = Math.max(140, targets.length * 42);
      const cx = startX + radius;
      const cy = startY + radius;
      targets.forEach((el, idx) => {
        const angle = -Math.PI / 2 + (idx * Math.PI * 2) / targets.length;
        const nx = Math.round(cx + Math.cos(angle) * radius - el.width / 2);
        const ny = Math.round(cy + Math.sin(angle) * radius - el.height / 2);
        actions.push({
          elementId: el.id,
          from: toProRect(el.x, el.y, el.width, el.height),
          to: toProRect(nx, ny, el.width, el.height),
        });
      });
    } else {
      const colWidths = Array.from({ length: cols }, () => 0);
      const rowHeights: number[] = [];
      targets.forEach((el, idx) => {
        const c = idx % cols;
        const r = Math.floor(idx / cols);
        colWidths[c] = Math.max(colWidths[c], el.width);
        rowHeights[r] = Math.max(rowHeights[r] ?? 0, el.height);
      });
      const colX: number[] = [];
      let cx = startX;
      for (let c = 0; c < cols; c += 1) {
        colX.push(cx);
        cx += colWidths[c] + gapX;
      }
      const rowY: number[] = [];
      let ry = startY;
      for (let r = 0; r < rowHeights.length; r += 1) {
        rowY.push(ry);
        ry += rowHeights[r] + gapY;
      }
      targets.forEach((el, idx) => {
        const c = idx % cols;
        const r = Math.floor(idx / cols);
        actions.push({
          elementId: el.id,
          from: toProRect(el.x, el.y, el.width, el.height),
          to: toProRect(Math.round(colX[c]), Math.round(rowY[r]), el.width, el.height),
        });
      });
    }

    const minL = Math.min(...actions.map((a) => a.to.left));
    const minT = Math.min(...actions.map((a) => a.to.top));
    const maxR = Math.max(...actions.map((a) => a.to.right ?? a.to.left + a.to.width));
    const maxB = Math.max(...actions.map((a) => a.to.bottom ?? a.to.top + a.to.height));

    return {
      strategy,
      actions,
      boundingRect: toProRect(minL, minT, maxR - minL, maxB - minT),
    };
  }

  applyLayoutPlan(plan: IBoardLayoutPlan): boolean {
    if (!plan?.actions?.length) return false;
    const updates = plan.actions.map((act) => ({
      id: act.elementId,
      patch: {
        x: act.to.left,
        y: act.to.top,
        width: act.to.width,
        height: act.to.height,
      },
    }));
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  resolveCaptureBounds(options?: {
    elementIds?: readonly string[];
    frameId?: string;
    padding?: number;
  }): IBoardProRect & { ok: true; bounds: IBoardProRect } {
    const pad = options?.padding ?? 24;
    if (options?.elementIds && options.elementIds.length > 0) {
      const rect = this.getElementsBoundingRectByIds(options.elementIds);
      if (rect) {
        const resolved = toProRect(
          rect.left - pad,
          rect.top - pad,
          rect.width + pad * 2,
          rect.height + pad * 2
        );
        return { ...resolved, ok: true, bounds: resolved };
      }
    }
    const b = computeBoardBounds(this._model.save(), options?.frameId, pad);
    const resolved = toProRect(b.x, b.y, b.width, b.height);
    return { ...resolved, ok: true, bounds: resolved };
  }

  // ==========================================================================
  // 4. Shapes, Text, Images, Ink, Connectors & Diagram Relations
  // ==========================================================================

  insertShape(options?: {
    id?: string;
    shapeType?: ShapeTypeEnum | string;
    transform?: IBoardElementTransform;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    rotation?: number;
    text?: string;
    fillColor?: string;
    strokeColor?: string;
    strokeWidth?: number;
    parentId?: string;
    laneId?: string;
    name?: string;
    shapeData?: IBoardShapeData;
  }): FShape | null {
    const id = options?.id || `shape-${generateRandomId(6)}`;
    const left = options?.transform?.left ?? options?.left ?? 120;
    const top = options?.transform?.top ?? options?.top ?? 120;
    const width = options?.transform?.width ?? options?.width ?? 160;
    const height = options?.transform?.height ?? options?.height ?? 80;
    const rotation = options?.transform?.rotation ?? options?.rotation ?? 0;
    const shapeEl = createBoardTextBoxShapeElement({
      id,
      left,
      top,
      width,
      height,
      rotation,
      shapeType: (options?.shapeType as ShapeTypeEnum) ?? ShapeTypeEnum.RoundRect,
      text: options?.text ?? '',
      fillColor: options?.fillColor ?? '#EFF6FF',
      strokeColor: options?.strokeColor ?? '#2563EB',
      strokeWidth: options?.strokeWidth ?? 1.5,
      isTextBox: false,
      parentId: options?.parentId,
      laneId: options?.laneId,
      name: options?.name,
    });
    if (options?.shapeData) {
      shapeEl.shapeData = { ...shapeEl.shapeData, ...Tools.deepClone(options.shapeData) };
    }
    const ok = this.addElements([shapeEl]);
    if (!ok) return null;
    return new FShape(this._model, this._commandService, id);
  }

  insertShapes(items: Array<NonNullable<Parameters<FBoard['insertShape']>[0]>>): FShape[] {
    if (!items.length) return [];
    const created: Array<{ id: string; el: Partial<IBoardElement> & { type: BoardElementType } }> =
      items.map((item) => {
        const id = item.id || `shape-${generateRandomId(6)}`;
        const left = item.transform?.left ?? item.left ?? 120;
        const top = item.transform?.top ?? item.top ?? 120;
        const width = item.transform?.width ?? item.width ?? 160;
        const height = item.transform?.height ?? item.height ?? 80;
        const rotation = item.transform?.rotation ?? item.rotation ?? 0;
        const el = createBoardTextBoxShapeElement({
          id,
          left,
          top,
          width,
          height,
          rotation,
          shapeType: (item.shapeType as ShapeTypeEnum) ?? ShapeTypeEnum.RoundRect,
          text: item.text ?? '',
          fillColor: item.fillColor ?? '#EFF6FF',
          strokeColor: item.strokeColor ?? '#2563EB',
          strokeWidth: item.strokeWidth ?? 1.5,
          isTextBox: false,
          parentId: item.parentId,
          laneId: item.laneId,
          name: item.name,
        });
        if (item.shapeData) {
          el.shapeData = { ...el.shapeData, ...Tools.deepClone(item.shapeData) };
        }
        return { id, el };
      });
    const ok = this.addElements(created.map((c) => c.el));
    if (!ok) return [];
    return created.map((c) => new FShape(this._model, this._commandService, c.id));
  }

  insertShapeAtPoint(
    point: { x: number; y: number },
    options?: Omit<NonNullable<Parameters<FBoard['insertShape']>[0]>, 'left' | 'top'>
  ): FShape | null {
    const width = options?.transform?.width ?? options?.width ?? 160;
    const height = options?.transform?.height ?? options?.height ?? 80;
    return this.insertShape({
      ...options,
      left: Math.round(point.x - width / 2),
      top: Math.round(point.y - height / 2),
      width,
      height,
    });
  }

  getShape(elementId: string): FShape | FConnectorShape | null {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    if (el.type === 'connector') {
      return new FConnectorShape(this._model, this._commandService, elementId);
    }
    if (el.type === 'shape') {
      return new FShape(this._model, this._commandService, elementId);
    }
    return null;
  }

  getShapes(): Array<FShape | FConnectorShape> {
    return this._model
      .getElementsOrdered()
      .filter((el) => el.type === 'shape' || el.type === 'connector')
      .map((el) =>
        el.type === 'connector'
          ? new FConnectorShape(this._model, this._commandService, el.id)
          : new FShape(this._model, this._commandService, el.id)
      );
  }

  insertText(
    optionsOrText:
      | string
      | {
          id?: string;
          text: string;
          left?: number;
          top?: number;
          width?: number;
          height?: number;
          transform?: IBoardElementTransform;
          textStyle?: IBoardTextStyle;
          parentId?: string;
          laneId?: string;
          name?: string;
        }
  ): IBoardTextElement | null {
    const opts = typeof optionsOrText === 'string' ? { text: optionsOrText } : optionsOrText;
    const id = opts.id || `text-${generateRandomId(6)}`;
    const left = opts.transform?.left ?? opts.left ?? 120;
    const top = opts.transform?.top ?? opts.top ?? 120;
    const width = opts.transform?.width ?? opts.width ?? 240;
    const height = opts.transform?.height ?? opts.height ?? 44;
    const ok = this.addElements([
      {
        id,
        type: 'text',
        text: opts.text,
        fontSize: opts.textStyle?.fontSize ?? 16,
        fontWeight: opts.textStyle?.bold ? 'bold' : 'normal',
        color: opts.textStyle?.color ?? '#0F172A',
        align: 'left',
        ...(opts.textStyle ? { textStyle: { ...opts.textStyle } } : {}),
        x: left,
        y: top,
        width,
        height,
        transform: {
          left,
          top,
          width,
          height,
          rotation: opts.transform?.rotation ?? 0,
        },
        ...(opts.parentId ? { parentId: opts.parentId } : {}),
        ...(opts.laneId ? { laneId: opts.laneId } : {}),
        ...(opts.name ? { name: opts.name } : {}),
      },
    ]);
    if (!ok) return null;
    const el = this._model.getElement(id);
    return el && el.type === 'text' ? Tools.deepClone(el) : null;
  }

  getTextContent(elementId: string): string | null {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    return extractElementPlainText(el);
  }

  setTextContent(elementId: string, text: string): boolean {
    const el = this._model.getElement(elementId);
    if (!el) return false;
    if (el.type === 'shape') {
      new FShape(this._model, this._commandService, elementId).getText().setText(text);
      return true;
    }
    if (el.type === 'sticky' || el.type === 'text' || el.type === 'mindmap' || el.type === 'placeholder') {
      return this.updateElement(elementId, { text });
    }
    if (el.type === 'container') {
      const nextCd = Tools.deepClone(el.containerData);
      nextCd.title = text;
      return this.updateElement(elementId, { title: text, containerData: nextCd });
    }
    if (el.type === 'frame' || el.type === 'swimlane' || el.type === 'entityCard' || el.type === 'chart' || el.type === 'table') {
      return this.updateElement(elementId, { title: text });
    }
    if (el.type === 'connector') {
      return this.setConnectorLabelText(elementId, text);
    }
    return false;
  }

  insertImage(options: {
    id?: string;
    source?: string;
    src?: string;
    imageSourceType?: ImageSourceType;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    transform?: IBoardElementTransform;
    parentId?: string;
    laneId?: string;
    caption?: string;
    name?: string;
  }): IBoardImageElement | null {
    const id = options.id || `image-${generateRandomId(6)}`;
    const src = options.source ?? options.src ?? '';
    const left = options.transform?.left ?? options.left ?? 120;
    const top = options.transform?.top ?? options.top ?? 120;
    const width = options.transform?.width ?? options.width ?? 240;
    const height = options.transform?.height ?? options.height ?? 160;
    const ok = this.addElements([
      {
        id,
        type: 'image',
        src,
        source: src,
        ...(options.imageSourceType ? { imageSourceType: options.imageSourceType } : {}),
        ...(options.caption ? { caption: options.caption } : {}),
        ...(options.name ? { name: options.name } : {}),
        x: left,
        y: top,
        width,
        height,
        transform: {
          left,
          top,
          width,
          height,
          rotation: options.transform?.rotation ?? 0,
        },
        ...(options.parentId ? { parentId: options.parentId } : {}),
        ...(options.laneId ? { laneId: options.laneId } : {}),
      },
    ]);
    if (!ok) return null;
    const el = this._model.getElement(id);
    return el && el.type === 'image' ? Tools.deepClone(el) : null;
  }

  insertInk(options: IBoardInkFacadeInsertOptions): IBoardInkElement | null {
    if (!options?.points?.length) return null;
    const id = options.id || `ink-${generateRandomId(6)}`;
    const stroke = options.stroke ?? options.color ?? '#2563EB';
    const strokeWidth =
      options.strokeWidth ??
      options.width ??
      (options.tool === BoardInkTool.Highlighter ? 14 : 3);
    const opacity =
      options.opacity ?? (options.tool === BoardInkTool.Highlighter ? 0.38 : 1);

    const xs = options.points.map((p) => p.x);
    const ys = options.points.map((p) => p.y);
    const minX = Math.min(...xs);
    const minY = Math.min(...ys);
    const maxX = Math.max(...xs);
    const maxY = Math.max(...ys);
    const width = Math.max(4, maxX - minX);
    const height = Math.max(4, maxY - minY);

    const ok = this.addElements([
      {
        id,
        type: 'ink',
        points: options.points.map((p) => ({
          x: p.x,
          y: p.y,
          ...(typeof p.pressure === 'number' ? { pressure: p.pressure } : {}),
        })),
        strokePoints: options.points.map((p) => ({
          x: p.x,
          y: p.y,
          ...(typeof p.pressure === 'number' ? { pressure: p.pressure } : {}),
          ...(p.pointType ? { pointType: p.pointType } : {}),
          ...(p.inHandle ? { inHandle: { kind: 'in' as const, x: p.inHandle.x, y: p.inHandle.y } } : {}),
          ...(p.outHandle ? { outHandle: { kind: 'out' as const, x: p.outHandle.x, y: p.outHandle.y } } : {}),
        })),
        tool: options.tool ?? BoardInkTool.Pen,
        closed: Boolean(options.closed),
        stroke,
        strokeWidth,
        opacity,
        x: minX,
        y: minY,
        width,
        height,
        transform: {
          left: minX,
          top: minY,
          width,
          height,
          rotation: 0,
        },
        ...(options.parentId ? { parentId: options.parentId } : {}),
        ...(options.laneId ? { laneId: options.laneId } : {}),
        ...(options.name ? { name: options.name } : {}),
        ...(options.custom !== undefined ? { custom: options.custom } : {}),
      },
    ]);
    if (!ok) return null;
    const el = this._model.getElement(id);
    return el && el.type === 'ink' ? Tools.deepClone(el) : null;
  }

  getInks(): IBoardInkElement[] {
    return this._model
      .getElementsOrdered()
      .filter((el): el is IBoardInkElement => el.type === 'ink')
      .map((el) => Tools.deepClone(el));
  }

  private _buildConnectorFromFacadeInput(options: {
    id?: string;
    start?: IBoardProConnectorEndpoint;
    end?: IBoardProConnectorEndpoint;
    fromElementId?: string;
    toElementId?: string;
    fromSite?: BoardConnectorSite;
    toSite?: BoardConnectorSite;
    routing?: BoardConnectorRouting;
    routingMode?: BoardConnectorRoutingMode;
    waypoints?: Array<{ x: number; y: number }>;
    style?: IBoardConnectorStyle;
    label?: (Partial<IBoardConnectorLabel> & { content?: string | IDocumentData }) | string;
    labels?: Array<Partial<IBoardConnectorLabel> & { content?: string | IDocumentData }>;
    parentId?: string;
    name?: string;
  }): IBoardConnectorElement {
    const start: IBoardProConnectorEndpoint =
      options.start ??
      (options.fromElementId
        ? {
            kind: 'shapeSite',
            shapeId: options.fromElementId,
            connectionSiteId: options.fromSite ?? BoardConnectorSite.Right,
          }
        : { kind: 'free', x: 80, y: 80 });
    const end: IBoardProConnectorEndpoint =
      options.end ??
      (options.toElementId
        ? {
            kind: 'shapeSite',
            shapeId: options.toElementId,
            connectionSiteId: options.toSite ?? BoardConnectorSite.Left,
          }
        : { kind: 'free', x: 260, y: 160 });

    const labelObj =
      typeof options.label === 'string'
        ? { content: options.label }
        : options.label;

    return createBoardConnectorElement({
      id: options.id,
      start,
      end,
      routing: options.routing ?? BoardConnectorRouting.Orthogonal,
      routingMode: options.routingMode ?? BoardConnectorRoutingMode.Auto,
      waypoints: options.waypoints,
      style: options.style,
      label: labelObj,
      labels: options.labels,
      parentId: options.parentId,
      name: options.name,
    });
  }

  insertConnector(
    options: Parameters<FBoard['_buildConnectorFromFacadeInput']>[0]
  ): IBoardConnectorElement | null {
    const conn = this._buildConnectorFromFacadeInput(options);
    const ok = this.addElements([conn]);
    if (!ok) return null;
    const saved = this._model.getElement(conn.id);
    return saved && saved.type === 'connector' ? Tools.deepClone(saved) : null;
  }

  insertConnectors(
    items: Array<Parameters<FBoard['_buildConnectorFromFacadeInput']>[0]>
  ): IBoardConnectorElement[] {
    if (!items.length) return [];
    const conns = items.map((it) => this._buildConnectorFromFacadeInput(it));
    const ok = this.addElements(conns);
    if (!ok) return [];
    return conns
      .map((c) => this._model.getElement(c.id))
      .filter((el): el is IBoardConnectorElement => Boolean(el && el.type === 'connector'))
      .map((el) => Tools.deepClone(el));
  }

  getConnectorConnection(connectorId: string): {
    start: IBoardProConnectorEndpoint;
    end: IBoardProConnectorEndpoint;
    routing: BoardConnectorRouting;
    routingMode: BoardConnectorRoutingMode;
  } | null {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return null;
    return {
      start: Tools.deepClone(el.connectorData.start),
      end: Tools.deepClone(el.connectorData.end),
      routing: el.connectorData.routing,
      routingMode: el.connectorData.routingMode,
    };
  }

  setConnectorConnection(
    connectorId: string,
    connection: Partial<{
      start: IBoardProConnectorEndpoint;
      end: IBoardProConnectorEndpoint;
      routing: BoardConnectorRouting;
      routingMode: BoardConnectorRoutingMode;
    }>
  ): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    if (connection.start) nextCd.start = Tools.deepClone(connection.start);
    if (connection.end) nextCd.end = Tools.deepClone(connection.end);
    if (connection.routing) nextCd.routing = connection.routing;
    if (connection.routingMode) nextCd.routingMode = connection.routingMode;
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  getConnectorStyle(connectorId: string): IBoardConnectorStyle | null {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector') return null;
    return Tools.deepClone(
      el.connectorData?.style ?? {
        stroke: el.stroke,
        strokeWidth: el.strokeWidth,
      }
    );
  }

  setConnectorStyle(connectorId: string, style: Partial<IBoardConnectorStyle>): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.style = {
      ...(nextCd.style ?? {}),
      ...Tools.deepClone(style),
    };
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  getConnectorLabels(connectorId: string): IBoardConnectorLabel[] {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector') return [];
    return Tools.deepClone(el.connectorData?.labels ?? []);
  }

  setConnectorLabels(
    connectorId: string,
    labels: Array<Partial<IBoardConnectorLabel> & { content?: string | IDocumentData }>
  ): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.labels = labels.map((lbl, idx) => normalizeConnectorLabel(lbl, idx, connectorId));
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  updateConnectorLabel(
    connectorId: string,
    labelId: string,
    patch: Partial<IBoardConnectorLabel>
  ): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData?.labels) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    const idx = nextCd.labels!.findIndex((l) => l.id === labelId);
    if (idx === -1) return false;
    nextCd.labels![idx] = {
      ...nextCd.labels![idx],
      ...Tools.deepClone(patch),
      id: labelId,
    };
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  removeConnectorLabel(connectorId: string, labelId: string): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData?.labels) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    const beforeLen = nextCd.labels!.length;
    nextCd.labels = nextCd.labels!.filter((l) => l.id !== labelId);
    if (nextCd.labels.length === beforeLen) return false;
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  getConnectorLabelText(connectorId: string, labelId?: string): string | null {
    const labels = this.getConnectorLabels(connectorId);
    if (labels.length === 0) return null;
    const target = labelId ? labels.find((l) => l.id === labelId) : labels[0];
    if (!target) return null;
    return extractConnectorLabelText(target.content);
  }

  setConnectorLabelText(
    connectorId: string,
    labelIdOrText: string,
    maybeText?: string
  ): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    const existing = nextCd.labels ?? [];
    if (maybeText !== undefined) {
      const idx = existing.findIndex((l) => l.id === labelIdOrText);
      if (idx === -1) {
        existing.push(normalizeConnectorLabel({ id: labelIdOrText, content: maybeText }, existing.length, connectorId));
      } else {
        existing[idx].content = maybeText;
      }
    } else if (existing.length === 0) {
      existing.push(normalizeConnectorLabel({ content: labelIdOrText }, 0, connectorId));
    } else {
      existing[0].content = labelIdOrText;
    }
    nextCd.labels = existing;
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  getConnectorLabelStyle(connectorId: string, labelId?: string): IBoardConnectorLabelStyle | null {
    const labels = this.getConnectorLabels(connectorId);
    if (labels.length === 0) return null;
    const target = labelId ? labels.find((l) => l.id === labelId) : labels[0];
    return target?.style ? Tools.deepClone(target.style) : null;
  }

  setConnectorLabelStyle(
    connectorId: string,
    labelIdOrStyle: string | Partial<IBoardConnectorLabelStyle>,
    maybeStyle?: Partial<IBoardConnectorLabelStyle>
  ): boolean {
    const el = this._model.getElement(connectorId);
    if (!el || el.type !== 'connector' || !el.connectorData) return false;
    const nextCd = Tools.deepClone(el.connectorData);
    const existing = nextCd.labels ?? [];
    if (typeof labelIdOrStyle === 'string') {
      if (!maybeStyle) return false;
      const idx = existing.findIndex((l) => l.id === labelIdOrStyle);
      if (idx === -1) return false;
      existing[idx].style = {
        ...(existing[idx].style ?? {}),
        ...Tools.deepClone(maybeStyle),
      };
    } else {
      if (existing.length === 0) {
        existing.push(normalizeConnectorLabel({ content: '', style: labelIdOrStyle }, 0, connectorId));
      } else {
        existing[0].style = {
          ...(existing[0].style ?? {}),
          ...Tools.deepClone(labelIdOrStyle),
        };
      }
    }
    nextCd.labels = existing;
    return this.updateElement(connectorId, { connectorData: nextCd });
  }

  normalizeConnectorRouting(connectorIds?: readonly string[]): boolean {
    const targets = (
      connectorIds
        ? connectorIds.map((id) => this._model.getElement(id))
        : this._model.getElementsOrdered().filter((e) => e.type === 'connector')
    ).filter((el): el is IBoardConnectorElement => Boolean(el && el.type === 'connector'));
    if (targets.length === 0) return false;

    const updates = targets.map((conn) => {
      const nextCd = Tools.deepClone(conn.connectorData);
      if (nextCd) {
        nextCd.routingMode = BoardConnectorRoutingMode.Auto;
        delete nextCd.waypoints;
      }
      const routed = computeBoardConnectorPath(
        { ...conn, waypoints: undefined, connectorData: nextCd },
        this._model.getElementsMap()
      );
      if (nextCd && nextCd.routing === BoardConnectorRouting.Orthogonal) {
        nextCd.orthogonalData = {
          settled: true,
          routePoints: routed.points.map((p, idx) => ({
            id: `${conn.id}-rp-${idx}`,
            x: p.x,
            y: p.y,
            kind: 'auto' as const,
          })),
        };
      }
      return {
        id: conn.id,
        patch: {
          waypoints: undefined,
          ...(nextCd ? { connectorData: nextCd } : {}),
        },
      };
    });

    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  private _buildClassRelationConnector(options: {
    id?: string;
    fromElementId: string;
    toElementId: string;
    relationType?: BoardUMLClassRelationType;
    label?: string;
    sourceMultiplicity?: string;
    targetMultiplicity?: string;
    fromSite?: BoardConnectorSite;
    toSite?: BoardConnectorSite;
  }): IBoardConnectorElement {
    const rel = options.relationType ?? BoardUMLClassRelationType.Association;
    let startMarker: IBoardConnectorMarkerSpec = { type: 'none' };
    let endMarker: IBoardConnectorMarkerSpec = { type: 'none' };
    let dash: number[] | undefined;

    if (rel === BoardUMLClassRelationType.DirectedAssociation) {
      endMarker = { type: 'openArrow' };
    } else if (rel === BoardUMLClassRelationType.Aggregation) {
      startMarker = { type: 'openDiamond' };
    } else if (rel === BoardUMLClassRelationType.Composition) {
      startMarker = { type: 'filledDiamond' };
    } else if (rel === BoardUMLClassRelationType.Generalization) {
      endMarker = { type: 'openTriangle' };
    } else if (rel === BoardUMLClassRelationType.Realization) {
      endMarker = { type: 'openTriangle' };
      dash = [6, 4];
    } else if (rel === BoardUMLClassRelationType.Dependency) {
      endMarker = { type: 'openArrow' };
      dash = [6, 4];
    }

    const labels: Array<Partial<IBoardConnectorLabel> & { content?: string }> = [];
    if (options.label) {
      labels.push({ content: options.label, placement: { pathRatio: 0.5 } });
    }
    if (options.sourceMultiplicity) {
      labels.push({ content: options.sourceMultiplicity, placement: { pathRatio: 0.15 } });
    }
    if (options.targetMultiplicity) {
      labels.push({ content: options.targetMultiplicity, placement: { pathRatio: 0.85 } });
    }

    const conn = createBoardConnectorElement({
      id: options.id,
      start: {
        kind: 'shapeSite',
        shapeId: options.fromElementId,
        connectionSiteId: options.fromSite ?? BoardConnectorSite.Right,
      },
      end: {
        kind: 'shapeSite',
        shapeId: options.toElementId,
        connectionSiteId: options.toSite ?? BoardConnectorSite.Left,
      },
      routing: BoardConnectorRouting.Orthogonal,
      style: {
        stroke: '#334155',
        strokeWidth: 1.8,
        startMarker,
        endMarker,
        ...(dash ? { dash } : {}),
      },
      ...(labels.length > 0 ? { labels } : {}),
    });
    conn.connectorData.meta = { relationKind: 'umlClass', relationType: rel };
    return conn;
  }

  insertClassRelation(
    options: Parameters<FBoard['_buildClassRelationConnector']>[0]
  ): IBoardConnectorElement | null {
    const conn = this._buildClassRelationConnector(options);
    if (!this.addElements([conn])) return null;
    const saved = this._model.getElement(conn.id);
    return saved && saved.type === 'connector' ? Tools.deepClone(saved) : null;
  }

  insertClassRelations(
    items: Array<Parameters<FBoard['_buildClassRelationConnector']>[0]>
  ): IBoardConnectorElement[] {
    if (!items.length) return [];
    const conns = items.map((it) => this._buildClassRelationConnector(it));
    if (!this.addElements(conns)) return [];
    return conns
      .map((c) => this._model.getElement(c.id))
      .filter((el): el is IBoardConnectorElement => Boolean(el && el.type === 'connector'))
      .map((el) => Tools.deepClone(el));
  }

  private _cardinalityToMarker(card?: BoardERDCardinality): IBoardConnectorMarkerSpec {
    switch (card) {
      case 'oneOrMany':
      case 'zeroOrMany':
        return { type: 'crowFoot' };
      case 'zeroOrOne':
      case 'one':
      default:
        return { type: 'bar' };
    }
  }

  private _buildEntityRelationConnector(options: {
    id?: string;
    fromElementId: string;
    toElementId: string;
    relationType?: BoardERDRelationType;
    fromCardinality?: BoardERDCardinality;
    toCardinality?: BoardERDCardinality;
    label?: string;
    fromSite?: BoardConnectorSite;
    toSite?: BoardConnectorSite;
  }): IBoardConnectorElement {
    const relType = options.relationType ?? BoardERDRelationType.Identifying;
    const conn = createBoardConnectorElement({
      id: options.id,
      start: {
        kind: 'shapeSite',
        shapeId: options.fromElementId,
        connectionSiteId: options.fromSite ?? BoardConnectorSite.Right,
      },
      end: {
        kind: 'shapeSite',
        shapeId: options.toElementId,
        connectionSiteId: options.toSite ?? BoardConnectorSite.Left,
      },
      routing: BoardConnectorRouting.Orthogonal,
      style: {
        stroke: '#1E293B',
        strokeWidth: 1.8,
        startMarker: this._cardinalityToMarker(options.fromCardinality ?? 'one'),
        endMarker: this._cardinalityToMarker(options.toCardinality ?? 'zeroOrMany'),
        ...(relType === BoardERDRelationType.NonIdentifying ? { dash: [6, 4] } : {}),
      },
      ...(options.label ? { label: { content: options.label } } : {}),
    });
    conn.connectorData.meta = {
      relationKind: 'erd',
      relationType: relType,
      fromCardinality: options.fromCardinality ?? 'one',
      toCardinality: options.toCardinality ?? 'zeroOrMany',
    };
    return conn;
  }

  insertEntityRelation(
    options: Parameters<FBoard['_buildEntityRelationConnector']>[0]
  ): IBoardConnectorElement | null {
    const conn = this._buildEntityRelationConnector(options);
    if (!this.addElements([conn])) return null;
    const saved = this._model.getElement(conn.id);
    return saved && saved.type === 'connector' ? Tools.deepClone(saved) : null;
  }

  insertEntityRelations(
    items: Array<Parameters<FBoard['_buildEntityRelationConnector']>[0]>
  ): IBoardConnectorElement[] {
    if (!items.length) return [];
    const conns = items.map((it) => this._buildEntityRelationConnector(it));
    if (!this.addElements(conns)) return [];
    return conns
      .map((c) => this._model.getElement(c.id))
      .filter((el): el is IBoardConnectorElement => Boolean(el && el.type === 'connector'))
      .map((el) => Tools.deepClone(el));
  }

  private _buildSequenceMessageConnector(options: {
    id?: string;
    fromLifelineId: string;
    toLifelineId: string;
    messageType?: BoardSequenceMessageType;
    offsetY?: number;
    label?: string;
  }): IBoardConnectorElement {
    const msgType = options.messageType ?? BoardSequenceMessageType.Synchronous;
    const offsetY = options.offsetY ?? 96;
    const isSelf =
      msgType === BoardSequenceMessageType.Self || options.fromLifelineId === options.toLifelineId;
    const dash =
      msgType === BoardSequenceMessageType.Reply || msgType === BoardSequenceMessageType.Create
        ? [6, 4]
        : undefined;
    const endMarker: IBoardConnectorMarkerSpec =
      msgType === BoardSequenceMessageType.Asynchronous || msgType === BoardSequenceMessageType.Reply
        ? { type: 'openArrow' }
        : msgType === BoardSequenceMessageType.Destroy
          ? { type: 'cross' }
          : { type: 'filledTriangle' };

    const conn = createBoardConnectorElement({
      id: options.id,
      start: {
        kind: 'lifeline',
        shapeId: options.fromLifelineId,
        offsetY,
      },
      end: {
        kind: 'lifeline',
        shapeId: options.toLifelineId,
        offsetY: isSelf ? offsetY + 32 : offsetY,
      },
      routing: isSelf ? BoardConnectorRouting.Orthogonal : BoardConnectorRouting.Straight,
      style: {
        stroke: '#334155',
        strokeWidth: 1.8,
        endMarker,
        ...(dash ? { dash } : {}),
      },
      ...(options.label ? { label: { content: options.label } } : {}),
    });
    conn.connectorData.meta = { relationKind: 'sequenceMessage', messageType: msgType };
    return conn;
  }

  insertSequenceMessage(
    options: Parameters<FBoard['_buildSequenceMessageConnector']>[0]
  ): IBoardConnectorElement | null {
    const conn = this._buildSequenceMessageConnector(options);
    if (!this.addElements([conn])) return null;
    const saved = this._model.getElement(conn.id);
    return saved && saved.type === 'connector' ? Tools.deepClone(saved) : null;
  }

  insertSequenceMessages(
    items: Array<Parameters<FBoard['_buildSequenceMessageConnector']>[0]>
  ): IBoardConnectorElement[] {
    if (!items.length) return [];
    const conns = items.map((it) => this._buildSequenceMessageConnector(it));
    if (!this.addElements(conns)) return [];
    return conns
      .map((c) => this._model.getElement(c.id))
      .filter((el): el is IBoardConnectorElement => Boolean(el && el.type === 'connector'))
      .map((el) => Tools.deepClone(el));
  }

  isTreeBranchCollapsed(elementId: string): boolean {
    const el = this._model.getElement(elementId);
    if (!el) return false;
    if (el.type === 'mindmap') return Boolean(el.collapsed);
    return Boolean(el.custom?.treeBranchCollapsed ?? el.metadata?.treeBranchCollapsed);
  }

  setTreeBranchCollapsed(elementId: string, collapsed: boolean): boolean {
    const el = this._model.getElement(elementId);
    if (!el) return false;
    if (el.type === 'mindmap') {
      return this.updateElement(elementId, { collapsed });
    }
    // Hide/show downstream shapes reachable via outgoing connectors from `elementId`
    const allElements = this._model.getElementsOrdered();
    const visited = new Set<string>([elementId]);
    const downstreamIds: string[] = [];
    const queue = [elementId];
    while (queue.length > 0) {
      const curr = queue.shift()!;
      for (const conn of allElements) {
        if (conn.type !== 'connector') continue;
        if (conn.from?.elementId === curr && conn.to?.elementId && !visited.has(conn.to.elementId)) {
          visited.add(conn.to.elementId);
          downstreamIds.push(conn.to.elementId, conn.id);
          queue.push(conn.to.elementId);
        }
      }
    }

    const updates: Array<{ id: string; patch: Record<string, unknown> }> = [
      {
        id: elementId,
        patch: {
          custom: { ...(el.custom ?? {}), treeBranchCollapsed: collapsed },
        },
      },
      ...downstreamIds.map((id) => ({
        id,
        patch: { hidden: collapsed, visible: !collapsed },
      })),
    ];
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  // ==========================================================================
  // 5. Containers & Swimlanes
  // ==========================================================================

  createContainer(options?: ICreateBoardContainerElementOptions): string | null {
    const container = createBoardContainerElement(options);
    return this.addElements([container], { placement: 'back' }) ? container.id : null;
  }

  disbandContainer(containerId: string): boolean {
    const container = this._model.getElement(containerId);
    if (!container || !isContainerLikeElement(container)) return false;

    const children = this.getContainerChildren(containerId);
    if (children.length > 0) {
      this.moveElementsOutOfContainer(children.map((c) => c.id));
    }
    return this.removeElement(containerId);
  }

  wrapElementsInContainer(
    elementIds: readonly string[],
    options?: ICreateBoardContainerElementOptions
  ): string | null {
    const rect = this.getElementsBoundingRectByIds(elementIds);
    if (!rect) return null;
    const padLeft = options?.padding?.left ?? 24;
    const padRight = options?.padding?.right ?? 24;
    const padTop = (options?.headerSize ?? 36) + (options?.padding?.top ?? 16);
    const padBottom = options?.padding?.bottom ?? 24;

    const containerId = options?.id || `container-${generateRandomId(6)}`;
    const container = createBoardContainerElement({
      ...options,
      id: containerId,
      left: Math.round(rect.left - padLeft),
      top: Math.round(rect.top - padTop),
      width: Math.round(rect.width + padLeft + padRight),
      height: Math.round(rect.height + padTop + padBottom),
    });

    if (!this.addElements([container], { placement: 'back' })) return null;
    return this.moveElementsToContainer(elementIds, containerId) ? containerId : null;
  }

  getContainerChildren(containerId: string): IBoardElement[] {
    return this._model
      .getContainerChildIds(containerId)
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el))
      .map((el) => Tools.deepClone(el));
  }

  getContainerDescendants(containerId: string): IBoardElement[] {
    return this._model
      .getContainerDescendantIds(containerId)
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el))
      .map((el) => Tools.deepClone(el));
  }

  getElementParentChain(elementId: string): IBoardElement[] {
    return this._model
      .getElementParentChainIds(elementId)
      .map((id) => this._model.getElement(id))
      .filter((el): el is IBoardElement => Boolean(el))
      .map((el) => Tools.deepClone(el));
  }

  reparentElements(
    elementIds: readonly string[],
    parentId: string | null,
    options?: { laneId?: string | null; preserveWorldPosition?: boolean }
  ): boolean {
    const parentEl = parentId ? this._model.getElement(parentId) : null;
    if (parentId && (!parentEl || !isContainerLikeElement(parentEl))) return false;
    if (
      parentEl &&
      parentEl.type === 'container' &&
      parentEl.containerData?.behavior?.membershipLocked
    ) {
      return false;
    }

    const preserveWorld = options?.preserveWorldPosition !== false;
    const updates: Array<{ id: string; element: IBoardElement }> = [];

    for (const id of elementIds) {
      if (id === parentId) continue;
      const el = this._model.getElement(id);
      if (!el) continue;
      if (el.parentId) {
        const oldParent = this._model.getElement(el.parentId);
        if (
          oldParent &&
          oldParent.type === 'container' &&
          oldParent.containerData?.behavior?.membershipLocked
        ) {
          continue;
        }
      }
      // Prevent cycle if `el` is an ancestor of `parentId`
      if (parentId && this._model.getContainerDescendantIds(id).includes(parentId)) {
        continue;
      }

      const nextEl = Tools.deepClone(el);
      if (parentId && parentEl) {
        nextEl.parentId = parentId;
        if (options?.laneId !== undefined) {
          if (options.laneId === null) delete nextEl.laneId;
          else nextEl.laneId = options.laneId;
        }
        const localLeft = preserveWorld ? el.x - parentEl.x : (el.transform?.left ?? 16);
        const localTop = preserveWorld ? el.y - parentEl.y : (el.transform?.top ?? 48);
        nextEl.transform = {
          ...(nextEl.transform ?? {}),
          left: localLeft,
          top: localTop,
          width: el.width,
          height: el.height,
          rotation: el.rotation ?? el.transform?.rotation ?? 0,
        };
      } else {
        delete nextEl.parentId;
        delete nextEl.laneId;
        nextEl.transform = {
          ...(nextEl.transform ?? {}),
          left: el.x,
          top: el.y,
          width: el.width,
          height: el.height,
          rotation: el.rotation ?? el.transform?.rotation ?? 0,
        };
      }
      updates.push({ id, element: nextEl });
    }

    if (updates.length === 0) return false;
    const ok = this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
    if (
      ok &&
      parentId &&
      parentEl?.type === 'container' &&
      parentEl.containerData?.behavior?.autoResize
    ) {
      this.fitContainerToContent(parentId);
    }
    return ok;
  }

  moveElementsToContainer(
    elementIds: readonly string[],
    containerId: string,
    options?: { laneId?: string }
  ): boolean {
    return this.reparentElements(elementIds, containerId, {
      laneId: options?.laneId,
      preserveWorldPosition: true,
    });
  }

  moveElementsOutOfContainer(elementIds: readonly string[]): boolean {
    return this.reparentElements(elementIds, null, { preserveWorldPosition: true });
  }

  fitContainerToContent(
    containerId: string,
    options?: { padding?: number | Partial<IBoardContainerPadding> }
  ): boolean {
    const container = this._model.getElement(containerId);
    if (!container || !isContainerLikeElement(container)) return false;

    const children = this.getContainerChildren(containerId);
    if (children.length === 0) return false;

    const childBounds = this.getElementsBoundingRectByIds(children.map((c) => c.id));
    if (!childBounds) return false;

    const basePad =
      container.type === 'container' && container.containerData?.padding
        ? container.containerData.padding
        : { top: 16, right: 20, bottom: 20, left: 20 };
    const headerH =
      container.type === 'container'
        ? (container.containerData?.headerSize ?? 36)
        : 36;
    const pad: IBoardContainerPadding =
      typeof options?.padding === 'number'
        ? {
            top: options.padding,
            right: options.padding,
            bottom: options.padding,
            left: options.padding,
          }
        : {
            top: options?.padding?.top ?? basePad.top,
            right: options?.padding?.right ?? basePad.right,
            bottom: options?.padding?.bottom ?? basePad.bottom,
            left: options?.padding?.left ?? basePad.left,
          };

    const newWorldLeft = Math.round(childBounds.left - pad.left);
    const newWorldTop = Math.round(childBounds.top - headerH - pad.top);
    const newWidth = Math.round(childBounds.width + pad.left + pad.right);
    const newHeight = Math.round(childBounds.height + headerH + pad.top + pad.bottom);

    const dx = newWorldLeft - container.x;
    const dy = newWorldTop - container.y;

    const updates: Array<{ id: string; element: IBoardElement }> = [];
    const nextContainer = Tools.deepClone(container);
    const parentOfContainer = container.parentId
      ? this._model.getElement(container.parentId)
      : undefined;
    const nextContainerLocalLeft = parentOfContainer
      ? newWorldLeft - parentOfContainer.x
      : newWorldLeft;
    const nextContainerLocalTop = parentOfContainer
      ? newWorldTop - parentOfContainer.y
      : newWorldTop;

    nextContainer.x = newWorldLeft;
    nextContainer.y = newWorldTop;
    nextContainer.width = newWidth;
    nextContainer.height = newHeight;
    nextContainer.transform = {
      ...(nextContainer.transform ?? {}),
      left: nextContainerLocalLeft,
      top: nextContainerLocalTop,
      width: newWidth,
      height: newHeight,
    };
    updates.push({ id: containerId, element: nextContainer });

    // Counter-shift direct children's local `transform` so their world positions remain unchanged
    if (dx !== 0 || dy !== 0) {
      for (const child of children) {
        const liveChild = this._model.getElement(child.id);
        if (!liveChild) continue;
        const nextChild = Tools.deepClone(liveChild);
        nextChild.transform = {
          ...(nextChild.transform ?? {}),
          left: (liveChild.transform?.left ?? liveChild.x - container.x) - dx,
          top: (liveChild.transform?.top ?? liveChild.y - container.y) - dy,
          width: liveChild.width,
          height: liveChild.height,
        };
        updates.push({ id: child.id, element: nextChild });
      }
    }

    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates,
    });
  }

  setContainerAutoResize(containerId: string, autoResize: boolean): boolean {
    const el = this._model.getElement(containerId);
    if (!el || el.type !== 'container') return false;
    const nextCd = Tools.deepClone(el.containerData);
    nextCd.behavior = { ...nextCd.behavior, autoResize };
    return this.updateElement(containerId, { containerData: nextCd });
  }

  setContainerMembershipLocked(containerId: string, locked: boolean): boolean {
    const el = this._model.getElement(containerId);
    if (!el || el.type !== 'container') return false;
    const nextCd = Tools.deepClone(el.containerData);
    nextCd.behavior = { ...nextCd.behavior, membershipLocked: locked };
    return this.updateElement(containerId, { containerData: nextCd });
  }

  getContainerStyle(containerId: string): {
    fillColor?: string;
    strokeColor?: string;
    strokeWidth?: number;
    title?: string;
    titleVisible?: boolean;
  } | null {
    const el = this._model.getElement(containerId);
    if (!el || !isContainerLikeElement(el)) return null;
    if (el.type === 'container') {
      return {
        fillColor: el.containerData?.shapeData?.fill?.color ?? el.backgroundColor,
        strokeColor: el.containerData?.shapeData?.stroke?.color ?? el.borderColor,
        strokeWidth: el.containerData?.shapeData?.stroke?.width ?? 1,
        title: el.containerData?.title ?? el.title,
        titleVisible: el.containerData?.titleVisible ?? true,
      };
    }
    if (el.type === 'frame' || el.type === 'swimlane') {
      return {
        fillColor: el.backgroundColor,
        strokeColor: el.borderColor,
        strokeWidth: 1.5,
        title: el.title,
        titleVisible: true,
      };
    }
    return {};
  }

  setContainerStyle(
    containerId: string,
    style: {
      fillColor?: string;
      strokeColor?: string;
      strokeWidth?: number;
      title?: string;
      titleVisible?: boolean;
    }
  ): boolean {
    const el = this._model.getElement(containerId);
    if (!el || !isContainerLikeElement(el)) return false;
    if (el.type === 'container') {
      const nextCd = Tools.deepClone(el.containerData);
      if (style.title !== undefined) nextCd.title = style.title;
      if (style.titleVisible !== undefined) nextCd.titleVisible = style.titleVisible;
      if (style.fillColor !== undefined) {
        nextCd.shapeData.fill = {
          ...(nextCd.shapeData.fill ?? {}),
          color: style.fillColor,
        };
      }
      if (style.strokeColor !== undefined || style.strokeWidth !== undefined) {
        nextCd.shapeData.stroke = {
          ...(nextCd.shapeData.stroke ?? {}),
          ...(style.strokeColor !== undefined ? { color: style.strokeColor } : {}),
          ...(style.strokeWidth !== undefined ? { width: style.strokeWidth } : {}),
        };
      }
      return this.updateElement(containerId, {
        containerData: nextCd,
        ...(style.title !== undefined ? { title: style.title } : {}),
        ...(style.fillColor !== undefined ? { backgroundColor: style.fillColor } : {}),
        ...(style.strokeColor !== undefined ? { borderColor: style.strokeColor } : {}),
      });
    }
    return this.updateElement(containerId, {
      ...(style.title !== undefined ? { title: style.title } : {}),
      ...(style.fillColor !== undefined ? { backgroundColor: style.fillColor } : {}),
      ...(style.strokeColor !== undefined ? { borderColor: style.strokeColor } : {}),
    });
  }

  resolveContainerAtPoint(
    point: { x: number; y: number },
    options?: { excludeIds?: readonly string[]; onlySpatialContainers?: boolean }
  ): IBoardElement | null {
    const found = resolveBoardContainerAtPoint(this._model.getSnapshot(), point, options);
    return found ? Tools.deepClone(found) : null;
  }

  resolveDropTargetAtPoint(
    point: { x: number; y: number },
    options?: { draggedElementIds?: readonly string[]; onlySpatialContainers?: boolean }
  ): { containerId: string; laneId?: string } | null {
    return resolveBoardDropTargetAtPoint(this._model.getSnapshot(), point, options);
  }

  createSwimlane(options?: ICreateBoardSwimlaneElementOptions): string | null {
    const swimlane = createBoardSwimlaneElement(options);
    return this.addElements([swimlane], { placement: 'back' }) ? swimlane.id : null;
  }

  private _mutateSwimlaneContainer(
    swimlaneId: string,
    mutator: (lanes: IBoardSwimlaneLane[], el: IBoardContainerElement) => boolean
  ): boolean {
    const el = this._model.getElement(swimlaneId);
    if (!el) return false;
    if (el.type === 'container' && el.containerData?.swimlane) {
      const nextEl = Tools.deepClone(el);
      const lanes = [...nextEl.containerData.swimlane!.lanes].sort((a, b) => a.order - b.order);
      if (!mutator(lanes, nextEl)) return false;
      lanes.forEach((l, idx) => {
        l.order = idx;
      });
      nextEl.containerData.swimlane!.lanes = lanes;
      return this.updateElement(swimlaneId, { element: nextEl });
    }
    if (el.type === 'swimlane') {
      const nextEl = Tools.deepClone(el);
      const lanes: IBoardSwimlaneLane[] = nextEl.lanes.map((l, idx) => ({
        ...l,
        order: l.order ?? idx,
      }));
      if (!mutator(lanes, nextEl as unknown as IBoardContainerElement)) return false;
      nextEl.lanes = lanes.map((l, idx) => ({ ...l, order: idx }));
      return this.updateElement(swimlaneId, { element: nextEl });
    }
    return false;
  }

  addSwimlaneLane(
    swimlaneId: string,
    lane: ICreateBoardSwimlaneLaneInput,
    options?: { index?: number }
  ): string | null {
    let createdLaneId: string | null = null;
    const ok = this._mutateSwimlaneContainer(swimlaneId, (lanes, el) => {
      const targetOrder =
        typeof options?.index === 'number'
          ? options.index
          : typeof lane.order === 'number'
            ? lane.order
            : lanes.length;
      const newLane: IBoardSwimlaneLane = {
        id: lane.id || `lane-${generateRandomId(4)}`,
        title: lane.title,
        order: targetOrder,
        size: lane.size ?? 240,
        minSize: lane.minSize ?? 80,
        ...(lane.locked !== undefined ? { locked: lane.locked } : {}),
        ...(lane.collapsed !== undefined ? { collapsed: lane.collapsed } : {}),
        ...(lane.color ? { color: lane.color } : {}),
      };
      const insertAt = Math.max(0, Math.min(lanes.length, newLane.order));
      lanes.splice(insertAt, 0, newLane);
      const sw = el.containerData?.swimlane;
      if (sw?.orientation === 'vertical') {
        el.width += newLane.size;
        el.transform.width = el.width;
      } else if (sw?.orientation === 'horizontal') {
        el.height += newLane.size;
        el.transform.height = el.height;
      }
      createdLaneId = newLane.id;
      return true;
    });
    return ok ? createdLaneId : null;
  }

  removeSwimlaneLane(swimlaneId: string, laneId: string): boolean {
    return this._mutateSwimlaneContainer(swimlaneId, (lanes) => {
      if (lanes.length <= 1) return false;
      const idx = lanes.findIndex((l) => l.id === laneId);
      if (idx === -1) return false;
      lanes.splice(idx, 1);
      return true;
    });
  }

  renameSwimlaneLane(swimlaneId: string, laneId: string, title: string): boolean {
    return this._mutateSwimlaneContainer(swimlaneId, (lanes) => {
      const lane = lanes.find((l) => l.id === laneId);
      if (!lane) return false;
      lane.title = title;
      return true;
    });
  }

  reorderSwimlaneLane(swimlaneId: string, laneId: string, newOrder: number): boolean {
    return this._mutateSwimlaneContainer(swimlaneId, (lanes) => {
      const idx = lanes.findIndex((l) => l.id === laneId);
      if (idx === -1) return false;
      const [moved] = lanes.splice(idx, 1);
      const dest = Math.max(0, Math.min(lanes.length, newOrder));
      lanes.splice(dest, 0, moved);
      return true;
    });
  }

  setSwimlaneLaneCollapsed(swimlaneId: string, laneId: string, collapsed: boolean): boolean {
    return this._mutateSwimlaneContainer(swimlaneId, (lanes) => {
      const lane = lanes.find((l) => l.id === laneId);
      if (!lane) return false;
      lane.collapsed = collapsed;
      return true;
    });
  }

  setSwimlaneLaneSize(swimlaneId: string, laneId: string, size: number): boolean {
    if (size <= 0) return false;
    return this._mutateSwimlaneContainer(swimlaneId, (lanes) => {
      const lane = lanes.find((l) => l.id === laneId);
      if (!lane) return false;
      lane.size = Math.max(lane.minSize ?? 40, size);
      return true;
    });
  }

  setSwimlaneLanes(
    swimlaneId: string,
    config: {
      orientation?: BoardSwimlaneOrientation | 'horizontal' | 'vertical';
      lanes: ICreateBoardSwimlaneLaneInput[];
      headerSize?: number;
    }
  ): boolean {
    if (!config?.lanes?.length) return false;
    return this._mutateSwimlaneContainer(swimlaneId, (lanes, el) => {
      lanes.splice(
        0,
        lanes.length,
        ...config.lanes.map((l, idx) => ({
          id: l.id || `lane-${idx + 1}`,
          title: l.title,
          order: l.order ?? idx,
          size: l.size ?? 240,
          minSize: l.minSize ?? 80,
          ...(l.collapsed !== undefined ? { collapsed: l.collapsed } : {}),
          ...(l.locked !== undefined ? { locked: l.locked } : {}),
          ...(l.color ? { color: l.color } : {}),
        }))
      );
      if (el.containerData?.swimlane) {
        if (config.orientation) {
          el.containerData.swimlane.orientation = config.orientation;
        }
        if (typeof config.headerSize === 'number') {
          el.containerData.swimlane.headerSize = config.headerSize;
          el.containerData.headerSize = config.headerSize;
        }
      }
      return true;
    });
  }

  // ==========================================================================
  // 6. Background, Theme, Sub-Plugins, Comments & UI Mixins
  // ==========================================================================

  getBackground(): IBoardBackgroundData {
    const snap = this._model.getSnapshot();
    if (snap.background) return Tools.deepClone(snap.background);
    if (snap.backgroundColor) {
      return {
        type: BoardBackgroundType.Solid,
        color: snap.backgroundColor,
      };
    }
    return { type: BoardBackgroundType.None };
  }

  setImageBackground(options: {
    source: string;
    imageSourceType?: ImageSourceType;
    fit?: BoardBackgroundImageFit;
  }): boolean {
    if (!options?.source) return false;
    const bg: IBoardBackgroundData = {
      type: BoardBackgroundType.Image,
      source: options.source,
      ...(options.imageSourceType ? { imageSourceType: options.imageSourceType } : {}),
      fit: options.fit ?? 'cover',
    };
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch: { background: bg },
    });
  }

  clearBackground(): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch: {
        background: { type: BoardBackgroundType.None },
        backgroundColor: '#FFFFFF',
      },
    });
  }

  getThemeData(): IBoardThemeData | null {
    const theme = this._model.getSnapshot().theme;
    return theme ? Tools.deepClone(theme) : null;
  }

  setTheme(theme: IBoardThemeData | null): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch: { theme },
    });
  }

  insertMindMap(options?: {
    id?: string;
    text?: string;
    left?: number;
    top?: number;
    structureKind?: BoardMindMapStructureKind;
    branchLineType?: BoardMindMapBranchLineType;
    children?: Array<{ id?: string; text: string; side?: BoardMindMapNodeSide }>;
  }): FBoardMindMap | null {
    const rootId = options?.id || `mindmap-${generateRandomId(6)}`;
    const left = options?.left ?? 280;
    const top = options?.top ?? 240;
    const ok = this.addElements([
      {
        id: rootId,
        type: 'mindmap',
        text: options?.text ?? 'Central Topic',
        x: left,
        y: top,
        width: 180,
        height: 52,
      },
    ]);
    if (!ok) return null;
    const mm = new FBoardMindMap(this._model, this._commandService, rootId);
    if (options?.structureKind || options?.branchLineType) {
      mm.setLayout({
        ...(options.structureKind ? { structureKind: options.structureKind } : {}),
        ...(options.branchLineType ? { branchLineType: options.branchLineType } : {}),
      });
    }
    if (options?.children?.length) {
      const rootNode = mm.getRootNode();
      for (const child of options.children) {
        rootNode.addChild(child);
      }
    }
    return mm;
  }

  getMindMap(idOrRootId: string): FBoardMindMap | null {
    const el = this._model.getElement(idOrRootId);
    if (!el || el.type !== 'mindmap') return null;
    let curr: IBoardElement | undefined = el;
    const seen = new Set<string>();
    while (curr?.type === 'mindmap' && curr.parentId && !seen.has(curr.id)) {
      seen.add(curr.id);
      const next = this._model.getElement(curr.parentId);
      if (!next || next.type !== 'mindmap') break;
      curr = next;
    }
    return new FBoardMindMap(this._model, this._commandService, curr.id);
  }

  getMindMaps(): FBoardMindMap[] {
    const allElements = this._model.getElementsMap();
    return this._model
      .getElementsOrdered()
      .filter(
        (el): el is IBoardMindmapElement =>
          el.type === 'mindmap' && (!el.parentId || !allElements[el.parentId])
      )
      .map((root) => new FBoardMindMap(this._model, this._commandService, root.id));
  }

  insertTable(options?: {
    id?: string;
    rows?: number | string[][];
    columns?: number;
    headers?: string[];
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    title?: string;
    preset?: BoardTableDiagramPreset;
    parentId?: string;
    laneId?: string;
  }): FBoardTable | null {
    const id = options?.id || `table-${generateRandomId(6)}`;
    const colCount =
      options?.headers?.length ??
      (Array.isArray(options?.rows) ? options.rows[0]?.length : undefined) ??
      options?.columns ??
      3;
    const headers =
      options?.headers ??
      Array.from({ length: colCount }, (_, i) => `Column ${i + 1}`);
    const rows: string[][] = Array.isArray(options?.rows)
      ? options.rows.map((r) => [...r])
      : Array.from(
          { length: Math.max(1, (typeof options?.rows === 'number' ? options.rows : 3) - 1) },
          () => Array.from({ length: colCount }, () => '')
        );
    const left = options?.left ?? 120;
    const top = options?.top ?? 120;
    const width = options?.width ?? Math.max(280, colCount * 120);
    const height = options?.height ?? Math.max(120, (1 + rows.length) * 38);

    const ok = this.addElements([
      {
        id,
        type: 'table',
        tableId: id,
        ...(options?.title !== undefined ? { title: options.title } : {}),
        headers,
        rows,
        x: left,
        y: top,
        width,
        height,
        transform: { left, top, width, height, rotation: 0 },
        ...(options?.parentId ? { parentId: options.parentId } : {}),
        ...(options?.laneId ? { laneId: options.laneId } : {}),
        ...(options?.preset
          ? {
              tableData: {
                id,
                preset: options.preset,
                rowHeights: Array.from({ length: 1 + rows.length }, () =>
                  Math.round(height / (1 + rows.length))
                ),
                columnWidths: Array.from({ length: colCount }, () =>
                  Math.round(width / colCount)
                ),
                cells: [headers, ...rows].map((r) =>
                  r.map((text) => ({ text, rowSpan: 1, colSpan: 1 }))
                ),
              },
            }
          : {}),
      },
    ]);
    if (!ok) return null;
    return new FBoardTable(this._model, this._commandService, id);
  }

  getTable(elementOrTableId: string): FBoardTable | null {
    const direct = this._model.getElement(elementOrTableId);
    if (direct && direct.type === 'table') {
      return new FBoardTable(this._model, this._commandService, direct.id);
    }
    const byTableId = this._model
      .getElementsOrdered()
      .find((el) => el.type === 'table' && el.tableId === elementOrTableId);
    if (byTableId) {
      return new FBoardTable(this._model, this._commandService, byTableId.id);
    }
    return null;
  }

  getTables(): FBoardTable[] {
    return this._model
      .getElementsOrdered()
      .filter((el) => el.type === 'table')
      .map((el) => new FBoardTable(this._model, this._commandService, el.id));
  }

  newChart(
    typeOrInitial?: ChartTypeString | BoardChartType | Partial<IBoardChartBuildSpec>
  ): FBoardChartBuilder {
    const initial: Partial<IBoardChartBuildSpec> | undefined =
      typeof typeOrInitial === 'string'
        ? { chartType: typeOrInitial || ChartTypeString.Column }
        : typeOrInitial;
    return new FBoardChartBuilder(this._model, this._commandService, initial);
  }

  insertChart(
    builderOrSpec?:
      | FBoardChartBuilder
      | ChartTypeString
      | BoardChartType
      | Partial<IBoardChartBuildSpec>
  ): FBoardChart | null {
    if (builderOrSpec instanceof FBoardChartBuilder) {
      return builderOrSpec.insert();
    }
    return this.newChart(builderOrSpec).insert();
  }

  getChart(elementOrChartId: string): FBoardChart | null {
    const direct = this._model.getElement(elementOrChartId);
    if (direct && direct.type === 'chart') {
      return new FBoardChart(this._model, this._commandService, direct.id);
    }
    const byChartId = this._model
      .getElementsOrdered()
      .find((el) => el.type === 'chart' && el.chartId === elementOrChartId);
    if (byChartId) {
      return new FBoardChart(this._model, this._commandService, byChartId.id);
    }
    return null;
  }

  getCharts(): FBoardChart[] {
    return this._model
      .getElementsOrdered()
      .filter((el) => el.type === 'chart')
      .map((el) => new FBoardChart(this._model, this._commandService, el.id));
  }

  async createElementCommentAsync(
    elementId: string,
    content: string,
    options?: { author?: string }
  ): Promise<IBoardCommentPin | null> {
    const el = this._model.getElement(elementId);
    if (!el) return null;
    const commentId = `comment-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddBoardCommentCommand.id, {
      unitId: this.getId(),
      id: commentId,
      x: Math.round(el.x + el.width),
      y: Math.round(el.y),
      text: content,
      author: options?.author,
      elementId,
    });
    if (!ok) return null;
    return this._model.getComments().find((c) => c.id === commentId) ?? null;
  }

  async createPositionCommentAsync(
    point: { x: number; y: number },
    content: string,
    options?: { author?: string }
  ): Promise<IBoardCommentPin | null> {
    const commentId = `comment-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddBoardCommentCommand.id, {
      unitId: this.getId(),
      id: commentId,
      x: Math.round(point.x),
      y: Math.round(point.y),
      text: content,
      author: options?.author,
    });
    if (!ok) return null;
    return this._model.getComments().find((c) => c.id === commentId) ?? null;
  }

  getComments(): IBoardCommentPin[] {
    return this._model.getComments();
  }

  getElementComments(elementId: string): IBoardCommentPin[] {
    return this._model.getComments().filter((c) => c.elementId === elementId);
  }

  async listCommentsAsync(): Promise<IBoardCommentPin[]> {
    return this.getComments();
  }

  async listElementCommentsAsync(elementId: string): Promise<IBoardCommentPin[]> {
    return this.getElementComments(elementId);
  }

  getPermission(): FBoardPermission {
    return new FBoardPermission(this._model, this._commandService, this._injector);
  }

  getElementPermission(elementId: string): FBoardElementPermission {
    return new FBoardElementPermission(
      this._model,
      this._commandService,
      this._injector,
      elementId
    );
  }

  focusElement(
    elementId: string,
    viewportPoint?: Partial<IBoardViewportPoint> & { zoom?: number; select?: boolean }
  ): boolean {
    const center = this.getElementCenter(elementId);
    if (!center) return false;
    const zoom = viewportPoint?.zoom ?? this._model.getViewport().zoom ?? 1;
    const targetX = typeof viewportPoint?.x === 'number' ? viewportPoint.x : 600;
    const targetY = typeof viewportPoint?.y === 'number' ? viewportPoint.y : 400;
    const ok = this.setViewport({
      panX: targetX - center.x * zoom,
      panY: targetY - center.y * zoom,
      zoom,
    });
    if (viewportPoint?.select !== false) {
      this.selectElements([elementId]);
    }
    return ok;
  }

  getElementViewportPoint(elementId: string): IBoardViewportPoint | null {
    const center = this.getElementCenter(elementId);
    if (!center) return null;
    const vp = this._model.getViewport();
    return {
      x: center.x * vp.zoom + vp.panX,
      y: center.y * vp.zoom + vp.panY,
    };
  }

  getInteractionMode(): BoardInteractionMode {
    const stored = this._model.getSnapshot().settings?.interactionMode;
    if (stored) return stored;
    return this.getPermission().isReadOnly()
      ? BoardInteractionMode.Viewing
      : BoardInteractionMode.Editing;
  }

  setInteractionMode(mode: BoardInteractionMode): boolean {
    return this.setSettings({ interactionMode: mode });
  }

  getObjectListPanelOpen(): boolean {
    return this._model.getSnapshot().settings?.objectListPanelOpen ?? true;
  }

  setObjectListPanelOpen(open: boolean): boolean {
    return this.setSettings({ objectListPanelOpen: open });
  }

  async getScreenshot(options?: IBoardScreenshotOptions): Promise<IBoardScreenshotResult> {
    return await captureBoardScreenshot(this._model.save(), options);
  }

  getSettings(): IBoardSettings {
    const snap = this._model.getSnapshot();
    return {
      snapToGrid: snap.snapToGrid ?? true,
      gridVisible: snap.gridStyle !== 'none',
      gridSize: snap.settings?.gridSize ?? 24,
      gridStyle: snap.gridStyle,
      darkCanvas: snap.settings?.darkCanvas ?? false,
      minimapVisible: snap.settings?.minimapVisible ?? true,
      rulerVisible: snap.settings?.rulerVisible ?? false,
      interactionMode: this.getInteractionMode(),
      objectListPanelOpen: snap.settings?.objectListPanelOpen ?? true,
      autoCaptureContainers: snap.settings?.autoCaptureContainers ?? true,
      ...(snap.settings ?? {}),
    };
  }

  setSettings(settings: Partial<IBoardSettings>): boolean {
    const patch: Record<string, unknown> = {
      settings,
    };
    if (settings.snapToGrid !== undefined) {
      patch.snapToGrid = settings.snapToGrid;
    }
    if (settings.gridStyle !== undefined) {
      patch.gridStyle = settings.gridStyle;
    } else if (settings.gridVisible !== undefined) {
      patch.gridStyle = settings.gridVisible ? 'dots' : 'none';
    }
    if (settings.darkCanvas !== undefined) {
      patch.backgroundColor = settings.darkCanvas ? '#0F172A' : '#F8FAFC';
    }
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this.getId(),
      patch,
    });
  }

  // ==========================================================================
  // 7. Existing Yudao Facilitation, MindMap, Export & Template Methods
  // ==========================================================================

  groupInFrame(elementIds: string[], title?: string): boolean {
    return this._commandService.syncExecuteCommand(GroupBoardElementsInFrameCommand.id, {
      unitId: this.getId(),
      elementIds,
      title,
    });
  }

  addMindmapChild(parentId: string, text?: string): boolean {
    return this._commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
      unitId: this.getId(),
      parentId,
      text,
    });
  }

  addMindmapSibling(nodeId: string, text?: string): boolean {
    return this._commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
      unitId: this.getId(),
      nodeId,
      text,
    });
  }

  layoutMindmap(rootId?: string): boolean {
    return this._commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
      unitId: this.getId(),
      rootId,
    });
  }

  voteSticky(elementId: string, voterId?: string): boolean {
    return this._commandService.syncExecuteCommand(VoteBoardStickyCommand.id, {
      unitId: this.getId(),
      elementId,
      voterId,
    });
  }

  importMermaid(
    mermaidCode: string,
    options?: { originX?: number; originY?: number; replaceExisting?: boolean }
  ): boolean {
    return this._commandService.syncExecuteCommand(ImportMermaidToBoardCommand.id, {
      unitId: this.getId(),
      mermaidCode,
      ...options,
    });
  }

  toMermaid(options?: IExportBoardMermaidOptions): string {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportMermaid(this._model.save(), options);
    }
    return exportBoardToMermaid(this._model.save(), options);
  }

  exportSvg(options?: IExportBoardSvgOptions): string {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportSvg(this._model.save(), options);
    }
    return exportBoardToSvg(this._model.save(), options);
  }

  async exportPdf(options?: IExportBoardPdfOptions): Promise<Uint8Array> {
    if (this._injector.has(IBoardIoService)) {
      return await this._injector.get(IBoardIoService).exportPdf(this._model.save(), options);
    }
    return await exportBoardToPdfBytes(this._model.save(), options);
  }

  exportPptx(options?: IExportBoardPptxOptions): Uint8Array {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportPptx(this._model.save(), options);
    }
    return exportBoardToPptxBytes(this._model.save(), options);
  }

  exportCsv(): string {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportCsv(this._model.save());
    }
    return exportBoardToCsv(this._model.save());
  }

  async exportRasterDataUrl(format: 'png' | 'jpeg' = 'png', scale = 2): Promise<string> {
    return await exportBoardToRasterDataUrl(this._model.save(), format, scale);
  }

  importCsvStickies(csvText: string, options?: IImportCsvStickiesOptions): boolean {
    const elements = importCsvToBoardStickies(csvText, options);
    if (elements.length === 0) return false;
    return this.addElements(elements);
  }

  setViewport(viewport: Partial<IBoardViewport>): boolean {
    return this._commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId: this.getId(),
      viewport,
    });
  }

  addComment(x: number, y: number, text: string, author?: string): boolean {
    return this._commandService.syncExecuteCommand(AddBoardCommentCommand.id, {
      unitId: this.getId(),
      x,
      y,
      text,
      author,
    });
  }

  replaceSnapshot(snapshot: IBoardUnitData): boolean {
    return this._commandService.syncExecuteCommand(ReplaceBoardSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot,
    });
  }

  selectElements(ids: string[]): this {
    if (this._injector.has(IBoardSelectionService)) {
      this._injector.get(IBoardSelectionService).selectElements(ids);
    }
    return this;
  }

  startPrivateBrainstorm(options?: {
    hideAuthorNames?: boolean;
    facilitatorId?: string;
  }): boolean {
    return this._commandService.syncExecuteCommand(StartPrivateBrainstormCommand.id, {
      unitId: this.getId(),
      ...options,
    });
  }

  revealPrivateBrainstorm(): boolean {
    return this._commandService.syncExecuteCommand(RevealPrivateBrainstormCommand.id, {
      unitId: this.getId(),
    });
  }

  stopPrivateBrainstorm(): boolean {
    return this._commandService.syncExecuteCommand(StopPrivateBrainstormCommand.id, {
      unitId: this.getId(),
    });
  }

  startVotingSession(options?: {
    title?: string;
    maxVotesPerUser?: number;
    allowMultiplePerSticky?: boolean;
    targetFrameId?: string;
  }): boolean {
    return this._commandService.syncExecuteCommand(StartBoardVotingSessionCommand.id, {
      unitId: this.getId(),
      ...options,
    });
  }

  castSessionVote(elementId: string, voterId?: string, unvote?: boolean): boolean {
    return this._commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
      unitId: this.getId(),
      elementId,
      voterId,
      unvote,
    });
  }

  endVotingSession(): boolean {
    return this._commandService.syncExecuteCommand(EndBoardVotingSessionCommand.id, {
      unitId: this.getId(),
    });
  }

  getVotingLeaderboard(targetFrameId?: string): IBoardVotingLeaderboardEntry[] {
    return computeBoardVotingLeaderboard(this._model.save(), { targetFrameId });
  }

  async importDocumentPages(
    fileBytes: Uint8Array,
    options?: IImportDocTilerOptions & {
      fileName?: string;
      format?: 'pdf' | 'pptx';
      replaceExisting?: boolean;
    }
  ): Promise<boolean> {
    return await this._commandService.executeCommand(ImportDocumentPagesToBoardCommand.id, {
      unitId: this.getId(),
      fileBytes,
      ...options,
    });
  }

  insertLatex(
    latex: string,
    options?: Partial<Omit<IBoardLatexElement, 'type' | 'latex'>>
  ): IBoardLatexElement | null {
    const id = options?.id || `latex-${generateRandomId(6)}`;
    const ok = this.addElements([
      {
        ...options,
        id,
        type: 'latex',
        latex,
      },
    ]);
    if (!ok) return null;
    const created = this._model.getElement(id);
    return created && created.type === 'latex' ? Tools.deepClone(created) : null;
  }

  insertResource(
    resourceUri: string,
    options?: {
      x?: number;
      y?: number;
      width?: number;
      height?: number;
      id?: string;
      frameId?: string;
      caption?: string;
    }
  ): IBoardImageElement | null {
    if (!getBoardResourceItem(resourceUri)) {
      return null;
    }
    const id = options?.id || `res-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertBoardResourceCommand.id, {
      unitId: this.getId(),
      resourceUri,
      ...options,
      id,
    });
    if (!ok) return null;
    const created = this._model.getElement(id);
    return created && created.type === 'image' ? Tools.deepClone(created) : null;
  }

  applyTemplate(templateId: BoardSceneTemplateId | string): boolean {
    return this._commandService.syncExecuteCommand(ApplyBoardTemplateCommand.id, {
      unitId: this.getId(),
      templateId,
    });
  }

  assignBreakoutFrame(frameId: string, breakoutGroup: IBoardBreakoutGroup | null): boolean {
    return this._commandService.syncExecuteCommand(AssignBoardBreakoutFrameCommand.id, {
      unitId: this.getId(),
      frameId,
      breakoutGroup,
    });
  }

  concealFrame(frameId: string): boolean {
    return this._commandService.syncExecuteCommand(SetBoardFrameConcealedCommand.id, {
      unitId: this.getId(),
      frameId,
      concealed: true,
    });
  }

  revealFrame(frameId: string): boolean {
    return this._commandService.syncExecuteCommand(SetBoardFrameConcealedCommand.id, {
      unitId: this.getId(),
      frameId,
      concealed: false,
    });
  }

  setFrameConcealed(frameId: string, concealed: boolean): boolean {
    return this._commandService.syncExecuteCommand(SetBoardFrameConcealedCommand.id, {
      unitId: this.getId(),
      frameId,
      concealed,
    });
  }

  isFrameConcealed(frameId: string): boolean {
    const el = this._model.getElement(frameId);
    return Boolean(el && el.type === 'frame' && el.concealed);
  }

  setFramePresenterNotes(frameId: string, presenterNotes: string | null): boolean {
    return this._commandService.syncExecuteCommand(SetBoardFramePresenterNotesCommand.id, {
      unitId: this.getId(),
      frameId,
      presenterNotes,
    });
  }

  getFramePresenterNotes(frameId: string): string | undefined {
    const el = this._model.getElement(frameId);
    return el && el.type === 'frame' ? el.presenterNotes : undefined;
  }

  handoffSpotlight(nextHostUserId: string, fromHostUserId?: string): boolean {
    if (!this._injector.has(IBoardSelectionService)) {
      return false;
    }
    const selectionService = this._injector.get(IBoardSelectionService);
    const effectiveFrom =
      fromHostUserId ??
      selectionService.getSpotlightState().spotlightHostId ??
      selectionService.getCurrentUserId();
    return selectionService.handoffPresenterControl(effectiveFrom, nextHostUserId);
  }

  exportPrintHtml(options?: IExportBoardPrintHtmlOptions): string {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportPrintHtml(this._model.save(), options);
    }
    return exportBoardPrintHtml(this._model.save(), options);
  }
}
