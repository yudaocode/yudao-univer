import { ICommandService, Inject, Injector, Tools } from '@univerjs/core';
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
  type BoardElementType,
  type BoardSceneTemplateId,
  type BoardUnitModel,
  CastBoardSessionVoteCommand,
  computeBoardVotingLeaderboard,
  DeleteBoardElementsCommand,
  EndBoardVotingSessionCommand,
  exportBoardPrintHtml,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  getBoardResourceItem,
  GroupBoardElementsInFrameCommand,
  type IBoardBreakoutGroup,
  type IBoardElement,
  type IBoardFrameElement,
  type IBoardImageElement,
  IBoardIoService,
  type IBoardLatexElement,
  type IBoardMindmapElement,
  IBoardSelectionService,
  type IBoardUnitData,
  type IBoardViewport,
  type IBoardVotingLeaderboardEntry,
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
  LayoutBoardMindmapCommand,
  ReplaceBoardSnapshotCommand,
  RevealPrivateBrainstormCommand,
  SetBoardFrameConcealedCommand,
  SetBoardFramePresenterNotesCommand,
  SetBoardViewportCommand,
  StartBoardVotingSessionCommand,
  StartPrivateBrainstormCommand,
  StopPrivateBrainstormCommand,
  UpdateBoardElementsCommand,
  VoteBoardStickyCommand,
} from '@yudaocode/univer-boards';
import {
  FBoardChart,
  FBoardElementPermission,
  FBoardMindMap,
  FBoardPermission,
  FBoardTable,
} from './f-board-entities';

export class FBoard extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    @Inject(Injector) protected readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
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

  save(): IBoardUnitData {
    return this._model.save();
  }

  getElements(): IBoardElement[] {
    return Tools.deepClone(this._model.getElementsOrdered());
  }

  getElementById(id: string): IBoardElement | undefined {
    const el = this._model.getElement(id);
    return el ? Tools.deepClone(el) : undefined;
  }

  getFrames(): IBoardFrameElement[] {
    return Tools.deepClone(this._model.getFramesOrdered());
  }

  addElements(
    elements: Array<Partial<IBoardElement> & { type: BoardElementType }>
  ): boolean {
    return this._commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: this.getId(),
      elements,
    });
  }

  updateElement(
    id: string,
    patch: Partial<IBoardElement> & Record<string, unknown>
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this.getId(),
      updates: [{ id, patch }],
    });
  }

  deleteElements(elementIds: string[]): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this.getId(),
      elementIds,
    });
  }

  alignElements(alignment: BoardAlignmentMode, elementIds?: string[]): boolean {
    return this._commandService.syncExecuteCommand(AlignBoardElementsCommand.id, {
      unitId: this.getId(),
      alignment,
      elementIds,
    });
  }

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

  startPrivateBrainstorm(options?: { hideAuthorNames?: boolean; facilitatorId?: string }): boolean {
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
    const id = options?.id || `latex-${Math.random().toString(36).slice(2, 8)}`;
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
    const id = options?.id || `res-${Math.random().toString(36).slice(2, 8)}`;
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

  getTables(): FBoardTable[] {
    return this._model
      .getElementsOrdered()
      .filter((el) => el.type === 'table')
      .map((el) => new FBoardTable(this._model, this._commandService, el.id));
  }

  getCharts(): FBoardChart[] {
    return this._model
      .getElementsOrdered()
      .filter((el) => el.type === 'chart')
      .map((el) => new FBoardChart(this._model, this._commandService, el.id));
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

  exportPrintHtml(options?: IExportBoardPrintHtmlOptions): string {
    if (this._injector.has(IBoardIoService)) {
      return this._injector.get(IBoardIoService).exportPrintHtml(this._model.save(), options);
    }
    return exportBoardPrintHtml(this._model.save(), options);
  }
}
