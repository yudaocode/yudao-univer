import { ICommandService, Inject, Injector, Tools } from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  type BoardAlignmentMode,
  type BoardElementType,
  type BoardUnitModel,
  DeleteBoardElementsCommand,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  GroupBoardElementsInFrameCommand,
  type IBoardElement,
  type IBoardFrameElement,
  IBoardIoService,
  IBoardSelectionService,
  type IBoardUnitData,
  type IBoardViewport,
  type IExportBoardMermaidOptions,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardSvgOptions,
  type IImportCsvStickiesOptions,
  importCsvToBoardStickies,
  ImportMermaidToBoardCommand,
  LayoutBoardMindmapCommand,
  ReplaceBoardSnapshotCommand,
  SetBoardViewportCommand,
  UpdateBoardElementsCommand,
  VoteBoardStickyCommand,
} from '@yudaocode/univer-boards';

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
}
