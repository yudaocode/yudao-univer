import {
  ICommandService,
  type ICreateUnitOptions,
  type IDocumentData,
  type Injector,
  toDisposable,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { skip } from 'rxjs';
import {
  type BoardUnitModel,
  createDefaultBoardUnitData,
  exportBoardToPptxBytes,
  FormulaShapeResultStatus,
  type IBoardData,
  IBoardIoService,
  IBoardSelectionService,
  type IBoardUnitData,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardSvgOptions,
  UpdateBoardElementsCommand,
} from '@yudaocode/univer-boards';
import './f-enum';
import { type IFormulaShapeResult } from './f-event';
import { FBoard } from './f-board';

export interface IFUniverBoardsMixin {
  /**
   * Creates a new `UNIVER_BOARD` unit and returns its `FBoard` facade instance.
   */
  createBoard(data?: Partial<IBoardUnitData>, options?: ICreateUnitOptions): FBoard;

  /**
   * Returns the currently active `FBoard` facade instance, or `null` if none is active.
   */
  getActiveBoard(): FBoard | null;

  /**
   * Returns the `FBoard` facade instance for `unitId`, or `null` if not found.
   */
  getBoard(unitId: string): FBoard | null;

  /**
   * Parses Mermaid diagram syntax and inserts native editable elements into the target or active board.
   */
  importBoardMermaid(
    mermaidCode: string,
    options?: {
      unitId?: string;
      originX?: number;
      originY?: number;
      replaceExisting?: boolean;
    }
  ): boolean;

  /**
   * Exports the specified or active board to standalone crisp `.svg` markup.
   */
  exportBoardSvg(
    unitIdOrOptions?: string | IExportBoardSvgOptions,
    options?: IExportBoardSvgOptions
  ): string;

  /**
   * Exports the specified or active board to vector `.pdf` bytes (`Uint8Array`).
   */
  exportBoardPdf(
    unitIdOrOptions?: string | IExportBoardPdfOptions,
    options?: IExportBoardPdfOptions
  ): Promise<Uint8Array>;

  /**
   * Exports the specified or active board to native OpenXML `.pptx` bytes (`Uint8Array`).
   */
  exportBoardPptx(
    unitIdOrOptions?: string | IExportBoardPptxOptions,
    options?: IExportBoardPptxOptions
  ): Uint8Array;

  /**
   * Exports a board snapshot into a `.pptx` `File` (or `false` if invalid).
   */
  exportBoardBySnapshotAsync(
    snapshot: Partial<IBoardData>,
    options?: IExportBoardPptxOptions
  ): Promise<File | Uint8Array | false>;

  /**
   * Exports the board identified by `unitId` (or the active board) into a `.pptx` `File`.
   */
  exportBoardByUnitIdAsync(
    unitId?: string,
    options?: IExportBoardPptxOptions
  ): Promise<File | Uint8Array | false>;

  /**
   * Serializes an `IBoardData` snapshot into canonical JSON text.
   */
  transformBoardDataToSnapshotJsonAsync(boardData: Partial<IBoardData>): Promise<string | false>;

  /**
   * Parses and normalizes canonical board snapshot JSON into `IBoardData`.
   */
  transformSnapshotJsonToBoardDataAsync(
    snapshotJson: string | Record<string, unknown>
  ): Promise<IBoardData | false>;
}

function wrapPptxBytesAsFile(bytes: Uint8Array, baseName: string): File | Uint8Array {
  const safeName = (baseName || 'board').replace(/[\\/:*?"<>|]+/g, '_') + '.pptx';
  if (typeof File !== 'undefined') {
    const ab = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength
    ) as ArrayBuffer;
    return new File([ab], safeName, {
      type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    });
  }
  return bytes;
}

export class FUniverBoardsMixin extends FUniver implements IFUniverBoardsMixin {
  private _boardEventsWired?: boolean;
  private _boardFormulaPrevResults?: Map<string, IFormulaShapeResult>;

  private _ensureBoardEventWiring(injector: Injector = this._injector): void {
    if (this._boardEventsWired) return;
    if (!injector.has(IBoardIoService) || !injector.has(IBoardSelectionService)) return;
    this._boardEventsWired = true;
    const prevResults = new Map<string, IFormulaShapeResult>();
    this._boardFormulaPrevResults = prevResults;

    const ioService = injector.get(IBoardIoService);
    const selectionService = injector.get(IBoardSelectionService);

    if (injector.has(ICommandService)) {
      const commandService = injector.get(ICommandService);
      const cmdDisp = commandService.onCommandExecuted((commandInfo) => {
        if (commandInfo.id !== UpdateBoardElementsCommand.id) return;
        const params = (commandInfo.params ?? {}) as {
          unitId?: string;
          updates?: Array<{ id: string }>;
        };
        const board = params.unitId ? this.getBoard(params.unitId) : this.getActiveBoard();
        if (!board || !Array.isArray(params.updates)) return;
        const unitId = board.getId();
        const subUnitId = board.getActivePageId();

        for (const upd of params.updates) {
          const el = board.getElement(upd.id);
          if (!el || el.type !== 'shape') continue;
          const fb = el.shapeData?.formulaBinding;
          if (!fb || typeof fb.formula !== 'string') continue;

          const status = !fb.formula.trim()
            ? FormulaShapeResultStatus.EMPTY
            : fb.lastValue?.value === undefined
              ? FormulaShapeResultStatus.PENDING
              : String(fb.lastValue.formatted ?? '').startsWith('#')
                ? FormulaShapeResultStatus.ERROR
                : FormulaShapeResultStatus.SUCCESS;
          const displayText = String(fb.lastValue?.formatted ?? fb.lastValue?.value ?? '');
          const nextResult: IFormulaShapeResult = {
            status,
            value: fb.lastValue?.value ?? null,
            displayText,
            formatted: fb.lastValue?.formatted,
          };
          const cacheKey = `${unitId}:${subUnitId}:${upd.id}`;
          const previousResult: IFormulaShapeResult = prevResults.get(cacheKey) ?? {
            status: FormulaShapeResultStatus.EMPTY,
            value: null,
            displayText: '',
          };
          if (
            prevResults.has(cacheKey) &&
            previousResult.status === nextResult.status &&
            previousResult.displayText === nextResult.displayText &&
            previousResult.value === nextResult.value
          ) {
            continue;
          }
          prevResults.set(cacheKey, nextResult);

          this.fireEvent(this.Event.FormulaShapeResultChanged, {
            shape: board.getShape(upd.id),
            shapeRef: {
              unitId,
              subUnitId,
              shapeId: upd.id,
              elementId: upd.id,
            },
            result: nextResult,
            previousResult,
            unitId,
            subUnitId,
            pageId: subUnitId,
            elementId: upd.id,
            formula: fb.formula,
            status,
            value: fb.lastValue?.value,
            formatted: fb.lastValue?.formatted,
          });
        }
      });
      this.disposeWithMe(cmdDisp);
    }

    const selSub = selectionService.selectedIds$.pipe(skip(1)).subscribe((ids) => {
      const board = this.getActiveBoard();
      if (!board) return;
      this.fireEvent(this.Event.BoardSelectionChanged, {
        board,
        unitId: board.getId(),
        elementIds: [...ids],
      });
    });
    this.disposeWithMe(toDisposable(() => selSub.unsubscribe()));

    const expSub = ioService.exported$.subscribe((evt) => {
      this.fireEvent(this.Event.BoardExported, {
        board: this.getBoard(evt.unitId) ?? undefined,
        unitId: evt.unitId,
        format: evt.format,
        byteLength: evt.byteLength,
      });
    });
    this.disposeWithMe(toDisposable(() => expSub.unsubscribe()));
  }

  override _initialize(injector: Injector): void {
    this._ensureBoardEventWiring(injector);

    const addedSub = this._univerInstanceService
      .getTypeOfUnitAdded$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD)
      .subscribe((evtOrModel) => {
        this._ensureBoardEventWiring(injector);
        const model: BoardUnitModel =
          evtOrModel && typeof evtOrModel === 'object' && 'unit' in evtOrModel
            ? (evtOrModel as { unit: BoardUnitModel }).unit
            : (evtOrModel as unknown as BoardUnitModel);
        if (!model || typeof model.getUnitId !== 'function') return;
        const board = injector.createInstance(FBoard, model);
        this.fireEvent(this.Event.BoardLoaded, {
          board,
          unitId: model.getUnitId(),
        });
      });
    this.disposeWithMe(toDisposable(() => addedSub.unsubscribe()));

    const disposedSub = this._univerInstanceService
      .getTypeOfUnitDisposed$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD)
      .subscribe((evtOrModel) => {
        const model: BoardUnitModel =
          evtOrModel && typeof evtOrModel === 'object' && 'unit' in evtOrModel
            ? (evtOrModel as { unit: BoardUnitModel }).unit
            : (evtOrModel as unknown as BoardUnitModel);
        if (!model || typeof model.getUnitId !== 'function') return;
        this.fireEvent(this.Event.BoardDisposed, {
          unitId: model.getUnitId(),
        });
      });
    this.disposeWithMe(toDisposable(() => disposedSub.unsubscribe()));
  }

  override createBoard(
    data?: Partial<IBoardUnitData>,
    options?: ICreateUnitOptions
  ): FBoard {
    this._ensureBoardEventWiring();
    const model = this._univerInstanceService.createUnit<
      Partial<IBoardUnitData>,
      BoardUnitModel
    >(UniverInstanceType.UNIVER_BOARD, data ?? {}, options);
    return this._injector.createInstance(FBoard, model);
  }

  override getActiveBoard(): FBoard | null {
    this._ensureBoardEventWiring();
    const model = this._univerInstanceService.getCurrentUnitOfType<BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD
    );
    if (!model) return null;
    return this._injector.createInstance(FBoard, model);
  }

  override getBoard(unitId: string): FBoard | null {
    this._ensureBoardEventWiring();
    const model = this._univerInstanceService.getUnit<BoardUnitModel>(
      unitId,
      UniverInstanceType.UNIVER_BOARD
    );
    if (!model) return null;
    return this._injector.createInstance(FBoard, model);
  }

  override importBoardMermaid(
    mermaidCode: string,
    options?: {
      unitId?: string;
      originX?: number;
      originY?: number;
      replaceExisting?: boolean;
    }
  ): boolean {
    const board = options?.unitId ? this.getBoard(options.unitId) : this.getActiveBoard();
    if (!board) {
      throw new Error(
        '[UniverBoards] No active or matching board unit found for importBoardMermaid().'
      );
    }
    return board.importMermaid(mermaidCode, options);
  }

  override exportBoardSvg(
    unitIdOrOptions?: string | IExportBoardSvgOptions,
    options?: IExportBoardSvgOptions
  ): string {
    const board =
      typeof unitIdOrOptions === 'string'
        ? this.getBoard(unitIdOrOptions)
        : this.getActiveBoard();
    if (!board) {
      throw new Error(
        '[UniverBoards] No active or matching board unit found for exportBoardSvg().'
      );
    }
    const opts = typeof unitIdOrOptions === 'string' ? options : unitIdOrOptions;
    return board.exportSvg(opts);
  }

  override async exportBoardPdf(
    unitIdOrOptions?: string | IExportBoardPdfOptions,
    options?: IExportBoardPdfOptions
  ): Promise<Uint8Array> {
    const board =
      typeof unitIdOrOptions === 'string'
        ? this.getBoard(unitIdOrOptions)
        : this.getActiveBoard();
    if (!board) {
      throw new Error(
        '[UniverBoards] No active or matching board unit found for exportBoardPdf().'
      );
    }
    const opts = typeof unitIdOrOptions === 'string' ? options : unitIdOrOptions;
    return await board.exportPdf(opts);
  }

  override exportBoardPptx(
    unitIdOrOptions?: string | IExportBoardPptxOptions,
    options?: IExportBoardPptxOptions
  ): Uint8Array {
    const board =
      typeof unitIdOrOptions === 'string'
        ? this.getBoard(unitIdOrOptions)
        : this.getActiveBoard();
    if (!board) {
      throw new Error(
        '[UniverBoards] No active or matching board unit found for exportBoardPptx().'
      );
    }
    const opts = typeof unitIdOrOptions === 'string' ? options : unitIdOrOptions;
    return board.exportPptx(opts);
  }

  override async exportBoardBySnapshotAsync(
    snapshot: Partial<IBoardData>,
    options?: IExportBoardPptxOptions
  ): Promise<File | Uint8Array | false> {
    if (!snapshot || typeof snapshot !== 'object') return false;
    const normalized = createDefaultBoardUnitData(Tools.deepClone(snapshot));
    const bytes = exportBoardToPptxBytes(normalized, options);
    return wrapPptxBytesAsFile(bytes, normalized.name || normalized.id || 'board');
  }

  override async exportBoardByUnitIdAsync(
    unitId?: string,
    options?: IExportBoardPptxOptions
  ): Promise<File | Uint8Array | false> {
    const board = unitId ? this.getBoard(unitId) : this.getActiveBoard();
    if (!board) return false;
    const bytes = board.exportPptx(options);
    return wrapPptxBytesAsFile(bytes, board.getName() || board.getId() || 'board');
  }

  override async transformBoardDataToSnapshotJsonAsync(
    boardData: Partial<IBoardData>
  ): Promise<string | false> {
    if (!boardData || typeof boardData !== 'object') return false;
    const normalized = createDefaultBoardUnitData(Tools.deepClone(boardData));
    return JSON.stringify(normalized);
  }

  override async transformSnapshotJsonToBoardDataAsync(
    snapshotJson: string | Record<string, unknown>
  ): Promise<IBoardData | false> {
    try {
      const parsed =
        typeof snapshotJson === 'string'
          ? (JSON.parse(snapshotJson) as Partial<IBoardData>)
          : (Tools.deepClone(snapshotJson) as Partial<IBoardData>);
      if (!parsed || typeof parsed !== 'object') return false;
      return createDefaultBoardUnitData(parsed);
    } catch {
      return false;
    }
  }
}

FUniver.extend(FUniverBoardsMixin);

// Provide non-destructive fallbacks for document unit lookups when `@univerjs/docs/facade` is not loaded
const fUniverProto = FUniver.prototype as unknown as Record<string, unknown>;
if (typeof fUniverProto.createDocument !== 'function') {
  fUniverProto.createDocument = function createDocumentFallback(
    this: FUniver,
    data?: Partial<IDocumentData>
  ) {
    return this._univerInstanceService.createUnit(
      UniverInstanceType.UNIVER_DOC,
      data ?? {}
    );
  };
}
if (typeof fUniverProto.getActiveDocument !== 'function') {
  fUniverProto.getActiveDocument = function getActiveDocumentFallback(this: FUniver) {
    return (
      this._univerInstanceService.getCurrentUnitOfType(UniverInstanceType.UNIVER_DOC) ??
      null
    );
  };
}
if (typeof fUniverProto.getDocument !== 'function') {
  fUniverProto.getDocument = function getDocumentFallback(this: FUniver, unitId: string) {
    return (
      this._univerInstanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC) ?? null
    );
  };
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverBoardsMixin {}
}
