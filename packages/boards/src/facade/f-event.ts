import { FEventName, type IEventBase } from '@univerjs/core/facade';
import type { BoardExportFormat } from '@yudaocode/univer-boards';
import type { FBoard } from './f-board';

export interface IBoardLoadedEventParams extends IEventBase {
  board: FBoard;
  unitId: string;
}

export interface IBoardDisposedEventParams extends IEventBase {
  unitId: string;
}

export interface IBoardSelectionChangedEventParams extends IEventBase {
  board: FBoard;
  unitId: string;
  elementIds: string[];
}

export interface IBoardExportedEventParams extends IEventBase {
  board?: FBoard;
  unitId: string;
  format: BoardExportFormat;
  byteLength: number;
}

export interface IShapeRef {
  unitId: string;
  subUnitId: string;
  shapeId: string;
  elementId?: string;
}

export interface IFormulaShapeResult {
  status: string;
  value?: string | number | boolean | null;
  displayText: string;
  formatted?: string;
}

export interface IFormulaShapeFacadeRef {
  getId(): string;
  isFormulaShape(): boolean;
  getFormula(): string | undefined;
  getFormulaResult(): string | number | boolean | null | undefined;
  getFormulaNumberFormat(): string | undefined;
}

export interface IFormulaShapeResultChangedEventParams extends IEventBase {
  shape?: IFormulaShapeFacadeRef | null;
  shapeRef: IShapeRef;
  result: IFormulaShapeResult;
  previousResult: IFormulaShapeResult;
  unitId: string;
  subUnitId: string;
  pageId?: string;
  elementId: string;
  formula: string;
  status: string;
  value?: string | number | boolean | null;
  formatted?: string;
}

export interface IFBoardEventNameMixin {
  readonly BoardLoaded: 'BoardLoaded';
  readonly BoardDisposed: 'BoardDisposed';
  readonly BoardSelectionChanged: 'BoardSelectionChanged';
  readonly BoardExported: 'BoardExported';
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export class FEventNameBoardsMixin implements IFBoardEventNameMixin {
  get BoardLoaded(): 'BoardLoaded' {
    return 'BoardLoaded';
  }

  get BoardDisposed(): 'BoardDisposed' {
    return 'BoardDisposed';
  }

  get BoardSelectionChanged(): 'BoardSelectionChanged' {
    return 'BoardSelectionChanged';
  }

  get BoardExported(): 'BoardExported' {
    return 'BoardExported';
  }

  get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged';
  }
}

FEventName.extend(FEventNameBoardsMixin);

const cachedSingleton = (FEventName as unknown as { _instance?: Record<string, unknown> })._instance;
if (cachedSingleton) {
  cachedSingleton.BoardLoaded = 'BoardLoaded';
  cachedSingleton.BoardDisposed = 'BoardDisposed';
  cachedSingleton.BoardSelectionChanged = 'BoardSelectionChanged';
  cachedSingleton.BoardExported = 'BoardExported';
  cachedSingleton.FormulaShapeResultChanged = 'FormulaShapeResultChanged';
}

export interface IBoardEventParamConfig {
  BoardLoaded: IBoardLoadedEventParams;
  BoardDisposed: IBoardDisposedEventParams;
  BoardSelectionChanged: IBoardSelectionChangedEventParams;
  BoardExported: IBoardExportedEventParams;
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFBoardEventNameMixin {}
  interface IEventParamConfig extends IBoardEventParamConfig {}
}
