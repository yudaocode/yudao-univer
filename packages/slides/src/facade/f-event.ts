import { FEventName, type IEventBase } from '@univerjs/core/facade';
import type { ISlidePrintOptions } from '@yudaocode/univer-slides';
import type { FPageElement, FSlideDeck, FSlidePage } from './f-slide-deck';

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

export interface ISlideLifecycleEventParams extends IEventBase {
  unitId: string;
  slideId: string;
  presentation?: FSlideDeck | null;
  slide?: FSlidePage | null;
  index?: number;
}

export interface ISlideElementLifecycleEventParams extends IEventBase {
  unitId: string;
  slideId: string;
  elementIds: string[];
  presentation?: FSlideDeck | null;
  slide?: FSlidePage | null;
  element?: FPageElement | null;
}

export interface IBeforeSlidePrintEventParams extends IEventBase {
  unitId: string;
  presentation?: FSlideDeck | null;
  options?: ISlidePrintOptions;
}

export interface ISlidePresentationLifecycleEventParams extends IEventBase {
  unitId: string;
  slideId?: string;
  presentation?: FSlideDeck | null;
}

export interface ISlidesEventParamConfig {
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
  SlideCreated: ISlideLifecycleEventParams;
  SlideDeleted: ISlideLifecycleEventParams;
  SlideMoved: ISlideLifecycleEventParams;
  ActiveSlideChanged: ISlideLifecycleEventParams;
  SlideElementAdded: ISlideElementLifecycleEventParams;
  SlideElementUpdated: ISlideElementLifecycleEventParams;
  SlideElementRemoved: ISlideElementLifecycleEventParams;
  BeforeSlidePrint: IBeforeSlidePrintEventParams;
  SlidePresentationStarted: ISlidePresentationLifecycleEventParams;
  SlidePresentationEnded: ISlidePresentationLifecycleEventParams;
}

export interface IFEventNameSlidesMixin {
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
  readonly SlideCreated: 'SlideCreated';
  readonly SlideDeleted: 'SlideDeleted';
  readonly SlideMoved: 'SlideMoved';
  readonly ActiveSlideChanged: 'ActiveSlideChanged';
  readonly SlideElementAdded: 'SlideElementAdded';
  readonly SlideElementUpdated: 'SlideElementUpdated';
  readonly SlideElementRemoved: 'SlideElementRemoved';
  readonly BeforeSlidePrint: 'BeforeSlidePrint';
  readonly SlidePresentationStarted: 'SlidePresentationStarted';
  readonly SlidePresentationEnded: 'SlidePresentationEnded';
}

export class FEventNameSlidesMixin extends FEventName implements IFEventNameSlidesMixin {
  override get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged' as const;
  }

  override get SlideCreated(): 'SlideCreated' {
    return 'SlideCreated' as const;
  }

  override get SlideDeleted(): 'SlideDeleted' {
    return 'SlideDeleted' as const;
  }

  override get SlideMoved(): 'SlideMoved' {
    return 'SlideMoved' as const;
  }

  override get ActiveSlideChanged(): 'ActiveSlideChanged' {
    return 'ActiveSlideChanged' as const;
  }

  override get SlideElementAdded(): 'SlideElementAdded' {
    return 'SlideElementAdded' as const;
  }

  override get SlideElementUpdated(): 'SlideElementUpdated' {
    return 'SlideElementUpdated' as const;
  }

  override get SlideElementRemoved(): 'SlideElementRemoved' {
    return 'SlideElementRemoved' as const;
  }

  override get BeforeSlidePrint(): 'BeforeSlidePrint' {
    return 'BeforeSlidePrint' as const;
  }

  override get SlidePresentationStarted(): 'SlidePresentationStarted' {
    return 'SlidePresentationStarted' as const;
  }

  override get SlidePresentationEnded(): 'SlidePresentationEnded' {
    return 'SlidePresentationEnded' as const;
  }
}

FEventName.extend(FEventNameSlidesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFEventNameSlidesMixin {}
  interface IEventParamConfig extends ISlidesEventParamConfig {}
}
