import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type SheetModalTabMode = 'import' | 'export' | 'print' | 'json';

export interface IUniverSheetsUIFeatures {
  /** Enable dataset tree binding, template cell corner markers & dynamic vertical list expansion. Default: `false` */
  datasetBinding?: boolean;
  /** Enable A4 portrait/landscape print pagination preview & repeating header row setup. Default: `false` */
  printTemplate?: boolean;
  /** Show sample dataset fill button in left sidebar (`datasetBinding` sub-toggle) */
  sampleDataFill?: boolean;
  /** Show Visual sub-tab (diagonal, barcode, QRCode, sparklines, shapes, alerts) in inspector */
  visualTab?: boolean;
  /** Show Analytics sub-tab (charts, pivot, slicers, timelines, formula auditing) in inspector */
  analyticsTab?: boolean;
  /** Show Online Fill sub-tab (fill widgets, dynamic rows, protection, drill-down) in inspector */
  fillTab?: boolean;
  /** Show AI Copilot formula & template helper card in inspector. Default: `true` */
  aiCopilot?: boolean;
  /** Show Version History & Report Migration Package card in inspector. Default: `true` */
  versionHistory?: boolean;
  /** Show LoopBlock & Tiling controls inside Bind sub-tab */
  loopBlocks?: boolean;
  /** Show Row/Column Outline grouping controls inside Bind sub-tab */
  outlines?: boolean;
  /** Show Query Parameter Bar configurator inside Bind sub-tab */
  queryParamsConfig?: boolean;
  /** Allow HTML5 drag-and-drop of dataset fields onto cells. Default: `true` */
  fieldDrag?: boolean;
  /** Show placeholder syntax (`${}` vs `#{}`) selector inside Bind sub-tab. Default: `true` */
  syntaxSelector?: boolean;
  /** Show advanced parent-cell / filter / zone / tree / subtotal controls inside Bind sub-tab. Default: `true` */
  advancedCellBinding?: boolean;
  /** Contextually split dynamic bound cell props (`expand`/`group`/`hideIf`) vs static cell `auto`, and guard merged cells against horizontal expand/grouping. Default: `false` */
  contextualCellBinding?: boolean;
  /** Show built-in dynamic expansion preview & export modal entry button. Default: `true` */
  builtinPreviewModal?: boolean;
}

export type IResolvedSheetsUIFeatures = Required<IUniverSheetsUIFeatures>;

export function resolveSheetsUIFeatures(raw?: IUniverSheetsUIFeatures): IResolvedSheetsUIFeatures {
  const datasetBinding = Boolean(raw?.datasetBinding);
  const printTemplate = Boolean(raw?.printTemplate);
  return {
    datasetBinding,
    printTemplate,
    sampleDataFill: raw?.sampleDataFill ?? datasetBinding,
    visualTab: raw?.visualTab ?? datasetBinding,
    analyticsTab: raw?.analyticsTab ?? datasetBinding,
    fillTab: raw?.fillTab ?? datasetBinding,
    aiCopilot: raw?.aiCopilot ?? true,
    versionHistory: raw?.versionHistory ?? true,
    loopBlocks: raw?.loopBlocks ?? datasetBinding,
    outlines: raw?.outlines ?? datasetBinding,
    queryParamsConfig: raw?.queryParamsConfig ?? datasetBinding,
    fieldDrag: raw?.fieldDrag ?? true,
    syntaxSelector: raw?.syntaxSelector ?? true,
    advancedCellBinding: raw?.advancedCellBinding ?? true,
    contextualCellBinding: Boolean(raw?.contextualCellBinding),
    builtinPreviewModal: raw?.builtinPreviewModal ?? true,
  };
}

export interface ISheetsUIFeatureService {
  readonly features$: Observable<IResolvedSheetsUIFeatures>;
  readonly modalOpen$: Observable<boolean>;
  readonly modalTab$: Observable<SheetModalTabMode>;

  getFeatures(): IResolvedSheetsUIFeatures;
  setFeatures(features: IUniverSheetsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedSheetsUIFeatures>): void;

  isModalOpen(): boolean;
  getModalTab(): SheetModalTabMode;
  openModal(tab?: SheetModalTabMode): void;
  closeModal(): void;
  setModalTab(tab: SheetModalTabMode): void;
}

export const ISheetsUIFeatureService = createIdentifier<ISheetsUIFeatureService>(
  'yudao.univer-sheets-ui.feature.service'
);

export class SheetsUIFeatureService extends Disposable implements ISheetsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedSheetsUIFeatures>;
  private readonly _modalOpen$ = new BehaviorSubject<boolean>(false);
  private readonly _modalTab$ = new BehaviorSubject<SheetModalTabMode>('export');

  readonly features$: Observable<IResolvedSheetsUIFeatures>;
  readonly modalOpen$ = this._modalOpen$.asObservable();
  readonly modalTab$ = this._modalTab$.asObservable();

  constructor(initial?: IUniverSheetsUIFeatures) {
    super();
    this._features$ = new BehaviorSubject<IResolvedSheetsUIFeatures>(resolveSheetsUIFeatures(initial));
    this.features$ = this._features$.asObservable();
    this.disposeWithMe({
      dispose: () => {
        this._features$.complete();
        this._modalOpen$.complete();
        this._modalTab$.complete();
      },
    });
  }

  getFeatures(): IResolvedSheetsUIFeatures {
    return this._features$.getValue();
  }

  setFeatures(features: IUniverSheetsUIFeatures): void {
    this._features$.next(resolveSheetsUIFeatures(features));
  }

  patchFeatures(patch: Partial<IResolvedSheetsUIFeatures>): void {
    this._features$.next({
      ...this._features$.getValue(),
      ...patch,
    });
  }

  isModalOpen(): boolean {
    return this._modalOpen$.getValue();
  }

  getModalTab(): SheetModalTabMode {
    return this._modalTab$.getValue();
  }

  openModal(tab: SheetModalTabMode = 'export'): void {
    this._modalTab$.next(tab);
    this._modalOpen$.next(true);
  }

  closeModal(): void {
    this._modalOpen$.next(false);
  }

  setModalTab(tab: SheetModalTabMode): void {
    this._modalTab$.next(tab);
  }
}
