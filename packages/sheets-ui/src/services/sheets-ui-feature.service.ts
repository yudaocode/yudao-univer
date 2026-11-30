import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type SheetModalTabMode = 'export' | 'print' | 'json';

export interface IUniverSheetsUIFeatures {
  /** Enable dataset tree binding, template cell corner markers & dynamic vertical list expansion. Default: `false` */
  datasetBinding?: boolean;
  /** Enable A4 portrait/landscape print pagination preview & repeating header row setup. Default: `false` */
  printTemplate?: boolean;
}

export type IResolvedSheetsUIFeatures = Required<IUniverSheetsUIFeatures>;

export function resolveSheetsUIFeatures(raw?: IUniverSheetsUIFeatures): IResolvedSheetsUIFeatures {
  return {
    datasetBinding: Boolean(raw?.datasetBinding),
    printTemplate: Boolean(raw?.printTemplate),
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
