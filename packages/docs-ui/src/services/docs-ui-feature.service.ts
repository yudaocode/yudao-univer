import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type DocModalTabMode = 'preview' | 'form' | 'json';

export interface IUniverDocsUIFeatures {
  /** Enable Canvas-Editor style structured SDT controls (text/date/select/checkbox/lock). Default: `false` */
  sdtControls?: boolean;
  /** Enable business dataset tree & variable binding for contract/EMR templates. Default: `false` */
  datasetBinding?: boolean;
  /** Enable print headers/footers & pagination helper shortcuts. Default: `false` */
  printPagination?: boolean;
}

export type IResolvedDocsUIFeatures = Required<IUniverDocsUIFeatures>;

export function resolveDocsUIFeatures(raw?: IUniverDocsUIFeatures): IResolvedDocsUIFeatures {
  return {
    sdtControls: Boolean(raw?.sdtControls),
    datasetBinding: Boolean(raw?.datasetBinding),
    printPagination: Boolean(raw?.printPagination),
  };
}

export interface IDocsUIFeatureService {
  readonly features$: Observable<IResolvedDocsUIFeatures>;
  readonly modalOpen$: Observable<boolean>;
  readonly modalTab$: Observable<DocModalTabMode>;

  getFeatures(): IResolvedDocsUIFeatures;
  setFeatures(features: IUniverDocsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedDocsUIFeatures>): void;

  isModalOpen(): boolean;
  getModalTab(): DocModalTabMode;
  openModal(tab?: DocModalTabMode): void;
  closeModal(): void;
  setModalTab(tab: DocModalTabMode): void;
}

export const IDocsUIFeatureService = createIdentifier<IDocsUIFeatureService>(
  'yudao.univer-docs-ui.feature.service'
);

export class DocsUIFeatureService extends Disposable implements IDocsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedDocsUIFeatures>;
  private readonly _modalOpen$ = new BehaviorSubject<boolean>(false);
  private readonly _modalTab$ = new BehaviorSubject<DocModalTabMode>('preview');

  readonly features$: Observable<IResolvedDocsUIFeatures>;
  readonly modalOpen$ = this._modalOpen$.asObservable();
  readonly modalTab$ = this._modalTab$.asObservable();

  constructor(initial?: IUniverDocsUIFeatures) {
    super();
    this._features$ = new BehaviorSubject<IResolvedDocsUIFeatures>(resolveDocsUIFeatures(initial));
    this.features$ = this._features$.asObservable();
    this.disposeWithMe({
      dispose: () => {
        this._features$.complete();
        this._modalOpen$.complete();
        this._modalTab$.complete();
      },
    });
  }

  getFeatures(): IResolvedDocsUIFeatures {
    return this._features$.getValue();
  }

  setFeatures(features: IUniverDocsUIFeatures): void {
    this._features$.next(resolveDocsUIFeatures(features));
  }

  patchFeatures(patch: Partial<IResolvedDocsUIFeatures>): void {
    this._features$.next({
      ...this._features$.getValue(),
      ...patch,
    });
  }

  isModalOpen(): boolean {
    return this._modalOpen$.getValue();
  }

  getModalTab(): DocModalTabMode {
    return this._modalTab$.getValue();
  }

  openModal(tab: DocModalTabMode = 'preview'): void {
    this._modalTab$.next(tab);
    this._modalOpen$.next(true);
  }

  closeModal(): void {
    this._modalOpen$.next(false);
  }

  setModalTab(tab: DocModalTabMode): void {
    this._modalTab$.next(tab);
  }
}
