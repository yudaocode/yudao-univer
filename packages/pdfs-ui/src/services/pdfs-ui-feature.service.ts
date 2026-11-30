import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type PdfModalTabMode = 'preview' | 'json';

export interface IReportWidgetsConfig {
  qrcode?: boolean;
  barcode?: boolean;
  dynamicTable?: boolean;
}

export interface IUniverPdfsUIFeatures {
  datasetBinding?: boolean;
  reportWidgets?: boolean | IReportWidgetsConfig;
  basePdfOverlay?: boolean;
}

export interface IResolvedPdfsUIFeatures {
  datasetBinding: boolean;
  qrcode: boolean;
  barcode: boolean;
  dynamicTable: boolean;
  basePdfOverlay: boolean;
}

export function resolvePdfsUIFeatures(raw?: IUniverPdfsUIFeatures): IResolvedPdfsUIFeatures {
  const rw = raw?.reportWidgets;
  const qrcode = typeof rw === 'boolean' ? rw : Boolean(rw?.qrcode);
  const barcode = typeof rw === 'boolean' ? rw : Boolean(rw?.barcode);
  const dynamicTable = typeof rw === 'boolean' ? rw : Boolean(rw?.dynamicTable);

  return {
    datasetBinding: Boolean(raw?.datasetBinding),
    qrcode,
    barcode,
    dynamicTable,
    basePdfOverlay: Boolean(raw?.basePdfOverlay),
  };
}

export interface IPdfsUIFeatureService {
  readonly features$: Observable<IResolvedPdfsUIFeatures>;
  readonly modalTab$: Observable<PdfModalTabMode>;
  getFeatures(): IResolvedPdfsUIFeatures;
  setFeatures(features: IUniverPdfsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedPdfsUIFeatures>): void;
  getModalTab(): PdfModalTabMode;
  setModalTab(tab: PdfModalTabMode): void;
}

export const IPdfsUIFeatureService = createIdentifier<IPdfsUIFeatureService>(
  'yudao.univer-pdfs-ui.feature.service'
);

export class PdfsUIFeatureService extends Disposable implements IPdfsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedPdfsUIFeatures>;
  private readonly _modalTab$ = new BehaviorSubject<PdfModalTabMode>('preview');

  readonly features$: Observable<IResolvedPdfsUIFeatures>;
  readonly modalTab$ = this._modalTab$.asObservable();

  constructor(initial?: IUniverPdfsUIFeatures) {
    super();
    this._features$ = new BehaviorSubject<IResolvedPdfsUIFeatures>(resolvePdfsUIFeatures(initial));
    this.features$ = this._features$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._features$.complete();
    this._modalTab$.complete();
  }

  getFeatures(): IResolvedPdfsUIFeatures {
    return this._features$.getValue();
  }

  setFeatures(features: IUniverPdfsUIFeatures): void {
    this._features$.next(resolvePdfsUIFeatures(features));
  }

  patchFeatures(patch: Partial<IResolvedPdfsUIFeatures>): void {
    this._features$.next({
      ...this._features$.getValue(),
      ...patch,
    });
  }

  getModalTab(): PdfModalTabMode {
    return this._modalTab$.getValue();
  }

  setModalTab(tab: PdfModalTabMode): void {
    this._modalTab$.next(tab);
  }
}
