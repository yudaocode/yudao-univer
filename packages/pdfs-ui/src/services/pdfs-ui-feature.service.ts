import { createIdentifier, Disposable } from '@univerjs/core';
import type { PdfElementType } from '@yudaocode/univer-pdfs';
import { BehaviorSubject, type Observable } from 'rxjs';

export type PdfModalTabMode = 'preview' | 'import' | 'json';
export type PdfShapeKind = 'rect' | 'ellipse' | 'line' | 'highlight';

export interface IReportWidgetsConfig {
  qrcode?: boolean;
  barcode?: boolean;
  dynamicTable?: boolean;
}

export interface IUniverPdfsUIFeatures {
  datasetBinding?: boolean;
  reportWidgets?: boolean | IReportWidgetsConfig;
  basePdfOverlay?: boolean;
  /** AI template copilot panel & toolbar button (default `true`) */
  ai?: boolean;
  /** Historical version snapshots panel (default `true`) */
  versions?: boolean;
  /** Optional Content Group `/OCProperties` layers panel (default `true`) */
  layers?: boolean;
  /** Embedded file `/EmbeddedFiles` attachments panel (default `true`) */
  attachments?: boolean;
  /** Page 90-degree rotation controls (default `true`) */
  pageRotate?: boolean;
  /** Page CropBox controls (default `true`) */
  cropBox?: boolean;
  /** Full-document & native-text find and replace panel (default `true`) */
  findReplace?: boolean;
  /** PDF `/Outlines` bookmarks panel (default `true`) */
  bookmarks?: boolean;
  /** Bates legal numbering panel (default `true`) */
  bates?: boolean;
  /** Page header & footer configuration panel (default `true`) */
  headerFooter?: boolean;
  /** Element hyperlink `/Subtype /Link` inspector (default `true`) */
  links?: boolean;
  /** Multi-column text flow controls (default `true`) */
  textColumns?: boolean;
  /** Per-page subtotal & grand-total table controls (default `true`) */
  tableTotals?: boolean;
  /** Freehand ink signature/annotation drawing mode (default `true`) */
  ink?: boolean;
  /** Interactive form-filling mode & form field validation/calc inspector (default `true`) */
  form?: boolean;
  /** AcroForm field auto-detect, export, & XFDF data I/O (default `true`) */
  acroForm?: boolean;
  /** Document metadata & annotation sanitization controls (default `true`) */
  sanitize?: boolean;
  /** Browser & silent hardware print actions (default `true`) */
  print?: boolean;
  /** Optional allowlist restricting insertable `PdfElementType` values (`null`/`undefined` = allow all) */
  allowedElementTypes?: PdfElementType[] | null;
  /** Optional allowlist restricting shape subtypes (`null`/`undefined` = allow all) */
  allowedShapeTypes?: PdfShapeKind[] | null;
}

export interface IResolvedPdfsUIFeatures {
  datasetBinding: boolean;
  qrcode: boolean;
  barcode: boolean;
  dynamicTable: boolean;
  basePdfOverlay: boolean;
  ai: boolean;
  versions: boolean;
  layers: boolean;
  attachments: boolean;
  pageRotate: boolean;
  cropBox: boolean;
  findReplace: boolean;
  bookmarks: boolean;
  bates: boolean;
  headerFooter: boolean;
  links: boolean;
  textColumns: boolean;
  tableTotals: boolean;
  ink: boolean;
  form: boolean;
  acroForm: boolean;
  sanitize: boolean;
  print: boolean;
  allowedElementTypes: PdfElementType[] | null;
  allowedShapeTypes: PdfShapeKind[] | null;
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
    ai: raw?.ai !== false,
    versions: raw?.versions !== false,
    layers: raw?.layers !== false,
    attachments: raw?.attachments !== false,
    pageRotate: raw?.pageRotate !== false,
    cropBox: raw?.cropBox !== false,
    findReplace: raw?.findReplace !== false,
    bookmarks: raw?.bookmarks !== false,
    bates: raw?.bates !== false,
    headerFooter: raw?.headerFooter !== false,
    links: raw?.links !== false,
    textColumns: raw?.textColumns !== false,
    tableTotals: raw?.tableTotals !== false,
    ink: raw?.ink !== false,
    form: raw?.form !== false,
    acroForm: raw?.acroForm !== false,
    sanitize: raw?.sanitize !== false,
    print: raw?.print !== false,
    allowedElementTypes: raw?.allowedElementTypes ? [...raw.allowedElementTypes] : null,
    allowedShapeTypes: raw?.allowedShapeTypes ? [...raw.allowedShapeTypes] : null,
  };
}

export function isPdfElementTypeAllowed(
  elementType: PdfElementType,
  features: IResolvedPdfsUIFeatures
): boolean {
  if (!features.allowedElementTypes) return true;
  return features.allowedElementTypes.includes(elementType);
}

export function isPdfShapeTypeAllowed(
  shapeType: PdfShapeKind,
  features: IResolvedPdfsUIFeatures
): boolean {
  if (!features.allowedShapeTypes) return true;
  return features.allowedShapeTypes.includes(shapeType);
}

export interface IPdfsUIFeatureService {
  readonly features$: Observable<IResolvedPdfsUIFeatures>;
  readonly modalTab$: Observable<PdfModalTabMode>;
  readonly editorEnabled$: Observable<boolean>;
  getFeatures(): IResolvedPdfsUIFeatures;
  setFeatures(features: IUniverPdfsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedPdfsUIFeatures>): void;
  getModalTab(): PdfModalTabMode;
  setModalTab(tab: PdfModalTabMode): void;
  isEditorEnabled(): boolean;
  setEditorEnabled(enabled: boolean): void;
}

export const IPdfsUIFeatureService = createIdentifier<IPdfsUIFeatureService>(
  'yudao.univer-pdfs-ui.feature.service'
);

export class PdfsUIFeatureService extends Disposable implements IPdfsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedPdfsUIFeatures>;
  private readonly _modalTab$ = new BehaviorSubject<PdfModalTabMode>('preview');
  private readonly _editorEnabled$: BehaviorSubject<boolean>;

  readonly features$: Observable<IResolvedPdfsUIFeatures>;
  readonly modalTab$ = this._modalTab$.asObservable();
  readonly editorEnabled$: Observable<boolean>;

  constructor(initial?: IUniverPdfsUIFeatures, editorEnabled = true) {
    super();
    this._features$ = new BehaviorSubject<IResolvedPdfsUIFeatures>(resolvePdfsUIFeatures(initial));
    this._editorEnabled$ = new BehaviorSubject<boolean>(editorEnabled);
    this.features$ = this._features$.asObservable();
    this.editorEnabled$ = this._editorEnabled$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._features$.complete();
    this._modalTab$.complete();
    this._editorEnabled$.complete();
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

  isEditorEnabled(): boolean {
    return this._editorEnabled$.getValue();
  }

  setEditorEnabled(enabled: boolean): void {
    this._editorEnabled$.next(Boolean(enabled));
  }
}
