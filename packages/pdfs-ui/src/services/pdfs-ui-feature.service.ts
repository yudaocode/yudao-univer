import { createIdentifier, Disposable } from '@univerjs/core';
import type { PdfElementType } from '@yudaocode/univer-pdfs';
import { BehaviorSubject, type Observable } from 'rxjs';

export type PdfModalTabMode = 'preview' | 'import' | 'export' | 'json';
export type PdfShapeKind = 'rect' | 'ellipse' | 'line' | 'highlight';

export const ALL_PDF_IO_MODAL_TABS: readonly PdfModalTabMode[] = [
  'preview',
  'import',
  'export',
  'json',
] as const;

export interface IPdfIoModalConfig {
  /** Allowed tabs in the IO / Preview modal (defaults to `['preview', 'import', 'export', 'json']`) */
  tabs?: PdfModalTabMode[];
  /** Default tab selected when opening the modal without an explicit `tab` parameter */
  defaultTab?: PdfModalTabMode | string;
  /** Whether to display the `IO 管道: ...` badge in the modal header (default `true`) */
  showPipelineBadge?: boolean;
}

export interface IResolvedPdfIoModalConfig {
  tabs: PdfModalTabMode[];
  defaultTab: PdfModalTabMode;
  showPipelineBadge: boolean;
  hasExplicitTabs: boolean;
}

function isValidPdfModalTab(val: unknown): val is PdfModalTabMode {
  return val === 'preview' || val === 'import' || val === 'export' || val === 'json';
}

export function resolvePdfIoModalConfig(
  raw?: IPdfIoModalConfig,
  base?: IResolvedPdfIoModalConfig
): IResolvedPdfIoModalConfig {
  let tabs: PdfModalTabMode[];
  let hasExplicitTabs: boolean;

  if (Array.isArray(raw?.tabs)) {
    const deduped: PdfModalTabMode[] = [];
    for (const item of raw.tabs) {
      if (isValidPdfModalTab(item) && !deduped.includes(item)) {
        deduped.push(item);
      }
    }
    if (deduped.length > 0) {
      tabs = deduped;
      hasExplicitTabs = true;
    } else {
      tabs = base?.tabs ? [...base.tabs] : [...ALL_PDF_IO_MODAL_TABS];
      hasExplicitTabs = Boolean(base?.hasExplicitTabs);
    }
  } else {
    tabs = base?.tabs ? [...base.tabs] : [...ALL_PDF_IO_MODAL_TABS];
    hasExplicitTabs = Boolean(base?.hasExplicitTabs);
  }

  const candidateDefault = raw?.defaultTab ?? base?.defaultTab ?? 'preview';
  let defaultTab: PdfModalTabMode;
  if (isValidPdfModalTab(candidateDefault) && tabs.includes(candidateDefault)) {
    defaultTab = candidateDefault;
  } else if (
    (candidateDefault === 'import' || candidateDefault === 'export') &&
    tabs.includes('preview')
  ) {
    defaultTab = 'preview';
  } else {
    defaultTab = tabs[0] ?? 'preview';
  }

  return {
    tabs,
    defaultTab,
    showPipelineBadge: raw?.showPipelineBadge ?? base?.showPipelineBadge ?? true,
    hasExplicitTabs,
  };
}

export function clampPdfModalTab(
  requested: string | undefined,
  config: IResolvedPdfIoModalConfig
): PdfModalTabMode {
  if (isValidPdfModalTab(requested)) {
    if (config.tabs.includes(requested)) {
      return requested;
    }
    if ((requested === 'import' || requested === 'export') && config.tabs.includes('preview')) {
      return 'preview';
    }
  }
  return config.defaultTab;
}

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
  readonly ioModal$: Observable<IResolvedPdfIoModalConfig>;
  getFeatures(): IResolvedPdfsUIFeatures;
  setFeatures(features: IUniverPdfsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedPdfsUIFeatures>): void;
  getModalTab(): PdfModalTabMode;
  setModalTab(tab: PdfModalTabMode): void;
  getIoModalConfig(): IResolvedPdfIoModalConfig;
  setIoModalConfig(config?: IPdfIoModalConfig): void;
  applyModalOpenConfig(override?: IPdfIoModalConfig): IResolvedPdfIoModalConfig;
  isEditorEnabled(): boolean;
  setEditorEnabled(enabled: boolean): void;
}

export const IPdfsUIFeatureService = createIdentifier<IPdfsUIFeatureService>(
  'yudao.univer-pdfs-ui.feature.service'
);

export class PdfsUIFeatureService extends Disposable implements IPdfsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedPdfsUIFeatures>;
  private readonly _modalTab$: BehaviorSubject<PdfModalTabMode>;
  private readonly _editorEnabled$: BehaviorSubject<boolean>;
  private _baseIoModal: IResolvedPdfIoModalConfig;
  private readonly _ioModal$: BehaviorSubject<IResolvedPdfIoModalConfig>;

  readonly features$: Observable<IResolvedPdfsUIFeatures>;
  readonly modalTab$: Observable<PdfModalTabMode>;
  readonly editorEnabled$: Observable<boolean>;
  readonly ioModal$: Observable<IResolvedPdfIoModalConfig>;

  constructor(
    initial?: IUniverPdfsUIFeatures,
    editorEnabled = true,
    ioModal?: IPdfIoModalConfig
  ) {
    super();
    this._baseIoModal = resolvePdfIoModalConfig(ioModal);
    this._features$ = new BehaviorSubject<IResolvedPdfsUIFeatures>(resolvePdfsUIFeatures(initial));
    this._modalTab$ = new BehaviorSubject<PdfModalTabMode>(this._baseIoModal.defaultTab);
    this._editorEnabled$ = new BehaviorSubject<boolean>(editorEnabled);
    this._ioModal$ = new BehaviorSubject<IResolvedPdfIoModalConfig>(this._baseIoModal);
    this.features$ = this._features$.asObservable();
    this.modalTab$ = this._modalTab$.asObservable();
    this.editorEnabled$ = this._editorEnabled$.asObservable();
    this.ioModal$ = this._ioModal$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._features$.complete();
    this._modalTab$.complete();
    this._editorEnabled$.complete();
    this._ioModal$.complete();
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
    this._modalTab$.next(clampPdfModalTab(tab, this._ioModal$.getValue()));
  }

  getIoModalConfig(): IResolvedPdfIoModalConfig {
    const cur = this._ioModal$.getValue();
    return {
      ...cur,
      tabs: [...cur.tabs],
    };
  }

  setIoModalConfig(config?: IPdfIoModalConfig): void {
    this._baseIoModal = resolvePdfIoModalConfig(config);
    this._ioModal$.next(this._baseIoModal);
    this._modalTab$.next(clampPdfModalTab(this._modalTab$.getValue(), this._baseIoModal));
  }

  applyModalOpenConfig(override?: IPdfIoModalConfig): IResolvedPdfIoModalConfig {
    const resolved = override
      ? resolvePdfIoModalConfig(override, this._baseIoModal)
      : {
          ...this._baseIoModal,
          tabs: [...this._baseIoModal.tabs],
        };
    this._ioModal$.next(resolved);
    return resolved;
  }

  isEditorEnabled(): boolean {
    return this._editorEnabled$.getValue();
  }

  setEditorEnabled(enabled: boolean): void {
    this._editorEnabled$.next(Boolean(enabled));
  }
}
