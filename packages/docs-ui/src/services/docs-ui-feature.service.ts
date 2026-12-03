import { createIdentifier, Disposable } from '@univerjs/core';
import type { DocSdtKind } from '@yudaocode/univer-docs';
import { BehaviorSubject, type Observable } from 'rxjs';

export type DocModalTabMode = 'import' | 'preview' | 'form' | 'json';

export interface IUniverDocsUIFeatures {
  /** Enable structured SDT form controls (text/date/select/cascader/checkbox/lock). Default: `false` */
  sdtControls?: boolean;
  /** Enable business dataset tree & variable binding for contract/EMR templates. Default: `false` */
  datasetBinding?: boolean;
  /** Enable standalone Document Outline & Word Count left sidebar even when `sdtControls` / `datasetBinding` are disabled. Default: `false` */
  outlineSidebar?: boolean;
  /** Enable print headers/footers & pagination helper shortcuts. Default: `false` */
  printPagination?: boolean;
  /** Show one-click sample dataset fill button in dataset sidebar. Default: `true` */
  sampleFill?: boolean;
  /** Allow HTML5 drag-and-drop of dataset fields onto document canvas. Default: `true` */
  fieldDrag?: boolean;
  /** Enable built-in preview & IO modal. Default: `true` */
  builtinPreviewModal?: boolean;
  /** Show table formula (`SUM`/`CNMONEY`) evaluation entry in inspector. Default: `true` */
  tableFormulas?: boolean;
  /** Show inline data formula (`IDocInlineFormula`) card in inspector. Default: `true` */
  inlineFormulas?: boolean;
  /** Show track changes (`修订留痕`) card in inspector. Default: `true` */
  trackChanges?: boolean;
  /** Show AI contract risk audit & clause copilot card in inspector. Default: `true` */
  aiCopilot?: boolean;
  /** Show version snapshot history card in inspector. Default: `true` */
  versionHistory?: boolean;
  /** Show multi-party co-signing role (`activeRole` / `editableRoles`) controls. Default: `true` */
  coSigningRoles?: boolean;
  /** Show medical formula / code block / QR & barcode quick insert section. Default: `true` */
  specialBlocks?: boolean;
  /** Show typesetting blocks / LaTeX / chart / shape / SmartArt / TOC quick insert section. Default: `true` */
  v204Blocks?: boolean;
  /** Show `computedExpr` / `visibleIf` / risk highlight rules section on SDT inspector. Default: `true` */
  controlComputedAndVisibleIf?: boolean;
  /** Show `visualChrome` / `prefix` / `postfix` / `preText` / `postText` section on SDT inspector. Default: `true` */
  controlVisualChrome?: boolean;
  /** Show format validator presets & length/precision/date bounds on SDT inspector. Default: `true` */
  controlValidator?: boolean;
  /** Show extra form-interaction properties (`hint`, `pasteDisabled`, `calculatorEnabled`) on SDT inspector. Default: `true` */
  controlFormExtras?: boolean;
  /** Show auto Table of Contents insert/refresh buttons in Outline sidebar tab. Default: `true` */
  tocInsert?: boolean;
  /** Show heading collapse/expand toggle buttons in Outline sidebar tab. Default: `true` */
  headingCollapse?: boolean;
  /** Show quick "+ Header/Footer SDT Control" shortcut in overview inspector. Default: `true` */
  headerFooterSdt?: boolean;
  /** Show "Refresh All Dynamic Fields" shortcut in overview inspector. Default: `true` */
  dynamicFields?: boolean;
  /** Show LTR / RTL text direction toggle buttons in overview inspector. Default: `true` */
  textDirection?: boolean;
  /** Show footnotes & endnotes management card in overview inspector. Default: `true` */
  footnotes?: boolean;
  /** Show named sub-area (`docAreas`) & macro variable card in overview inspector. Default: `true` */
  docAreas?: boolean;
  /** Show control cascade rules (`cascadeRules` & `conceptId`) in inspector. Default: `true` */
  cascadeRules?: boolean;
  /** Show extended table border preset / diagonal cell / auto-fit actions in table card. Default: `true` */
  extendedTableBorders?: boolean;
  /** Show paragraph pagination, tab-stop leader, border/shading & divider card in overview inspector. Default: `true` */
  paragraphAdvancedLayout?: boolean;
  /** Show mail-merge batch & legacy format (`.doc`/`.rtf`/`.odt`/`.md`) browser IO card in overview inspector. Default: `true` */
  legacyFormatIo?: boolean;
  /** Show document bookmarks management card in overview inspector. Default: `true` */
  bookmarks?: boolean;
  /** Optional allow-list of permitted SDT control kinds (all kinds allowed when omitted) */
  allowedSdtKinds?: DocSdtKind[];
}

export type IResolvedDocsUIFeatures = Required<
  Omit<IUniverDocsUIFeatures, 'allowedSdtKinds'>
> & {
  allowedSdtKinds?: DocSdtKind[];
};

export function isDocSdtKindAllowed(
  features: Pick<IUniverDocsUIFeatures, 'allowedSdtKinds'> | undefined,
  kind: DocSdtKind
): boolean {
  if (!features?.allowedSdtKinds || features.allowedSdtKinds.length === 0) return true;
  return features.allowedSdtKinds.includes(kind);
}

export function resolveDocsUIFeatures(raw?: IUniverDocsUIFeatures): IResolvedDocsUIFeatures {
  return {
    sdtControls: Boolean(raw?.sdtControls),
    datasetBinding: Boolean(raw?.datasetBinding),
    outlineSidebar: Boolean(raw?.outlineSidebar),
    printPagination: Boolean(raw?.printPagination),
    sampleFill: raw?.sampleFill ?? true,
    fieldDrag: raw?.fieldDrag ?? true,
    builtinPreviewModal: raw?.builtinPreviewModal ?? true,
    tableFormulas: raw?.tableFormulas ?? true,
    inlineFormulas: raw?.inlineFormulas ?? true,
    trackChanges: raw?.trackChanges ?? true,
    aiCopilot: raw?.aiCopilot ?? true,
    versionHistory: raw?.versionHistory ?? true,
    coSigningRoles: raw?.coSigningRoles ?? true,
    specialBlocks: raw?.specialBlocks ?? true,
    v204Blocks: raw?.v204Blocks ?? true,
    controlComputedAndVisibleIf: raw?.controlComputedAndVisibleIf ?? true,
    controlVisualChrome: raw?.controlVisualChrome ?? true,
    controlValidator: raw?.controlValidator ?? true,
    controlFormExtras: raw?.controlFormExtras ?? true,
    tocInsert: raw?.tocInsert ?? true,
    headingCollapse: raw?.headingCollapse ?? true,
    headerFooterSdt: raw?.headerFooterSdt ?? true,
    dynamicFields: raw?.dynamicFields ?? true,
    textDirection: raw?.textDirection ?? true,
    footnotes: raw?.footnotes ?? true,
    docAreas: raw?.docAreas ?? true,
    cascadeRules: raw?.cascadeRules ?? true,
    extendedTableBorders: raw?.extendedTableBorders ?? true,
    paragraphAdvancedLayout: raw?.paragraphAdvancedLayout ?? true,
    legacyFormatIo: raw?.legacyFormatIo ?? true,
    bookmarks: raw?.bookmarks ?? true,
    ...(raw?.allowedSdtKinds ? { allowedSdtKinds: [...raw.allowedSdtKinds] } : {}),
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
