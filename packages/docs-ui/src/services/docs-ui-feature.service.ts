import { createIdentifier, Disposable } from '@univerjs/core';
import type { DocSdtKind } from '@yudaocode/univer-docs';
import { BehaviorSubject, type Observable } from 'rxjs';

export type DocModalTabMode = 'preview' | 'form' | 'json';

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
