import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type { ISheetIoModalConfig } from '../controllers/config.schema';

export type SheetModalTabMode = 'import' | 'export' | 'print' | 'json';

const VALID_MODAL_TABS: readonly SheetModalTabMode[] = ['import', 'export', 'print', 'json'];

export interface IOpenSheetModalOptions {
  tab?: SheetModalTabMode;
  initialTab?: SheetModalTabMode;
  tabs?: SheetModalTabMode[];
  showPipelineBadge?: boolean;
}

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

function normalizeAllowedTabs(tabs?: SheetModalTabMode[]): SheetModalTabMode[] | undefined {
  if (!Array.isArray(tabs) || tabs.length === 0) return undefined;
  const deduped: SheetModalTabMode[] = [];
  for (const t of tabs) {
    if (VALID_MODAL_TABS.includes(t) && !deduped.includes(t)) {
      deduped.push(t);
    }
  }
  return deduped.length > 0 ? deduped : undefined;
}

export interface ISheetsUIFeatureService {
  readonly features$: Observable<IResolvedSheetsUIFeatures>;
  readonly modalOpen$: Observable<boolean>;
  readonly modalTab$: Observable<SheetModalTabMode>;
  readonly ioModalConfig$: Observable<ISheetIoModalConfig>;

  getFeatures(): IResolvedSheetsUIFeatures;
  setFeatures(features: IUniverSheetsUIFeatures): void;
  patchFeatures(patch: Partial<IResolvedSheetsUIFeatures>): void;

  getIoModalConfig(): ISheetIoModalConfig;
  setIoModalConfig(config: ISheetIoModalConfig): void;

  isModalOpen(): boolean;
  getModalTab(): SheetModalTabMode;
  openModal(tabOrOptions?: SheetModalTabMode | IOpenSheetModalOptions): void;
  closeModal(): void;
  setModalTab(tab: SheetModalTabMode): void;
}

export const ISheetsUIFeatureService = createIdentifier<ISheetsUIFeatureService>(
  'yudao.univer-sheets-ui.feature.service'
);

export class SheetsUIFeatureService extends Disposable implements ISheetsUIFeatureService {
  private readonly _features$: BehaviorSubject<IResolvedSheetsUIFeatures>;
  private readonly _modalOpen$ = new BehaviorSubject<boolean>(false);
  private readonly _modalTab$: BehaviorSubject<SheetModalTabMode>;
  private _baseIoModalConfig: ISheetIoModalConfig;
  private _invocationOverride: Partial<ISheetIoModalConfig> | null = null;
  private readonly _ioModalConfig$: BehaviorSubject<ISheetIoModalConfig>;

  readonly features$: Observable<IResolvedSheetsUIFeatures>;
  readonly modalOpen$ = this._modalOpen$.asObservable();
  readonly modalTab$: Observable<SheetModalTabMode>;
  readonly ioModalConfig$: Observable<ISheetIoModalConfig>;

  constructor(initial?: IUniverSheetsUIFeatures, initialIoModal?: ISheetIoModalConfig) {
    super();
    this._features$ = new BehaviorSubject<IResolvedSheetsUIFeatures>(resolveSheetsUIFeatures(initial));
    this.features$ = this._features$.asObservable();

    const normalizedBase: ISheetIoModalConfig = {
      ...(initialIoModal ?? {}),
      ...(normalizeAllowedTabs(initialIoModal?.tabs)
        ? { tabs: normalizeAllowedTabs(initialIoModal?.tabs) }
        : {}),
    };
    this._baseIoModalConfig = normalizedBase;
    const initDefaultTab = this._clampTabToAllowed(
      normalizedBase.defaultTab ?? 'export',
      normalizedBase.tabs
    );
    this._modalTab$ = new BehaviorSubject<SheetModalTabMode>(initDefaultTab);
    this.modalTab$ = this._modalTab$.asObservable();
    this._ioModalConfig$ = new BehaviorSubject<ISheetIoModalConfig>(normalizedBase);
    this.ioModalConfig$ = this._ioModalConfig$.asObservable();

    this.disposeWithMe({
      dispose: () => {
        this._features$.complete();
        this._modalOpen$.complete();
        this._modalTab$.complete();
        this._ioModalConfig$.complete();
      },
    });
  }

  private _clampTabToAllowed(
    requested: SheetModalTabMode,
    allowedTabs?: SheetModalTabMode[]
  ): SheetModalTabMode {
    const validReq = VALID_MODAL_TABS.includes(requested) ? requested : 'export';
    if (Array.isArray(allowedTabs) && allowedTabs.length > 0 && !allowedTabs.includes(validReq)) {
      return allowedTabs[0];
    }
    return validReq;
  }

  private _computeEffectiveIoModalConfig(): ISheetIoModalConfig {
    const ov = this._invocationOverride;
    if (!ov) return { ...this._baseIoModalConfig };
    const overrideTabs = normalizeAllowedTabs(ov.tabs);
    return {
      ...this._baseIoModalConfig,
      ...(overrideTabs ? { tabs: overrideTabs } : {}),
      ...(ov.defaultTab !== undefined ? { defaultTab: ov.defaultTab } : {}),
      ...(ov.showPipelineBadge !== undefined ? { showPipelineBadge: ov.showPipelineBadge } : {}),
    };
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

  getIoModalConfig(): ISheetIoModalConfig {
    return this._computeEffectiveIoModalConfig();
  }

  setIoModalConfig(config: ISheetIoModalConfig): void {
    this._baseIoModalConfig = {
      ...config,
      ...(normalizeAllowedTabs(config.tabs) ? { tabs: normalizeAllowedTabs(config.tabs) } : {}),
    };
    const eff = this._computeEffectiveIoModalConfig();
    this._ioModalConfig$.next(eff);
    const clamped = this._clampTabToAllowed(this._modalTab$.getValue(), eff.tabs);
    if (clamped !== this._modalTab$.getValue()) {
      this._modalTab$.next(clamped);
    }
  }

  isModalOpen(): boolean {
    return this._modalOpen$.getValue();
  }

  getModalTab(): SheetModalTabMode {
    return this._modalTab$.getValue();
  }

  openModal(tabOrOptions?: SheetModalTabMode | IOpenSheetModalOptions): void {
    if (typeof tabOrOptions === 'string') {
      this._invocationOverride = null;
      const eff = this._computeEffectiveIoModalConfig();
      this._ioModalConfig$.next(eff);
      this._modalTab$.next(this._clampTabToAllowed(tabOrOptions, eff.tabs));
      this._modalOpen$.next(true);
      return;
    }

    const opts = tabOrOptions ?? {};
    const overrideTabs = normalizeAllowedTabs(opts.tabs);
    this._invocationOverride =
      overrideTabs !== undefined || opts.showPipelineBadge !== undefined
        ? {
            ...(overrideTabs !== undefined ? { tabs: overrideTabs } : {}),
            ...(opts.showPipelineBadge !== undefined
              ? { showPipelineBadge: opts.showPipelineBadge }
              : {}),
          }
        : null;

    const eff = this._computeEffectiveIoModalConfig();
    this._ioModalConfig$.next(eff);
    const requestedTab = opts.initialTab ?? opts.tab ?? eff.defaultTab ?? 'export';
    this._modalTab$.next(this._clampTabToAllowed(requestedTab, eff.tabs));
    this._modalOpen$.next(true);
  }

  closeModal(): void {
    this._modalOpen$.next(false);
    if (this._invocationOverride !== null) {
      this._invocationOverride = null;
      this._ioModalConfig$.next(this._computeEffectiveIoModalConfig());
    }
  }

  setModalTab(tab: SheetModalTabMode): void {
    const eff = this._computeEffectiveIoModalConfig();
    this._modalTab$.next(this._clampTabToAllowed(tab, eff.tabs));
  }
}
