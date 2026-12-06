import {
  ColumnSeparatorType,
  DocumentFlavor,
  type IDisposable,
  type IDocumentData,
  type Plugin,
  type PluginCtor,
  SectionType,
  type Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FEnum, FEventName, FUniver } from '@univerjs/core/facade';
import {
  createRuntimeSocket,
  type FNetwork,
  getOrCreateNetworkForFacade,
  type IFUniverNetworkMixin,
  registerSharedChartTheme,
  UniverNetworkPlugin,
} from './collab-and-automation';
import {
  attachEmbedFacade,
  type FEmbed,
  FEmbedHostSurface,
  getSharedEmbedRegistry,
  type ICanonicalCreateEmbedInput,
  type IEmbedRegistry,
  type IFacadeCreateEmbedOptions,
  type IFUniverEmbedMixin,
  type IRegisteredEmbedUnit,
  type UnitResourceRefType,
} from './embed-manager';
import {
  FUnitComparison,
  type IFUniverComparisonMixin,
  type IUnitComparisonInput,
  type IUnitComparisonQueryOptions,
  type IUnitComparisonQueryResult,
  prepareUnitComparison,
  UnitComparisonDetailLevel,
  UnitComparisonFidelity,
} from './history-compare';
import {
  CollaborationEventNames,
  CollaborationStatus,
  type FCollaboration,
  getOrCreateCollaborationForFacade,
  type IFUniverCollaborationMixin,
  type IWebSocketLike,
} from './realtime-collab';
import { UniverChartEmbedPlugin, UniverResourcesPlugin } from './resource-catalog';
import type { DesignerType } from './types';

function triggerSharedBrowserDownload(
  file: File | Blob | Uint8Array,
  filename = 'download',
  fileExt?: string
): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
    return;
  }
  const blob =
    file instanceof Uint8Array
      ? new Blob([file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength) as ArrayBuffer])
      : file;
  const cleanExt = fileExt ? fileExt.replace(/^\./, '') : '';
  const finalName =
    cleanExt && !filename.toLowerCase().endsWith(`.${cleanExt.toLowerCase()}`)
      ? `${filename}.${cleanExt}`
      : filename;
  const url = URL.createObjectURL(blob);
  try {
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = finalName;
    anchor.click?.();
  } finally {
    URL.revokeObjectURL?.(url);
  }
}

export interface IFUniverSharedRuntimeMixin
  extends IFUniverEmbedMixin,
    IFUniverComparisonMixin,
    IFUniverCollaborationMixin,
    IFUniverNetworkMixin {
  registerTheme(name: string, theme: Record<string, unknown>): void;
}

class FEnumSharedRuntimeMixin extends FEnum {
  get FEmbedHostSurface(): typeof FEmbedHostSurface {
    return FEmbedHostSurface;
  }

  get CollaborationStatus(): typeof CollaborationStatus {
    return CollaborationStatus;
  }

  get UnitComparisonFidelity(): typeof UnitComparisonFidelity {
    return UnitComparisonFidelity;
  }

  get UnitComparisonDetailLevel(): typeof UnitComparisonDetailLevel {
    return UnitComparisonDetailLevel;
  }

  get ColumnSeparatorType(): typeof ColumnSeparatorType {
    return ColumnSeparatorType;
  }

  get DocumentFlavor(): typeof DocumentFlavor {
    return DocumentFlavor;
  }

  get SectionType(): typeof SectionType {
    return SectionType;
  }
}

class FEventNameSharedRuntimeMixin extends FEventName {
  get CollaborationStatusChanged(): 'CollaborationStatusChanged' {
    return CollaborationEventNames.CollaborationStatusChanged;
  }

  get CollaborationChangesetResend(): 'CollaborationChangesetResend' {
    return CollaborationEventNames.CollaborationChangesetResend;
  }

  get CollaborationConflict(): 'CollaborationConflict' {
    return CollaborationEventNames.CollaborationConflict;
  }
}

const suiteRegisterThemeHooks = new Set<(name: string, theme: Record<string, unknown>) => void>();
let suiteDownloadFileHook:
  | ((file: any, filename?: string, fileExt?: string) => void)
  | undefined;
let baseAddEventFn: ((event: any, callback: (params: any) => void) => IDisposable) | undefined =
  FUniver.prototype.addEvent;
const collabEventNameSet = new Set<string>(Object.values(CollaborationEventNames));

class FUniverSharedRuntimeMixin extends FUniver implements IFUniverSharedRuntimeMixin {
  override addEvent(event: any, callback: (params: any) => void): IDisposable {
    if (typeof event === 'string' && collabEventNameSet.has(event)) {
      return this.getCollaboration().onEvent(event, callback);
    }
    if (typeof baseAddEventFn === 'function') {
      return baseAddEventFn.call(this, event, callback);
    }
    return this.getCollaboration().onEvent(String(event), callback);
  }

  override getCollaboration(): FCollaboration {
    return getOrCreateCollaborationForFacade(this);
  }

  override loadServerUnit(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    subUnitId?: string
  ) {
    return this.getCollaboration().loadServerUnitInternal(unitId, unitType, { subUnitId });
  }

  override loadServerUnitOfRevision(
    unitId: string,
    unitType: UniverInstanceType | DesignerType | string,
    revision: number
  ) {
    return this.getCollaboration().loadServerUnitInternal(unitId, unitType, { revision });
  }

  override getNetwork(): FNetwork {
    return getOrCreateNetworkForFacade(this);
  }

  override createSocket(
    url: string,
    webSocketFactory?: (url: string) => IWebSocketLike
  ): IWebSocketLike {
    return createRuntimeSocket(url, webSocketFactory);
  }

  override compareUnits(
    unitType: DesignerType,
    beforeSnapshot: unknown,
    afterSnapshot: unknown
  ): FUnitComparison {
    return FUnitComparison.create(unitType, beforeSnapshot, afterSnapshot);
  }

  override compareUnitData(
    input: IUnitComparisonInput,
    query?: IUnitComparisonQueryOptions
  ): IUnitComparisonQueryResult {
    return FUnitComparison.fromInput(input).query(query);
  }

  override prepareUnitComparison(input: IUnitComparisonInput): FUnitComparison;
  override prepareUnitComparison(
    unitType: DesignerType,
    beforeSnapshot: unknown,
    afterSnapshot: unknown
  ): FUnitComparison;
  override prepareUnitComparison(
    inputOrUnitType: IUnitComparisonInput | DesignerType,
    beforeSnapshot?: unknown,
    afterSnapshot?: unknown
  ): FUnitComparison {
    if (typeof inputOrUnitType === 'object' && inputOrUnitType !== null) {
      return FUnitComparison.fromInput(inputOrUnitType);
    }
    return prepareUnitComparison(inputOrUnitType, beforeSnapshot, afterSnapshot);
  }

  private _ensureDefaultEmbedDelegate(): IFUniverEmbedMixin {
    const selfAny = this as unknown as { __sharedEmbedDelegate?: IFUniverEmbedMixin };
    if (!selfAny.__sharedEmbedDelegate) {
      const targetProxy: Record<string, unknown> = {};
      for (const methodName of [
        'getActivePdf',
        'getActiveEnterpriseDoc',
        'getActiveDocument',
        'getActiveEnterpriseWorkbook',
        'getActiveWorkbook',
        'getActiveSlideDeck',
        'getActiveBoard',
        'getActiveBase',
      ]) {
        const fn = (this as unknown as Record<string, unknown>)[methodName];
        if (typeof fn === 'function') {
          targetProxy[methodName] = (fn as (...args: unknown[]) => unknown).bind(this);
        }
      }
      selfAny.__sharedEmbedDelegate = attachEmbedFacade(targetProxy, getSharedEmbedRegistry());
    }
    return selfAny.__sharedEmbedDelegate;
  }

  override createEmbed<TChild = unknown>(
    options: ICanonicalCreateEmbedInput | IFacadeCreateEmbedOptions
  ): FEmbed<TChild> {
    return this._ensureDefaultEmbedDelegate().createEmbed<TChild>(options);
  }

  override getEmbed(
    embedIdOrQuery: string | { hostUnitId: string; embedId: string }
  ): FEmbed | undefined {
    return this._ensureDefaultEmbedDelegate().getEmbed(embedIdOrQuery);
  }

  override listEmbeds(hostUnitIdOrFilter?: string | { hostUnitId?: string }): FEmbed[] {
    return this._ensureDefaultEmbedDelegate().listEmbeds(hostUnitIdOrFilter);
  }

  override removeEmbed(
    embedIdOrQuery: string | { hostUnitId: string; embedId: string }
  ): boolean {
    return this._ensureDefaultEmbedDelegate().removeEmbed(embedIdOrQuery);
  }

  override loadUnitAsync(
    refOrUnitId: string,
    expectedTypeOrOptions?:
      | UnitResourceRefType
      | DesignerType
      | { unitType?: UniverInstanceType | UnitResourceRefType | DesignerType | string }
  ): Promise<IRegisteredEmbedUnit> {
    return this._ensureDefaultEmbedDelegate().loadUnitAsync(refOrUnitId, expectedTypeOrOptions);
  }

  override getEmbedRegistry(): IEmbedRegistry {
    return this._ensureDefaultEmbedDelegate().getEmbedRegistry();
  }

  override registerTheme(name: string, theme: Record<string, unknown>): void {
    registerSharedChartTheme(name, theme);
    for (const hook of suiteRegisterThemeHooks) {
      try {
        hook.call(this, name, theme);
      } catch {
        // Ignore if suite-specific theme hook is not active on this Univer instance
      }
    }
  }

  downloadFile(file: File | Blob | Uint8Array, filename?: string, fileExt?: string): void {
    if (typeof suiteDownloadFileHook === 'function') {
      suiteDownloadFileHook.call(this, file, filename ?? 'download', fileExt ?? '');
      return;
    }
    triggerSharedBrowserDownload(file, filename, fileExt);
  }
}

let sharedEnumEventInstalled = false;

export function installSharedRuntimeFacade(): void {
  if (!sharedEnumEventInstalled) {
    sharedEnumEventInstalled = true;
    FEnum.extend(FEnumSharedRuntimeMixin);
    FEventName.extend(FEventNameSharedRuntimeMixin);
  }

  const proto = FUniver.prototype as unknown as {
    registerTheme?: (name: string, theme: Record<string, unknown>) => void;
    downloadFile?: (file: any, filename?: string, fileExt?: string) => void;
    addEvent?: (event: any, callback: (params: any) => void) => IDisposable;
    getCollaboration?: () => FCollaboration;
    _initObserverListener?: (...args: any[]) => unknown;
  };

  if (
    typeof proto._initObserverListener === 'function' &&
    !(proto._initObserverListener as unknown as { __safeHeadlessGuard?: boolean }).__safeHeadlessGuard
  ) {
    const rawInitObserver = proto._initObserverListener;
    const guardedInitObserver = function (this: unknown, ...args: unknown[]) {
      try {
        return rawInitObserver.apply(this, args);
      } catch {
        // Headless Univer instance constructed without UniverRenderEnginePlugin / UI services
        return undefined;
      }
    };
    (guardedInitObserver as unknown as { __safeHeadlessGuard?: boolean }).__safeHeadlessGuard = true;
    proto._initObserverListener = guardedInitObserver;
  }

  if (
    typeof proto.registerTheme === 'function' &&
    proto.registerTheme !== FUniverSharedRuntimeMixin.prototype.registerTheme
  ) {
    suiteRegisterThemeHooks.add(proto.registerTheme);
  }
  if (
    typeof proto.downloadFile === 'function' &&
    proto.downloadFile !== FUniverSharedRuntimeMixin.prototype.downloadFile
  ) {
    suiteDownloadFileHook = proto.downloadFile;
  }
  if (
    typeof proto.addEvent === 'function' &&
    proto.addEvent !== FUniverSharedRuntimeMixin.prototype.addEvent
  ) {
    baseAddEventFn = proto.addEvent;
  }

  if (
    proto.getCollaboration !== FUniverSharedRuntimeMixin.prototype.getCollaboration ||
    proto.registerTheme !== FUniverSharedRuntimeMixin.prototype.registerTheme ||
    proto.downloadFile !== FUniverSharedRuntimeMixin.prototype.downloadFile ||
    proto.addEvent !== FUniverSharedRuntimeMixin.prototype.addEvent
  ) {
    FUniver.extend(FUniverSharedRuntimeMixin);
  }

  const rawProto = FUniver.prototype as unknown as Record<string, unknown>;
  if (typeof rawProto.createDocument !== 'function') {
    rawProto.createDocument = function createDocumentFallback(
      this: FUniver,
      data?: Partial<IDocumentData>
    ) {
      return this._univerInstanceService.createUnit(UniverInstanceType.UNIVER_DOC, data ?? {});
    };
  }
  if (typeof rawProto.getActiveDocument !== 'function') {
    rawProto.getActiveDocument = function getActiveDocumentFallback(this: FUniver) {
      return this._univerInstanceService.getCurrentUnitOfType(UniverInstanceType.UNIVER_DOC) ?? null;
    };
  }
  if (typeof rawProto.getDocument !== 'function') {
    rawProto.getDocument = function getDocumentFallback(this: FUniver, unitId: string) {
      return this._univerInstanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC) ?? null;
    };
  }
  (FEnum as unknown as { _instance?: unknown })._instance = undefined;
}

installSharedRuntimeFacade();

// ============================================================================
// Pro 1.6.3 Preset Composition Helpers (`Workstream 7`)
// ============================================================================

export interface IUniverRuntimePresetResult<TConfig = Record<string, unknown>> {
  readonly name: string;
  readonly plugins: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]>;
  readonly config: TConfig;
  install(univer: Univer): void;
}

export interface IUniverSheetsAdvancedPresetConfig {
  workerURL?: string | Worker;
  enforceWatermark?: boolean;
  maxMemberWindowSize?: number;
  enableExchange?: boolean;
}

export interface IUniverDocsAdvancedPresetConfig {
  enablePrint?: boolean;
  enableFootnotes?: boolean;
  enableFormula?: boolean;
  enableExchange?: boolean;
}

export interface IUniverSheetsCollaborationPresetConfig {
  enableDefaultConflictUI?: boolean;
  offlineEditing?: boolean;
  singleActiveInstanceLock?: boolean;
  enableHistoryUI?: boolean;
}

export interface IUniverDocsCollaborationPresetConfig {
  enableDefaultConflictUI?: boolean;
  enableHistoryUI?: boolean;
}

function buildPresetDescriptor<TConfig extends object>(
  name: string,
  plugins: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]>,
  config: TConfig
): IUniverRuntimePresetResult<TConfig> {
  return {
    name,
    plugins,
    config,
    install(univer: Univer) {
      installSharedRuntimeFacade();
      for (const entry of plugins) {
        if (Array.isArray(entry)) {
          univer.registerPlugin(entry[0], entry[1]);
        } else {
          univer.registerPlugin(entry);
        }
      }
    },
  };
}

export function UniverSheetsAdvancedPreset(
  config: IUniverSheetsAdvancedPresetConfig = {}
): IUniverRuntimePresetResult<Required<Omit<IUniverSheetsAdvancedPresetConfig, 'workerURL'>> & { workerURL?: string | Worker }> {
  const resolved = {
    ...(config.workerURL !== undefined ? { workerURL: config.workerURL } : {}),
    enforceWatermark: config.enforceWatermark ?? false,
    maxMemberWindowSize: config.maxMemberWindowSize ?? 1000,
    enableExchange: config.enableExchange ?? true,
  };
  return buildPresetDescriptor(
    'UniverSheetsAdvancedPreset',
    [UniverNetworkPlugin, UniverResourcesPlugin, UniverChartEmbedPlugin],
    resolved
  );
}

export function UniverDocsAdvancedPreset(
  config: IUniverDocsAdvancedPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverDocsAdvancedPresetConfig>> {
  const resolved: Required<IUniverDocsAdvancedPresetConfig> = {
    enablePrint: config.enablePrint ?? true,
    enableFootnotes: config.enableFootnotes ?? true,
    enableFormula: config.enableFormula ?? true,
    enableExchange: config.enableExchange ?? true,
  };
  return buildPresetDescriptor(
    'UniverDocsAdvancedPreset',
    [UniverNetworkPlugin, UniverResourcesPlugin, UniverChartEmbedPlugin],
    resolved
  );
}

export function UniverSheetsCollaborationPreset(
  config: IUniverSheetsCollaborationPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverSheetsCollaborationPresetConfig>> {
  const resolved: Required<IUniverSheetsCollaborationPresetConfig> = {
    enableDefaultConflictUI: config.enableDefaultConflictUI ?? true,
    offlineEditing: config.offlineEditing ?? true,
    singleActiveInstanceLock: config.singleActiveInstanceLock ?? true,
    enableHistoryUI: config.enableHistoryUI ?? true,
  };
  return buildPresetDescriptor(
    'UniverSheetsCollaborationPreset',
    [UniverNetworkPlugin, UniverResourcesPlugin],
    resolved
  );
}

export function UniverDocsCollaborationPreset(
  config: IUniverDocsCollaborationPresetConfig = {}
): IUniverRuntimePresetResult<Required<IUniverDocsCollaborationPresetConfig>> {
  const resolved: Required<IUniverDocsCollaborationPresetConfig> = {
    enableDefaultConflictUI: config.enableDefaultConflictUI ?? true,
    enableHistoryUI: config.enableHistoryUI ?? true,
  };
  return buildPresetDescriptor(
    'UniverDocsCollaborationPreset',
    [UniverNetworkPlugin, UniverResourcesPlugin],
    resolved
  );
}

declare module '@univerjs/core/facade' {
  interface FUniver extends IFUniverSharedRuntimeMixin {
    downloadFile(file: File | Blob | Uint8Array, filename?: string, fileExt?: string): void;
  }
}
