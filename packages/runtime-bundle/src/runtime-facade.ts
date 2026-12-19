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
import { FEnum, FEventName, FUniver, type IEventBase } from '@univerjs/core/facade';
import {
  createRuntimeSocket,
  executeServerScript,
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

export interface IShapeRef {
  unitId: string;
  subUnitId: string;
  shapeId: string;
  pageId?: string;
  elementId?: string;
  hostType?: string;
}

export interface IFormulaShapeResult {
  status: any;
  value: any;
  displayText: string;
  formula?: string;
  formatted?: string;
  numberFormat?: string;
  error?: string | null;
}

/** Event payload emitted after a Formula Shape result actually changes. */
export interface IFormulaShapeResultChangedEventParams extends IEventBase {
  /** Live host-neutral Shape facade. */
  shape: any;
  /** Stable host and Shape identity. */
  shapeRef: IShapeRef;
  /** Newly applied result. */
  result: IFormulaShapeResult;
  /** Result visible before this change. */
  previousResult: IFormulaShapeResult;
  unitId?: string;
  subUnitId?: string;
  shapeId?: string;
  formula?: string;
  displayText?: string;
  previousDisplayText?: string;
  [key: string]: any;
}

/** Formula Shape event names exposed through `univerAPI.Event`. */
export interface IFShapeFormulaEventNameMixin {
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export interface IShapeFormulaEventParamConfig {
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
}

export class FShapeFormulaEventNameMixin
  extends FEventName
  implements IFShapeFormulaEventNameMixin
{
  override get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged';
  }
}

export interface IFUniverNodeRuntimeMixin {
  /**
   * Execute a function in a Uniscript on the server.
   * @param scriptNameOrId The name or the ID of the Uniscript to run. Name should end with ".us".
   * @param func The function in the Uniscript to run
   * @param params Parameters to the function
   */
  runOnServer(scriptNameOrId: string, func: string, ...params: any[]): Promise<string>;
}

export class FUniverNodeRuntimeMixin extends FUniver implements IFUniverNodeRuntimeMixin {
  override runOnServer(scriptNameOrId: string, func: string, ...params: any[]): Promise<string> {
    return executeServerScript(scriptNameOrId, func, params, {
      network: getOrCreateNetworkForFacade(this),
    });
  }
}

export interface IFUniverSharedRuntimeMixin
  extends IFUniverEmbedMixin,
    IFUniverComparisonMixin,
    IFUniverCollaborationMixin,
    IFUniverNetworkMixin,
    IFUniverNodeRuntimeMixin {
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

  get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged';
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

  override runOnServer(scriptNameOrId: string, func: string, ...params: any[]): Promise<string> {
    return executeServerScript(scriptNameOrId, func, params, {
      network: this.getNetwork(),
    });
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
    runOnServer?: (scriptNameOrId: string, func: string, ...params: any[]) => Promise<string>;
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
    proto.addEvent !== FUniverSharedRuntimeMixin.prototype.addEvent ||
    proto.runOnServer !== FUniverSharedRuntimeMixin.prototype.runOnServer
  ) {
    FUniver.extend(FUniverSharedRuntimeMixin);
  }

  const wrapHeadlessDocumentModel = (model: any) => {
    if (!model) return null;
    if (typeof model.getId === 'function' && typeof model.save === 'function') {
      return model;
    }
    return {
      getId: () => (typeof model.getUnitId === 'function' ? model.getUnitId() : String(model.id ?? '')),
      getName: () => String(model.getSnapshot?.()?.title ?? ''),
      getSnapshot: () => (typeof model.getSnapshot === 'function' ? model.getSnapshot() : model),
      save: () => (typeof model.getSnapshot === 'function' ? model.getSnapshot() : model),
      getBody: () => model.getBody?.() ?? model.getSnapshot?.()?.body ?? null,
      getDataModel: () => model,
    };
  };

  const rawProto = FUniver.prototype as unknown as Record<string, unknown>;
  if (typeof rawProto.createDocument !== 'function') {
    rawProto.createDocument = function createDocumentFallback(
      this: FUniver,
      data?: Partial<IDocumentData>
    ) {
      const model = this._univerInstanceService.createUnit(UniverInstanceType.UNIVER_DOC, data ?? {});
      return wrapHeadlessDocumentModel(model);
    };
  }
  if (typeof rawProto.getActiveDocument !== 'function') {
    rawProto.getActiveDocument = function getActiveDocumentFallback(this: FUniver) {
      const model = this._univerInstanceService.getCurrentUnitOfType(UniverInstanceType.UNIVER_DOC) ?? null;
      return wrapHeadlessDocumentModel(model);
    };
  }
  if (typeof rawProto.getDocument !== 'function') {
    rawProto.getDocument = function getDocumentFallback(this: FUniver, unitId: string) {
      const model = this._univerInstanceService.getUnit(unitId, UniverInstanceType.UNIVER_DOC) ?? null;
      return wrapHeadlessDocumentModel(model);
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

function isPluginAlreadyRegistered(univer: Univer, pluginCtor: PluginCtor<Plugin>): boolean {
  const pluginName = (pluginCtor as unknown as { pluginName?: string }).pluginName;
  if (!pluginName) return false;
  try {
    const holder = (univer as unknown as {
      _pluginService?: {
        _plugins?: unknown[];
        _pluginRegistry?: Set<string> | Map<string, unknown> | Record<string, unknown>;
      };
    })._pluginService;
    if (holder?._pluginRegistry) {
      const reg = holder._pluginRegistry as any;
      if (typeof reg.has === 'function' && reg.has(pluginName)) return true;
      if (typeof reg === 'object' && pluginName in reg) return true;
    }
    if (Array.isArray(holder?._plugins)) {
      return holder._plugins.some(
        (p: any) =>
          p?.constructor === pluginCtor ||
          p?.constructor?.pluginName === pluginName ||
          p?.pluginName === pluginName
      );
    }
  } catch {
    // Fallback to normal registration
  }
  return false;
}

export function buildPresetDescriptor<TConfig extends object>(
  name: string,
  plugins: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]>,
  config: TConfig,
  onInstall?: (univer: Univer, config: TConfig) => void
): IUniverRuntimePresetResult<TConfig> {
  return {
    name,
    plugins,
    config,
    install(univer: Univer) {
      installSharedRuntimeFacade();
      for (const entry of plugins) {
        const ctor = Array.isArray(entry) ? entry[0] : entry;
        if (isPluginAlreadyRegistered(univer, ctor)) continue;
        try {
          if (Array.isArray(entry)) {
            univer.registerPlugin(entry[0], entry[1]);
          } else {
            univer.registerPlugin(entry);
          }
        } catch (err: any) {
          if (!String(err?.message ?? err).includes('duplicated plugin name')) {
            throw err;
          }
        }
      }
      onInstall?.(univer, config);
    },
  };
}

declare module '@univerjs/core/facade' {
  interface FUniver extends IFUniverSharedRuntimeMixin, IFUniverNodeRuntimeMixin {
    downloadFile(file: File | Blob | Uint8Array, filename?: string, fileExt?: string): void;
  }

  interface FEventName extends IFShapeFormulaEventNameMixin {}

  interface IEventParamConfig extends IShapeFormulaEventParamConfig {}
}
