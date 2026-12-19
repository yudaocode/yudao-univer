import {
  generateRandomId,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  RedoCommand,
  Tools,
  UndoCommand,
  UniverInstanceType,
} from '@univerjs/core';
import { FBase as FCoreBase } from '@univerjs/core/facade';
import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  AddBaseTableCommand,
  AddBaseViewCommand,
  applyBaseRowReadScope,
  assertValidBaseTableName,
  type BaseCellValue,
  BaseEventSource,
  type BaseFieldType,
  type BaseUnitModel,
  type BaseViewType,
  type BaseWebhookExecutor,
  computeBaseDashboardWidget,
  computeBaseGanttTasks,
  computeBaseHierarchicalList,
  computeBasePivotView,
  CreateBaseDashboardCommand,
  createBaseSharedViewLink,
  DeleteBaseAutomationRuleCommand,
  DeleteBaseFieldCommand,
  DeleteBaseRecordCommentCommand,
  DeleteBaseRecordsCommand,
  DeleteBaseTableCommand,
  exportBasePrintHtml,
  exportBaseTableToCsv,
  exportBaseToPdfBytes,
  exportBaseToXlsxBytes,
  type IBaseAutomationRule,
  type IBaseAutomationRunLog,
  type IBaseDashboardWidget,
  type IBaseDashboardWidgetResult,
  type IBaseDetailLayout,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseGanttLayoutResult,
  type IBaseHierarchicalListResult,
  type IBasePdfExportOptions,
  type IBasePivotComputedResult,
  type IBasePivotViewConfig,
  type IBasePrintOptions,
  type IBaseRecord,
  type IBaseRecordComment,
  type IBaseRowScopeContext,
  type IBaseSchemaSnapshot,
  type IBaseSharedViewAccessResult,
  type IBaseSharedViewBundle,
  type IBaseShareVerifyCredentials,
  type IBaseSnapshot,
  type IBaseTable,
  type IBaseTableSchemaSnapshot,
  type IBaseUnitData,
  type IBaseView,
  type IBaseViewQueryOverrides,
  type IBaseViewQueryResult,
  type IBaseViewShareConfig,
  type ITableSnapshot,
  ReplaceBaseSnapshotCommand,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  resolveTableFormulaName,
  resolveTableHierarchyFieldId,
  SaveBaseAutomationRuleCommand,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SetBaseNameCommand,
  SubmitBaseFormResponseCommand,
  ToggleBaseAutomationRuleCommand,
  TriggerBaseAutomationCommand,
  UpdateBaseDetailLayoutCommand,
  UpdateBaseFieldCommand,
  UpdateBaseRecordCommand,
  UpdateBaseTableCommand,
  UpdateBaseViewCommand,
  verifyAndExtractSharedBaseView,
} from '@yudaocode/univer-bases';
import {
  FBaseDashboard,
  FBasePermission,
  FBasePivotView,
  FBaseTable,
  type IBasePivotViewCreateConfig,
  type ICreateBaseDashboardOptions,
  type ICreateBasePivotViewOptions,
  registerBaseFacadeResolver,
} from './f-base-entities';

export interface ICreateBaseSharedViewOptions
  extends Partial<Omit<IBaseViewShareConfig, 'tableId' | 'viewId'>> {
  tableId?: string;
  viewId?: string;
  baseUrl?: string;
  createdAt?: string;
}

export interface IOpenBaseSharedViewResult extends IBaseSharedViewAccessResult {
  sharedBase: FBase | null;
}

export interface IInsertBaseTableOptions {
  name?: string;
  index?: number;
  primaryFieldName?: string;
  table?: Partial<Omit<ITableSnapshot, 'name'>>;
}

export interface IDuplicateBaseTableOptions {
  name?: string;
  index?: number;
  includeRecords?: boolean;
  regenerateViewIds?: boolean;
}

const BASE_FACADE_BY_MODEL = new WeakMap<BaseUnitModel, FBase>();

registerBaseFacadeResolver((model, commandService) => {
  const cached = BASE_FACADE_BY_MODEL.get(model);
  if (cached) return cached;
  return new FBase(
    model,
    undefined as unknown as Injector,
    commandService,
    undefined as unknown as IUniverInstanceService
  );
});

export class FBase extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IUniverInstanceService private readonly _instanceService: IUniverInstanceService
  ) {
    super();
    if (this._injector || !BASE_FACADE_BY_MODEL.has(this._baseModel)) {
      BASE_FACADE_BY_MODEL.set(this._baseModel, this);
    }
  }

  override ensureNotDisposed(): void {
    super.ensureNotDisposed();
  }

  getId(): string {
    return this._baseModel.getUnitId();
  }

  getBase(): BaseUnitModel {
    return this._baseModel;
  }

  getModel(): BaseUnitModel {
    return this._baseModel;
  }

  getName(): string {
    return this._baseModel.getName();
  }

  setName(name: string): this {
    this._commandService.syncExecuteCommand(SetBaseNameCommand.id, {
      unitId: this.getId(),
      name,
    });
    return this;
  }

  save(): IBaseSnapshot {
    return this._baseModel.save();
  }

  getSnapshot(): IBaseUnitData {
    return this._baseModel.save();
  }

  getSchema(): IBaseSchemaSnapshot {
    const snap = this._baseModel.getSnapshot();
    const tables: Record<string, IBaseTableSchemaSnapshot> = {};
    for (const tid of snap.tableOrder) {
      const tbl = snap.tables[tid];
      if (!tbl) continue;
      tables[tid] = {
        id: tbl.id,
        name: tbl.name,
        formulaName: resolveTableFormulaName(tbl),
        description: tbl.description,
        icon: tbl.icon,
        primaryFieldId: tbl.primaryFieldId,
        hierarchyFieldId: resolveTableHierarchyFieldId(tbl),
        fieldOrder: [...tbl.fieldOrder],
        fields: Tools.deepClone(tbl.fields),
        viewOrder: [...tbl.viewOrder],
        views: Tools.deepClone(tbl.views),
        recordCount: tbl.recordOrder.length,
      };
    }
    return {
      id: snap.id,
      name: snap.name,
      schemaVersion: snap.schemaVersion,
      tableOrder: [...snap.tableOrder],
      tables,
      externalReferences: snap.externalReferences
        ? Tools.deepClone(snap.externalReferences)
        : undefined,
    };
  }

  loadSnapshot(snapshot: IBaseUnitData): boolean {
    return this._commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot: Tools.deepClone(snapshot),
    });
  }

  getTables(): FBaseTable[] {
    return this._baseModel
      .getTables()
      .map((t) => new FBaseTable(this._baseModel, this._commandService, t.id, this));
  }

  getTable(tableId: string): IBaseTable | undefined {
    const tbl = this._baseModel.getTable(tableId);
    return tbl ? Tools.deepClone(tbl) : undefined;
  }

  getTableById(tableId: string): FBaseTable | null {
    const tbl = this._baseModel.getTable(tableId);
    if (!tbl) return null;
    return new FBaseTable(this._baseModel, this._commandService, tableId, this);
  }

  getTableByName(displayName: string): FBaseTable | null {
    const trimmed = displayName.trim();
    const tbl = this._baseModel.getTables().find((t) => t.name === trimmed || t.name === displayName);
    if (!tbl) return null;
    return new FBaseTable(this._baseModel, this._commandService, tbl.id, this);
  }

  getActiveTable(): FBaseTable | null {
    const tbl = this._baseModel.getActiveTable();
    if (!tbl) return null;
    return new FBaseTable(this._baseModel, this._commandService, tbl.id, this);
  }

  getTableEntities(): FBaseTable[] {
    return this.getTables();
  }

  insertTable(displayName: string, options?: IInsertBaseTableOptions): FBaseTable;
  insertTable(options: IInsertBaseTableOptions & { name: string }): FBaseTable;
  insertTable(
    displayNameOrOptions: string | (IInsertBaseTableOptions & { name: string }),
    maybeOptions?: IInsertBaseTableOptions
  ): FBaseTable {
    if (this.isSharedReadOnly()) {
      throw new Error('[UniverBases] Cannot insert table into a read-only shared Base.');
    }
    const isString = typeof displayNameOrOptions === 'string';
    const displayName = isString ? displayNameOrOptions : displayNameOrOptions.name;
    const options = isString ? maybeOptions : displayNameOrOptions;
    const existingNames = this._baseModel.getTables().map((t) => t.name);
    assertValidBaseTableName(displayName, existingNames);

    let createdId = '';
    const ok = this._commandService.syncExecuteCommand(AddBaseTableCommand.id, {
      unitId: this.getId(),
      tableId: options?.table?.id,
      name: displayName.trim(),
      formulaName: options?.table?.formulaName,
      description: options?.table?.description,
      icon: options?.table?.icon,
      index: options?.index,
      primaryFieldName: options?.primaryFieldName,
      emptyRecords: !options?.table?.records,
      defaultViewName: 'Grid',
      tableSnapshot: options?.table ? Tools.deepClone(options.table) : undefined,
      makeActive: this._baseModel.getTables().length === 0,
      source: BaseEventSource.Facade,
      onCreated: (tid: string) => {
        createdId = tid;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Failed to insert table "${displayName}".`);
    }
    return new FBaseTable(this._baseModel, this._commandService, createdId, this);
  }

  duplicateTable(
    tableOrId: FBaseTable | string,
    options?: IDuplicateBaseTableOptions
  ): FBaseTable {
    const srcId = typeof tableOrId === 'string' ? tableOrId : tableOrId.getId();
    const src = this._baseModel.getTable(srcId);
    if (!src) {
      throw new Error(`[UniverBases] Source table "${srcId}" does not exist.`);
    }

    const cloned = Tools.deepClone(src);
    const nextName =
      options?.name && options.name.trim()
        ? options.name.trim()
        : this._baseModel.uniqueTableName(`${src.name} Copy`);
    const nextId = `tbl_${generateRandomId(6)}`;
    cloned.id = nextId;
    cloned.name = nextName;
    delete cloned.formulaName;

    if (options?.includeRecords === false) {
      cloned.records = {};
      cloned.recordOrder = [];
      cloned.nextAutoNumber = 1;
    } else {
      const remappedRecords: Record<string, IBaseRecord> = {};
      const remappedOrder: string[] = [];
      for (const rid of cloned.recordOrder) {
        const rec = cloned.records[rid];
        if (!rec) continue;
        const newRecId = `rec_${generateRandomId(6)}`;
        const clonedCells = Tools.deepClone(rec.cells);
        remappedRecords[newRecId] = {
          ...rec,
          id: newRecId,
          cells: clonedCells,
          values: clonedCells,
        };
        remappedOrder.push(newRecId);
      }
      cloned.records = remappedRecords;
      cloned.recordOrder = remappedOrder;
    }

    if (options?.regenerateViewIds !== false) {
      const remappedViews: Record<string, IBaseView> = {};
      const remappedViewOrder: string[] = [];
      let nextActiveViewId = '';
      for (const vid of cloned.viewOrder) {
        const vw = cloned.views[vid];
        if (!vw) continue;
        const newVid = `vw_${generateRandomId(6)}`;
        remappedViews[newVid] = { ...vw, id: newVid };
        remappedViewOrder.push(newVid);
        if (vid === cloned.activeViewId) {
          nextActiveViewId = newVid;
        }
      }
      cloned.views = remappedViews;
      cloned.viewOrder = remappedViewOrder;
      cloned.activeViewId = nextActiveViewId || remappedViewOrder[0] || '';
    }

    const srcIdx = this._baseModel.getSnapshot().tableOrder.indexOf(srcId);
    return this.insertTable(nextName, {
      index: options?.index !== undefined ? options.index : srcIdx >= 0 ? srcIdx + 1 : undefined,
      table: cloned,
    });
  }

  getDashboards(): FBaseDashboard[] {
    return this._baseModel
      .getDashboards()
      .map((d) => new FBaseDashboard(this._baseModel, this._commandService, d.id));
  }

  getDashboardById(dashboardId: string): FBaseDashboard | null {
    const found = this._baseModel.getDashboards().find((d) => d.id === dashboardId);
    if (!found) return null;
    return new FBaseDashboard(this._baseModel, this._commandService, found.id);
  }

  getActiveDashboard(): FBaseDashboard | null {
    const active = this._baseModel.getActiveDashboard();
    if (!active) return null;
    return new FBaseDashboard(this._baseModel, this._commandService, active.id);
  }

  createDashboard(name: string, options?: ICreateBaseDashboardOptions): FBaseDashboard;
  createDashboard(options?: ICreateBaseDashboardOptions): FBaseDashboard;
  createDashboard(
    nameOrOptions?: string | ICreateBaseDashboardOptions,
    maybeOptions?: ICreateBaseDashboardOptions
  ): FBaseDashboard {
    const isString = typeof nameOrOptions === 'string';
    const options: ICreateBaseDashboardOptions | undefined = isString
      ? maybeOptions
      : nameOrOptions && typeof nameOrOptions === 'object'
        ? nameOrOptions
        : maybeOptions;
    const rawName = isString
      ? nameOrOptions
      : typeof options?.name === 'string'
        ? options.name
        : '';
    const trimmedName =
      rawName.trim() || `Dashboard ${this._baseModel.getDashboards().length + 1}`;

    let createdId = '';
    const requestedId = options?.id ?? options?.dashboardId;
    const ok = this._commandService.syncExecuteCommand(CreateBaseDashboardCommand.id, {
      unitId: this.getId(),
      dashboardId: requestedId,
      index: options?.index,
      name: trimmedName,
      makeActive: options?.makeActive !== false,
      onCreated: (did: string) => {
        createdId = did;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Failed to create dashboard "${trimmedName}".`);
    }
    return new FBaseDashboard(this._baseModel, this._commandService, createdId);
  }

  insertDashboard(name: string, options?: ICreateBaseDashboardOptions): FBaseDashboard;
  insertDashboard(options?: ICreateBaseDashboardOptions): FBaseDashboard;
  insertDashboard(
    nameOrOptions?: string | ICreateBaseDashboardOptions,
    maybeOptions?: ICreateBaseDashboardOptions
  ): FBaseDashboard {
    if (typeof nameOrOptions === 'string') {
      return this.createDashboard(nameOrOptions, maybeOptions);
    }
    return this.createDashboard(nameOrOptions);
  }

  createPivotView(
    name: string,
    tableId: string,
    options?: ICreateBasePivotViewOptions
  ): FBasePivotView;
  createPivotView(options: ICreateBasePivotViewOptions): FBasePivotView;
  createPivotView(
    name: string,
    configOrOptions: (IBasePivotViewCreateConfig | ICreateBasePivotViewOptions) & {
      tableId?: string;
    }
  ): FBasePivotView;
  createPivotView(
    nameOrOptions: string | ICreateBasePivotViewOptions,
    tableIdOrConfig?:
      | string
      | ((IBasePivotViewCreateConfig | ICreateBasePivotViewOptions) & { tableId?: string }),
    maybeOptions?: ICreateBasePivotViewOptions
  ): FBasePivotView {
    let viewName = 'Pivot View';
    let resolvedTableId = '';
    let resolvedOptions: ICreateBasePivotViewOptions = {};

    if (typeof nameOrOptions === 'string') {
      viewName = nameOrOptions.trim() || 'Pivot View';
      if (typeof tableIdOrConfig === 'string') {
        resolvedTableId = tableIdOrConfig;
        resolvedOptions = maybeOptions ?? {};
      } else if (tableIdOrConfig && typeof tableIdOrConfig === 'object') {
        const hasEnvelope =
          'config' in tableIdOrConfig ||
          'viewId' in tableIdOrConfig ||
          'index' in tableIdOrConfig ||
          'makeActive' in tableIdOrConfig ||
          'view' in tableIdOrConfig;
        if (hasEnvelope) {
          const env = tableIdOrConfig as ICreateBasePivotViewOptions;
          resolvedOptions = env;
          resolvedTableId =
            env.tableId ??
            env.config?.tableId ??
            this._baseModel.getActiveTableId() ??
            this._baseModel.getSnapshot().tableOrder[0] ??
            '';
        } else {
          const cfg = tableIdOrConfig as IBasePivotViewCreateConfig;
          resolvedOptions = { config: cfg };
          resolvedTableId =
            cfg.tableId ??
            this._baseModel.getActiveTableId() ??
            this._baseModel.getSnapshot().tableOrder[0] ??
            '';
        }
      } else {
        resolvedTableId =
          this._baseModel.getActiveTableId() ??
          this._baseModel.getSnapshot().tableOrder[0] ??
          '';
      }
    } else if (nameOrOptions && typeof nameOrOptions === 'object') {
      resolvedOptions = nameOrOptions;
      viewName =
        typeof nameOrOptions.name === 'string' && nameOrOptions.name.trim()
          ? nameOrOptions.name.trim()
          : 'Pivot View';
      resolvedTableId =
        nameOrOptions.tableId ??
        nameOrOptions.config?.tableId ??
        this._baseModel.getActiveTableId() ??
        this._baseModel.getSnapshot().tableOrder[0] ??
        '';
    }

    const tbl = this.getTableById(resolvedTableId);
    if (!tbl) {
      throw new Error(`[UniverBases] Table "${resolvedTableId}" does not exist.`);
    }
    return tbl.createPivotView(viewName, {
      ...resolvedOptions,
      makeActive: resolvedOptions.makeActive ?? false,
    });
  }

  insertPivotView(
    name: string,
    tableId: string,
    options?: ICreateBasePivotViewOptions
  ): FBasePivotView;
  insertPivotView(options: ICreateBasePivotViewOptions): FBasePivotView;
  insertPivotView(
    name: string,
    configOrOptions: (IBasePivotViewCreateConfig | ICreateBasePivotViewOptions) & {
      tableId?: string;
    }
  ): FBasePivotView;
  insertPivotView(
    nameOrOptions: string | ICreateBasePivotViewOptions,
    tableIdOrConfig?:
      | string
      | ((IBasePivotViewCreateConfig | ICreateBasePivotViewOptions) & { tableId?: string }),
    maybeOptions?: ICreateBasePivotViewOptions
  ): FBasePivotView {
    if (typeof nameOrOptions === 'string') {
      if (typeof tableIdOrConfig === 'string') {
        return this.createPivotView(nameOrOptions, tableIdOrConfig, maybeOptions);
      }
      return this.createPivotView(nameOrOptions, tableIdOrConfig ?? {});
    }
    return this.createPivotView(nameOrOptions);
  }

  getPivotView(tableId: string, viewId: string): FBasePivotView | null {
    const tbl = this.getTableById(tableId);
    const vw = tbl?.getViewById(viewId);
    if (!vw || vw.getType() !== 'pivot') return null;
    return vw instanceof FBasePivotView ? vw : vw.asPivotView();
  }

  getPivotViews(tableId: string): FBasePivotView[] {
    const tbl = this.getTableById(tableId);
    if (!tbl) return [];
    const out: FBasePivotView[] = [];
    for (const v of tbl.getViews()) {
      if (v instanceof FBasePivotView) {
        out.push(v);
      } else if (v.getType() === 'pivot') {
        const pv = v.asPivotView();
        if (pv) out.push(pv);
      }
    }
    return out;
  }

  getPermission(): FBasePermission {
    return new FBasePermission(this._baseModel, this._commandService);
  }

  private _getSharedViewMeta():
    | { readOnly?: boolean; allowSubmitForm?: boolean; allowExportCsv?: boolean }
    | undefined {
    const meta = this._baseModel.getSnapshot().metadata;
    if (meta && typeof meta.sharedView === 'object' && meta.sharedView !== null) {
      return meta.sharedView as {
        readOnly?: boolean;
        allowSubmitForm?: boolean;
        allowExportCsv?: boolean;
      };
    }
    return undefined;
  }

  isSharedReadOnly(): boolean {
    return Boolean(this._getSharedViewMeta()?.readOnly);
  }

  addTable(params: {
    tableId?: string;
    name?: string;
    description?: string;
    fields?: IBaseField[];
    makeActive?: boolean;
  }): string | null {
    if (this.isSharedReadOnly()) return null;
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseTableCommand.id, {
      unitId: this.getId(),
      ...params,
      onCreated: (tid: string) => {
        createdId = tid;
      },
    });
    return ok ? createdId : null;
  }

  updateTable(
    tableId: string,
    patch: { name?: string; description?: string; icon?: string }
  ): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
      unitId: this.getId(),
      tableId,
      patch,
    });
  }

  deleteTable(tableOrId: FBaseTable | string): boolean {
    if (this.isSharedReadOnly()) return false;
    const tableId = typeof tableOrId === 'string' ? tableOrId : tableOrId.getId();
    return this._commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
      unitId: this.getId(),
      tableId,
      allowEmptyTables: true,
    });
  }

  setActiveTable(tableId: string, viewId?: string): boolean {
    return this._commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
      unitId: this.getId(),
      tableId,
      viewId,
    });
  }

  addField(params: {
    tableId?: string;
    fieldId?: string;
    name: string;
    type: BaseFieldType;
    width?: number;
    required?: boolean;
    config?: IBaseFieldConfig;
    createSymmetric?: boolean;
    symmetricFieldName?: string;
  }): string | null {
    if (this.isSharedReadOnly()) return null;
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseFieldCommand.id, {
      unitId: this.getId(),
      ...params,
      onCreated: (fid: string) => {
        createdId = fid;
      },
    });
    return ok ? createdId : null;
  }

  updateField(
    fieldId: string,
    patch: Partial<Omit<IBaseField, 'id'>>,
    tableId?: string
  ): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
      unitId: this.getId(),
      tableId,
      fieldId,
      patch,
    });
  }

  deleteField(fieldId: string, tableId?: string): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(DeleteBaseFieldCommand.id, {
      unitId: this.getId(),
      tableId,
      fieldId,
    });
  }

  addRecord(
    cells?: Record<string, BaseCellValue>,
    options?: { tableId?: string; recordId?: string; createdBy?: string }
  ): string | null {
    if (this.isSharedReadOnly()) return null;
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: this.getId(),
      tableId: options?.tableId,
      recordId: options?.recordId,
      createdBy: options?.createdBy,
      cells,
      onCreated: (rid: string) => {
        createdId = rid;
      },
    });
    return ok ? createdId : null;
  }

  updateRecord(
    recordId: string,
    cells: Record<string, BaseCellValue>,
    tableId?: string
  ): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId: this.getId(),
      tableId,
      recordId,
      cells,
    });
  }

  deleteRecords(recordIds: string[], tableId?: string): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
      unitId: this.getId(),
      tableId,
      recordIds,
    });
  }

  addView(params: {
    tableId?: string;
    viewId?: string;
    name?: string;
    type: BaseViewType;
    makeActive?: boolean;
  }): string | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseViewCommand.id, {
      unitId: this.getId(),
      ...params,
      onCreated: (vid: string) => {
        createdId = vid;
      },
    });
    return ok ? createdId : null;
  }

  updateView(
    patch: Partial<Omit<IBaseView, 'id'>>,
    options?: { tableId?: string; viewId?: string }
  ): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId: this.getId(),
      tableId: options?.tableId,
      viewId: options?.viewId,
      patch,
    });
  }

  setActiveView(viewId: string, tableId?: string): boolean {
    return this._commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
      unitId: this.getId(),
      tableId,
      viewId,
    });
  }

  queryView(
    tableId?: string,
    viewId?: string,
    overrides?: IBaseViewQueryOverrides
  ): IBaseViewQueryResult {
    return this._baseModel.queryView(tableId, viewId, overrides);
  }

  computeGanttTasks(tableId?: string, viewId?: string): IBaseGanttLayoutResult {
    return computeBaseGanttTasks(this._baseModel.getSnapshot(), tableId, viewId);
  }

  computeHierarchicalList(tableId?: string, viewId?: string): IBaseHierarchicalListResult {
    return computeBaseHierarchicalList(this._baseModel.getSnapshot(), tableId, viewId);
  }

  computeDashboardWidget(widget: IBaseDashboardWidget): IBaseDashboardWidgetResult {
    return computeBaseDashboardWidget(this._baseModel.getSnapshot(), widget);
  }

  computePivotView(tableId?: string, viewId?: string): IBasePivotComputedResult {
    return computeBasePivotView(this._baseModel.getSnapshot(), tableId, viewId);
  }

  addRecordComment(params: {
    tableId?: string;
    recordId: string;
    text: string;
    author?: string;
    authorId?: string;
    mentions?: string[];
    commentId?: string;
  }): IBaseRecordComment | null;
  addRecordComment(
    recordId: string,
    text: string,
    options?: {
      tableId?: string;
      author?: string;
      authorId?: string;
      mentions?: string[];
      commentId?: string;
    }
  ): IBaseRecordComment | null;
  addRecordComment(
    recordIdOrParams:
      | string
      | {
          tableId?: string;
          recordId: string;
          text: string;
          author?: string;
          authorId?: string;
          mentions?: string[];
          commentId?: string;
        },
    text?: string,
    options?: {
      tableId?: string;
      author?: string;
      authorId?: string;
      mentions?: string[];
      commentId?: string;
    }
  ): IBaseRecordComment | null {
    const normalized =
      typeof recordIdOrParams === 'string'
        ? {
            recordId: recordIdOrParams,
            text: text ?? '',
            tableId: options?.tableId,
            author: options?.author,
            authorId: options?.authorId,
            mentions: options?.mentions,
            commentId: options?.commentId,
          }
        : recordIdOrParams;

    let created: IBaseRecordComment | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommentCommand.id, {
      unitId: this.getId(),
      ...normalized,
      onCreated: (c: IBaseRecordComment) => {
        created = c;
      },
    });
    return ok ? created : null;
  }

  replyRecordComment(
    recordId: string,
    commentId: string,
    text: string,
    options?: { tableId?: string; author?: string; authorId?: string; replyId?: string }
  ): boolean {
    return this._commandService.syncExecuteCommand(ReplyBaseRecordCommentCommand.id, {
      unitId: this.getId(),
      tableId: options?.tableId,
      recordId,
      commentId,
      text,
      author: options?.author,
      authorId: options?.authorId,
      replyId: options?.replyId,
    });
  }

  resolveRecordComment(
    recordId: string,
    commentId: string,
    resolved?: boolean,
    tableId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(ResolveBaseRecordCommentCommand.id, {
      unitId: this.getId(),
      tableId,
      recordId,
      commentId,
      resolved,
    });
  }

  deleteRecordComment(
    recordId: string,
    commentId: string,
    options?: { tableId?: string; replyId?: string } | string
  ): boolean {
    const tableId = typeof options === 'string' ? options : options?.tableId;
    const replyId = typeof options === 'object' ? options?.replyId : undefined;
    return this._commandService.syncExecuteCommand(DeleteBaseRecordCommentCommand.id, {
      unitId: this.getId(),
      tableId,
      recordId,
      commentId,
      replyId,
    });
  }

  getRecordComments(
    recordIdOrParams: string | { recordId: string; tableId?: string },
    explicitTableId?: string
  ): IBaseRecordComment[] {
    const recordId =
      typeof recordIdOrParams === 'string' ? recordIdOrParams : recordIdOrParams.recordId;
    const tableId =
      typeof recordIdOrParams === 'string'
        ? explicitTableId ?? this._baseModel.getActiveTableId()
        : recordIdOrParams.tableId ?? this._baseModel.getActiveTableId();
    const list = this._baseModel.getTable(tableId)?.recordComments?.[recordId] ?? [];
    return Tools.deepClone(list);
  }

  updateDetailLayout(
    detailLayout: IBaseDetailLayout,
    options?: { tableId?: string; viewId?: string }
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseDetailLayoutCommand.id, {
      unitId: this.getId(),
      tableId: options?.tableId,
      viewId: options?.viewId,
      detailLayout,
    });
  }

  saveAutomationRule(rule: Omit<IBaseAutomationRule, 'id'> & { id?: string }): string | null {
    let savedId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(SaveBaseAutomationRuleCommand.id, {
      unitId: this.getId(),
      rule,
      onSaved: (rid: string) => {
        savedId = rid;
      },
    });
    return ok ? savedId : null;
  }

  deleteAutomationRule(ruleId: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseAutomationRuleCommand.id, {
      unitId: this.getId(),
      ruleId,
    });
  }

  toggleAutomationRule(ruleId: string, enabled?: boolean): boolean {
    return this._commandService.syncExecuteCommand(ToggleBaseAutomationRuleCommand.id, {
      unitId: this.getId(),
      ruleId,
      enabled,
    });
  }

  triggerAutomation(params?: {
    ruleId?: string;
    tableId?: string;
    recordId?: string;
    webhookPayload?: unknown;
    webhookExecutor?: BaseWebhookExecutor;
  }): IBaseAutomationRunLog[] {
    let logs: IBaseAutomationRunLog[] = [];
    this._commandService.syncExecuteCommand(TriggerBaseAutomationCommand.id, {
      unitId: this.getId(),
      ...params,
      onExecuted: (executedLogs: IBaseAutomationRunLog[]) => {
        logs = executedLogs;
      },
    });
    return logs;
  }

  applyRowReadScope(context: IBaseRowScopeContext): IBaseUnitData {
    return applyBaseRowReadScope(this._baseModel.getSnapshot(), context);
  }

  createSharedView(options?: ICreateBaseSharedViewOptions): IBaseSharedViewBundle {
    const snapshot = this._baseModel.getSnapshot();
    const tableId = options?.tableId ?? this._baseModel.getActiveTableId();
    const table = snapshot.tables[tableId];
    const viewId = options?.viewId ?? table?.activeViewId ?? table?.viewOrder[0] ?? '';
    return createBaseSharedViewLink(
      snapshot,
      {
        ...options,
        tableId,
        viewId,
      },
      {
        baseUrl: options?.baseUrl,
        createdAt: options?.createdAt,
      }
    );
  }

  openSharedView(
    bundle: IBaseSharedViewBundle,
    credentials?: IBaseShareVerifyCredentials & {
      makeCurrent?: boolean;
      loadIntoCurrent?: boolean;
    }
  ): IOpenBaseSharedViewResult {
    const access = verifyAndExtractSharedBaseView(bundle, credentials);
    if (!access.allowed || !access.unitData) {
      return {
        ...access,
        sharedBase: null,
      };
    }

    if (credentials?.loadIntoCurrent) {
      this.loadSnapshot(access.unitData);
      return {
        ...access,
        sharedBase: this,
      };
    }

    const sharedUnitId = `shared_${bundle.shareId || bundle.id}_${generateRandomId(4)}`;
    const sharedModel = this._instanceService.createUnit<Partial<IBaseUnitData>, BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE,
      {
        ...access.unitData,
        id: sharedUnitId,
      },
      { makeCurrent: Boolean(credentials?.makeCurrent) }
    );
    const sharedBase = this._injector.createInstance(FBase, sharedModel);
    return {
      ...access,
      sharedBase,
    };
  }

  submitForm(
    values: Record<string, BaseCellValue>,
    options?: { tableId?: string; viewId?: string; submittedBy?: string }
  ): string | null {
    if (this.isSharedReadOnly() && !this._getSharedViewMeta()?.allowSubmitForm) {
      return null;
    }
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(SubmitBaseFormResponseCommand.id, {
      unitId: this.getId(),
      tableId: options?.tableId,
      viewId: options?.viewId,
      submittedBy: options?.submittedBy,
      values,
      onSubmitted: (rid: string) => {
        createdId = rid;
      },
    });
    return ok ? createdId : null;
  }

  exportXlsx(options?: { tableIds?: string[] }): Uint8Array {
    return exportBaseToXlsxBytes(this._baseModel.getSnapshot(), options);
  }

  exportCsv(tableId?: string, options?: { delimiter?: ',' | '\t'; viewId?: string }): string {
    if (this.isSharedReadOnly() && !this._getSharedViewMeta()?.allowExportCsv) {
      throw new Error('[UniverBases] CSV export is disabled for this shared view.');
    }
    return exportBaseTableToCsv(this._baseModel.getSnapshot(), tableId, options);
  }

  exportPdfBytes(options?: IBasePdfExportOptions): Uint8Array {
    return exportBaseToPdfBytes(this._baseModel.getSnapshot(), options);
  }

  exportPrintHtml(options?: IBasePrintOptions): string {
    return exportBasePrintHtml(this._baseModel.getSnapshot(), options);
  }

  undo(): boolean {
    void this._injector;
    this._instanceService?.focusUnit(this.getId());
    return this._commandService.syncExecuteCommand(UndoCommand.id);
  }

  redo(): boolean {
    this._instanceService?.focusUnit(this.getId());
    return this._commandService.syncExecuteCommand(RedoCommand.id);
  }
}
