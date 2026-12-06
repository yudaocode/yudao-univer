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
import {
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  AddBaseTableCommand,
  AddBaseViewCommand,
  applyBaseRowReadScope,
  type BaseCellValue,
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
  type IBasePrintOptions,
  type IBaseRecordComment,
  type IBaseRowScopeContext,
  type IBaseSharedViewAccessResult,
  type IBaseSharedViewBundle,
  type IBaseShareVerifyCredentials,
  type IBaseTable,
  type IBaseUnitData,
  type IBaseView,
  type IBaseViewQueryOverrides,
  type IBaseViewQueryResult,
  type IBaseViewShareConfig,
  ReplaceBaseSnapshotCommand,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  SaveBaseAutomationRuleCommand,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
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
  FBaseTable,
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

export class FBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IUniverInstanceService private readonly _instanceService: IUniverInstanceService
  ) {}

  getId(): string {
    return this._baseModel.getUnitId();
  }

  getModel(): BaseUnitModel {
    return this._baseModel;
  }

  getName(): string {
    return this._baseModel.getName();
  }

  setName(name: string): void {
    this._baseModel.setName(name);
  }

  getSnapshot(): IBaseUnitData {
    return this._baseModel.save();
  }

  loadSnapshot(snapshot: IBaseUnitData): boolean {
    return this._commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot: Tools.deepClone(snapshot),
    });
  }

  getTables(): IBaseTable[] {
    return Tools.deepClone(this._baseModel.getTables());
  }

  getTable(tableId: string): IBaseTable | undefined {
    const tbl = this._baseModel.getTable(tableId);
    return tbl ? Tools.deepClone(tbl) : undefined;
  }

  getTableById(tableId: string): FBaseTable | null {
    const tbl = this._baseModel.getTable(tableId);
    if (!tbl) return null;
    return new FBaseTable(this._baseModel, this._commandService, tableId);
  }

  getActiveTable(): FBaseTable | null {
    const tbl = this._baseModel.getActiveTable();
    if (!tbl) return null;
    return new FBaseTable(this._baseModel, this._commandService, tbl.id);
  }

  getTableEntities(): FBaseTable[] {
    return this._baseModel
      .getTables()
      .map((t) => new FBaseTable(this._baseModel, this._commandService, t.id));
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

  createDashboard(name: string, options?: { dashboardId?: string; makeActive?: boolean }): FBaseDashboard {
    let createdId = '';
    const ok = this._commandService.syncExecuteCommand(CreateBaseDashboardCommand.id, {
      unitId: this.getId(),
      dashboardId: options?.dashboardId,
      name: name.trim() || '新建仪表盘',
      makeActive: options?.makeActive !== false,
      onCreated: (did: string) => {
        createdId = did;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Failed to create dashboard "${name}".`);
    }
    return new FBaseDashboard(this._baseModel, this._commandService, createdId);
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

  updateTable(tableId: string, patch: { name?: string; description?: string; icon?: string }): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
      unitId: this.getId(),
      tableId,
      patch,
    });
  }

  deleteTable(tableId: string): boolean {
    if (this.isSharedReadOnly()) return false;
    return this._commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
      unitId: this.getId(),
      tableId,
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
    this._instanceService.focusUnit(this.getId());
    return this._commandService.syncExecuteCommand(UndoCommand.id);
  }

  redo(): boolean {
    this._instanceService.focusUnit(this.getId());
    return this._commandService.syncExecuteCommand(RedoCommand.id);
  }
}
