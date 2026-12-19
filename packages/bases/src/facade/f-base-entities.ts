import { generateRandomId, type ICommandService, type IDocumentData, Tools } from '@univerjs/core';
import { FBase as FCoreBase } from '@univerjs/core/facade';
import type { FBase } from './f-base';
import {
  AddBaseDashboardWidgetCommand,
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  AddBaseViewCommand,
  applyBaseRowReadScope,
  assertValidBaseTableName,
  type BaseCellValue,
  BaseEventSource,
  BaseFieldKeyEnum,
  type BaseFieldType,
  type BaseFilterConjunction,
  BaseHierarchyError,
  BaseHierarchyErrorCode,
  type BasePivotAggregation,
  type BasePivotChartType,
  type BasePivotDisplayMode,
  type BaseUnitModel,
  type BaseViewType,
  BatchInsertBaseRecordsCommand,
  checkHierarchyFieldEligibility,
  computeBaseDashboard,
  computeBaseDashboardWidget,
  computeBasePivotView,
  DeleteBaseDashboardCommand,
  DeleteBaseDashboardWidgetCommand,
  DeleteBaseFieldCommand,
  DeleteBaseRecordCommentCommand,
  DeleteBaseRecordsCommand,
  DeleteBaseTableCommand,
  DeleteBaseViewCommand,
  getBaseDashboardPermissionObjectId,
  getBaseFieldPermissionObjectId,
  getBaseRecordPermissionObjectId,
  getBaseTablePermissionObjectId,
  getBaseViewPermissionObjectId,
  getLinkTargetTableId,
  getRecordParentIdFromCells,
  type IBaseAttachment,
  type IBaseConditionalColorRule,
  type IBaseDashboard,
  type IBaseDashboardSnapshot,
  type IBaseDashboardWidget,
  type IBaseDashboardWidgetAppearance,
  type IBaseDashboardWidgetLayout,
  type IBaseDashboardWidgetResult,
  type IBaseDetailLayout,
  type IBaseEvaluatedRow,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseFilterRule,
  type IBaseFormulaExternalReference,
  type IBaseFormulaShapeData,
  type IBaseGroupNode,
  type IBaseGroupRule,
  type IBasePermissionsState,
  type IBasePivotChartConfig,
  type IBasePivotComputedResult,
  type IBasePivotValueSpec,
  type IBasePivotViewConfig,
  type IBasePivotViewSnapshot,
  type IBaseRecord,
  type IBaseRecordComment,
  type IBaseRowAccessRule,
  type IBaseSortRule,
  type IBaseTable,
  type IBaseTableSchemaSnapshot,
  type IBaseUnitData,
  type IBaseView,
  type IBaseViewQueryOverrides,
  type IBaseViewQueryResult,
  type IFieldSnapshot,
  type IFilterConfig,
  type IGroupConfig,
  type IRecordSnapshot,
  isAllowMultipleLink,
  isComputedBaseField,
  isRelationalLinkField,
  type ISortConfig,
  type ITableSnapshot,
  type IViewFieldSetting,
  type IViewSnapshot,
  normalizeBasePivotConfig,
  normalizeLinkIds,
  renderBasePivotChartSvg,
  ReorderBaseFieldsCommand,
  ReorderBaseViewsCommand,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  resolveTableFormulaName,
  resolveTableHierarchyFieldId,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SetBaseAccessRulesCommand,
  SetBaseHierarchyFieldCommand,
  SetBasePermissionCommand,
  SetBaseRecordOrderKeyCommand,
  SetBaseRecordParentCommand,
  SetBaseWorkspaceModeCommand,
  UpdateBaseDashboardCommand,
  UpdateBaseDashboardWidgetCommand,
  UpdateBaseFieldCommand,
  UpdateBaseRecordCommand,
  UpdateBaseTableCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';

// ============================================================================
// Shared Facade Helper Types
// ============================================================================

type BaseFacadeResolver = (model: BaseUnitModel, commandService: ICommandService) => FBase;
let registeredBaseFacadeResolver: BaseFacadeResolver | null = null;

/** @internal */
export function registerBaseFacadeResolver(resolver: BaseFacadeResolver): void {
  registeredBaseFacadeResolver = resolver;
}

function resolveOwningBaseFacade(
  model: BaseUnitModel,
  commandService: ICommandService
): FBase {
  if (!registeredBaseFacadeResolver) {
    throw new Error('[UniverBases] Base facade resolver is not initialized.');
  }
  return registeredBaseFacadeResolver(model, commandService);
}

export interface IFacadeCommentNode {
  id: string;
  threadId: string;
  recordId: string;
  personId: string;
  author: string;
  text: string;
  dT: string;
  resolved?: boolean;
  contents: IDocumentData;
}

export interface IFacadeRecordThreadComment extends IBaseRecordComment {
  root: IFacadeCommentNode;
  children: IFacadeCommentNode[];
}

export interface IListRecordOptions {
  viewId?: string;
  filter?: IFilterConfig;
  sort?: ISortConfig[];
  searchQuery?: string;
  offset?: number;
  limit?: number;
}

export interface IQueryRecordsResult {
  records: FBaseTableRecord[];
  total: number;
  offset: number;
  limit: number;
  hasMore: boolean;
}

export interface IBaseTableSearchMatch {
  recordId: string;
  fieldId: string;
  displayValue: string;
}

export interface IBaseTableSearchRequest {
  query: string;
  fieldIds?: string[];
  caseSensitive?: boolean;
  exact?: boolean;
  offset?: number;
  limit?: number;
}

export interface IBaseTableSearchResult {
  records: FBaseTableRecord[];
  matches: IBaseTableSearchMatch[];
  total: number;
}

export interface IBaseViewProjection {
  viewId: string;
  tableId: string;
  visibleFieldIds: string[];
  rowRecordIds: string[];
  rows: IBaseEvaluatedRow[];
  groups: IBaseGroupNode[];
  totalRecordCount: number;
  filteredRecordCount: number;
}

export type BasePivotFieldAreaInput =
  | 'row'
  | 'column'
  | 'value'
  | 'filter'
  | 'page'
  | 'Row'
  | 'Column'
  | 'Value'
  | 'Filter'
  | 'Page'
  | number;

export interface IDetachedBasePivotTableBuilder {
  addField(
    sourceId: string,
    dimension: BasePivotFieldAreaInput,
    options?: { aggregation?: BasePivotAggregation; label?: string }
  ): IDetachedBasePivotTableBuilder;
  addFieldWithSourceId(
    sourceId: string,
    dimension: BasePivotFieldAreaInput,
    options?: { aggregation?: BasePivotAggregation; label?: string }
  ): IDetachedBasePivotTableBuilder;
  setChartType(chartType: BasePivotChartType): IDetachedBasePivotTableBuilder;
  setDisplayMode(displayMode: BasePivotDisplayMode): IDetachedBasePivotTableBuilder;
  toJSON(): IBasePivotViewConfig;
}

export interface ICreateBaseDashboardOptions {
  id?: string;
  dashboardId?: string;
  name?: string;
  index?: number;
  makeActive?: boolean;
}

export interface IBasePivotViewCreateConfig extends Partial<IBasePivotViewConfig> {
  tableId?: string;
  pivot?: Partial<IBasePivotViewConfig> | Record<string, unknown>;
  chart?: IBasePivotChartConfig;
  displayMode?: BasePivotDisplayMode;
}

export interface ICreateBasePivotViewOptions {
  id?: string;
  viewId?: string;
  name?: string;
  tableId?: string;
  index?: number;
  makeActive?: boolean;
  config?: IBasePivotViewCreateConfig;
  view?: Partial<IBaseView>;
}

export interface IBaseDashboardWidgetCreateOptions {
  id?: string;
  layout?: IBaseDashboardWidgetLayout;
  index?: number;
  title?: string;
}

export interface IAddBaseDashboardFormulaShapeOptions extends IBaseDashboardWidgetCreateOptions {
  shapeType?: string | number;
  shapeData?: IBaseFormulaShapeData;
  formula?: string;
  description?: string;
  appearance?: IBaseDashboardWidgetAppearance;
}

export interface IAddBaseDashboardImageOptions extends IBaseDashboardWidgetCreateOptions {
  source?: string;
  url?: string;
  imageUrl?: string;
  sourceType?: string | number;
  alt?: string;
  displayMode?: 'contain' | 'cover';
  appearance?: IBaseDashboardWidgetAppearance;
}

export interface IAddBaseDashboardPivotChartOptions extends IBaseDashboardWidgetCreateOptions {
  chartType?: BasePivotChartType;
  chart?: IBasePivotChartConfig;
  appearance?: IBaseDashboardWidgetAppearance;
}

export interface IAddBaseDashboardTableFilterOptions extends IBaseDashboardWidgetCreateOptions {
  filter?: IFilterConfig | null;
  fieldId?: string;
  filterFieldId?: string;
  selectedFilterValue?: string;
  appearance?: IBaseDashboardWidgetAppearance;
}

export interface IAddBaseDashboardTextOptions extends IBaseDashboardWidgetCreateOptions {
  document?: IDocumentData;
  text?: string;
  markdownContent?: string;
  appearance?: IBaseDashboardWidgetAppearance;
}

function buildTextDocData(text: string): IDocumentData {
  return {
    id: `doc_${generateRandomId(5)}`,
    body: {
      dataStream: `${text}\r\n`,
      paragraphs: [{ startIndex: text.length, paragraphId: 'p_0' }],
    },
    documentStyle: {},
  };
}

function toHybridThreadComment(raw: IBaseRecordComment): IFacadeRecordThreadComment {
  const cloned = Tools.deepClone(raw);
  const root: IFacadeCommentNode = {
    id: cloned.id,
    threadId: cloned.id,
    recordId: cloned.recordId,
    personId: cloned.authorId || cloned.author,
    author: cloned.author,
    text: cloned.text,
    dT: cloned.createdAt,
    resolved: cloned.resolved,
    contents: buildTextDocData(cloned.text),
  };
  const children: IFacadeCommentNode[] = (cloned.replies ?? []).map((r) => ({
    id: r.id,
    threadId: cloned.id,
    recordId: cloned.recordId,
    personId: r.authorId || r.author,
    author: r.author,
    text: r.text,
    dT: r.createdAt,
    contents: buildTextDocData(r.text),
  }));
  return {
    ...cloned,
    root,
    children,
  };
}

function mapValuesByFieldKey(
  table: IBaseTable,
  values: Record<string, BaseCellValue> | undefined,
  fieldKey: BaseFieldKeyEnum = BaseFieldKeyEnum.Auto
): Record<string, BaseCellValue> {
  if (!values) return {};
  const mapped: Record<string, BaseCellValue> = {};
  for (const [key, val] of Object.entries(values)) {
    if (fieldKey === BaseFieldKeyEnum.Id) {
      mapped[key] = val;
    } else if (fieldKey === BaseFieldKeyEnum.Name) {
      const byName = Object.values(table.fields).find((f) => f.name === key);
      mapped[byName ? byName.id : key] = val;
    } else {
      if (table.fields[key]) {
        mapped[key] = val;
      } else {
        const byName = Object.values(table.fields).find((f) => f.name === key);
        mapped[byName ? byName.id : key] = val;
      }
    }
  }
  return mapped;
}

function moveItemInOrder(
  currentOrder: string[],
  itemId: string,
  position: { beforeId?: string; afterId?: string } | number
): string[] {
  const without = currentOrder.filter((id) => id !== itemId);
  if (typeof position === 'number') {
    const clamped = Math.max(0, Math.min(without.length, Math.trunc(position)));
    without.splice(clamped, 0, itemId);
    return without;
  }
  if (position.beforeId) {
    const idx = without.indexOf(position.beforeId);
    if (idx >= 0) {
      without.splice(idx, 0, itemId);
      return without;
    }
  }
  if (position.afterId) {
    const idx = without.indexOf(position.afterId);
    if (idx >= 0) {
      without.splice(idx + 1, 0, itemId);
      return without;
    }
  }
  without.push(itemId);
  return without;
}

// ============================================================================
// 1. Row-Level & Field-Level ACL + Object Permission Facades
// ============================================================================

export class FBaseObjectPermission extends FCoreBase {
  private readonly _objectId: string;

  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _targetTableId: string = '*',
    objectId?: string
  ) {
    super();
    this._objectId =
      objectId ??
      (this._targetTableId !== '*'
        ? getBaseTablePermissionObjectId(this._baseModel.getUnitId(), this._targetTableId)
        : '*');
  }

  getObjectId(): string {
    return this._objectId;
  }

  getTargetId(): string {
    return this._targetTableId;
  }

  canEdit(): boolean {
    const snap = this._baseModel.getSnapshot();
    const sharedMeta = snap.metadata?.sharedView as { readOnly?: boolean } | undefined;
    if (sharedMeta?.readOnly) return false;

    const state = snap.permissionsState;
    if (!state) return true;
    if (state.editable === false) return false;
    if (state.unitPoints && Object.values(state.unitPoints).some((v) => v === false)) {
      if (state.unitPoints['base.unit.edit'] === false) return false;
    }

    if (this._targetTableId !== '*') {
      const tblObjId = getBaseTablePermissionObjectId(
        this._baseModel.getUnitId(),
        this._targetTableId
      );
      if (state.objectEditable?.[tblObjId] === false) return false;
    }
    if (this._objectId !== '*' && state.objectEditable?.[this._objectId] === false) {
      return false;
    }
    return true;
  }

  async setEditable(editable: boolean = true): Promise<boolean> {
    const snap = this._baseModel.getSnapshot();
    const nextState: IBasePermissionsState = Tools.deepClone(snap.permissionsState ?? {});
    if (!nextState.objectEditable) {
      nextState.objectEditable = {};
    }
    nextState.objectEditable[this._objectId] = editable;
    return this._commandService.syncExecuteCommand(SetBasePermissionCommand.id, {
      unitId: this._baseModel.getUnitId(),
      permissionsState: nextState,
    });
  }

  async setReadOnly(): Promise<boolean> {
    return this.setEditable(false);
  }

  getRules(): IBaseRowAccessRule[] {
    const all = this._baseModel.getAccessRules();
    if (this._targetTableId === '*') {
      return Tools.deepClone(all);
    }
    return Tools.deepClone(
      all.filter((r) => r.tableId === this._targetTableId || r.tableId === '*')
    );
  }

  addRule(
    rule: Omit<IBaseRowAccessRule, 'id' | 'tableId'> & { id?: string; tableId?: string }
  ): IBaseRowAccessRule {
    const cur = Tools.deepClone(this._baseModel.getAccessRules());
    const newRule: IBaseRowAccessRule = {
      ...Tools.deepClone(rule),
      id: rule.id || `acl_${generateRandomId(6)}`,
      tableId: rule.tableId || this._targetTableId,
    };
    cur.push(newRule);
    this._commandService.syncExecuteCommand(SetBaseAccessRulesCommand.id, {
      unitId: this._baseModel.getUnitId(),
      rules: cur,
    });
    return Tools.deepClone(newRule);
  }

  updateRule(ruleId: string, patch: Partial<Omit<IBaseRowAccessRule, 'id'>>): boolean {
    const cur = Tools.deepClone(this._baseModel.getAccessRules());
    const idx = cur.findIndex((r) => r.id === ruleId);
    if (idx < 0) return false;
    cur[idx] = {
      ...cur[idx],
      ...Tools.deepClone(patch),
      id: ruleId,
    };
    return this._commandService.syncExecuteCommand(SetBaseAccessRulesCommand.id, {
      unitId: this._baseModel.getUnitId(),
      rules: cur,
    });
  }

  removeRule(ruleId: string): boolean {
    const cur = Tools.deepClone(this._baseModel.getAccessRules());
    const next = cur.filter((r) => r.id !== ruleId);
    if (next.length === cur.length) return false;
    return this._commandService.syncExecuteCommand(SetBaseAccessRulesCommand.id, {
      unitId: this._baseModel.getUnitId(),
      rules: next,
    });
  }

  clearRules(): boolean {
    const cur = Tools.deepClone(this._baseModel.getAccessRules());
    const next =
      this._targetTableId === '*'
        ? []
        : cur.filter((r) => r.tableId !== this._targetTableId);
    return this._commandService.syncExecuteCommand(SetBaseAccessRulesCommand.id, {
      unitId: this._baseModel.getUnitId(),
      rules: next,
    });
  }

  restrictFields(
    fieldIds: string[],
    options?: {
      roles?: string[];
      userIds?: string[];
      maskMode?: 'mask' | 'hide';
      maskValue?: BaseCellValue;
      ownerFieldId?: string;
      filters?: IBaseFilterRule[];
    }
  ): IBaseRowAccessRule {
    return this.addRule({
      allowAllRecords: !options?.ownerFieldId && !options?.filters?.length,
      ownerFieldId: options?.ownerFieldId,
      filters: options?.filters,
      roles: options?.roles,
      userIds: options?.userIds,
      restrictedFieldIds: [...fieldIds],
      maskMode: options?.maskMode ?? 'mask',
      maskValue: options?.maskValue,
    });
  }

  evaluateForUser(user: {
    userId: string;
    userName?: string;
    roles?: string[];
  }): IBaseUnitData {
    return applyBaseRowReadScope(this._baseModel.getSnapshot(), {
      userId: user.userId,
      userName: user.userName,
      roles: user.roles,
      rules: this._baseModel.getAccessRules(),
    });
  }

  canReadRecord(
    recordId: string,
    user: { userId: string; userName?: string; roles?: string[] },
    explicitTableId?: string
  ): boolean {
    const scoped = this.evaluateForUser(user);
    const tblId =
      explicitTableId ||
      (this._targetTableId !== '*' ? this._targetTableId : scoped.activeTableId);
    return Boolean(scoped.tables[tblId]?.records[recordId]);
  }

  canReadField(
    fieldId: string,
    user: { userId: string; userName?: string; roles?: string[] },
    explicitTableId?: string
  ): boolean {
    const scoped = this.evaluateForUser(user);
    const tblId =
      explicitTableId ||
      (this._targetTableId !== '*' ? this._targetTableId : scoped.activeTableId);
    const fld = scoped.tables[tblId]?.fields[fieldId];
    return Boolean(fld && !fld.hidden);
  }
}

export interface IBaseObjectPermissionBatchItem {
  objectId?: string;
  objectType?: 'table' | 'field' | 'record' | 'view' | 'dashboard';
  tableId?: string;
  fieldId?: string;
  recordId?: string;
  viewId?: string;
  dashboardId?: string;
  editable?: boolean;
  canEdit?: boolean;
}

export class FBasePermission extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService
  ) {
    super();
  }

  canEdit(): boolean {
    const snap = this._baseModel.getSnapshot();
    const sharedMeta = snap.metadata?.sharedView as { readOnly?: boolean } | undefined;
    if (sharedMeta?.readOnly) return false;
    const state = snap.permissionsState;
    if (!state) return true;
    if (state.editable === false) return false;
    if (state.unitPoints?.['base.unit.edit'] === false) return false;
    return true;
  }

  getPoint(action: string): boolean {
    const state = this._baseModel.getSnapshot().permissionsState;
    if (state?.unitPoints && action in state.unitPoints) {
      return Boolean(state.unitPoints[action]);
    }
    return this.canEdit();
  }

  async setPoint(action: string, value: boolean): Promise<boolean> {
    const snap = this._baseModel.getSnapshot();
    const nextState: IBasePermissionsState = Tools.deepClone(snap.permissionsState ?? {});
    if (!nextState.unitPoints) nextState.unitPoints = {};
    nextState.unitPoints[action] = value;
    return this._commandService.syncExecuteCommand(SetBasePermissionCommand.id, {
      unitId: this._baseModel.getUnitId(),
      permissionsState: nextState,
    });
  }

  async setEditable(editable: boolean = true): Promise<boolean> {
    const snap = this._baseModel.getSnapshot();
    const nextState: IBasePermissionsState = Tools.deepClone(snap.permissionsState ?? {});
    nextState.editable = editable;
    if (!nextState.unitPoints) nextState.unitPoints = {};
    nextState.unitPoints['base.unit.edit'] = editable;
    return this._commandService.syncExecuteCommand(SetBasePermissionCommand.id, {
      unitId: this._baseModel.getUnitId(),
      permissionsState: nextState,
    });
  }

  async setReadOnly(): Promise<boolean> {
    return this.setEditable(false);
  }

  async setObjectPermissions(changes: readonly IBaseObjectPermissionBatchItem[]): Promise<boolean> {
    const unitId = this._baseModel.getUnitId();
    const snap = this._baseModel.getSnapshot();
    const nextState: IBasePermissionsState = Tools.deepClone(snap.permissionsState ?? {});
    if (!nextState.objectEditable) nextState.objectEditable = {};

    for (const item of changes) {
      const editable = item.editable ?? item.canEdit ?? true;
      let resolvedId = item.objectId;
      if (!resolvedId) {
        if (item.objectType === 'table' && item.tableId) {
          resolvedId = getBaseTablePermissionObjectId(unitId, item.tableId);
        } else if (item.objectType === 'field' && item.tableId && item.fieldId) {
          resolvedId = getBaseFieldPermissionObjectId(unitId, item.tableId, item.fieldId);
        } else if (item.objectType === 'record' && item.tableId && item.recordId) {
          resolvedId = getBaseRecordPermissionObjectId(unitId, item.tableId, item.recordId);
        } else if (item.objectType === 'view' && item.tableId && item.viewId) {
          resolvedId = getBaseViewPermissionObjectId(unitId, item.tableId, item.viewId);
        } else if (item.objectType === 'dashboard' && item.dashboardId) {
          resolvedId = getBaseDashboardPermissionObjectId(unitId, item.dashboardId);
        }
      }
      if (resolvedId) {
        nextState.objectEditable[resolvedId] = editable;
      }
    }

    return this._commandService.syncExecuteCommand(SetBasePermissionCommand.id, {
      unitId,
      permissionsState: nextState,
    });
  }

  getRules(): IBaseRowAccessRule[] {
    return Tools.deepClone(this._baseModel.getAccessRules());
  }

  setRules(rules: IBaseRowAccessRule[]): boolean {
    return this._commandService.syncExecuteCommand(SetBaseAccessRulesCommand.id, {
      unitId: this._baseModel.getUnitId(),
      rules: Tools.deepClone(rules),
    });
  }

  addRule(rule: Omit<IBaseRowAccessRule, 'id'> & { id?: string }): IBaseRowAccessRule {
    return this.getObjectPermission(rule.tableId).addRule(rule);
  }

  removeRule(ruleId: string): boolean {
    return this.getObjectPermission('*').removeRule(ruleId);
  }

  getTablePermission(tableId: string): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      tableId,
      getBaseTablePermissionObjectId(this._baseModel.getUnitId(), tableId)
    );
  }

  getObjectPermission(targetTableId: string = '*', objectId?: string): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      targetTableId,
      objectId
    );
  }

  applyReadScope(context: {
    userId: string;
    userName?: string;
    roles?: string[];
    rules?: IBaseRowAccessRule[];
  }): IBaseUnitData {
    return applyBaseRowReadScope(this._baseModel.getSnapshot(), {
      userId: context.userId,
      userName: context.userName,
      roles: context.roles,
      rules: context.rules ?? this._baseModel.getAccessRules(),
    });
  }

  checkRecordAccess(
    tableId: string,
    recordId: string,
    user: { userId: string; userName?: string; roles?: string[] }
  ): boolean {
    return this.getTablePermission(tableId).canReadRecord(recordId, user, tableId);
  }
}

// ============================================================================
// 2. FBaseTableField
// ============================================================================

export class FBaseTableField extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string,
    private readonly _fieldId: string
  ) {
    super();
  }

  private _getRawField(): IBaseField | undefined {
    return this._baseModel.getTable(this._tableId)?.fields[this._fieldId];
  }

  getId(): string {
    return this._fieldId;
  }

  getTableId(): string {
    return this._tableId;
  }

  getName(): string {
    return this._getRawField()?.name ?? '';
  }

  setName(name: string): boolean {
    return this.update({ name });
  }

  getType(): BaseFieldType {
    return this._getRawField()?.type ?? 'text';
  }

  setType(
    type: BaseFieldType,
    config?: IBaseFieldConfig,
    options?: { externalReferences?: IBaseFormulaExternalReference[] }
  ): boolean {
    return this.changeType(type, config, options);
  }

  changeType(
    type: BaseFieldType,
    config?: IBaseFieldConfig,
    options?: { externalReferences?: IBaseFormulaExternalReference[] }
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId: this._fieldId,
      patch: { type, ...(config ? { config } : {}) },
      externalReferences: options?.externalReferences,
      replaceConfig: Boolean(config),
    });
  }

  isPrimary(): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    const raw = this._getRawField();
    return Boolean(raw?.isPrimary || tbl?.primaryFieldId === this._fieldId);
  }

  isComputed(): boolean {
    return isComputedBaseField(this.getType());
  }

  isReadonly(): boolean {
    const raw = this._getRawField();
    return Boolean(raw?.readonly || raw?.system || isComputedBaseField(this.getType()));
  }

  isRequired(): boolean {
    return Boolean(this._getRawField()?.required);
  }

  setRequired(required: boolean): boolean {
    return this.update({ required });
  }

  isHidden(): boolean {
    return Boolean(this._getRawField()?.hidden);
  }

  setHidden(hidden: boolean): boolean {
    return this.update({ hidden });
  }

  getWidth(): number {
    return this._getRawField()?.width ?? 150;
  }

  setWidth(width: number): boolean {
    return this.update({ width });
  }

  getDescription(): string | undefined {
    return this._getRawField()?.description;
  }

  setDescription(description: string): boolean {
    return this.update({ description });
  }

  getDefaultValue(): BaseCellValue {
    const raw = this._getRawField();
    return raw?.defaultValue !== undefined ? Tools.deepClone(raw.defaultValue) : undefined;
  }

  setDefaultValue(defaultValue: BaseCellValue): boolean {
    return this.update({ defaultValue });
  }

  getConfig(): IBaseFieldConfig | undefined {
    const cfg = this._getRawField()?.config;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  setConfig(
    config: IBaseFieldConfig,
    options?: { externalReferences?: IBaseFormulaExternalReference[] }
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId: this._fieldId,
      patch: { config },
      externalReferences: options?.externalReferences,
      replaceConfig: true,
    });
  }

  updateConfig(
    config: Partial<IBaseFieldConfig>,
    options?: { externalReferences?: IBaseFormulaExternalReference[] }
  ): boolean {
    return this.update({ config: config as IBaseFieldConfig }, options);
  }

  getField(): IFieldSnapshot {
    const f = this._getRawField();
    if (!f) {
      throw new Error(`[UniverBases] Field "${this._fieldId}" not found.`);
    }
    return Tools.deepClone(f);
  }

  move(position: { beforeFieldId?: string; afterFieldId?: string } | number): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl || !tbl.fields[this._fieldId]) return false;
    const nextOrder = moveItemInOrder(
      tbl.fieldOrder,
      this._fieldId,
      typeof position === 'number'
        ? position
        : { beforeId: position.beforeFieldId, afterId: position.afterFieldId }
    );
    return this._commandService.syncExecuteCommand(ReorderBaseFieldsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldOrder: nextOrder,
    });
  }

  update(
    patch: Partial<Omit<IBaseField, 'id'>>,
    options?: { externalReferences?: IBaseFormulaExternalReference[] }
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId: this._fieldId,
      patch,
      externalReferences: options?.externalReferences,
    });
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      this._tableId,
      getBaseFieldPermissionObjectId(this._baseModel.getUnitId(), this._tableId, this._fieldId)
    );
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId: this._fieldId,
    });
  }

  toJSON(): IBaseField | undefined {
    const f = this._getRawField();
    return f ? Tools.deepClone(f) : undefined;
  }
}

export const FBaseField = FBaseTableField;
export type FBaseField = FBaseTableField;

// ============================================================================
// 3. FBaseTableRecord
// ============================================================================

export class FBaseTableRecord extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string,
    private readonly _recordId: string,
    private readonly _tableFacade?: FBaseTable,
    private readonly _baseFacade?: FBase
  ) {
    super();
  }

  getBaseFacade(): FBase {
    if (this._baseFacade) return this._baseFacade;
    if (this._tableFacade) return this._tableFacade.getBaseFacade();
    return resolveOwningBaseFacade(this._baseModel, this._commandService);
  }

  getTableFacade(): FBaseTable {
    if (this._tableFacade) return this._tableFacade;
    return new FBaseTable(
      this._baseModel,
      this._commandService,
      this._tableId,
      this.getBaseFacade()
    );
  }

  private _getRawRecord(): IBaseRecord | undefined {
    return this._baseModel.getTable(this._tableId)?.records[this._recordId];
  }

  private _resolveField(fieldIdOrName: string): IBaseField | undefined {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl) return undefined;
    return (
      tbl.fields[fieldIdOrName] ??
      Object.values(tbl.fields).find((f) => f.name === fieldIdOrName)
    );
  }

  getId(): string {
    return this._recordId;
  }

  getTableId(): string {
    return this._tableId;
  }

  getAutoNumber(): number | undefined {
    return this._getRawRecord()?.autoNumber;
  }

  getOrderKey(): string | undefined {
    return this._getRawRecord()?.orderKey;
  }

  setOrderKey(orderKey: string): boolean {
    return this._commandService.syncExecuteCommand(SetBaseRecordOrderKeyCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      orderKey,
    });
  }

  getCreatedTime(): string {
    return this._getRawRecord()?.createdTime ?? '';
  }

  getLastModifiedTime(): string {
    return this._getRawRecord()?.lastModifiedTime ?? '';
  }

  getCreatedBy(): string | undefined {
    return this._getRawRecord()?.createdBy;
  }

  getUpdatedBy(): string | undefined {
    const rec = this._getRawRecord();
    return rec?.updatedBy ?? rec?.lastModifiedBy;
  }

  getRawValue(fieldIdOrName: string): BaseCellValue {
    const rec = this._getRawRecord();
    const fld = this._resolveField(fieldIdOrName);
    if (!rec || !fld) return null;
    const raw = rec.cells[fld.id];
    return raw === undefined ? null : Tools.deepClone(raw);
  }

  getValue(fieldIdOrName: string): BaseCellValue {
    const rec = this._getRawRecord();
    const fld = this._resolveField(fieldIdOrName);
    if (!rec || !fld) return null;
    const val = this._baseModel.evaluateCell(this._tableId, rec, fld);
    return val === undefined ? null : Tools.deepClone(val);
  }

  getDisplayValue(fieldIdOrName: string): string {
    const rec = this._getRawRecord();
    const fld = this._resolveField(fieldIdOrName);
    if (!rec || !fld) return '';
    const val = this._baseModel.evaluateCell(this._tableId, rec, fld);
    return this._baseModel.formatCell(this._tableId, fld, val);
  }

  getValues(): Record<string, BaseCellValue> {
    const tbl = this._baseModel.getTable(this._tableId);
    const rec = this._getRawRecord();
    if (!tbl || !rec) return {};
    const out: Record<string, BaseCellValue> = {};
    for (const fid of tbl.fieldOrder) {
      const f = tbl.fields[fid];
      if (!f) continue;
      const val = this._baseModel.evaluateCell(this._tableId, rec, f);
      out[fid] = val === undefined ? null : Tools.deepClone(val);
    }
    return out;
  }

  setValue(fieldIdOrName: string, value: BaseCellValue): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl) return false;
    const fld = this._resolveField(fieldIdOrName);
    const targetId = fld ? fld.id : fieldIdOrName;
    return this._commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      cells: { [targetId]: value },
      source: BaseEventSource.Facade,
    });
  }

  setValues(
    values: Record<string, BaseCellValue>,
    fieldKey: BaseFieldKeyEnum = BaseFieldKeyEnum.Auto
  ): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl) return false;
    const mappedCells = mapValuesByFieldKey(tbl, values, fieldKey);
    return this._commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      cells: mappedCells,
      source: BaseEventSource.Facade,
    });
  }

  updateValues(cells: Record<string, BaseCellValue>): boolean {
    return this.setValues(cells, BaseFieldKeyEnum.Auto);
  }

  duplicate(record?: Partial<Omit<IRecordSnapshot, 'id'>>): FBaseTableRecord {
    const tbl = this._baseModel.getTable(this._tableId);
    const src = this._getRawRecord();
    if (!tbl || !src) {
      throw new Error(`[UniverBases] Record "${this._recordId}" not found.`);
    }

    const copiedCells: Record<string, BaseCellValue> = {};
    for (const [fid, val] of Object.entries(src.cells)) {
      const fld = tbl.fields[fid];
      if (fld && isComputedBaseField(fld.type)) continue;
      copiedCells[fid] = Tools.deepClone(val);
    }
    const overrideValues = record?.values ?? record?.cells;
    if (overrideValues) {
      for (const [fid, val] of Object.entries(overrideValues)) {
        copiedCells[fid] = Tools.deepClone(val);
      }
    }

    const curIdx = tbl.recordOrder.indexOf(this._recordId);
    let createdId = '';
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      cells: copiedCells,
      orderKey: record?.orderKey,
      createdAt: record?.createdAt,
      updatedAt: record?.updatedAt,
      createdBy: record?.createdBy ?? src.createdBy,
      updatedBy: record?.updatedBy ?? src.updatedBy,
      index: curIdx >= 0 ? curIdx + 1 : undefined,
      source: BaseEventSource.Facade,
      onCreated: (rid: string) => {
        createdId = rid;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Failed to duplicate record "${this._recordId}".`);
    }
    return new FBaseTableRecord(
      this._baseModel,
      this._commandService,
      this._tableId,
      createdId,
      this._tableFacade,
      this._baseFacade
    );
  }

  getRecord(): IRecordSnapshot {
    const rec = this._getRawRecord();
    if (!rec) {
      throw new Error(`[UniverBases] Record "${this._recordId}" not found.`);
    }
    const cloned = Tools.deepClone(rec);
    const nowMs = Date.now();
    return {
      ...cloned,
      values: cloned.values ?? cloned.cells,
      orderKey: cloned.orderKey ?? '',
      createdAt: cloned.createdAt ?? nowMs,
      updatedAt: cloned.updatedAt ?? nowMs,
    };
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      this._tableId,
      getBaseRecordPermissionObjectId(this._baseModel.getUnitId(), this._tableId, this._recordId)
    );
  }

  // --------------------------------------------------------------------------
  // Attachment Helpers
  // --------------------------------------------------------------------------

  private _requireAttachmentField(fieldId: string): IBaseField {
    const tbl = this._baseModel.getTable(this._tableId);
    const fld = tbl?.fields[fieldId];
    if (!fld || fld.type !== 'attachment') {
      throw new Error(`[UniverBases] Field "${fieldId}" is not an Attachment field.`);
    }
    return fld;
  }

  getAttachments(fieldId: string): IBaseAttachment[] {
    this._requireAttachmentField(fieldId);
    const raw = this._getRawRecord()?.cells[fieldId];
    if (!Array.isArray(raw)) return [];
    return Tools.deepClone(raw as IBaseAttachment[]);
  }

  setAttachments(fieldId: string, attachments: readonly IBaseAttachment[]): boolean {
    this._requireAttachmentField(fieldId);
    const normalized = attachments.map((att) => ({
      ...Tools.deepClone(att),
      id: att.id || `att_${generateRandomId(5)}`,
      url: att.url ?? att.source,
      source: att.source ?? att.url,
    }));
    return this.setValue(fieldId, normalized);
  }

  deleteAttachments(fieldId: string, attachments: readonly IBaseAttachment[]): boolean {
    this._requireAttachmentField(fieldId);
    if (!attachments.length) return true;
    const current = this.getAttachments(fieldId);
    const removeIds = new Set(attachments.map((a) => a.id).filter(Boolean));
    const removeSources = new Set(
      attachments.map((a) => a.source ?? a.url).filter((s): s is string => Boolean(s))
    );
    const remaining = current.filter((att) => {
      if (att.id && removeIds.has(att.id)) return false;
      const src = att.source ?? att.url;
      if (src && removeSources.has(src)) return false;
      return true;
    });
    if (remaining.length === current.length) return true;
    return this.setValue(fieldId, remaining);
  }

  // --------------------------------------------------------------------------
  // RecordLink Helpers
  // --------------------------------------------------------------------------

  private _requireRecordLinkField(fieldId: string): { field: IBaseField; targetTable: IBaseTable } {
    const tbl = this._baseModel.getTable(this._tableId);
    const field = tbl?.fields[fieldId];
    if (!field || !isRelationalLinkField(field)) {
      throw new Error(`[UniverBases] Field "${fieldId}" is not a RecordLink field.`);
    }
    const targetTableId = getLinkTargetTableId(field);
    const targetTable = targetTableId ? this._baseModel.getTable(targetTableId) : undefined;
    if (!targetTable) {
      throw new Error(`[UniverBases] Target table for RecordLink field "${fieldId}" does not exist.`);
    }
    return { field, targetTable };
  }

  getLinkedRecordIds(fieldId: string): string[] {
    this._requireRecordLinkField(fieldId);
    return normalizeLinkIds(this._getRawRecord()?.cells[fieldId]);
  }

  setLinkedRecordIds(fieldId: string, recordIds: readonly string[]): boolean {
    const { field, targetTable } = this._requireRecordLinkField(fieldId);
    const deduped: string[] = [];
    for (const rid of recordIds) {
      if (!targetTable.records[rid]) {
        throw new Error(`[UniverBases] Linked target record "${rid}" does not exist.`);
      }
      if (!deduped.includes(rid)) deduped.push(rid);
    }
    if (!isAllowMultipleLink(field) && deduped.length > 1) {
      throw new Error(`[UniverBases] Single-link field "${fieldId}" cannot store multiple target records.`);
    }
    return this.setValue(fieldId, deduped);
  }

  addLinkedRecord(fieldId: string, recordId: string): boolean {
    const { field, targetTable } = this._requireRecordLinkField(fieldId);
    if (!targetTable.records[recordId]) {
      throw new Error(`[UniverBases] Linked target record "${recordId}" does not exist.`);
    }
    const current = normalizeLinkIds(this._getRawRecord()?.cells[fieldId]);
    if (!isAllowMultipleLink(field)) {
      if (current.length === 1 && current[0] === recordId) return true;
      return this.setValue(fieldId, [recordId]);
    }
    if (current.includes(recordId)) return true;
    return this.setValue(fieldId, [...current, recordId]);
  }

  removeLinkedRecord(fieldId: string, recordId: string): boolean {
    this._requireRecordLinkField(fieldId);
    const current = normalizeLinkIds(this._getRawRecord()?.cells[fieldId]);
    if (!current.includes(recordId)) return true;
    return this.setValue(
      fieldId,
      current.filter((id) => id !== recordId)
    );
  }

  // --------------------------------------------------------------------------
  // 5-Level Record Hierarchy
  // --------------------------------------------------------------------------

  private _ensureHierarchyFieldReadable(fieldId: string): { table: IBaseTable; materialized: boolean } {
    const table = this._baseModel.getTable(this._tableId);
    if (!table) {
      throw new Error(`[UniverBases] Table "${this._tableId}" not found.`);
    }
    const check = checkHierarchyFieldEligibility(table, fieldId, true);
    if (!check.valid) {
      throw new BaseHierarchyError(BaseHierarchyErrorCode.InvalidField, check.message);
    }
    return { table, materialized: Boolean(table.fields[fieldId]) };
  }

  addChild(
    fieldId: string,
    values?: Record<string, BaseCellValue>,
    fieldKey: BaseFieldKeyEnum = BaseFieldKeyEnum.Id,
    record?: Partial<Omit<IRecordSnapshot, 'id' | 'values'>>
  ): FBaseTableRecord {
    const { table } = this._ensureHierarchyFieldReadable(fieldId);
    if (!table.records[this._recordId]) {
      throw new BaseHierarchyError(
        BaseHierarchyErrorCode.MissingRecord,
        `Parent record "${this._recordId}" does not exist.`
      );
    }

    const mappedCells = mapValuesByFieldKey(table, values, fieldKey);
    mappedCells[fieldId] = [this._recordId];

    let createdId = '';
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      cells: mappedCells,
      orderKey: record?.orderKey,
      createdAt: record?.createdAt,
      updatedAt: record?.updatedAt,
      createdBy: record?.createdBy,
      updatedBy: record?.updatedBy,
      source: BaseEventSource.Facade,
      hierarchyChanges: [
        {
          recordId: '__pending__',
          fieldId,
          oldParentRecordId: null,
          parentRecordId: this._recordId,
        },
      ],
      onCreated: (rid: string) => {
        createdId = rid;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Child record creation was canceled or failed.`);
    }
    return new FBaseTableRecord(
      this._baseModel,
      this._commandService,
      this._tableId,
      createdId,
      this._tableFacade,
      this._baseFacade
    );
  }

  getParent(fieldId: string): FBaseTableRecord | null {
    const { table, materialized } = this._ensureHierarchyFieldReadable(fieldId);
    if (!materialized) return null;
    const parentId = getRecordParentIdFromCells(table.records[this._recordId], fieldId);
    if (!parentId || !table.records[parentId]) return null;
    return new FBaseTableRecord(
      this._baseModel,
      this._commandService,
      this._tableId,
      parentId,
      this._tableFacade,
      this._baseFacade
    );
  }

  setParent(fieldId: string, parentRecordId: string | null, orderKey?: string): boolean {
    const { table } = this._ensureHierarchyFieldReadable(fieldId);
    const oldParentId = getRecordParentIdFromCells(table.records[this._recordId], fieldId);
    return this._commandService.syncExecuteCommand(SetBaseRecordParentCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId,
      recordId: this._recordId,
      parentRecordId,
      orderKey,
      source: BaseEventSource.Facade,
      changes: [
        {
          recordId: this._recordId,
          fieldId,
          oldParentRecordId: oldParentId,
          parentRecordId,
        },
      ],
    });
  }

  getChildren(fieldId: string): FBaseTableRecord[] {
    const { table, materialized } = this._ensureHierarchyFieldReadable(fieldId);
    if (!materialized) return [];

    const childIds: string[] = [];
    for (const rid of table.recordOrder) {
      if (rid === this._recordId) continue;
      const pid = getRecordParentIdFromCells(table.records[rid], fieldId);
      if (pid === this._recordId) {
        childIds.push(rid);
      }
    }

    const orderIdx = new Map(table.recordOrder.map((rid, idx) => [rid, idx]));
    childIds.sort((a, b) => {
      const ka = table.records[a]?.orderKey;
      const kb = table.records[b]?.orderKey;
      if (ka !== undefined && kb !== undefined && ka !== kb) {
        return ka < kb ? -1 : 1;
      }
      if (ka !== undefined && kb === undefined) return -1;
      if (ka === undefined && kb !== undefined) return 1;
      return (orderIdx.get(a) ?? 0) - (orderIdx.get(b) ?? 0);
    });

    return childIds.map(
      (rid) =>
        new FBaseTableRecord(
          this._baseModel,
          this._commandService,
          this._tableId,
          rid,
          this._tableFacade,
          this._baseFacade
        )
    );
  }

  getAncestors(fieldId: string): FBaseTableRecord[] {
    const { table, materialized } = this._ensureHierarchyFieldReadable(fieldId);
    if (!materialized) return [];

    const ancestors: FBaseTableRecord[] = [];
    const visited = new Set<string>([this._recordId]);
    let cur = getRecordParentIdFromCells(table.records[this._recordId], fieldId);
    while (cur && table.records[cur] && !visited.has(cur)) {
      visited.add(cur);
      ancestors.push(
        new FBaseTableRecord(
          this._baseModel,
          this._commandService,
          this._tableId,
          cur,
          this._tableFacade,
          this._baseFacade
        )
      );
      cur = getRecordParentIdFromCells(table.records[cur], fieldId);
    }
    return ancestors;
  }

  getDescendants(fieldId: string): FBaseTableRecord[] {
    const { materialized } = this._ensureHierarchyFieldReadable(fieldId);
    if (!materialized) return [];

    const result: FBaseTableRecord[] = [];
    const visited = new Set<string>([this._recordId]);

    const walk = (rec: FBaseTableRecord) => {
      for (const child of rec.getChildren(fieldId)) {
        if (visited.has(child.getId())) continue;
        visited.add(child.getId());
        result.push(child);
        walk(child);
      }
    };
    walk(this);
    return result;
  }

  // --------------------------------------------------------------------------
  // Record Comments
  // --------------------------------------------------------------------------

  getComments(): IFacadeRecordThreadComment[] {
    const list = this._baseModel.getTable(this._tableId)?.recordComments?.[this._recordId] ?? [];
    return list.map(toHybridThreadComment);
  }

  async listCommentsAsync(): Promise<IFacadeRecordThreadComment[]> {
    return this.getComments();
  }

  async createCommentAsync(
    content: string | { dataStream?: string; text?: string; getData?: () => IDocumentData },
    options?: {
      author?: string;
      authorId?: string;
      personId?: string;
      mentions?: string[];
      commentId?: string;
      parentCommentId?: string;
    }
  ): Promise<IFacadeRecordThreadComment> {
    let text = '';
    if (typeof content === 'string') {
      text = content;
    } else if (typeof content.getData === 'function') {
      text = (content.getData().body?.dataStream ?? '').replace(/\r\n?$/g, '');
    } else {
      text = (content.text ?? content.dataStream ?? '').replace(/\r\n?$/g, '');
    }

    if (options?.parentCommentId) {
      const ok = this.replyComment(options.parentCommentId, text, {
        author: options.author ?? options.personId,
        authorId: options.authorId ?? options.personId,
      });
      if (!ok) {
        throw new Error(`[UniverBases] Failed to reply to comment "${options.parentCommentId}".`);
      }
      const updated = this.getComments().find((c) => c.id === options.parentCommentId);
      if (!updated) {
        throw new Error(`[UniverBases] Thread "${options.parentCommentId}" not found.`);
      }
      return updated;
    }

    const created = this.addComment(text, {
      author: options?.author ?? options?.personId,
      authorId: options?.authorId ?? options?.personId,
      mentions: options?.mentions,
      commentId: options?.commentId,
    });
    if (!created) {
      throw new Error(`[UniverBases] Failed to create comment on record "${this._recordId}".`);
    }
    return toHybridThreadComment(created);
  }

  addComment(
    text: string,
    options?: { author?: string; authorId?: string; mentions?: string[]; commentId?: string }
  ): IBaseRecordComment | null {
    let created: IBaseRecordComment | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommentCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      text,
      author: options?.author,
      authorId: options?.authorId,
      mentions: options?.mentions,
      commentId: options?.commentId,
      onCreated: (c: IBaseRecordComment) => {
        created = c;
      },
    });
    return ok ? created : null;
  }

  replyComment(
    commentId: string,
    text: string,
    options?: { author?: string; authorId?: string; replyId?: string }
  ): boolean {
    return this._commandService.syncExecuteCommand(ReplyBaseRecordCommentCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      commentId,
      text,
      author: options?.author,
      authorId: options?.authorId,
      replyId: options?.replyId,
    });
  }

  resolveComment(commentId: string, resolved?: boolean): boolean {
    return this._commandService.syncExecuteCommand(ResolveBaseRecordCommentCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      commentId,
      resolved,
    });
  }

  deleteComment(commentId: string, replyId?: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseRecordCommentCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      commentId,
      replyId,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordIds: [this._recordId],
    });
  }

  toJSON(): IBaseRecord | undefined {
    const r = this._getRawRecord();
    return r ? Tools.deepClone(r) : undefined;
  }
}

export const FBaseRecord = FBaseTableRecord;
export type FBaseRecord = FBaseTableRecord;

// ============================================================================
// 4. FBaseTableView & FBasePivotView
// ============================================================================

export class FBaseTableView extends FCoreBase {
  constructor(
    protected readonly _baseModel: BaseUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _tableId: string,
    protected readonly _viewId: string,
    protected readonly _tableFacade?: FBaseTable,
    protected readonly _baseFacade?: FBase
  ) {
    super();
  }

  protected _getRawView(): IBaseView | undefined {
    return this._baseModel.getTable(this._tableId)?.views[this._viewId];
  }

  getId(): string {
    return this._viewId;
  }

  getTableId(): string {
    return this._tableId;
  }

  getName(): string {
    return this._getRawView()?.name ?? '';
  }

  setName(name: string): boolean {
    return this.update({ name });
  }

  getType(): BaseViewType {
    return this._getRawView()?.type ?? 'grid';
  }

  activate(): boolean {
    return this._commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewId: this._viewId,
    });
  }

  getFilter(): IFilterConfig | null {
    const vw = this._getRawView();
    if (!vw) return null;
    if (vw.filter) return Tools.deepClone(vw.filter);
    if (vw.filters && vw.filters.length > 0) {
      return {
        conjunction: vw.filterConjunction ?? 'and',
        conditions: Tools.deepClone(vw.filters),
      };
    }
    return null;
  }

  setFilter(filter: IFilterConfig | null): boolean {
    if (!filter) {
      return this.update({
        filter: null,
        filters: [],
      });
    }
    const conjunction: BaseFilterConjunction = filter.conjunction ?? 'and';
    const normalizedRules: IBaseFilterRule[] = (filter.conditions ?? []).map((c, idx) => ({
      id: c.id || `flt_${idx}_${generateRandomId(4)}`,
      fieldId: c.fieldId,
      operator: c.operator,
      value: c.operand !== undefined ? c.operand : c.value,
      operand: c.operand !== undefined ? c.operand : c.value,
    }));
    return this.update({
      filter: {
        conjunction,
        conditions: normalizedRules,
      },
      filterConjunction: conjunction,
      filters: normalizedRules,
    });
  }

  getFilters(): IBaseFilterRule[] {
    const flt = this.getFilter();
    if (!flt) return [];
    return (flt.conditions ?? []).map((c, idx) => ({
      id: c.id || `flt_${idx}`,
      fieldId: c.fieldId,
      operator: c.operator,
      value: c.operand !== undefined ? c.operand : c.value,
      operand: c.operand,
    }));
  }

  setFilters(filters: IBaseFilterRule[], conjunction?: BaseFilterConjunction): boolean {
    const resolvedConj = conjunction ?? this._getRawView()?.filterConjunction ?? 'and';
    return this.setFilter({
      conjunction: resolvedConj,
      conditions: filters,
    });
  }

  getSort(): ISortConfig[] {
    const vw = this._getRawView();
    return Tools.deepClone(vw?.sort ?? vw?.sorts ?? []);
  }

  setSort(sort: ISortConfig[]): boolean {
    const cloned = Tools.deepClone(sort ?? []);
    const legacySorts: IBaseSortRule[] = cloned.map((s, idx) => ({
      id: s.id || `srt_${idx}_${generateRandomId(4)}`,
      fieldId: s.fieldId,
      direction: s.direction,
    }));
    return this.update({ sort: cloned, sorts: legacySorts });
  }

  getSorts(): IBaseSortRule[] {
    return this.getSort().map((s, idx) => ({
      id: s.id || `srt_${idx}`,
      fieldId: s.fieldId,
      direction: s.direction,
    }));
  }

  setSorts(sorts: IBaseSortRule[]): boolean {
    return this.setSort(sorts);
  }

  getGroup(): IGroupConfig[] {
    const vw = this._getRawView();
    return Tools.deepClone(vw?.group ?? vw?.groups ?? []);
  }

  setGroup(group: IGroupConfig[]): boolean {
    const cloned = Tools.deepClone(group ?? []);
    return this.update({ group: cloned, groups: cloned });
  }

  getGroups(): IBaseGroupRule[] {
    return this.getGroup();
  }

  setGroups(groups: IBaseGroupRule[]): boolean {
    return this.setGroup(groups);
  }

  setFieldVisible(fieldId: string, visible: boolean): boolean {
    const vw = this._getRawView();
    if (!vw) return false;
    const nextSettings: Record<string, IViewFieldSetting> = Tools.deepClone(
      vw.fieldSettings ?? {}
    );
    nextSettings[fieldId] = {
      ...(nextSettings[fieldId] ?? {}),
      hidden: !visible,
      visible,
    };
    const hiddenSet = new Set(vw.hiddenFieldIds ?? []);
    if (visible) {
      hiddenSet.delete(fieldId);
    } else {
      hiddenSet.add(fieldId);
    }
    return this.update({
      fieldSettings: nextSettings,
      hiddenFieldIds: Array.from(hiddenSet),
    });
  }

  setFieldWidth(fieldId: string, width: number): boolean {
    const vw = this._getRawView();
    if (!vw) return false;
    const clamped = Math.max(40, Math.round(width));
    const nextSettings: Record<string, IViewFieldSetting> = Tools.deepClone(
      vw.fieldSettings ?? {}
    );
    nextSettings[fieldId] = {
      ...(nextSettings[fieldId] ?? {}),
      width: clamped,
    };
    return this.update({ fieldSettings: nextSettings });
  }

  getFieldSettings(): Record<string, IViewFieldSetting>;
  getFieldSettings(fieldId: string): IViewFieldSetting | undefined;
  getFieldSettings(
    fieldId?: string
  ): IViewFieldSetting | Record<string, IViewFieldSetting> | undefined {
    const vw = this._getRawView();
    const tbl = this._baseModel.getTable(this._tableId);
    if (!vw || !tbl) return fieldId ? undefined : {};

    const buildOne = (fid: string): IViewFieldSetting | undefined => {
      const fld = tbl.fields[fid];
      if (!fld && !vw.fieldSettings?.[fid]) return undefined;
      const explicit = vw.fieldSettings?.[fid];
      const hiddenByList = (vw.hiddenFieldIds ?? []).includes(fid);
      const isHidden =
        explicit?.hidden ?? (explicit?.visible !== undefined ? !explicit.visible : hiddenByList || Boolean(fld?.hidden));
      return {
        hidden: isHidden,
        visible: !isHidden,
        width: explicit?.width ?? fld?.width ?? 150,
      };
    };

    if (fieldId !== undefined) {
      return buildOne(fieldId);
    }

    const all: Record<string, IViewFieldSetting> = {};
    for (const fid of tbl.fieldOrder) {
      const s = buildOne(fid);
      if (s) all[fid] = s;
    }
    return all;
  }

  getConfig<T = Record<string, unknown>>(): T {
    const vw = this._getRawView();
    return Tools.deepClone((vw?.config ?? {}) as T);
  }

  updateConfig(patch: Record<string, unknown>): boolean {
    const vw = this._getRawView();
    if (!vw) return false;
    const nextCfg: Record<string, unknown> = {
      ...(vw.config ? Tools.deepClone(vw.config as Record<string, unknown>) : {}),
      ...Tools.deepClone(patch),
    };
    const extraViewPatch: Partial<IBaseView> = {};
    if (vw.type === 'kanban' && typeof nextCfg.groupFieldId === 'string') {
      extraViewPatch.kanbanGroupFieldId = nextCfg.groupFieldId;
    }
    if (vw.type === 'calendar' && typeof nextCfg.startDateFieldId === 'string') {
      extraViewPatch.calendarDateFieldId = nextCfg.startDateFieldId;
    }
    if (vw.type === 'gantt' || vw.type === 'timeline') {
      if (typeof nextCfg.startDateFieldId === 'string') {
        extraViewPatch.ganttStartDateFieldId = nextCfg.startDateFieldId;
      }
      if (typeof nextCfg.endDateFieldId === 'string') {
        extraViewPatch.ganttEndDateFieldId = nextCfg.endDateFieldId;
      }
      if (typeof nextCfg.progressFieldId === 'string') {
        extraViewPatch.ganttProgressFieldId = nextCfg.progressFieldId;
      }
      if (typeof nextCfg.dependencyFieldId === 'string') {
        extraViewPatch.ganttDependencyFieldId = nextCfg.dependencyFieldId;
      }
    }
    return this.update({
      ...extraViewPatch,
      config: nextCfg,
    });
  }

  getConditionalColorRules(): IBaseConditionalColorRule[] {
    const vw = this._getRawView();
    if (!vw) return [];
    const cfgRules = (
      vw.config as { conditionalColorRules?: IBaseConditionalColorRule[] } | undefined
    )?.conditionalColorRules;
    return Tools.deepClone(cfgRules ?? vw.colorRules ?? []);
  }

  setConditionalColorRules(rules: IBaseConditionalColorRule[]): boolean {
    const vw = this._getRawView();
    if (!vw) return false;
    const normalized = rules.map((r) => ({
      ...Tools.deepClone(r),
      id: r.id || `clr_${generateRandomId(5)}`,
      value: r.operand !== undefined ? r.operand : r.value,
    }));
    const nextConfig: Record<string, unknown> = {
      ...(vw.config ? Tools.deepClone(vw.config as Record<string, unknown>) : {}),
      conditionalColoring: { rules: normalized },
      conditionalColorRules: normalized,
    };
    return this.update({
      colorRules: normalized,
      config: nextConfig,
    });
  }

  addConditionalColorRule(
    rule: Omit<IBaseConditionalColorRule, 'id'> & { id?: string }
  ): string {
    const ruleId = rule.id || `clr_${generateRandomId(5)}`;
    const current = this.getConditionalColorRules();
    current.push({
      ...Tools.deepClone(rule),
      id: ruleId,
      value: rule.operand !== undefined ? rule.operand : rule.value,
    });
    this.setConditionalColorRules(current);
    return ruleId;
  }

  deleteConditionalColorRule(ruleId: string): boolean {
    const current = this.getConditionalColorRules();
    const filtered = current.filter((r) => r.id !== ruleId);
    if (filtered.length === current.length) return false;
    return this.setConditionalColorRules(filtered);
  }

  clearConditionalColorRules(): boolean {
    return this.setConditionalColorRules([]);
  }

  getVisibleFields(): FBaseTableField[] {
    const q = this.query();
    return q.visibleFields.map(
      (f) => new FBaseTableField(this._baseModel, this._commandService, this._tableId, f.id)
    );
  }

  getProjection(): IBaseViewProjection {
    const q = this.query();
    return {
      viewId: this._viewId,
      tableId: this._tableId,
      visibleFieldIds: q.visibleFields.map((f) => f.id),
      rowRecordIds: q.rows.map((r) => r.recordId),
      rows: q.rows,
      groups: q.groups,
      totalRecordCount: q.totalRecordCount,
      filteredRecordCount: q.filteredRecordCount,
    };
  }

  getView(): IViewSnapshot {
    const vw = this._getRawView();
    if (!vw) {
      throw new Error(`[UniverBases] View "${this._viewId}" not found.`);
    }
    return Tools.deepClone(vw);
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      this._tableId,
      getBaseViewPermissionObjectId(this._baseModel.getUnitId(), this._tableId, this._viewId)
    );
  }

  move(position: { beforeViewId?: string; afterViewId?: string } | number): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl || !tbl.views[this._viewId]) return false;
    const nextOrder = moveItemInOrder(
      tbl.viewOrder,
      this._viewId,
      typeof position === 'number'
        ? position
        : { beforeId: position.beforeViewId, afterId: position.afterViewId }
    );
    return this._commandService.syncExecuteCommand(ReorderBaseViewsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewOrder: nextOrder,
    });
  }

  moveField(
    fieldId: string,
    position: { beforeFieldId?: string; afterFieldId?: string } | number
  ): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    const vw = this._getRawView();
    if (!tbl || !vw || !tbl.fields[fieldId]) return false;
    const baseOrder = vw.fieldOrder?.length ? [...vw.fieldOrder] : [...tbl.fieldOrder];
    const nextOrder = moveItemInOrder(
      baseOrder,
      fieldId,
      typeof position === 'number'
        ? position
        : { beforeId: position.beforeFieldId, afterId: position.afterFieldId }
    );
    return this.update({ fieldOrder: nextOrder });
  }

  query(overrides?: IBaseViewQueryOverrides): IBaseViewQueryResult {
    return this._baseModel.queryView(this._tableId, this._viewId, overrides);
  }

  update(patch: Partial<Omit<IBaseView, 'id'>>): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewId: this._viewId,
      patch,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewId: this._viewId,
    });
  }

  asPivotView(): FBasePivotView | null {
    if (this.getType() !== 'pivot') return null;
    return new FBasePivotView(
      this._baseModel,
      this._commandService,
      this._tableId,
      this._viewId,
      this._tableFacade,
      this._baseFacade
    );
  }

  toJSON(): IBaseView | undefined {
    const v = this._getRawView();
    return v ? Tools.deepClone(v) : undefined;
  }
}

export const FBaseView = FBaseTableView;
export type FBaseView = FBaseTableView;

function attachNonEnumerablePromiseMethods<T extends object>(plain: T): T & Promise<T> {
  const hybrid = Object.assign({}, plain) as T & Promise<T>;
  let cachedPromise: Promise<T> | null = null;
  const getPromise = () => {
    if (!cachedPromise) {
      cachedPromise = Promise.resolve(plain);
    }
    return cachedPromise;
  };
  Object.defineProperties(hybrid, {
    then: {
      value: <TResult1 = T, TResult2 = never>(
        onfulfilled?: ((value: T) => TResult1 | PromiseLike<TResult1>) | null,
        onrejected?: ((reason: unknown) => TResult2 | PromiseLike<TResult2>) | null
      ) => getPromise().then(onfulfilled, onrejected),
      enumerable: false,
      configurable: true,
    },
    catch: {
      value: <TResult = never>(
        onrejected?: ((reason: unknown) => TResult | PromiseLike<TResult>) | null
      ) => getPromise().catch(onrejected),
      enumerable: false,
      configurable: true,
    },
    finally: {
      value: (onfinally?: (() => void) | null) => getPromise().finally(onfinally),
      enumerable: false,
      configurable: true,
    },
  });
  return hybrid;
}

function normalizePivotAreaDimension(
  dimension: BasePivotFieldAreaInput
): 'row' | 'column' | 'value' | 'filter' {
  if (typeof dimension === 'number') {
    if (dimension === 1) return 'row';
    if (dimension === 2) return 'column';
    if (dimension === 3) return 'value';
    return 'filter';
  }
  const lower = String(dimension).toLowerCase();
  if (lower === 'row') return 'row';
  if (lower === 'column' || lower === 'col') return 'column';
  if (lower === 'filter' || lower === 'page') return 'filter';
  return 'value';
}

export class FBasePivotView extends FBaseTableView {
  override getConfig<T = IBasePivotViewConfig>(): T {
    return this.getPivotConfig() as unknown as T;
  }

  setConfig(config: Partial<IBasePivotViewConfig>): boolean {
    return this.updateConfig(config);
  }

  override updateConfig(patch: Partial<IBasePivotViewConfig> & Record<string, unknown>): boolean {
    return this.setPivotConfig(patch);
  }

  getPivotConfig(): IBasePivotViewConfig {
    const tbl = this._baseModel.getTable(this._tableId);
    const vw = this._getRawView();
    if (!tbl) {
      return {
        rowFieldIds: [],
        columnFieldIds: [],
        valueSpecs: [{ aggregation: 'count', showValuesAs: 'normal' }],
        displayMode: 'chart-and-table',
        chartType: 'column',
        showGrandTotals: true,
        chart: { type: 'column' },
      };
    }
    return normalizeBasePivotConfig(
      tbl,
      (vw?.config as Partial<IBasePivotViewConfig> | undefined) ?? vw?.pivotConfig
    );
  }

  setPivotConfig(config: Partial<IBasePivotViewConfig>): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    const current = this.getPivotConfig();
    const rawMerged: Partial<IBasePivotViewConfig> = {
      ...current,
      ...Tools.deepClone(config),
    };
    if (config.chart && typeof config.chart === 'object' && !config.chartType) {
      const ct = config.chart.type;
      if (
        ct === 'column' ||
        ct === 'bar' ||
        ct === 'line' ||
        ct === 'pie' ||
        ct === 'doughnut' ||
        ct === 'funnel'
      ) {
        rawMerged.chartType = ct;
      } else if (ct === 'donut') {
        rawMerged.chartType = 'doughnut';
      }
    }
    const merged: IBasePivotViewConfig = tbl
      ? normalizeBasePivotConfig(tbl, rawMerged)
      : (rawMerged as IBasePivotViewConfig);
    return this.update({
      pivotConfig: merged,
      config: merged,
    });
  }

  setRowFields(rowFieldIds: string[]): boolean {
    return this.setPivotConfig({ rowFieldIds });
  }

  setColumnFields(columnFieldIds: string[]): boolean {
    return this.setPivotConfig({ columnFieldIds });
  }

  setValueSpecs(valueSpecs: IBasePivotValueSpec[]): boolean {
    return this.setPivotConfig({ valueSpecs });
  }

  getDisplayMode(): BasePivotDisplayMode {
    return this.getPivotConfig().displayMode;
  }

  setDisplayMode(displayMode: BasePivotDisplayMode): boolean {
    return this.setPivotConfig({ displayMode });
  }

  getChartConfig(): IBasePivotChartConfig {
    const cfg = this.getPivotConfig();
    return Tools.deepClone(cfg.chart ?? { type: cfg.chartType ?? 'column' });
  }

  setChartConfig(chartConfig: Partial<IBasePivotChartConfig>): boolean {
    const current = this.getPivotConfig();
    const mergedChart: IBasePivotChartConfig = {
      ...(current.chart ?? { type: current.chartType ?? 'column' }),
      ...Tools.deepClone(chartConfig),
    };
    return this.setPivotConfig({ chart: mergedChart });
  }

  setChartType(chartType: BasePivotChartType): boolean {
    const current = this.getPivotConfig();
    return this.setPivotConfig({
      chartType,
      chart: { ...(current.chart ?? {}), type: chartType },
    });
  }

  setShowGrandTotals(showGrandTotals: boolean): boolean {
    return this.setPivotConfig({ showGrandTotals });
  }

  private _computeSync(
    filters?: Array<IFilterConfig | null> | IFilterConfig | IBaseFilterRule[]
  ): IBasePivotComputedResult {
    let queryOverrides: IBaseViewQueryOverrides | undefined;
    if (Array.isArray(filters)) {
      const nonNull = filters.filter((item): item is IFilterConfig | IBaseFilterRule =>
        Boolean(item)
      );
      if (nonNull.length > 0) {
        const isFilterConfigArray = nonNull.some(
          (item) => 'conditions' in item || 'conjunction' in item || 'filters' in item
        );
        if (isFilterConfigArray) {
          const combinedRules: IBaseFilterRule[] = [];
          let conjunction: BaseFilterConjunction = 'and';
          nonNull.forEach((cfg, cfgIdx) => {
            const fc = cfg as IFilterConfig;
            if (fc.conjunction) conjunction = fc.conjunction;
            const conds = fc.conditions ?? fc.filters ?? [];
            conds.forEach((c, cIdx) => {
              combinedRules.push({
                id: c.id || `pflt_${cfgIdx}_${cIdx}`,
                fieldId: c.fieldId,
                operator: c.operator,
                value: c.operand !== undefined ? c.operand : c.value,
                operand: c.operand,
              });
            });
          });
          queryOverrides = {
            filterConjunction: conjunction,
            filters: combinedRules,
          };
        } else {
          queryOverrides = { filters: nonNull as IBaseFilterRule[] };
        }
      }
    } else if (filters && Array.isArray(filters.conditions)) {
      queryOverrides = {
        filterConjunction: filters.conjunction ?? 'and',
        filters: filters.conditions.map((c, idx) => ({
          id: c.id || `pflt_${idx}`,
          fieldId: c.fieldId,
          operator: c.operator,
          value: c.operand !== undefined ? c.operand : c.value,
          operand: c.operand,
        })),
      };
    }
    return computeBasePivotView(this._baseModel.getSnapshot(), this._tableId, this._viewId, {
      queryOverrides,
    });
  }

  calculate(
    filters?: Array<IFilterConfig | null> | IFilterConfig | IBaseFilterRule[]
  ): IBasePivotComputedResult & Promise<IBasePivotComputedResult> {
    const plain = this._computeSync(filters);
    return attachNonEnumerablePromiseMethods(plain);
  }

  compute(): IBasePivotComputedResult {
    return this._computeSync();
  }

  renderChartSvg(chartType?: BasePivotChartType): string {
    const computed = this.compute();
    return renderBasePivotChartSvg(computed, chartType ?? computed.config.chartType);
  }

  drillDownCell(rowKey: string, colKey: string): FBaseTableRecord[] {
    const computed = this.compute();
    const cell = computed.cellsByKey[`${rowKey}::${colKey}`];
    if (!cell) return [];
    return cell.recordIds.map(
      (rid) =>
        new FBaseTableRecord(
          this._baseModel,
          this._commandService,
          this._tableId,
          rid,
          this._tableFacade,
          this._baseFacade
        )
    );
  }

  getPivotTable(): IDetachedBasePivotTableBuilder {
    const draft = Tools.deepClone(this.getPivotConfig());
    const builder: IDetachedBasePivotTableBuilder = {
      addField(sourceId, dimension, options) {
        const area = normalizePivotAreaDimension(dimension);
        if (area === 'row') {
          if (!draft.rowFieldIds.includes(sourceId)) draft.rowFieldIds.push(sourceId);
        } else if (area === 'column') {
          if (!draft.columnFieldIds.includes(sourceId)) draft.columnFieldIds.push(sourceId);
        } else if (area === 'value') {
          draft.valueSpecs.push({
            fieldId: sourceId,
            aggregation: options?.aggregation ?? 'sum',
            label: options?.label,
            showValuesAs: 'normal',
          });
        }
        return builder;
      },
      addFieldWithSourceId(sourceId, dimension, options) {
        return builder.addField(sourceId, dimension, options);
      },
      setChartType(chartType) {
        draft.chartType = chartType;
        draft.chart = { ...(draft.chart ?? {}), type: chartType };
        return builder;
      },
      setDisplayMode(displayMode) {
        draft.displayMode = displayMode;
        return builder;
      },
      toJSON() {
        return Tools.deepClone(draft);
      },
    };
    return builder;
  }

  getSnapshot(): IBasePivotViewSnapshot {
    const vw = this._getRawView();
    if (!vw || vw.type !== 'pivot') {
      throw new Error(
        `[UniverBases] Pivot View "${this._viewId}" not found or has changed to another view type.`
      );
    }
    const cfg = this.getPivotConfig();
    return {
      ...Tools.deepClone(vw),
      config: cfg,
      pivotConfig: cfg,
    };
  }
}

// ============================================================================
// 5. FBaseTableRange & FBaseTable
// ============================================================================

function unwrapRangeInputCell(cell: unknown): BaseCellValue {
  if (
    cell &&
    typeof cell === 'object' &&
    !Array.isArray(cell) &&
    'v' in cell &&
    !('url' in cell) &&
    !('id' in cell)
  ) {
    return (cell as { v?: BaseCellValue }).v ?? null;
  }
  return cell as BaseCellValue;
}

export class FBaseTableRange extends FCoreBase {
  private readonly _startRow: number;
  private readonly _startCol: number;
  private readonly _numRows: number;
  private readonly _numCols: number;

  constructor(
    private readonly _table: FBaseTable,
    startRow: number,
    startCol: number,
    numRows: number = 1,
    numCols: number = 1
  ) {
    super();
    this._startRow = Math.max(0, Math.trunc(startRow));
    this._startCol = Math.max(0, Math.trunc(startCol));
    this._numRows = Math.max(0, Math.trunc(numRows));
    this._numCols = Math.max(0, Math.trunc(numCols));
  }

  getBaseId(): string {
    return this._table.getBase().getUnitId();
  }

  getTableId(): string {
    return this._table.getId();
  }

  getTable(): FBaseTable {
    return this._table;
  }

  getRow(): number {
    return this._startRow;
  }

  getRowIndex(): number {
    return this._startRow;
  }

  getColumn(): number {
    return this._startCol;
  }

  getColumnIndex(): number {
    return this._startCol;
  }

  getNumRows(): number {
    return this._numRows;
  }

  getNumColumns(): number {
    return this._numCols;
  }

  getRange(): { startRow: number; endRow: number; startColumn: number; endColumn: number } {
    return {
      startRow: this._startRow,
      endRow: Math.max(this._startRow, this._startRow + this._numRows - 1),
      startColumn: this._startCol,
      endColumn: Math.max(this._startCol, this._startCol + this._numCols - 1),
    };
  }

  private _getOrderedRecordsSlice(): FBaseTableRecord[] {
    if (this._numRows <= 0) return [];
    return this._table.getRecords().slice(this._startRow, this._startRow + this._numRows);
  }

  private _getOrderedFieldsSlice(): FBaseTableField[] {
    if (this._numCols <= 0) return [];
    return this._table.getFields().slice(this._startCol, this._startCol + this._numCols);
  }

  getRecordIds(): string[] {
    return this._getOrderedRecordsSlice().map((rec) => rec.getId());
  }

  getFieldIds(): string[] {
    return this._getOrderedFieldsSlice().map((fld) => fld.getId());
  }

  getValue(): BaseCellValue {
    const vals = this.getValues();
    return vals[0]?.[0] ?? null;
  }

  getValues(): BaseCellValue[][] {
    const records = this._getOrderedRecordsSlice();
    const fields = this._getOrderedFieldsSlice();
    return records.map((rec) =>
      fields.map((fld) => {
        const val = rec.getValue(fld.getId());
        return val === undefined ? null : val;
      })
    );
  }

  setValue(value: BaseCellValue | { v?: BaseCellValue }): boolean {
    const records = this._getOrderedRecordsSlice();
    const fields = this._getOrderedFieldsSlice();
    if (records.length === 0 || fields.length === 0) return false;
    const unwrapped = unwrapRangeInputCell(value);
    const matrix: BaseCellValue[][] = Array.from({ length: records.length }, () =>
      Array.from({ length: fields.length }, () => Tools.deepClone(unwrapped))
    );
    return this.setValues(matrix);
  }

  setValues(matrix: Array<Array<BaseCellValue | { v?: BaseCellValue }>>): boolean {
    if (!Array.isArray(matrix) || matrix.length === 0) return false;

    const allRecords = this._table.getRecords();
    const allFields = this._table.getFields();

    if (
      matrix.length > this._numRows ||
      this._startRow + matrix.length > allRecords.length
    ) {
      throw new RangeError(
        `[UniverBases] Range row dimensions exceeded: matrix has ${matrix.length} rows for range (${this._numRows} rows, table has ${allRecords.length} records).`
      );
    }
    for (let r = 0; r < matrix.length; r++) {
      const rowValues = matrix[r];
      if (!Array.isArray(rowValues)) continue;
      if (
        rowValues.length > this._numCols ||
        this._startCol + rowValues.length > allFields.length
      ) {
        throw new RangeError(
          `[UniverBases] Range column dimensions exceeded at row ${r}: ${rowValues.length} columns for range (${this._numCols} columns, table has ${allFields.length} fields).`
        );
      }
    }

    const records = this._getOrderedRecordsSlice();
    const fields = this._getOrderedFieldsSlice();
    if (records.length === 0 || fields.length === 0) return false;

    const rowLimit = Math.min(records.length, matrix.length);
    let updatedAny = false;

    for (let r = 0; r < rowLimit; r++) {
      const rowValues = matrix[r];
      if (!Array.isArray(rowValues)) continue;
      const colLimit = Math.min(fields.length, rowValues.length);
      if (colLimit <= 0) continue;

      const cells: Record<string, BaseCellValue> = {};
      for (let c = 0; c < colLimit; c++) {
        cells[fields[c].getId()] = unwrapRangeInputCell(rowValues[c]);
      }

      if (this._table.__executeUpdateRecord(records[r].getId(), cells)) {
        updatedAny = true;
      }
    }

    return updatedAny;
  }

  offset(
    rowOffset: number,
    colOffset: number,
    numRows: number = this._numRows,
    numCols: number = this._numCols
  ): FBaseTableRange {
    const nextRow = this._startRow + Math.trunc(rowOffset);
    const nextCol = this._startCol + Math.trunc(colOffset);
    const nextNumRows = Math.trunc(numRows);
    const nextNumCols = Math.trunc(numCols);
    if (nextRow < 0 || nextCol < 0 || nextNumRows <= 0 || nextNumCols <= 0) {
      throw new RangeError(
        `[UniverBases] Invalid offset range: (${nextRow}, ${nextCol}, ${nextNumRows}, ${nextNumCols}).`
      );
    }
    return new FBaseTableRange(this._table, nextRow, nextCol, nextNumRows, nextNumCols);
  }

  clear(): boolean {
    const records = this._getOrderedRecordsSlice();
    const fields = this._getOrderedFieldsSlice();
    if (records.length === 0 || fields.length === 0) return false;
    const nullMatrix: BaseCellValue[][] = Array.from({ length: records.length }, () =>
      Array.from({ length: fields.length }, () => null)
    );
    return this.setValues(nullMatrix);
  }
}

export const FBaseRange = FBaseTableRange;
export type FBaseRange = FBaseTableRange;

export interface IAddBaseTableFieldOptions {
  id?: string;
  fieldId?: string;
  fieldKey?: BaseFieldKeyEnum;
  index?: number;
  width?: number;
  required?: boolean;
  readonly?: boolean;
  system?: boolean;
  hidden?: boolean;
  defaultValue?: BaseCellValue;
  description?: string;
  config?: IBaseFieldConfig;
  field?: Partial<Omit<IFieldSnapshot, 'id' | 'name' | 'type'>> & { id?: string };
  externalReferences?: IBaseFormulaExternalReference[];
  createSymmetric?: boolean;
  symmetricFieldName?: string;
}

export class FBaseTable extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string,
    private readonly _baseFacade?: FBase
  ) {
    super();
  }

  getBaseFacade(): FBase {
    if (this._baseFacade) return this._baseFacade;
    return resolveOwningBaseFacade(this._baseModel, this._commandService);
  }

  private _getRawTable(): IBaseTable | undefined {
    return this._baseModel.getTable(this._tableId);
  }

  // Live snapshot getters for 100% backwards-compatibility with callers inspecting IBaseTable properties
  get id(): string {
    return this._tableId;
  }

  get name(): string {
    return this._getRawTable()?.name ?? '';
  }

  get formulaName(): string {
    return this.getFormulaName();
  }

  get description(): string | undefined {
    return this._getRawTable()?.description;
  }

  get icon(): string | undefined {
    return this._getRawTable()?.icon;
  }

  get primaryFieldId(): string {
    return this._getRawTable()?.primaryFieldId ?? '';
  }

  get hierarchyFieldId(): string | null | undefined {
    return this._getRawTable()?.hierarchyFieldId;
  }

  get fieldOrder(): string[] {
    return [...(this._getRawTable()?.fieldOrder ?? [])];
  }

  get fields(): Record<string, IBaseField> {
    return Tools.deepClone(this._getRawTable()?.fields ?? {});
  }

  get recordOrder(): string[] {
    return [...(this._getRawTable()?.recordOrder ?? [])];
  }

  get records(): Record<string, IBaseRecord> {
    return Tools.deepClone(this._getRawTable()?.records ?? {});
  }

  get viewOrder(): string[] {
    return [...(this._getRawTable()?.viewOrder ?? [])];
  }

  get views(): Record<string, IBaseView> {
    return Tools.deepClone(this._getRawTable()?.views ?? {});
  }

  get activeViewId(): string {
    return this._getRawTable()?.activeViewId ?? '';
  }

  get recordComments(): Record<string, IBaseRecordComment[]> | undefined {
    const rc = this._getRawTable()?.recordComments;
    return rc ? Tools.deepClone(rc) : undefined;
  }

  get nextAutoNumber(): number | undefined {
    return this._getRawTable()?.nextAutoNumber;
  }

  get detailLayout(): IBaseDetailLayout | undefined {
    const dl = this._getRawTable()?.detailLayout;
    return dl ? Tools.deepClone(dl) : undefined;
  }

  private _wrapView(view: IBaseView): FBaseTableView | FBasePivotView {
    if (view.type === 'pivot') {
      return new FBasePivotView(
        this._baseModel,
        this._commandService,
        this._tableId,
        view.id,
        this,
        this._baseFacade
      );
    }
    return new FBaseTableView(
      this._baseModel,
      this._commandService,
      this._tableId,
      view.id,
      this,
      this._baseFacade
    );
  }

  getId(): string {
    return this._tableId;
  }

  getName(): string {
    return this._getRawTable()?.name ?? '';
  }

  setName(name: string): boolean {
    const otherNames = this._baseModel
      .getTables()
      .filter((t) => t.id !== this._tableId)
      .map((t) => t.name);
    assertValidBaseTableName(name, otherNames);
    return this._commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      patch: { name: name.trim() },
    });
  }

  getFormulaName(): string {
    const tbl = this._getRawTable();
    if (!tbl) return '';
    return resolveTableFormulaName(tbl);
  }

  getDescription(): string | undefined {
    return this._getRawTable()?.description;
  }

  setDescription(description: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      patch: { description },
    });
  }

  activate(viewId?: string): boolean {
    return this._commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewId,
    });
  }

  getFields(): FBaseTableField[] {
    const tbl = this._getRawTable();
    if (!tbl) return [];
    return tbl.fieldOrder
      .filter((fid) => Boolean(tbl.fields[fid]))
      .map((fid) => new FBaseTableField(this._baseModel, this._commandService, this._tableId, fid));
  }

  getFieldById(fieldId: string): FBaseTableField | null {
    const tbl = this._getRawTable();
    if (!tbl?.fields[fieldId]) return null;
    return new FBaseTableField(this._baseModel, this._commandService, this._tableId, fieldId);
  }

  getFieldByName(name: string): FBaseTableField | null {
    const tbl = this._getRawTable();
    if (!tbl) return null;
    const found = Object.values(tbl.fields).find((f) => f.name === name);
    if (!found) return null;
    return new FBaseTableField(this._baseModel, this._commandService, this._tableId, found.id);
  }

  getPrimaryFieldId(): string {
    return this._getRawTable()?.primaryFieldId ?? '';
  }

  getPrimaryField(): FBaseTableField {
    const tbl = this._getRawTable();
    const fid = tbl?.primaryFieldId ?? tbl?.fieldOrder[0] ?? '';
    return new FBaseTableField(this._baseModel, this._commandService, this._tableId, fid);
  }

  addField(
    name: string,
    type: BaseFieldType,
    options?: IAddBaseTableFieldOptions
  ): FBaseTableField;
  addField(params: {
    fieldId?: string;
    fieldKey?: BaseFieldKeyEnum;
    name: string;
    type: BaseFieldType;
    width?: number;
    required?: boolean;
    readonly?: boolean;
    system?: boolean;
    defaultValue?: BaseCellValue;
    description?: string;
    config?: IBaseFieldConfig;
    externalReferences?: IBaseFormulaExternalReference[];
    createSymmetric?: boolean;
    symmetricFieldName?: string;
    index?: number;
  }): FBaseTableField | null;
  addField(
    nameOrParams:
      | string
      | {
          fieldId?: string;
          fieldKey?: BaseFieldKeyEnum;
          name: string;
          type: BaseFieldType;
          width?: number;
          required?: boolean;
          readonly?: boolean;
          system?: boolean;
          defaultValue?: BaseCellValue;
          description?: string;
          config?: IBaseFieldConfig;
          externalReferences?: IBaseFormulaExternalReference[];
          createSymmetric?: boolean;
          symmetricFieldName?: string;
          index?: number;
        },
    type?: BaseFieldType,
    options?: IAddBaseTableFieldOptions
  ): FBaseTableField | null {
    const tbl = this._getRawTable();
    const resolveConfigFieldRefs = (
      rawCfg: IBaseFieldConfig | undefined,
      fieldKey?: BaseFieldKeyEnum
    ): IBaseFieldConfig | undefined => {
      if (!rawCfg || !tbl || fieldKey === BaseFieldKeyEnum.Id) return rawCfg;
      const clonedCfg = Tools.deepClone(rawCfg);
      if (typeof clonedCfg.linkFieldId === 'string' && !tbl.fields[clonedCfg.linkFieldId]) {
        const byName = Object.values(tbl.fields).find((f) => f.name === clonedCfg.linkFieldId);
        if (byName) clonedCfg.linkFieldId = byName.id;
      }
      return clonedCfg;
    };

    let cmdParams: Parameters<typeof AddBaseFieldCommand.handler>[1];
    const isPositional = typeof nameOrParams === 'string';

    if (isPositional) {
      const nested = options?.field;
      const rawCfg = nested?.config ?? options?.config;
      cmdParams = {
        unitId: this._baseModel.getUnitId(),
        tableId: this._tableId,
        fieldId: options?.fieldId ?? options?.id ?? nested?.id,
        name: nameOrParams,
        type: type!,
        index: options?.index,
        width: nested?.width ?? options?.width,
        required: nested?.required ?? options?.required,
        readonly: nested?.readonly ?? options?.readonly,
        system: nested?.system ?? options?.system,
        hidden: nested?.hidden ?? options?.hidden,
        defaultValue:
          nested?.defaultValue !== undefined ? nested.defaultValue : options?.defaultValue,
        description: nested?.description ?? options?.description,
        config: resolveConfigFieldRefs(rawCfg, options?.fieldKey),
        externalReferences: options?.externalReferences,
        createSymmetric: options?.createSymmetric,
        symmetricFieldName: options?.symmetricFieldName,
        source: BaseEventSource.Facade,
      };
    } else {
      cmdParams = {
        unitId: this._baseModel.getUnitId(),
        tableId: this._tableId,
        ...nameOrParams,
        config: resolveConfigFieldRefs(nameOrParams.config, nameOrParams.fieldKey),
        source: BaseEventSource.Facade,
      };
    }

    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseFieldCommand.id, {
      ...cmdParams,
      onCreated: (fid: string) => {
        createdId = fid;
      },
    });
    if (!ok || !createdId) {
      if (isPositional) {
        throw new Error(`[UniverBases] Failed to create field "${nameOrParams}".`);
      }
      return null;
    }
    return new FBaseTableField(this._baseModel, this._commandService, this._tableId, createdId);
  }

  deleteField(fieldId: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId,
    });
  }

  getRecords(): FBaseTableRecord[] {
    const tbl = this._getRawTable();
    if (!tbl) return [];
    return tbl.recordOrder
      .filter((rid) => Boolean(tbl.records[rid]))
      .map(
        (rid) =>
          new FBaseTableRecord(
            this._baseModel,
            this._commandService,
            this._tableId,
            rid,
            this,
            this._baseFacade
          )
      );
  }

  getRecordById(recordId: string): FBaseTableRecord | null {
    const tbl = this._getRawTable();
    if (!tbl?.records[recordId]) return null;
    return new FBaseTableRecord(
      this._baseModel,
      this._commandService,
      this._tableId,
      recordId,
      this,
      this._baseFacade
    );
  }

  addRecord(
    values?: Record<string, BaseCellValue>,
    fieldKey?: BaseFieldKeyEnum,
    record?: Partial<Omit<IRecordSnapshot, 'id' | 'values'>> & { id?: string; index?: number }
  ): FBaseTableRecord;
  addRecord(
    cells?: Record<string, BaseCellValue>,
    options?: {
      recordId?: string;
      id?: string;
      fieldKey?: BaseFieldKeyEnum;
      record?: Partial<Omit<IRecordSnapshot, 'id' | 'values'>> & { id?: string; index?: number };
      createdBy?: string;
      index?: number;
    }
  ): FBaseTableRecord;
  addRecord(
    valuesOrCells?: Record<string, BaseCellValue>,
    fieldKeyOrOptions?:
      | BaseFieldKeyEnum
      | {
          recordId?: string;
          id?: string;
          fieldKey?: BaseFieldKeyEnum;
          record?: Partial<Omit<IRecordSnapshot, 'id' | 'values'>> & {
            id?: string;
            index?: number;
          };
          createdBy?: string;
          index?: number;
        },
    recordMeta?: Partial<Omit<IRecordSnapshot, 'id' | 'values'>> & { id?: string; index?: number }
  ): FBaseTableRecord | null {
    const tbl = this._getRawTable();
    if (!tbl) {
      throw new Error(`[UniverBases] Table "${this._tableId}" not found.`);
    }

    const isFieldKey = typeof fieldKeyOrOptions === 'string' || fieldKeyOrOptions === undefined;
    const legacyOpts =
      typeof fieldKeyOrOptions === 'object' && fieldKeyOrOptions !== null
        ? fieldKeyOrOptions
        : undefined;
    const fieldKey: BaseFieldKeyEnum =
      typeof fieldKeyOrOptions === 'string'
        ? fieldKeyOrOptions
        : (legacyOpts?.fieldKey ?? BaseFieldKeyEnum.Auto);
    const effectiveRecordMeta = recordMeta ?? legacyOpts?.record;

    const mappedCells = mapValuesByFieldKey(tbl, valuesOrCells, fieldKey);

    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: effectiveRecordMeta?.id ?? legacyOpts?.recordId ?? legacyOpts?.id,
      orderKey: effectiveRecordMeta?.orderKey,
      createdAt: effectiveRecordMeta?.createdAt,
      updatedAt: effectiveRecordMeta?.updatedAt,
      createdBy: effectiveRecordMeta?.createdBy ?? legacyOpts?.createdBy,
      updatedBy: effectiveRecordMeta?.updatedBy,
      index: effectiveRecordMeta?.index ?? legacyOpts?.index,
      cells: mappedCells,
      source: BaseEventSource.Facade,
      onCreated: (rid: string) => {
        createdId = rid;
      },
    });
    if (!ok || !createdId) {
      if (isFieldKey && effectiveRecordMeta !== undefined) {
        throw new Error(`[UniverBases] Failed to create record in table "${this._tableId}".`);
      }
      return null;
    }
    return new FBaseTableRecord(
      this._baseModel,
      this._commandService,
      this._tableId,
      createdId,
      this,
      this._baseFacade
    );
  }

  addRecords(
    records: Array<
      | Record<string, BaseCellValue>
      | {
          id?: string;
          values?: Record<string, BaseCellValue>;
          cells?: Record<string, BaseCellValue>;
          orderKey?: string;
          createdAt?: number;
          updatedAt?: number;
          createdBy?: string;
          updatedBy?: string;
        }
    >,
    fieldKey: BaseFieldKeyEnum = BaseFieldKeyEnum.Auto
  ): FBaseTableRecord[] {
    const tbl = this._getRawTable();
    if (!tbl || !records.length) return [];

    const batchItems = records.map((item) => {
      const hasEnvelope =
        item &&
        typeof item === 'object' &&
        ('values' in item ||
          'cells' in item ||
          'createdAt' in item ||
          'updatedAt' in item ||
          'orderKey' in item) &&
        ((item.values !== undefined && typeof item.values === 'object') ||
          (item.cells !== undefined && typeof item.cells === 'object'));

      if (hasEnvelope) {
        const env = item as {
          id?: string;
          values?: Record<string, BaseCellValue>;
          cells?: Record<string, BaseCellValue>;
          orderKey?: string;
          createdAt?: number;
          updatedAt?: number;
          createdBy?: string;
          updatedBy?: string;
        };
        return {
          id: env.id,
          cells: mapValuesByFieldKey(tbl, env.values ?? env.cells, fieldKey),
          orderKey: env.orderKey,
          createdAt: env.createdAt,
          updatedAt: env.updatedAt,
          createdBy: env.createdBy,
          updatedBy: env.updatedBy,
        };
      }

      return {
        cells: mapValuesByFieldKey(tbl, item as Record<string, BaseCellValue>, fieldKey),
      };
    });

    let createdIds: string[] = [];
    const ok = this._commandService.syncExecuteCommand(BatchInsertBaseRecordsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      records: batchItems,
      source: BaseEventSource.Facade,
      onCreated: (ids: string[]) => {
        createdIds = ids;
      },
    });
    if (!ok) return [];
    return createdIds.map(
      (rid) =>
        new FBaseTableRecord(
          this._baseModel,
          this._commandService,
          this._tableId,
          rid,
          this,
          this._baseFacade
        )
    );
  }

  deleteRecords(recordIds: string[]): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordIds,
    });
  }

  getDataRange(): FBaseTableRange {
    const tbl = this._getRawTable();
    return new FBaseTableRange(
      this,
      0,
      0,
      tbl?.recordOrder.length ?? 0,
      tbl?.fieldOrder.length ?? 0
    );
  }

  getRange(
    startRow: number,
    startCol: number,
    numRows: number = 1,
    numCols: number = 1
  ): FBaseTableRange {
    return new FBaseTableRange(this, startRow, startCol, numRows, numCols);
  }

  /** @internal */
  __executeUpdateRecord(recordId: string, cells: Record<string, BaseCellValue>): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId,
      cells,
      source: BaseEventSource.Facade,
    });
  }

  getViews(): Array<FBaseTableView | FBasePivotView> {
    const tbl = this._getRawTable();
    if (!tbl) return [];
    return tbl.viewOrder
      .map((vid) => tbl.views[vid])
      .filter((v): v is IBaseView => Boolean(v))
      .map((v) => this._wrapView(v));
  }

  getViewById(viewId: string): FBaseTableView | FBasePivotView | null {
    const vw = this._getRawTable()?.views[viewId];
    return vw ? this._wrapView(vw) : null;
  }

  getViewByName(viewName: string): FBaseTableView | FBasePivotView | null {
    const tbl = this._getRawTable();
    if (!tbl) return null;
    for (const vid of tbl.viewOrder) {
      const vw = tbl.views[vid];
      if (vw && vw.name === viewName) {
        return this._wrapView(vw);
      }
    }
    if (viewName === 'Grid') {
      for (const vid of tbl.viewOrder) {
        const vw = tbl.views[vid];
        if (vw && vw.type === 'grid' && vw.name === '表格视图') {
          return this._wrapView(vw);
        }
      }
    }
    return null;
  }

  getActiveView(): FBaseTableView | FBasePivotView | null {
    const tbl = this._getRawTable();
    if (!tbl) return null;
    const vw = tbl.views[tbl.activeViewId] ?? tbl.views[tbl.viewOrder[0]];
    return vw ? this._wrapView(vw) : null;
  }

  createView(
    name: string,
    type: BaseViewType,
    options?: {
      id?: string;
      viewId?: string;
      index?: number;
      makeActive?: boolean;
      view?: Partial<IViewSnapshot>;
    }
  ): FBaseTableView | FBasePivotView {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      viewId: options?.viewId ?? options?.id ?? options?.view?.id,
      name,
      type,
      index: options?.index,
      view: options?.view,
      makeActive: options?.makeActive ?? false,
      source: BaseEventSource.Facade,
      onCreated: (vid: string) => {
        createdId = vid;
      },
    });
    if (!ok || !createdId) {
      throw new Error(`[UniverBases] Failed to create view "${name}".`);
    }
    const viewFacade = this.getViewById(createdId);
    if (!viewFacade) {
      throw new Error(`[UniverBases] View "${createdId}" not found after creation.`);
    }
    return viewFacade;
  }

  addView(params: {
    viewId?: string;
    name?: string;
    type: BaseViewType;
    index?: number;
    view?: Partial<IBaseView>;
    makeActive?: boolean;
  }): FBaseTableView | FBasePivotView | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      ...params,
      source: BaseEventSource.Facade,
      onCreated: (vid: string) => {
        createdId = vid;
      },
    });
    if (!ok || !createdId) return null;
    return this.getViewById(createdId);
  }

  createPivotView(options?: ICreateBasePivotViewOptions): FBasePivotView;
  createPivotView(
    name: string,
    configOrOptions?: IBasePivotViewCreateConfig | ICreateBasePivotViewOptions
  ): FBasePivotView;
  createPivotView(
    nameOrOptions?: string | ICreateBasePivotViewOptions,
    configOrOptions?: IBasePivotViewCreateConfig | ICreateBasePivotViewOptions
  ): FBasePivotView {
    let viewName = '透视分析视图';
    let viewId: string | undefined;
    let index: number | undefined;
    let makeActive = true;
    let rawConfig: IBasePivotViewCreateConfig | undefined;
    let extraView: Partial<IBaseView> | undefined;

    if (typeof nameOrOptions === 'string') {
      viewName = nameOrOptions.trim() || '透视分析视图';
      if (configOrOptions && typeof configOrOptions === 'object') {
        const hasEnvelopeKeys =
          'config' in configOrOptions ||
          'viewId' in configOrOptions ||
          'index' in configOrOptions ||
          'makeActive' in configOrOptions ||
          'view' in configOrOptions;
        if (hasEnvelopeKeys) {
          const env = configOrOptions as ICreateBasePivotViewOptions;
          viewId = env.id ?? env.viewId;
          index = env.index;
          if (env.makeActive !== undefined) makeActive = env.makeActive;
          rawConfig = env.config;
          extraView = env.view;
        } else {
          rawConfig = configOrOptions as IBasePivotViewCreateConfig;
        }
      }
    } else if (nameOrOptions && typeof nameOrOptions === 'object') {
      viewName =
        typeof nameOrOptions.name === 'string' && nameOrOptions.name.trim()
          ? nameOrOptions.name.trim()
          : '透视分析视图';
      viewId = nameOrOptions.id ?? nameOrOptions.viewId;
      index = nameOrOptions.index;
      if (nameOrOptions.makeActive !== undefined) makeActive = nameOrOptions.makeActive;
      rawConfig = nameOrOptions.config;
      extraView = nameOrOptions.view;
    }

    const tbl = this._getRawTable();
    const normalizedCfg =
      rawConfig && tbl
        ? normalizeBasePivotConfig(tbl, rawConfig)
        : (rawConfig as IBasePivotViewConfig | undefined);

    const created = this.createView(viewName, 'pivot', {
      id: viewId,
      index,
      makeActive,
      view: {
        ...(extraView ?? {}),
        ...(normalizedCfg
          ? {
              pivotConfig: normalizedCfg,
              config: normalizedCfg,
            }
          : {}),
      },
    });
    if (created instanceof FBasePivotView) {
      return created;
    }
    const asPivot = created.asPivotView();
    if (!asPivot) {
      throw new Error(`[UniverBases] Failed to create Pivot View "${viewName}".`);
    }
    return asPivot;
  }

  getHierarchyFieldId(): string {
    const tbl = this._getRawTable();
    if (!tbl) return '';
    return resolveTableHierarchyFieldId(tbl);
  }

  setHierarchyField(fieldId: string | null): boolean {
    return this._commandService.syncExecuteCommand(SetBaseHierarchyFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId,
      source: BaseEventSource.Facade,
    });
  }

  queryRecords(options?: IListRecordOptions): IQueryRecordsResult {
    const overrides: IBaseViewQueryOverrides = {};
    if (options?.filter) {
      overrides.filterConjunction = options.filter.conjunction ?? 'and';
      overrides.filters = (options.filter.conditions ?? []).map((c, idx) => ({
        id: c.id || `qflt_${idx}`,
        fieldId: c.fieldId,
        operator: c.operator,
        value: c.operand !== undefined ? c.operand : c.value,
        operand: c.operand,
      }));
    }
    if (options?.sort) {
      overrides.sorts = options.sort;
    }
    if (options?.searchQuery !== undefined) {
      overrides.searchQuery = options.searchQuery;
    }

    const res = this._baseModel.queryView(this._tableId, options?.viewId, overrides);
    const total = res.rows.length;
    const offset = Math.max(0, Math.trunc(options?.offset ?? 0));
    const limit =
      options?.limit !== undefined ? Math.max(0, Math.trunc(options.limit)) : total;
    const sliced = res.rows.slice(offset, offset + limit);

    return {
      records: sliced.map(
        (r) =>
          new FBaseTableRecord(
            this._baseModel,
            this._commandService,
            this._tableId,
            r.recordId,
            this,
            this._baseFacade
          )
      ),
      total,
      offset,
      limit,
      hasMore: offset + sliced.length < total,
    };
  }

  search(request: IBaseTableSearchRequest, viewId?: string): IBaseTableSearchResult {
    const q = this._baseModel.queryView(this._tableId, viewId);
    const candidateFields = request.fieldIds?.length
      ? q.allFields.filter((f) => request.fieldIds!.includes(f.id))
      : viewId
        ? q.visibleFields
        : q.allFields;

    const rawNeedle = request.query ?? '';
    const needle = request.caseSensitive ? rawNeedle : rawNeedle.toLowerCase();

    const matchedRecordIds: string[] = [];
    const matches: IBaseTableSearchMatch[] = [];

    for (const row of q.rows) {
      let rowMatched = false;
      for (const fld of candidateFields) {
        const disp = row.displayValues[fld.id] ?? '';
        const hay = request.caseSensitive ? disp : disp.toLowerCase();
        const hit = needle === '' ? true : request.exact ? hay === needle : hay.includes(needle);
        if (hit) {
          rowMatched = true;
          matches.push({
            recordId: row.recordId,
            fieldId: fld.id,
            displayValue: disp,
          });
        }
      }
      if (rowMatched) {
        matchedRecordIds.push(row.recordId);
      }
    }

    const total = matchedRecordIds.length;
    const offset = Math.max(0, Math.trunc(request.offset ?? 0));
    const limit =
      request.limit !== undefined ? Math.max(0, Math.trunc(request.limit)) : total;
    const pageIds = matchedRecordIds.slice(offset, offset + limit);

    return {
      records: pageIds.map(
        (rid) =>
          new FBaseTableRecord(
            this._baseModel,
            this._commandService,
            this._tableId,
            rid,
            this,
            this._baseFacade
          )
      ),
      matches,
      total,
    };
  }

  getSchema(): IBaseTableSchemaSnapshot {
    const tbl = this._getRawTable();
    if (!tbl) {
      throw new Error(`[UniverBases] Table "${this._tableId}" not found.`);
    }
    return {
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

  getTable(): ITableSnapshot {
    const tbl = this._getRawTable();
    if (!tbl) {
      throw new Error(`[UniverBases] Table "${this._tableId}" not found.`);
    }
    return Tools.deepClone(tbl);
  }

  getBase(): BaseUnitModel {
    return this._baseModel;
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      this._tableId,
      getBaseTablePermissionObjectId(this._baseModel.getUnitId(), this._tableId)
    );
  }

  query(viewId?: string, overrides?: IBaseViewQueryOverrides): IBaseViewQueryResult {
    return this._baseModel.queryView(this._tableId, viewId, overrides);
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      allowEmptyTables: true,
    });
  }

  toJSON(): IBaseTable | undefined {
    const t = this._getRawTable();
    return t ? Tools.deepClone(t) : undefined;
  }
}

// ============================================================================
// 6. FBaseDashboard (12-Column Free-Layout Dashboard 2.0 Facade)
// ============================================================================

export class FBaseDashboard extends FCoreBase {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _dashboardId: string
  ) {
    super();
  }

  private _getRawDashboard(): IBaseDashboard | undefined {
    return this._baseModel.getDashboards().find((d) => d.id === this._dashboardId);
  }

  private _resolveDefaultTableId(explicitTableId?: string): string {
    if (explicitTableId) return explicitTableId;
    return (
      this._baseModel.getActiveTableId() ||
      this._baseModel.getSnapshot().tableOrder[0] ||
      ''
    );
  }

  private _upsertAndReturnWidget(
    widget: Omit<IBaseDashboardWidget, 'id'> & { id?: string },
    index?: number
  ): IBaseDashboardWidget {
    const dash = this._getRawDashboard();
    if (!dash) {
      throw new Error(`[UniverBases] Dashboard "${this._dashboardId}" not found.`);
    }
    const wid = widget.id || `wdg_${generateRandomId(6)}`;
    const nextList = Tools.deepClone(dash.widgets);
    const fullWidget: IBaseDashboardWidget = {
      ...Tools.deepClone(widget),
      id: wid,
    };

    const existingIdx = nextList.findIndex((w) => w.id === wid);
    if (existingIdx >= 0) {
      nextList[existingIdx] = { ...nextList[existingIdx], ...fullWidget, id: wid };
      if (typeof index === 'number' && index >= 0 && index < nextList.length) {
        const [moved] = nextList.splice(existingIdx, 1);
        nextList.splice(index, 0, moved);
      }
    } else if (typeof index === 'number' && index >= 0 && index <= nextList.length) {
      nextList.splice(index, 0, fullWidget);
    } else {
      nextList.push(fullWidget);
    }

    const ok = this._commandService.syncExecuteCommand(UpdateBaseDashboardCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      patch: { widgets: nextList },
    });
    if (!ok) {
      throw new Error(`[UniverBases] Failed to upsert widget "${wid}".`);
    }
    return Tools.deepClone(fullWidget);
  }

  getId(): string {
    return this._dashboardId;
  }

  getName(): string {
    return this._getRawDashboard()?.name ?? '';
  }

  setName(name: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseDashboardCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      patch: { name },
    });
  }

  activate(): boolean {
    return this._commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
      unitId: this._baseModel.getUnitId(),
      mode: 'dashboard',
      dashboardId: this._dashboardId,
    });
  }

  getSnapshot(): IBaseDashboardSnapshot {
    const dash = this._getRawDashboard();
    if (!dash) {
      throw new Error(`[UniverBases] Dashboard "${this._dashboardId}" not found.`);
    }
    const widgetsMap: Record<string, IBaseDashboardWidget> = {};
    const widgetOrder: string[] = [];
    for (const w of dash.widgets) {
      widgetsMap[w.id] = Tools.deepClone(w);
      widgetOrder.push(w.id);
    }
    return {
      id: dash.id,
      name: dash.name,
      widgets: widgetsMap,
      widgetOrder,
    };
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(
      this._baseModel,
      this._commandService,
      '*',
      getBaseDashboardPermissionObjectId(this._baseModel.getUnitId(), this._dashboardId)
    );
  }

  getWidgets(): IBaseDashboardWidget[] {
    return Tools.deepClone(this._getRawDashboard()?.widgets ?? []);
  }

  getWidgetById(widgetId: string): IBaseDashboardWidget | null {
    const found = this._getRawDashboard()?.widgets.find((w) => w.id === widgetId);
    return found ? Tools.deepClone(found) : null;
  }

  upsertWidget(
    widget: Omit<IBaseDashboardWidget, 'id'> & { id?: string },
    index?: number
  ): boolean {
    this._upsertAndReturnWidget(widget, index);
    return true;
  }

  moveWidget(widgetId: string, index: number): boolean;
  moveWidget(widgetId: string, layout: Partial<IBaseDashboardWidgetLayout>): boolean;
  moveWidget(
    widgetId: string,
    indexOrLayout: number | Partial<IBaseDashboardWidgetLayout>
  ): boolean {
    const dash = this._getRawDashboard();
    if (!dash) return false;
    const curIdx = dash.widgets.findIndex((w) => w.id === widgetId);
    if (curIdx < 0) return false;
    const nextList = Tools.deepClone(dash.widgets);

    if (typeof indexOrLayout === 'number') {
      const [moved] = nextList.splice(curIdx, 1);
      const clamped = Math.max(0, Math.min(nextList.length, Math.trunc(indexOrLayout)));
      nextList.splice(clamped, 0, moved);
    } else if (indexOrLayout && typeof indexOrLayout === 'object') {
      const prevLayout = nextList[curIdx].layout ?? {
        column: 0,
        row: 0,
        columnSpan: 4,
        rowSpan: 3,
      };
      nextList[curIdx] = {
        ...nextList[curIdx],
        layout: {
          ...prevLayout,
          ...Tools.deepClone(indexOrLayout),
        },
      };
    } else {
      return false;
    }

    return this._commandService.syncExecuteCommand(UpdateBaseDashboardCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      patch: { widgets: nextList },
    });
  }

  removeWidget(widgetId: string): boolean {
    return this.deleteWidget(widgetId);
  }

  addFormulaShape(
    tableId: string,
    options: IAddBaseDashboardFormulaShapeOptions
  ): IBaseDashboardWidget;
  addFormulaShape(
    options: IAddBaseDashboardFormulaShapeOptions & { tableId?: string }
  ): IBaseDashboardWidget;
  addFormulaShape(
    tableIdOrOptions:
      | string
      | (IAddBaseDashboardFormulaShapeOptions & { tableId?: string }),
    maybeOptions?: IAddBaseDashboardFormulaShapeOptions
  ): IBaseDashboardWidget {
    const isPositional = typeof tableIdOrOptions === 'string';
    const opts: IAddBaseDashboardFormulaShapeOptions & { tableId?: string } = isPositional
      ? (maybeOptions ?? {})
      : (tableIdOrOptions ?? {});
    const tableId = this._resolveDefaultTableId(
      isPositional ? tableIdOrOptions : opts.tableId
    );
    const resolvedFormula = opts.formula ?? opts.shapeData?.formula;
    const resolvedShapeData: IBaseFormulaShapeData | undefined = opts.shapeData
      ? { ...Tools.deepClone(opts.shapeData), ...(resolvedFormula ? { formula: resolvedFormula } : {}) }
      : resolvedFormula
        ? { formula: resolvedFormula }
        : undefined;

    return this._upsertAndReturnWidget(
      {
        id: opts.id,
        title: opts.title ?? opts.description ?? 'Formula Shape',
        type: 'formulaShape',
        tableId,
        shapeType: opts.shapeType,
        shapeData: resolvedShapeData,
        description: opts.description,
        formulaExpression: resolvedFormula,
        appearance: opts.appearance,
        layout: opts.layout ?? { column: 0, row: 0, columnSpan: 4, rowSpan: 3 },
      },
      opts.index
    );
  }

  addImage(options: IAddBaseDashboardImageOptions): IBaseDashboardWidget {
    const resolvedSource = options.source ?? options.url ?? options.imageUrl ?? '';
    const mode = options.displayMode ?? 'cover';
    return this._upsertAndReturnWidget(
      {
        id: options.id,
        title: options.title ?? options.alt ?? 'Image',
        type: 'image',
        source: resolvedSource,
        imageUrl: resolvedSource,
        sourceType: options.sourceType,
        alt: options.alt,
        displayMode: mode,
        objectFit: mode,
        appearance: options.appearance,
        layout: options.layout ?? { column: 0, row: 0, columnSpan: 4, rowSpan: 4 },
      },
      options.index
    );
  }

  addPivotChart(
    tableId: string,
    pivotViewId: string,
    options?: IAddBaseDashboardPivotChartOptions
  ): IBaseDashboardWidget;
  addPivotChart(
    options: IAddBaseDashboardPivotChartOptions & { tableId?: string; pivotViewId?: string }
  ): IBaseDashboardWidget;
  addPivotChart(
    tableIdOrOptions:
      | string
      | (IAddBaseDashboardPivotChartOptions & { tableId?: string; pivotViewId?: string }),
    pivotViewId?: string,
    maybeOptions?: IAddBaseDashboardPivotChartOptions
  ): IBaseDashboardWidget {
    const isPositional = typeof tableIdOrOptions === 'string';
    const opts: IAddBaseDashboardPivotChartOptions & {
      tableId?: string;
      pivotViewId?: string;
    } = isPositional ? (maybeOptions ?? {}) : (tableIdOrOptions ?? {});
    const tableId = this._resolveDefaultTableId(
      isPositional ? tableIdOrOptions : opts.tableId
    );
    const tbl = this._baseModel.getTable(tableId);
    const resolvedPivotViewId =
      (isPositional ? pivotViewId : opts.pivotViewId) ??
      (tbl
        ? tbl.viewOrder.find((vid) => tbl.views[vid]?.type === 'pivot') ?? ''
        : '');
    const vw = tbl?.views[resolvedPivotViewId];
    const resolvedChart: IBasePivotChartConfig | undefined = opts.chart
      ? Tools.deepClone(opts.chart)
      : opts.chartType
        ? { type: opts.chartType }
        : undefined;

    return this._upsertAndReturnWidget(
      {
        id: opts.id,
        title: opts.title ?? vw?.name ?? 'Pivot Chart',
        type: 'pivotChart',
        tableId,
        pivotViewId: resolvedPivotViewId,
        pivotConfig: (vw?.config as IBasePivotViewConfig | undefined) ?? vw?.pivotConfig,
        ...(resolvedChart ? { chart: resolvedChart } : {}),
        appearance: opts.appearance,
        layout: opts.layout ?? { column: 0, row: 0, columnSpan: 6, rowSpan: 4 },
      },
      opts.index
    );
  }

  addTableFilter(
    tableId: string,
    options?: IAddBaseDashboardTableFilterOptions
  ): IBaseDashboardWidget;
  addTableFilter(
    options: IAddBaseDashboardTableFilterOptions & { tableId?: string }
  ): IBaseDashboardWidget;
  addTableFilter(
    tableIdOrOptions:
      | string
      | (IAddBaseDashboardTableFilterOptions & { tableId?: string }),
    maybeOptions?: IAddBaseDashboardTableFilterOptions
  ): IBaseDashboardWidget {
    const isPositional = typeof tableIdOrOptions === 'string';
    const opts: IAddBaseDashboardTableFilterOptions & { tableId?: string } = isPositional
      ? (maybeOptions ?? {})
      : (tableIdOrOptions ?? {});
    const tableId = this._resolveDefaultTableId(
      isPositional ? tableIdOrOptions : opts.tableId
    );
    const firstCond = opts.filter?.conditions?.[0];
    return this._upsertAndReturnWidget(
      {
        id: opts.id,
        title: opts.title ?? 'Filter',
        type: 'tableFilter',
        tableId,
        filter: opts.filter ?? null,
        filterFieldId: opts.filterFieldId ?? opts.fieldId ?? firstCond?.fieldId,
        selectedFilterValue:
          opts.selectedFilterValue ??
          (firstCond?.operand !== undefined
            ? String(firstCond.operand)
            : firstCond?.value !== undefined
              ? String(firstCond.value)
              : undefined),
        appearance: opts.appearance,
        layout: opts.layout ?? { column: 0, row: 0, columnSpan: 4, rowSpan: 2 },
      },
      opts.index
    );
  }

  addText(options: IAddBaseDashboardTextOptions | string): IBaseDashboardWidget {
    const opts: IAddBaseDashboardTextOptions =
      typeof options === 'string' ? { text: options } : options;
    const stream = opts.document?.body?.dataStream;
    const md =
      opts.markdownContent ??
      opts.text ??
      (stream ? stream.replace(/\r\n?$/g, '') : '');
    return this._upsertAndReturnWidget(
      {
        id: opts.id,
        title: opts.title ?? 'Text',
        type: 'text',
        document: opts.document ?? buildTextDocData(md),
        markdownContent: md,
        appearance: opts.appearance,
        layout: opts.layout ?? { column: 0, row: 0, columnSpan: 6, rowSpan: 4 },
      },
      opts.index
    );
  }

  addWidget(widget: Omit<IBaseDashboardWidget, 'id'> & { id?: string }): string | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseDashboardWidgetCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      widget,
      onCreated: (wid: string) => {
        createdId = wid;
      },
    });
    return ok ? createdId : null;
  }

  updateWidget(widgetId: string, patch: Partial<Omit<IBaseDashboardWidget, 'id'>>): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseDashboardWidgetCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      widgetId,
      patch,
    });
  }

  updateWidgetLayout(widgetId: string, layout: IBaseDashboardWidgetLayout): boolean {
    return this.updateWidget(widgetId, { layout });
  }

  setTableFilterValue(widgetId: string, selectedFilterValue: string): boolean {
    return this.updateWidget(widgetId, { selectedFilterValue });
  }

  deleteWidget(widgetId: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseDashboardWidgetCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
      widgetId,
    });
  }

  computeWidget(widgetId: string): IBaseDashboardWidgetResult | null {
    const dash = this._getRawDashboard();
    if (!dash) return null;
    const idx = dash.widgets.findIndex((w) => w.id === widgetId);
    if (idx < 0) return null;
    return computeBaseDashboardWidget(this._baseModel.getSnapshot(), dash.widgets[idx], {
      dashboard: dash,
      widgetIndex: idx,
    });
  }

  computeAllWidgets(): IBaseDashboardWidgetResult[] {
    const dash = this._getRawDashboard();
    if (!dash) return [];
    return computeBaseDashboard(this._baseModel.getSnapshot(), dash);
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseDashboardCommand.id, {
      unitId: this._baseModel.getUnitId(),
      dashboardId: this._dashboardId,
    });
  }

  toJSON(): IBaseDashboard | undefined {
    const d = this._getRawDashboard();
    return d ? Tools.deepClone(d) : undefined;
  }
}

export function createBaseDashboardFacade(
  base: FBase,
  name?: string | ICreateBaseDashboardOptions,
  options?: ICreateBaseDashboardOptions
): FBaseDashboard {
  if (typeof name === 'string') {
    return base.createDashboard(name, options);
  }
  return base.createDashboard(name);
}
