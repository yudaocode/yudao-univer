import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddBaseDashboardWidgetCommand,
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  AddBaseViewCommand,
  applyBaseRowReadScope,
  type BaseCellValue,
  type BaseFieldType,
  type BaseFilterConjunction,
  type BasePivotChartType,
  type BasePivotDisplayMode,
  type BaseUnitModel,
  type BaseViewType,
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
  type IBaseDashboard,
  type IBaseDashboardWidget,
  type IBaseDashboardWidgetLayout,
  type IBaseDashboardWidgetResult,
  type IBaseField,
  type IBaseFieldConfig,
  type IBaseFilterRule,
  type IBaseGroupRule,
  type IBasePivotComputedResult,
  type IBasePivotValueSpec,
  type IBasePivotViewConfig,
  type IBaseRecord,
  type IBaseRecordComment,
  type IBaseRowAccessRule,
  type IBaseSortRule,
  type IBaseTable,
  type IBaseUnitData,
  type IBaseView,
  type IBaseViewQueryOverrides,
  type IBaseViewQueryResult,
  isComputedBaseField,
  normalizeBasePivotConfig,
  renderBasePivotChartSvg,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SetBaseAccessRulesCommand,
  SetBaseWorkspaceModeCommand,
  UpdateBaseDashboardCommand,
  UpdateBaseDashboardWidgetCommand,
  UpdateBaseFieldCommand,
  UpdateBaseRecordCommand,
  UpdateBaseTableCommand,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';

// ============================================================================
// 1. Row-Level & Field-Level ACL Facades: FBaseObjectPermission & FBasePermission
// ============================================================================

export class FBaseObjectPermission {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _targetTableId: string = '*'
  ) {}

  getTargetId(): string {
    return this._targetTableId;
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
      allowAllRecords: !options?.ownerFieldId && !(options?.filters?.length),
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

export class FBasePermission {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService
  ) {}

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
    return new FBaseObjectPermission(this._baseModel, this._commandService, tableId);
  }

  getObjectPermission(targetTableId: string = '*'): FBaseObjectPermission {
    return new FBaseObjectPermission(this._baseModel, this._commandService, targetTableId);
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

export class FBaseTableField {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string,
    private readonly _fieldId: string
  ) {}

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

  setType(type: BaseFieldType, config?: IBaseFieldConfig): boolean {
    return this.update({ type, ...(config ? { config } : {}) });
  }

  isPrimary(): boolean {
    return Boolean(this._getRawField()?.isPrimary);
  }

  isComputed(): boolean {
    return isComputedBaseField(this.getType());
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

  getConfig(): IBaseFieldConfig | undefined {
    const cfg = this._getRawField()?.config;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  updateConfig(config: Partial<IBaseFieldConfig>): boolean {
    return this.update({ config: config as IBaseFieldConfig });
  }

  update(patch: Partial<Omit<IBaseField, 'id'>>): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      fieldId: this._fieldId,
      patch,
    });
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

// ============================================================================
// 3. FBaseTableRecord
// ============================================================================

export class FBaseTableRecord {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string,
    private readonly _recordId: string
  ) {}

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

  getCreatedTime(): string {
    return this._getRawRecord()?.createdTime ?? '';
  }

  getLastModifiedTime(): string {
    return this._getRawRecord()?.lastModifiedTime ?? '';
  }

  getCreatedBy(): string | undefined {
    return this._getRawRecord()?.createdBy;
  }

  getRawValue(fieldIdOrName: string): BaseCellValue {
    const rec = this._getRawRecord();
    const fld = this._resolveField(fieldIdOrName);
    if (!rec || !fld) return undefined;
    return Tools.deepClone(rec.cells[fld.id]);
  }

  getValue(fieldIdOrName: string): BaseCellValue {
    const rec = this._getRawRecord();
    const fld = this._resolveField(fieldIdOrName);
    if (!rec || !fld) return undefined;
    return Tools.deepClone(this._baseModel.evaluateCell(this._tableId, rec, fld));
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
      out[fid] = Tools.deepClone(this._baseModel.evaluateCell(this._tableId, rec, f));
    }
    return out;
  }

  setValue(fieldIdOrName: string, value: BaseCellValue): boolean {
    const fld = this._resolveField(fieldIdOrName);
    if (!fld) return false;
    return this.updateValues({ [fld.id]: value });
  }

  updateValues(cells: Record<string, BaseCellValue>): boolean {
    const tbl = this._baseModel.getTable(this._tableId);
    if (!tbl) return false;
    const mappedCells: Record<string, BaseCellValue> = {};
    for (const [key, val] of Object.entries(cells)) {
      const fld = this._resolveField(key);
      mappedCells[fld ? fld.id : key] = val;
    }
    return this._commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: this._recordId,
      cells: mappedCells,
    });
  }

  getComments(): IBaseRecordComment[] {
    const list = this._baseModel.getTable(this._tableId)?.recordComments?.[this._recordId] ?? [];
    return Tools.deepClone(list);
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

// ============================================================================
// 4. FBaseTableView & FBasePivotView
// ============================================================================

export class FBaseTableView {
  constructor(
    protected readonly _baseModel: BaseUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _tableId: string,
    protected readonly _viewId: string
  ) {}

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

  getFilters(): IBaseFilterRule[] {
    return Tools.deepClone(this._getRawView()?.filters ?? []);
  }

  setFilters(filters: IBaseFilterRule[], conjunction?: BaseFilterConjunction): boolean {
    return this.update({
      filters,
      ...(conjunction ? { filterConjunction: conjunction } : {}),
    });
  }

  getSorts(): IBaseSortRule[] {
    return Tools.deepClone(this._getRawView()?.sorts ?? []);
  }

  setSorts(sorts: IBaseSortRule[]): boolean {
    return this.update({ sorts });
  }

  getGroups(): IBaseGroupRule[] {
    return Tools.deepClone(this._getRawView()?.groups ?? []);
  }

  setGroups(groups: IBaseGroupRule[]): boolean {
    return this.update({ groups });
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
      this._viewId
    );
  }

  toJSON(): IBaseView | undefined {
    const v = this._getRawView();
    return v ? Tools.deepClone(v) : undefined;
  }
}

export class FBasePivotView extends FBaseTableView {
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
      };
    }
    return normalizeBasePivotConfig(tbl, vw?.pivotConfig);
  }

  setPivotConfig(config: Partial<IBasePivotViewConfig>): boolean {
    const current = this.getPivotConfig();
    return this.update({
      pivotConfig: {
        ...current,
        ...Tools.deepClone(config),
      },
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

  setDisplayMode(displayMode: BasePivotDisplayMode): boolean {
    return this.setPivotConfig({ displayMode });
  }

  setChartType(chartType: BasePivotChartType): boolean {
    return this.setPivotConfig({ chartType });
  }

  setShowGrandTotals(showGrandTotals: boolean): boolean {
    return this.setPivotConfig({ showGrandTotals });
  }

  compute(): IBasePivotComputedResult {
    return computeBasePivotView(this._baseModel.getSnapshot(), this._tableId, this._viewId);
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
      (rid) => new FBaseTableRecord(this._baseModel, this._commandService, this._tableId, rid)
    );
  }
}

// ============================================================================
// 5. FBaseTableRange & FBaseTable
// ============================================================================

export class FBaseTableRange {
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
    this._startRow = Math.max(0, Math.trunc(startRow));
    this._startCol = Math.max(0, Math.trunc(startCol));
    this._numRows = Math.max(0, Math.trunc(numRows));
    this._numCols = Math.max(0, Math.trunc(numCols));
  }

  getTable(): FBaseTable {
    return this._table;
  }

  getRowIndex(): number {
    return this._startRow;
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

  setValues(matrix: BaseCellValue[][]): boolean {
    if (!Array.isArray(matrix) || matrix.length === 0) return false;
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
        cells[fields[c].getId()] = rowValues[c];
      }

      if (this._table.__executeUpdateRecord(records[r].getId(), cells)) {
        updatedAny = true;
      }
    }

    return updatedAny;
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

export class FBaseTable {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _tableId: string
  ) {}

  private _getRawTable(): IBaseTable | undefined {
    return this._baseModel.getTable(this._tableId);
  }

  private _wrapView(view: IBaseView): FBaseTableView | FBasePivotView {
    if (view.type === 'pivot') {
      return new FBasePivotView(
        this._baseModel,
        this._commandService,
        this._tableId,
        view.id
      );
    }
    return new FBaseTableView(
      this._baseModel,
      this._commandService,
      this._tableId,
      view.id
    );
  }

  getId(): string {
    return this._tableId;
  }

  getName(): string {
    return this._getRawTable()?.name ?? '';
  }

  setName(name: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      patch: { name },
    });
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

  getPrimaryField(): FBaseTableField | null {
    const tbl = this._getRawTable();
    if (!tbl) return null;
    return this.getFieldById(tbl.primaryFieldId);
  }

  addField(params: {
    fieldId?: string;
    name: string;
    type: BaseFieldType;
    width?: number;
    required?: boolean;
    description?: string;
    config?: IBaseFieldConfig;
    createSymmetric?: boolean;
    symmetricFieldName?: string;
  }): FBaseTableField | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseFieldCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      ...params,
      onCreated: (fid: string) => {
        createdId = fid;
      },
    });
    return ok && createdId
      ? new FBaseTableField(this._baseModel, this._commandService, this._tableId, createdId)
      : null;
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
        (rid) => new FBaseTableRecord(this._baseModel, this._commandService, this._tableId, rid)
      );
  }

  getRecordById(recordId: string): FBaseTableRecord | null {
    const tbl = this._getRawTable();
    if (!tbl?.records[recordId]) return null;
    return new FBaseTableRecord(this._baseModel, this._commandService, this._tableId, recordId);
  }

  addRecord(
    cells?: Record<string, BaseCellValue>,
    options?: { recordId?: string; createdBy?: string; index?: number }
  ): FBaseTableRecord | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordId: options?.recordId,
      createdBy: options?.createdBy,
      index: options?.index,
      cells,
      onCreated: (rid: string) => {
        createdId = rid;
      },
    });
    return ok && createdId
      ? new FBaseTableRecord(this._baseModel, this._commandService, this._tableId, createdId)
      : null;
  }

  deleteRecords(recordIds: string[]): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseRecordsCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      recordIds,
    });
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

  getActiveView(): FBaseTableView | FBasePivotView | null {
    const tbl = this._getRawTable();
    if (!tbl) return null;
    const vw = tbl.views[tbl.activeViewId] ?? tbl.views[tbl.viewOrder[0]];
    return vw ? this._wrapView(vw) : null;
  }

  addView(params: {
    viewId?: string;
    name?: string;
    type: BaseViewType;
    view?: Partial<IBaseView>;
    makeActive?: boolean;
  }): FBaseTableView | FBasePivotView | null {
    let createdId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddBaseViewCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
      ...params,
      onCreated: (vid: string) => {
        createdId = vid;
      },
    });
    if (!ok || !createdId) return null;
    return this.getViewById(createdId);
  }

  createPivotView(
    name?: string,
    config?: Partial<IBasePivotViewConfig>
  ): FBasePivotView | null {
    const created = this.addView({
      name: name ?? '透视分析视图',
      type: 'pivot',
      view: config
        ? {
            pivotConfig: config as IBasePivotViewConfig,
          }
        : undefined,
      makeActive: true,
    });
    return created instanceof FBasePivotView ? created : created?.asPivotView() ?? null;
  }

  getPermission(): FBaseObjectPermission {
    return new FBaseObjectPermission(this._baseModel, this._commandService, this._tableId);
  }

  query(viewId?: string, overrides?: IBaseViewQueryOverrides): IBaseViewQueryResult {
    return this._baseModel.queryView(this._tableId, viewId, overrides);
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
      unitId: this._baseModel.getUnitId(),
      tableId: this._tableId,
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

export class FBaseDashboard {
  constructor(
    private readonly _baseModel: BaseUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _dashboardId: string
  ) {}

  private _getRawDashboard(): IBaseDashboard | undefined {
    return this._baseModel.getDashboards().find((d) => d.id === this._dashboardId);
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

  getWidgets(): IBaseDashboardWidget[] {
    return Tools.deepClone(this._getRawDashboard()?.widgets ?? []);
  }

  getWidgetById(widgetId: string): IBaseDashboardWidget | undefined {
    const found = this._getRawDashboard()?.widgets.find((w) => w.id === widgetId);
    return found ? Tools.deepClone(found) : undefined;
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
