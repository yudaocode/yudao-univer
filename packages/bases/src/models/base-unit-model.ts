import { Tools, UnitModel, UniverInstanceType } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  computeBaseDashboardWidget,
  computeBaseGanttTasks,
  computeBaseHierarchicalList,
  computeBasePivotView,
  type IBaseDashboardWidgetResult,
  type IBaseGanttLayoutResult,
  type IBaseHierarchicalListResult,
  type IBasePivotComputedResult,
  type IBaseViewQueryOverrides,
  type IBaseViewQueryResult,
  queryBaseTableView,
} from '../engine/base-query-engine';
import { formatBaseCellValue, resolveBaseCellValue } from '../engine/base-formula-engine';
import { createDefaultBaseUnitData } from '../presets/base-presets';
import { createUniqueBaseTableName, validateBaseTableName } from '../utils/table-name';
import type {
  BaseCellValue,
  IBaseAutomationRule,
  IBaseAutomationRunLog,
  IBaseDashboard,
  IBaseDashboardWidget,
  IBaseField,
  IBaseFormulaExternalReference,
  IBasePermissionsState,
  IBaseQueuedWebhook,
  IBaseRecord,
  IBaseRowAccessRule,
  IBaseTable,
  IBaseUnitData,
  IBaseView,
} from '../types/base-data';

export class BaseUnitModel extends UnitModel<IBaseUnitData, UniverInstanceType.UNIVER_BASE> {
  override readonly type = UniverInstanceType.UNIVER_BASE;

  private _snapshot: IBaseUnitData;
  private readonly _name$: BehaviorSubject<string>;
  override readonly name$: Observable<string>;

  private readonly _snapshotChanged$ = new Subject<IBaseUnitData>();
  readonly snapshotChanged$: Observable<IBaseUnitData> = this._snapshotChanged$.asObservable();

  constructor(snapshot?: Partial<IBaseUnitData>) {
    super();
    this._snapshot = createDefaultBaseUnitData(snapshot);
    this._name$ = new BehaviorSubject<string>(this._snapshot.name);
    this.name$ = this._name$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._name$.complete();
    this._snapshotChanged$.complete();
  }

  override getUnitId(): string {
    return this._snapshot.id;
  }

  override setName(name: string): void {
    this._snapshot.name = name;
    this._snapshot.updatedAt = Date.now();
    this._name$.next(name);
    this.incrementRev();
    this._notifyChange();
  }

  getName(): string {
    return this._snapshot.name;
  }

  setSnapshot(snapshot: IBaseUnitData): void {
    this.__replaceSnapshot(snapshot);
  }

  checkTableName(name: string, excludeTableId?: string): boolean {
    const existingNames = this.getTables()
      .filter((t) => t.id !== excludeTableId)
      .map((t) => t.name);
    return validateBaseTableName(name, existingNames).valid;
  }

  uniqueTableName(baseName: string, excludeTableId?: string): string {
    const existingNames = this.getTables()
      .filter((t) => t.id !== excludeTableId)
      .map((t) => t.name);
    return createUniqueBaseTableName(baseName, existingNames);
  }

  override getSnapshot(): IBaseUnitData {
    return this._snapshot;
  }

  save(): IBaseUnitData {
    return Tools.deepClone(this._snapshot);
  }

  override getRev(): number {
    return this._snapshot.rev;
  }

  override incrementRev(): void {
    this._snapshot.rev += 1;
  }

  override setRev(rev: number): void {
    this._snapshot.rev = rev;
  }

  getTables(): IBaseTable[] {
    return this._snapshot.tableOrder
      .map((id) => this._snapshot.tables[id])
      .filter((t): t is IBaseTable => Boolean(t));
  }

  getTable(tableId: string): IBaseTable | undefined {
    return this._snapshot.tables[tableId];
  }

  getActiveTableId(): string {
    return this._snapshot.activeTableId;
  }

  getActiveTable(): IBaseTable | undefined {
    return (
      this._snapshot.tables[this._snapshot.activeTableId] ??
      this._snapshot.tables[this._snapshot.tableOrder[0]]
    );
  }

  getActiveViewId(): string {
    const tbl = this.getActiveTable();
    if (!tbl) return this._snapshot.activeViewId;
    if (this._snapshot.activeViewId && tbl.views[this._snapshot.activeViewId]) {
      return this._snapshot.activeViewId;
    }
    return tbl.activeViewId || tbl.viewOrder[0] || '';
  }

  getActiveView(): IBaseView | undefined {
    const tbl = this.getActiveTable();
    if (!tbl) return undefined;
    const vid = this.getActiveViewId();
    return tbl.views[vid] ?? tbl.views[tbl.viewOrder[0]];
  }

  getWorkspaceMode(): 'table' | 'dashboard' {
    return this._snapshot.workspaceMode ?? 'table';
  }

  getDashboards(): IBaseDashboard[] {
    return this._snapshot.dashboards ?? [];
  }

  getActiveDashboard(): IBaseDashboard | undefined {
    const list = this.getDashboards();
    if (list.length === 0) return undefined;
    if (this._snapshot.activeDashboardId) {
      const found = list.find((d) => d.id === this._snapshot.activeDashboardId);
      if (found) return found;
    }
    return list[0];
  }

  evaluateCell(tableId: string, record: IBaseRecord, field: IBaseField): BaseCellValue {
    return resolveBaseCellValue(this._snapshot, tableId, record, field);
  }

  formatCell(tableId: string, field: IBaseField, value: BaseCellValue): string {
    return formatBaseCellValue(this._snapshot, tableId, field, value);
  }

  queryView(
    tableId?: string,
    viewId?: string,
    overrides?: IBaseViewQueryOverrides
  ): IBaseViewQueryResult {
    return queryBaseTableView(this._snapshot, tableId, viewId, overrides);
  }

  computeGanttTasks(tableId?: string, viewId?: string): IBaseGanttLayoutResult {
    return computeBaseGanttTasks(this._snapshot, tableId, viewId);
  }

  computeHierarchicalList(tableId?: string, viewId?: string): IBaseHierarchicalListResult {
    return computeBaseHierarchicalList(this._snapshot, tableId, viewId);
  }

  computeDashboardWidget(widget: IBaseDashboardWidget): IBaseDashboardWidgetResult {
    return computeBaseDashboardWidget(this._snapshot, widget);
  }

  computePivotView(tableId?: string, viewId?: string): IBasePivotComputedResult {
    return computeBasePivotView(this._snapshot, tableId, viewId);
  }

  getAccessRules(): IBaseRowAccessRule[] {
    return this._snapshot.accessRules ?? [];
  }

  getAutomations(): IBaseAutomationRule[] {
    return this._snapshot.automations ?? [];
  }

  getAutomationLogs(): IBaseAutomationRunLog[] {
    return this._snapshot.automationLogs ?? [];
  }

  // =========================================================================
  // Internal synchronous mutators invoked exclusively by IMutation handlers
  // =========================================================================

  __replaceSnapshot(nextSnapshot: IBaseUnitData): void {
    const prevId = this._snapshot.id;
    const normalized = createDefaultBaseUnitData({
      ...Tools.deepClone(nextSnapshot),
      id: nextSnapshot.id || prevId,
    });
    const prevName = this._snapshot.name;
    this._snapshot = normalized;
    this.incrementRev();
    if (this._snapshot.name !== prevName) {
      this._name$.next(this._snapshot.name);
    }
    this._notifyChange();
  }

  __applyTablesState(params: {
    name?: string;
    tableOrder: string[];
    tables: Record<string, IBaseTable>;
    activeTableId?: string;
    activeViewId?: string;
    workspaceMode?: 'table' | 'dashboard';
    automations?: IBaseAutomationRule[];
    automationLogs?: IBaseAutomationRunLog[];
    queuedWebhooks?: IBaseQueuedWebhook[];
    accessRules?: IBaseRowAccessRule[];
    externalReferences?: Record<string, IBaseFormulaExternalReference[]>;
    permissionsState?: IBasePermissionsState;
  }): void {
    const prevName = this._snapshot.name;
    if (params.name !== undefined) {
      this._snapshot.name = params.name;
    }
    this._snapshot.tableOrder = [...params.tableOrder];
    this._snapshot.tables = Tools.deepClone(params.tables);
    if (params.activeTableId !== undefined) {
      this._snapshot.activeTableId = params.activeTableId;
    }
    if (params.activeViewId !== undefined) {
      this._snapshot.activeViewId = params.activeViewId;
    }
    if (params.workspaceMode !== undefined) {
      this._snapshot.workspaceMode = params.workspaceMode;
    }
    if (params.automations !== undefined) {
      this._snapshot.automations = Tools.deepClone(params.automations);
    }
    if (params.automationLogs !== undefined) {
      this._snapshot.automationLogs = Tools.deepClone(params.automationLogs);
    }
    if (params.queuedWebhooks !== undefined) {
      this._snapshot.queuedWebhooks = Tools.deepClone(params.queuedWebhooks);
    }
    if (params.accessRules !== undefined) {
      this._snapshot.accessRules = Tools.deepClone(params.accessRules);
    }
    if (params.externalReferences !== undefined) {
      this._snapshot.externalReferences = Tools.deepClone(params.externalReferences);
    }
    if (params.permissionsState !== undefined) {
      this._snapshot.permissionsState = Tools.deepClone(params.permissionsState);
    }
    this._snapshot.updatedAt = Date.now();
    this.incrementRev();
    if (this._snapshot.name !== prevName) {
      this._name$.next(this._snapshot.name);
    }
    this._notifyChange();
  }

  __setActiveNavigation(params: {
    activeTableId?: string;
    activeViewId?: string;
    activeDashboardId?: string;
    workspaceMode?: 'table' | 'dashboard';
  }): void {
    if (params.activeTableId && this._snapshot.tables[params.activeTableId]) {
      this._snapshot.activeTableId = params.activeTableId;
      const tbl = this._snapshot.tables[params.activeTableId];
      if (!params.activeViewId) {
        this._snapshot.activeViewId = tbl.activeViewId || tbl.viewOrder[0] || '';
      }
    }
    if (params.activeViewId) {
      const tbl = this._snapshot.tables[this._snapshot.activeTableId];
      if (tbl && tbl.views[params.activeViewId]) {
        tbl.activeViewId = params.activeViewId;
        this._snapshot.activeViewId = params.activeViewId;
      }
    }
    if (params.activeDashboardId !== undefined) {
      this._snapshot.activeDashboardId = params.activeDashboardId;
    }
    if (params.workspaceMode !== undefined) {
      this._snapshot.workspaceMode = params.workspaceMode;
    }
    this._snapshot.updatedAt = Date.now();
    this.incrementRev();
    this._notifyChange();
  }

  __applyDashboardsState(params: {
    dashboards: IBaseDashboard[];
    activeDashboardId?: string;
    workspaceMode?: 'table' | 'dashboard';
  }): void {
    this._snapshot.dashboards = Tools.deepClone(params.dashboards);
    if (params.activeDashboardId !== undefined) {
      this._snapshot.activeDashboardId = params.activeDashboardId;
    }
    if (params.workspaceMode !== undefined) {
      this._snapshot.workspaceMode = params.workspaceMode;
    }
    this._snapshot.updatedAt = Date.now();
    this.incrementRev();
    this._notifyChange();
  }

  private _notifyChange(): void {
    this._snapshotChanged$.next(this._snapshot);
  }
}
