import {
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { FBase as FCoreBase } from '@univerjs/core/facade';
import { ISidebarService } from '@univerjs/ui';
import {
  type BaseUnitModel,
  type IBasePeopleOption,
  IBaseSelectionService,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SetBaseWorkspaceModeCommand,
} from '@yudaocode/univer-bases';
import {
  type BaseSelection,
  DEFAULT_BASE_GUTTER_WIDTH,
  DEFAULT_BASE_HEADER_HEIGHT,
  DEFAULT_BASE_VIEWPORT_HEIGHT,
  DEFAULT_BASE_VIEWPORT_WIDTH,
  hitTestBaseViewLayout,
  type IBaseUIStateService,
  type IBaseViewLayoutMetrics,
  type IBaseViewport,
  type IScrollToRecordOptions,
  type IStartEditingCellInput,
  resolveBaseGridRowHeight,
} from '@yudaocode/univer-bases-ui';
import { FBaseRenderedView } from './f-base-rendered-view';
import {
  BASE_INSPECTOR_SIDEBAR_ID,
  openBaseInspectorSidebar,
  renderOrEnsureUIStateService,
} from './ui-facade-bridge';

export class FBaseUI extends FCoreBase {
  private readonly _uiStateService: IBaseUIStateService;

  constructor(
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService,
    @IUniverInstanceService private readonly _instanceService: IUniverInstanceService
  ) {
    super();
    this._uiStateService = renderOrEnsureUIStateService(this._injector);
  }

  private _getActiveBaseModel(): BaseUnitModel | null {
    return (
      this._instanceService.getCurrentUnitOfType<BaseUnitModel>(UniverInstanceType.UNIVER_BASE) ??
      null
    );
  }

  private _resolveOwnerForView(viewId: string): { model: BaseUnitModel; tableId: string } | null {
    const active = this._getActiveBaseModel();
    if (active) {
      const snap = active.getSnapshot();
      const activeTid = active.getActiveTableId();
      if (snap.tables[activeTid]?.views[viewId]) {
        return { model: active, tableId: activeTid };
      }
      const otherTbl = Object.values(snap.tables).find((t) => Boolean(t.views[viewId]));
      if (otherTbl) {
        return { model: active, tableId: otherTbl.id };
      }
    }

    const units = this._instanceService.getAllUnitsForType<BaseUnitModel>(
      UniverInstanceType.UNIVER_BASE
    );
    for (const unit of units) {
      const snap = unit.getSnapshot();
      const found = Object.values(snap.tables).find((t) => Boolean(t.views[viewId]));
      if (found) {
        return { model: unit, tableId: found.id };
      }
    }
    return null;
  }

  private _resolveLayoutForView(viewId: string): IBaseViewLayoutMetrics | null {
    const registered = this._uiStateService.getViewLayout(viewId);
    const owner = this._resolveOwnerForView(viewId);
    if (!owner) {
      return registered;
    }

    const selectionSearch = this._injector.has(IBaseSelectionService)
      ? this._injector.get(IBaseSelectionService).getState().searchQuery
      : '';
    const query = owner.model.queryView(
      owner.tableId,
      viewId,
      selectionSearch ? { searchQuery: selectionSearch } : undefined
    );
    const viewRowHeightMode = (
      query.view.config as { rowHeight?: string } | undefined
    )?.rowHeight;

    const fieldIds = query.visibleFields.map((f) => f.id);
    const fieldWidths = query.visibleFields.map(
      (f, idx) =>
        query.view.fieldSettings?.[f.id]?.width ??
        f.width ??
        (registered && registered.fieldIds[idx] === f.id ? registered.fieldWidths[idx] : undefined) ??
        150
    );
    const recordIds = query.rows.map((r) => r.recordId);

    const resolved: IBaseViewLayoutMetrics = {
      viewId,
      viewType: query.view.type,
      gutterWidth: registered?.gutterWidth ?? DEFAULT_BASE_GUTTER_WIDTH,
      headerHeight: registered?.headerHeight ?? DEFAULT_BASE_HEADER_HEIGHT,
      rowHeight: registered?.rowHeight ?? resolveBaseGridRowHeight(viewRowHeightMode),
      fieldIds,
      fieldWidths,
      recordIds,
      viewportWidth:
        registered && registered.viewportWidth > 0
          ? registered.viewportWidth
          : DEFAULT_BASE_VIEWPORT_WIDTH,
      viewportHeight:
        registered && registered.viewportHeight > 0
          ? registered.viewportHeight
          : DEFAULT_BASE_VIEWPORT_HEIGHT,
    };
    this._uiStateService.setViewLayout(viewId, resolved);
    return resolved;
  }

  private _resolveViewportForView(viewId: string): IBaseViewport {
    const layout = this._resolveLayoutForView(viewId);
    const offset = this._uiStateService.getScrollOffset(viewId);
    return {
      x: offset.x,
      y: offset.y,
      width:
        layout && layout.viewportWidth > 0 ? layout.viewportWidth : DEFAULT_BASE_VIEWPORT_WIDTH,
      height:
        layout && layout.viewportHeight > 0 ? layout.viewportHeight : DEFAULT_BASE_VIEWPORT_HEIGHT,
    };
  }

  async activateTable(tableId: string): Promise<void> {
    let model = this._getActiveBaseModel();
    if (!model || !model.getSnapshot().tables[tableId]) {
      const units = this._instanceService.getAllUnitsForType<BaseUnitModel>(
        UniverInstanceType.UNIVER_BASE
      );
      const owner = units.find((u) => Boolean(u.getSnapshot().tables[tableId]));
      if (owner) {
        this._instanceService.setCurrentUnitForType(owner.getUnitId());
        model = owner;
      }
    }
    if (!model) return;
    this._commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
      unitId: model.getUnitId(),
      tableId,
    });
  }

  async activateView(viewId: string): Promise<void> {
    let model = this._getActiveBaseModel();
    if (
      !model ||
      !Object.values(model.getSnapshot().tables).some((t) => Boolean(t.views[viewId]))
    ) {
      const units = this._instanceService.getAllUnitsForType<BaseUnitModel>(
        UniverInstanceType.UNIVER_BASE
      );
      const owner = units.find((u) =>
        Object.values(u.getSnapshot().tables).some((t) => Boolean(t.views[viewId]))
      );
      if (owner) {
        this._instanceService.setCurrentUnitForType(owner.getUnitId());
        model = owner;
      }
    }
    if (!model) return;
    const snap = model.getSnapshot();
    let owningTableId = model.getActiveTableId();
    if (!snap.tables[owningTableId]?.views[viewId]) {
      const foundTable = Object.values(snap.tables).find((t) => Boolean(t.views[viewId]));
      if (foundTable) {
        owningTableId = foundTable.id;
      }
    }
    this._commandService.syncExecuteCommand(SetActiveBaseViewCommand.id, {
      unitId: model.getUnitId(),
      tableId: owningTableId,
      viewId,
    });
  }

  async activateDashboard(dashboardId: string): Promise<void> {
    let model = this._getActiveBaseModel();
    if (!model || !model.getDashboards().some((d) => d.id === dashboardId)) {
      const units = this._instanceService.getAllUnitsForType<BaseUnitModel>(
        UniverInstanceType.UNIVER_BASE
      );
      const owner = units.find((u) => u.getDashboards().some((d) => d.id === dashboardId));
      if (owner) {
        this._instanceService.setCurrentUnitForType(owner.getUnitId());
        model = owner;
      }
    }
    if (!model) return;
    this._commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
      unitId: model.getUnitId(),
      mode: 'dashboard',
      dashboardId,
    });
  }

  getActiveDashboardId(): string | null {
    const model = this._getActiveBaseModel();
    if (!model) return null;
    return model.getActiveDashboard()?.id ?? null;
  }

  openLeftSidebar(): void {
    this._uiStateService.setLeftSidebarOpen(true);
  }

  closeLeftSidebar(): void {
    this._uiStateService.setLeftSidebarOpen(false);
  }

  openRightSidebar(): void {
    this._uiStateService.setRightSidebarOpen(true);
    if (this._injector.has(ISidebarService)) {
      openBaseInspectorSidebar(this._injector.get(ISidebarService));
    }
  }

  closeRightSidebar(): void {
    this._uiStateService.setRightSidebarOpen(false);
    if (this._injector.has(ISidebarService)) {
      const sidebarService = this._injector.get(ISidebarService);
      if (sidebarService.visible && sidebarService.options?.id === BASE_INSPECTOR_SIDEBAR_ID) {
        sidebarService.close(BASE_INSPECTOR_SIDEBAR_ID);
      }
    }
  }

  openRecordDetail(recordId: string): void {
    this._uiStateService.setDraftRecordValues(null);
    if (this._injector.has(IBaseSelectionService)) {
      this._injector.get(IBaseSelectionService).openRecordDrawer(recordId);
    }
  }

  closeRecordDetail(): void {
    this._uiStateService.setDraftRecordValues(null);
    if (this._injector.has(IBaseSelectionService)) {
      this._injector.get(IBaseSelectionService).openRecordDrawer(null);
    }
  }

  openDraftRecordDetail(values: Record<string, unknown> = {}): void {
    if (this._injector.has(IBaseSelectionService)) {
      this._injector.get(IBaseSelectionService).openRecordDrawer(null);
    }
    this._uiStateService.setDraftRecordValues(values);
  }

  openFieldConfigPanel(fieldId: string): void {
    this._uiStateService.setConfiguringFieldId(fieldId);
  }

  openViewSettingsPanel(viewId: string): void {
    this._uiStateService.setConfiguringViewId(viewId);
  }

  scrollToField(fieldId: string, options: IScrollToRecordOptions = {}): void {
    const viewId = options.viewId ?? this.getActiveViewId() ?? '__default__';
    const current = this._uiStateService.getScrollOffset(viewId);
    let targetX = current.x;

    if (typeof options.x === 'number' && Number.isFinite(options.x)) {
      targetX = Math.max(0, options.x);
    } else if (fieldId) {
      const layout = this._resolveLayoutForView(viewId);
      if (layout) {
        const colIdx = layout.fieldIds.indexOf(fieldId);
        if (colIdx >= 0) {
          let colStart = 0;
          for (let i = 0; i < colIdx; i++) {
            colStart += Math.max(1, layout.fieldWidths[i] ?? 150);
          }
          const colWidth = Math.max(1, layout.fieldWidths[colIdx] ?? 150);
          const visibleGridWidth = Math.max(0, layout.viewportWidth - layout.gutterWidth);
          if (options.align === 'center') {
            targetX = Math.max(0, colStart - Math.max(0, (visibleGridWidth - colWidth) / 2));
          } else if (options.align === 'end') {
            targetX = Math.max(0, colStart - Math.max(0, visibleGridWidth - colWidth));
          } else {
            targetX = colStart;
          }
        }
      }
    }

    const targetY =
      typeof options.y === 'number' && Number.isFinite(options.y)
        ? Math.max(0, options.y)
        : current.y;

    this._uiStateService.setScrollOffset(viewId, { x: targetX, y: targetY });
  }

  scrollToRecord(recordId: string, options: IScrollToRecordOptions = {}): void {
    const viewId = options.viewId ?? this.getActiveViewId() ?? '__default__';
    const current = this._uiStateService.getScrollOffset(viewId);
    let targetY = current.y;

    if (typeof options.y === 'number' && Number.isFinite(options.y)) {
      targetY = Math.max(0, options.y);
    } else if (recordId) {
      const layout = this._resolveLayoutForView(viewId);
      if (layout) {
        const rowIdx = layout.recordIds.indexOf(recordId);
        if (rowIdx >= 0) {
          const rowStart = rowIdx * Math.max(1, layout.rowHeight);
          const visibleGridHeight = Math.max(0, layout.viewportHeight - layout.headerHeight);
          if (options.align === 'center') {
            targetY = Math.max(
              0,
              rowStart - Math.max(0, (visibleGridHeight - layout.rowHeight) / 2)
            );
          } else if (options.align === 'end') {
            targetY = Math.max(0, rowStart - Math.max(0, visibleGridHeight - layout.rowHeight));
          } else {
            targetY = rowStart;
          }
        }
      }
    }

    const targetX =
      typeof options.x === 'number' && Number.isFinite(options.x)
        ? Math.max(0, options.x)
        : current.x;

    this._uiStateService.setScrollOffset(viewId, { x: targetX, y: targetY });
  }

  getSelection(): BaseSelection | null {
    return this._uiStateService.getSelection();
  }

  setSelection(selection: BaseSelection | null): void {
    this._uiStateService.setSelection(selection);
    if (this._injector.has(IBaseSelectionService)) {
      const selService = this._injector.get(IBaseSelectionService);
      if (!selection) {
        selService.clearSelection();
      } else if (Array.isArray(selection.recordIds)) {
        selService.setSelectedRecords(selection.recordIds);
      } else if (typeof selection.recordId === 'string') {
        selService.setSelectedRecords([selection.recordId]);
      }
    }
  }

  startEditingCell(input: IStartEditingCellInput): void {
    if (this._uiStateService.getState().disableEdit) {
      return;
    }
    const currentSel = this._uiStateService.getSelection();
    if (
      !currentSel ||
      currentSel.recordId !== input.recordId ||
      currentSel.fieldId !== input.fieldId
    ) {
      this.setSelection({
        type: 'cell',
        tableId: input.tableId ?? this.getActiveTableId() ?? undefined,
        viewId: input.viewId ?? this.getActiveViewId() ?? undefined,
        recordId: input.recordId,
        fieldId: input.fieldId,
      });
    }
    this._uiStateService.setEditingCell(input);
  }

  stopEditingCell(): void {
    this._uiStateService.setEditingCell(null);
  }

  getActiveTableId(): string | null {
    const model = this._getActiveBaseModel();
    if (!model) return null;
    return model.getActiveTable()?.id ?? null;
  }

  getActiveViewId(): string | null {
    const model = this._getActiveBaseModel();
    if (!model) return null;
    const vid = model.getActiveView()?.id;
    return vid || null;
  }

  getRenderedView(): FBaseRenderedView | null {
    const model = this._getActiveBaseModel();
    if (!model) return null;
    const activeTable = model.getActiveTable();
    const activeView = model.getActiveView();
    if (!activeTable || !activeView) return null;

    const viewId = activeView.id;
    const viewType = activeView.type;
    this._resolveLayoutForView(viewId);

    return new FBaseRenderedView(
      viewId,
      viewType,
      this._uiStateService,
      (x, y) => {
        const layout = this._resolveLayoutForView(viewId);
        if (!layout) return null;
        return hitTestBaseViewLayout(layout, this._resolveViewportForView(viewId), x, y);
      },
      () => this._resolveViewportForView(viewId)
    );
  }

  getPersonOptions(): IBasePeopleOption[] {
    return this._uiStateService.getPersonOptions();
  }

  setPersonOptions(options: IBasePeopleOption[]): void {
    this._uiStateService.setPersonOptions(options);
  }

  getGroupOptions(): IBasePeopleOption[] {
    return this._uiStateService.getGroupOptions();
  }

  setGroupOptions(options: IBasePeopleOption[]): void {
    this._uiStateService.setGroupOptions(options);
  }
}
