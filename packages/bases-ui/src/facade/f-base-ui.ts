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
} from '@yudaocode/univer-bases';
import {
  BASE_INSPECTOR_SIDEBAR_ID,
  openBaseInspectorSidebar,
   renderOrEnsureUIStateService,
} from './ui-facade-bridge';
import type {
  BaseSelection,
  IBaseUIStateService,
  IScrollToRecordOptions,
  IStartEditingCellInput,
} from '../services/base-ui-state.service';
import type { FBaseRenderedView } from './f-base-rendered-view';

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

  scrollToField(_fieldId: string, options: IScrollToRecordOptions = {}): void {
    const viewId = options.viewId ?? this.getActiveViewId() ?? '__default__';
    this._uiStateService.setScrollOffset(viewId, {
      x: options.x ?? 0,
      y: options.y ?? 0,
    });
  }

  scrollToRecord(_recordId: string, options: IScrollToRecordOptions = {}): void {
    const viewId = options.viewId ?? this.getActiveViewId() ?? '__default__';
    this._uiStateService.setScrollOffset(viewId, {
      x: options.x ?? 0,
      y: options.y ?? 0,
    });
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
    return null;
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
