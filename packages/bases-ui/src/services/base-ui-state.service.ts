import { createIdentifier, Disposable, Tools } from '@univerjs/core';
import type { BaseViewType, IBasePeopleOption } from '@yudaocode/univer-bases';
import { BehaviorSubject, type Observable } from 'rxjs';

export interface BaseSelection {
  type?: 'cell' | 'range' | 'records';
  tableId?: string;
  viewId?: string;
  recordId?: string;
  recordIds?: string[];
  fieldId?: string;
  fieldIds?: string[];
  startRow?: number;
  endRow?: number;
  startColumn?: number;
  endColumn?: number;
  [key: string]: unknown;
}

export interface IScrollToRecordOptions {
  viewId?: string;
  x?: number;
  y?: number;
  align?: 'start' | 'center' | 'end';
}

export interface IStartEditingCellInput {
  tableId?: string;
  viewId?: string;
  recordId: string;
  fieldId: string;
  initialValue?: unknown;
}

export interface IBaseViewport {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface BaseHitTestResult {
  type: 'cell' | 'header' | 'rowHeader' | 'groupHeader';
  recordId?: string;
  fieldId?: string;
  rowIndex?: number;
  columnIndex?: number;
}

export interface IBaseUIState {
  leftSidebarOpen: boolean;
  rightSidebarOpen: boolean;
  draftRecordValues: Record<string, unknown> | null;
  configuringFieldId: string | null;
  configuringViewId: string | null;
  selection: BaseSelection | null;
  editingCell: IStartEditingCellInput | null;
  scrollOffsets: Record<string, { x: number; y: number }>;
  personOptions: IBasePeopleOption[];
  groupOptions: IBasePeopleOption[];
  disableEdit: boolean;
  mountedView: { viewId: string; viewType: BaseViewType } | null;
  refreshRevision: number;
}

export interface IBaseUIStateService {
  readonly state$: Observable<IBaseUIState>;
  getState(): IBaseUIState;
  setLeftSidebarOpen(open: boolean): void;
  setRightSidebarOpen(open: boolean): void;
  setDraftRecordValues(values: Record<string, unknown> | null): void;
  setConfiguringFieldId(fieldId: string | null): void;
  setConfiguringViewId(viewId: string | null): void;
  setSelection(selection: BaseSelection | null): void;
  getSelection(): BaseSelection | null;
  setEditingCell(input: IStartEditingCellInput | null): void;
  getEditingCell(): IStartEditingCellInput | null;
  setScrollOffset(viewId: string, offset: { x: number; y: number }): void;
  getScrollOffset(viewId: string): { x: number; y: number };
  setPersonOptions(options: IBasePeopleOption[]): void;
  getPersonOptions(): IBasePeopleOption[];
  setGroupOptions(options: IBasePeopleOption[]): void;
  getGroupOptions(): IBasePeopleOption[];
  setDisableEdit(disableEdit: boolean): void;
  setMountedView(mounted: { viewId: string; viewType: BaseViewType } | null): void;
  triggerRefresh(): void;
}

export const IBaseUIStateService = createIdentifier<IBaseUIStateService>(
  'univer.bases-ui.state.service'
);

export class BaseUIStateService extends Disposable implements IBaseUIStateService {
  private readonly _state$ = new BehaviorSubject<IBaseUIState>({
    leftSidebarOpen: true,
    rightSidebarOpen: false,
    draftRecordValues: null,
    configuringFieldId: null,
    configuringViewId: null,
    selection: null,
    editingCell: null,
    scrollOffsets: {},
    personOptions: [],
    groupOptions: [],
    disableEdit: false,
    mountedView: null,
    refreshRevision: 0,
  });

  readonly state$: Observable<IBaseUIState> = this._state$.asObservable();

  override dispose(): void {
    super.dispose();
    this._state$.complete();
  }

  getState(): IBaseUIState {
    return this._state$.getValue();
  }

  setLeftSidebarOpen(open: boolean): void {
    this._state$.next({ ...this.getState(), leftSidebarOpen: open });
  }

  setRightSidebarOpen(open: boolean): void {
    this._state$.next({ ...this.getState(), rightSidebarOpen: open });
  }

  setDraftRecordValues(values: Record<string, unknown> | null): void {
    this._state$.next({
      ...this.getState(),
      draftRecordValues: values ? Tools.deepClone(values) : null,
    });
  }

  setConfiguringFieldId(fieldId: string | null): void {
    this._state$.next({ ...this.getState(), configuringFieldId: fieldId });
  }

  setConfiguringViewId(viewId: string | null): void {
    this._state$.next({ ...this.getState(), configuringViewId: viewId });
  }

  setSelection(selection: BaseSelection | null): void {
    this._state$.next({
      ...this.getState(),
      selection: selection ? Tools.deepClone(selection) : null,
    });
  }

  getSelection(): BaseSelection | null {
    const sel = this.getState().selection;
    return sel ? Tools.deepClone(sel) : null;
  }

  setEditingCell(input: IStartEditingCellInput | null): void {
    this._state$.next({
      ...this.getState(),
      editingCell: input ? Tools.deepClone(input) : null,
    });
  }

  getEditingCell(): IStartEditingCellInput | null {
    const ed = this.getState().editingCell;
    return ed ? Tools.deepClone(ed) : null;
  }

  setScrollOffset(viewId: string, offset: { x: number; y: number }): void {
    const cur = this.getState();
    this._state$.next({
      ...cur,
      scrollOffsets: {
        ...cur.scrollOffsets,
        [viewId]: { x: offset.x, y: offset.y },
      },
    });
  }

  getScrollOffset(viewId: string): { x: number; y: number } {
    return this.getState().scrollOffsets[viewId] ?? { x: 0, y: 0 };
  }

  setPersonOptions(options: IBasePeopleOption[]): void {
    this._state$.next({
      ...this.getState(),
      personOptions: options.map((o) => ({ ...o })),
    });
  }

  getPersonOptions(): IBasePeopleOption[] {
    return this.getState().personOptions.map((o) => ({ ...o }));
  }

  setGroupOptions(options: IBasePeopleOption[]): void {
    this._state$.next({
      ...this.getState(),
      groupOptions: options.map((o) => ({ ...o })),
    });
  }

  getGroupOptions(): IBasePeopleOption[] {
    return this.getState().groupOptions.map((o) => ({ ...o }));
  }

  setDisableEdit(disableEdit: boolean): void {
    this._state$.next({ ...this.getState(), disableEdit });
  }

  setMountedView(mounted: { viewId: string; viewType: BaseViewType } | null): void {
    this._state$.next({ ...this.getState(), mountedView: mounted });
  }

  triggerRefresh(): void {
    const cur = this.getState();
    this._state$.next({ ...cur, refreshRevision: cur.refreshRevision + 1 });
  }
}
