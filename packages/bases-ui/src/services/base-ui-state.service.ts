import { createIdentifier, Disposable, Tools } from '@univerjs/core';
import type { BaseViewType, IBasePeopleOption } from '@yudaocode/univer-bases';
import { BehaviorSubject, type Observable } from 'rxjs';

export const DEFAULT_BASE_VIEWPORT_WIDTH = 960;
export const DEFAULT_BASE_VIEWPORT_HEIGHT = 600;
export const DEFAULT_BASE_GUTTER_WIDTH = 72;
export const DEFAULT_BASE_HEADER_HEIGHT = 38;
export const DEFAULT_BASE_ROW_HEIGHT = 36;

export function resolveBaseGridRowHeight(rowHeightMode?: string): number {
  switch (rowHeightMode) {
    case 'compact':
      return 28;
    case 'short':
      return 32;
    case 'tall':
      return 56;
    case 'extraTall':
      return 84;
    case 'medium':
    default:
      return DEFAULT_BASE_ROW_HEIGHT;
  }
}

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

export interface IBaseViewLayoutMetrics {
  viewId: string;
  viewType: BaseViewType;
  gutterWidth: number;
  headerHeight: number;
  rowHeight: number;
  fieldIds: string[];
  fieldWidths: number[];
  recordIds: string[];
  viewportWidth: number;
  viewportHeight: number;
}

export interface BaseHitTestResult {
  region: 'cell' | 'header' | 'row-header' | 'group-header' | 'blank';
  type?: 'cell' | 'header' | 'rowHeader' | 'groupHeader' | 'blank';
  recordId?: string;
  fieldId?: string;
  rowIndex?: number;
  columnIndex?: number;
}

export function hitTestBaseViewLayout(
  layout: IBaseViewLayoutMetrics,
  viewport: IBaseViewport,
  x: number,
  y: number
): BaseHitTestResult | null {
  if (!Number.isFinite(x) || !Number.isFinite(y) || x < 0 || y < 0) {
    return null;
  }
  if (
    viewport.width <= 0 ||
    viewport.height <= 0 ||
    x >= viewport.width ||
    y >= viewport.height
  ) {
    return null;
  }

  const gutterWidth = Math.max(0, layout.gutterWidth);
  const headerHeight = Math.max(0, layout.headerHeight);
  const rowHeight = Math.max(1, layout.rowHeight);

  let colHit: { fieldId: string; columnIndex: number } | null = null;
  if (x >= gutterWidth) {
    const gridX = x - gutterWidth + Math.max(0, viewport.x);
    let accX = 0;
    for (let c = 0; c < layout.fieldIds.length; c++) {
      const w = Math.max(1, layout.fieldWidths[c] ?? 150);
      if (gridX >= accX && gridX < accX + w) {
        colHit = { fieldId: layout.fieldIds[c], columnIndex: c };
        break;
      }
      accX += w;
    }
  }

  let rowHit: { recordId: string; rowIndex: number } | null = null;
  if (y >= headerHeight) {
    const gridY = y - headerHeight + Math.max(0, viewport.y);
    const rIdx = Math.floor(gridY / rowHeight);
    if (rIdx >= 0 && rIdx < layout.recordIds.length) {
      rowHit = { recordId: layout.recordIds[rIdx], rowIndex: rIdx };
    }
  }

  if (y < headerHeight) {
    if (x >= gutterWidth && colHit) {
      return {
        region: 'header',
        type: 'header',
        fieldId: colHit.fieldId,
        columnIndex: colHit.columnIndex,
      };
    }
    return { region: 'blank', type: 'blank' };
  }

  if (x < gutterWidth) {
    if (rowHit) {
      return {
        region: 'row-header',
        type: 'rowHeader',
        recordId: rowHit.recordId,
        rowIndex: rowHit.rowIndex,
      };
    }
    return { region: 'blank', type: 'blank' };
  }

  if (colHit && rowHit) {
    return {
      region: 'cell',
      type: 'cell',
      recordId: rowHit.recordId,
      fieldId: colHit.fieldId,
      rowIndex: rowHit.rowIndex,
      columnIndex: colHit.columnIndex,
    };
  }

  return { region: 'blank', type: 'blank' };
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
  viewLayouts: Record<string, IBaseViewLayoutMetrics>;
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
  setViewLayout(viewId: string, layout: IBaseViewLayoutMetrics): void;
  getViewLayout(viewId: string): IBaseViewLayoutMetrics | null;
  getViewport(viewId: string): IBaseViewport;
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
    viewLayouts: {},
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
    const prev = cur.scrollOffsets[viewId];
    const nextX = Math.max(0, Number.isFinite(offset.x) ? offset.x : 0);
    const nextY = Math.max(0, Number.isFinite(offset.y) ? offset.y : 0);
    if (prev && prev.x === nextX && prev.y === nextY) return;
    this._state$.next({
      ...cur,
      scrollOffsets: {
        ...cur.scrollOffsets,
        [viewId]: { x: nextX, y: nextY },
      },
    });
  }

  getScrollOffset(viewId: string): { x: number; y: number } {
    const off = this.getState().scrollOffsets[viewId];
    return off ? { x: off.x, y: off.y } : { x: 0, y: 0 };
  }

  setViewLayout(viewId: string, layout: IBaseViewLayoutMetrics): void {
    const cur = this.getState();
    const prev = cur.viewLayouts[viewId];
    if (
      prev &&
      prev.viewType === layout.viewType &&
      prev.gutterWidth === layout.gutterWidth &&
      prev.headerHeight === layout.headerHeight &&
      prev.rowHeight === layout.rowHeight &&
      prev.viewportWidth === layout.viewportWidth &&
      prev.viewportHeight === layout.viewportHeight &&
      prev.fieldIds.length === layout.fieldIds.length &&
      prev.recordIds.length === layout.recordIds.length &&
      prev.fieldIds.every((id, i) => id === layout.fieldIds[i]) &&
      prev.fieldWidths.every((w, i) => w === layout.fieldWidths[i]) &&
      prev.recordIds.every((id, i) => id === layout.recordIds[i])
    ) {
      return;
    }
    this._state$.next({
      ...cur,
      viewLayouts: {
        ...cur.viewLayouts,
        [viewId]: {
          ...layout,
          fieldIds: [...layout.fieldIds],
          fieldWidths: [...layout.fieldWidths],
          recordIds: [...layout.recordIds],
        },
      },
    });
  }

  getViewLayout(viewId: string): IBaseViewLayoutMetrics | null {
    const layout = this.getState().viewLayouts[viewId];
    if (!layout) return null;
    return {
      ...layout,
      fieldIds: [...layout.fieldIds],
      fieldWidths: [...layout.fieldWidths],
      recordIds: [...layout.recordIds],
    };
  }

  getViewport(viewId: string): IBaseViewport {
    const offset = this.getScrollOffset(viewId);
    const layout = this.getState().viewLayouts[viewId];
    return {
      x: offset.x,
      y: offset.y,
      width:
        layout && layout.viewportWidth > 0 ? layout.viewportWidth : DEFAULT_BASE_VIEWPORT_WIDTH,
      height:
        layout && layout.viewportHeight > 0 ? layout.viewportHeight : DEFAULT_BASE_VIEWPORT_HEIGHT,
    };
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
    const cur = this.getState();
    if (
      cur.mountedView?.viewId === mounted?.viewId &&
      cur.mountedView?.viewType === mounted?.viewType
    ) {
      return;
    }
    this._state$.next({ ...cur, mountedView: mounted });
  }

  triggerRefresh(): void {
    const cur = this.getState();
    this._state$.next({ ...cur, refreshRevision: cur.refreshRevision + 1 });
  }
}
