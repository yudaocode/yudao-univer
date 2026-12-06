import { generateRandomId, type ICommandService, type Injector, Tools } from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  type BoardChartType,
  type BoardMindmapDirection,
  type BoardUnitModel,
  canUserEditBoardElement,
  DeleteBoardElementsCommand,
  getMindmapDescendantIds,
  type IBoardChartElement,
  type IBoardChartSeries,
  type IBoardMindmapElement,
  type IBoardPermissionConfig,
  IBoardSelectionService,
  type IBoardTableElement,
  LayoutBoardMindmapCommand,
  resolveElementGoverningFrameId,
  SetBoardPermissionCommand,
  UpdateBoardElementsCommand,
} from '@yudaocode/univer-boards';

// ============================================================================
// 1. FBoardMindMapNode & FBoardMindMap
// ============================================================================

export class FBoardMindMapNode extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _nodeId: string
  ) {
    super();
  }

  getId(): string {
    return this._nodeId;
  }

  getData(): IBoardMindmapElement | undefined {
    const el = this._model.getElement(this._nodeId);
    return el && el.type === 'mindmap' ? Tools.deepClone(el) : undefined;
  }

  getText(): string {
    return this.getData()?.text ?? '';
  }

  setText(text: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, patch: { text } }],
    });
  }

  getParentId(): string | undefined {
    return this.getData()?.parentId;
  }

  getParent(): FBoardMindMapNode | null {
    const pid = this.getParentId();
    if (!pid) return null;
    const parentEl = this._model.getElement(pid);
    if (!parentEl || parentEl.type !== 'mindmap') return null;
    return new FBoardMindMapNode(this._model, this._commandService, pid);
  }

  getChildren(): FBoardMindMapNode[] {
    return this._model
      .getElementsOrdered()
      .filter((el): el is IBoardMindmapElement => el.type === 'mindmap' && el.parentId === this._nodeId)
      .map((child) => new FBoardMindMapNode(this._model, this._commandService, child.id));
  }

  isCollapsed(): boolean {
    return Boolean(this.getData()?.collapsed);
  }

  setCollapsed(collapsed: boolean): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, patch: { collapsed } }],
    });
  }

  toggleCollapse(): boolean {
    return this.setCollapsed(!this.isCollapsed());
  }

  getDirection(): BoardMindmapDirection {
    return this.getData()?.direction ?? 'both';
  }

  getBranchColor(): string {
    return this.getData()?.branchColor ?? '#2563EB';
  }

  setBranchColor(branchColor: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, patch: { branchColor } }],
    });
  }

  addChild(text?: string): FBoardMindMapNode | null {
    const childId = `mindmap-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
      unitId: this._model.getUnitId(),
      parentId: this._nodeId,
      id: childId,
      text,
    });
    if (!ok) return null;
    return new FBoardMindMapNode(this._model, this._commandService, childId);
  }

  addSibling(text?: string): FBoardMindMapNode | null {
    const siblingId = `mindmap-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
      unitId: this._model.getUnitId(),
      nodeId: this._nodeId,
      id: siblingId,
      text,
    });
    if (!ok) return null;
    return new FBoardMindMapNode(this._model, this._commandService, siblingId);
  }

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elementIds: [this._nodeId],
    });
  }
}

export class FBoardMindMap extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _rootId: string
  ) {
    super();
  }

  getId(): string {
    return this._rootId;
  }

  getRoot(): FBoardMindMapNode {
    return new FBoardMindMapNode(this._model, this._commandService, this._rootId);
  }

  getNodes(): FBoardMindMapNode[] {
    const map = this._model.getElementsMap();
    const root = map[this._rootId];
    if (!root || root.type !== 'mindmap') return [];
    const descIds = getMindmapDescendantIds(map, this._rootId);
    return [this._rootId, ...descIds].map(
      (id) => new FBoardMindMapNode(this._model, this._commandService, id)
    );
  }

  getNodeById(nodeId: string): FBoardMindMapNode | null {
    const nodes = this.getNodes();
    return nodes.find((n) => n.getId() === nodeId) ?? null;
  }

  layout(options?: { horizontalGap?: number; verticalGap?: number }): boolean {
    return this._commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
      unitId: this._model.getUnitId(),
      rootId: this._rootId,
      ...options,
    });
  }

  expandAll(): boolean {
    const updates = this.getNodes()
      .filter((n) => n.isCollapsed())
      .map((n) => ({ id: n.getId(), patch: { collapsed: false } }));
    if (updates.length === 0) return true;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates,
    });
  }

  collapseAll(): boolean {
    const updates = this.getNodes()
      .filter((n) => n.getChildren().length > 0 && !n.isCollapsed())
      .map((n) => ({ id: n.getId(), patch: { collapsed: true } }));
    if (updates.length === 0) return true;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates,
    });
  }
}

// ============================================================================
// 2. FBoardTable
// ============================================================================

export class FBoardTable extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _elementId: string
  ) {
    super();
  }

  getId(): string {
    return this._elementId;
  }

  getData(): IBoardTableElement | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'table' ? Tools.deepClone(el) : undefined;
  }

  getTitle(): string {
    return this.getData()?.title ?? '';
  }

  setTitle(title: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { title } }],
    });
  }

  getHeaders(): string[] {
    return this.getData()?.headers ?? [];
  }

  setHeaders(headers: string[]): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { headers: [...headers] } }],
    });
  }

  getRows(): string[][] {
    return this.getData()?.rows ?? [];
  }

  getRowCount(): number {
    return this.getRows().length;
  }

  getColumnCount(): number {
    return this.getHeaders().length;
  }

  getCellValue(rowIndex: number, colIndex: number): string {
    const rows = this.getRows();
    return rows[rowIndex]?.[colIndex] ?? '';
  }

  setCellValue(rowIndex: number, colIndex: number, value: string): boolean {
    const data = this.getData();
    if (!data) return false;
    if (rowIndex < 0 || rowIndex >= data.rows.length || colIndex < 0 || colIndex >= data.headers.length) {
      return false;
    }
    const nextRows = data.rows.map((r) => [...r]);
    while (nextRows[rowIndex].length <= colIndex) {
      nextRows[rowIndex].push('');
    }
    nextRows[rowIndex][colIndex] = value;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { rows: nextRows } }],
    });
  }

  insertRow(rowIndex?: number, cells?: string[]): boolean {
    const data = this.getData();
    if (!data) return false;
    const colCount = Math.max(1, data.headers.length);
    const normalizedRow = Array.from({ length: colCount }, (_, idx) => cells?.[idx] ?? '');
    const nextRows = data.rows.map((r) => [...r]);
    const idx =
      rowIndex === undefined
        ? nextRows.length
        : Math.max(0, Math.min(nextRows.length, rowIndex));
    nextRows.splice(idx, 0, normalizedRow);
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            rows: nextRows,
            height: Math.max(data.height, 44 + (nextRows.length + 1) * 30),
          },
        },
      ],
    });
  }

  deleteRow(rowIndex: number): boolean {
    const data = this.getData();
    if (!data || rowIndex < 0 || rowIndex >= data.rows.length) return false;
    const nextRows = data.rows.filter((_, idx) => idx !== rowIndex);
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { rows: nextRows } }],
    });
  }

  insertColumn(colIndex?: number, header = '新增列', defaultCell = ''): boolean {
    const data = this.getData();
    if (!data) return false;
    const nextHeaders = [...data.headers];
    const idx =
      colIndex === undefined
        ? nextHeaders.length
        : Math.max(0, Math.min(nextHeaders.length, colIndex));
    nextHeaders.splice(idx, 0, header);
    const nextRows = data.rows.map((row) => {
      const copy = [...row];
      copy.splice(idx, 0, defaultCell);
      return copy;
    });
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            headers: nextHeaders,
            rows: nextRows,
            width: Math.max(data.width, nextHeaders.length * 96),
          },
        },
      ],
    });
  }

  deleteColumn(colIndex: number): boolean {
    const data = this.getData();
    if (!data || colIndex < 0 || colIndex >= data.headers.length || data.headers.length <= 1) {
      return false;
    }
    const nextHeaders = data.headers.filter((_, idx) => idx !== colIndex);
    const nextRows = data.rows.map((row) => row.filter((_, idx) => idx !== colIndex));
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { headers: nextHeaders, rows: nextRows } }],
    });
  }
}

// ============================================================================
// 3. FBoardChart
// ============================================================================

export class FBoardChart extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _elementId: string
  ) {
    super();
  }

  getId(): string {
    return this._elementId;
  }

  getData(): IBoardChartElement | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'chart' ? Tools.deepClone(el) : undefined;
  }

  getTitle(): string {
    return this.getData()?.title ?? '';
  }

  setTitle(title: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { title } }],
    });
  }

  getChartType(): BoardChartType {
    return this.getData()?.chartType ?? 'bar';
  }

  setChartType(chartType: BoardChartType): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { chartType } }],
    });
  }

  getCategories(): string[] {
    return this.getData()?.categories ?? [];
  }

  setCategories(categories: string[]): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { categories: [...categories] } }],
    });
  }

  getSeries(): IBoardChartSeries[] {
    return this.getData()?.series ?? [];
  }

  setSeries(series: IBoardChartSeries[]): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: { series: series.map((s) => ({ ...s, values: [...s.values] })) },
        },
      ],
    });
  }

  addSeries(seriesItem: IBoardChartSeries): boolean {
    const current = this.getSeries();
    return this.setSeries([...current, { ...seriesItem, values: [...seriesItem.values] }]);
  }

  updateData(categories: string[], series: IBoardChartSeries[]): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            categories: [...categories],
            series: series.map((s) => ({ ...s, values: [...s.values] })),
          },
        },
      ],
    });
  }
}

// ============================================================================
// 4. FBoardElementPermission & FBoardPermission
// ============================================================================

export class FBoardElementPermission extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _injector: Injector,
    private readonly _elementId: string
  ) {
    super();
  }

  getElementId(): string {
    return this._elementId;
  }

  private _currentUserId(): string {
    return this._injector.has(IBoardSelectionService)
      ? this._injector.get(IBoardSelectionService).getCurrentUserId()
      : 'user-local';
  }

  isLocked(): boolean {
    const el = this._model.getElement(this._elementId);
    if (el?.locked) return true;
    const perms = this._model.getPermissions();
    return Boolean(perms?.lockedElementIds?.includes(this._elementId));
  }

  setLocked(locked: boolean): boolean {
    const currentPerms: IBoardPermissionConfig = this._model.getPermissions() ?? {};
    const existingSet = new Set<string>(currentPerms.lockedElementIds ?? []);
    if (locked) {
      existingSet.add(this._elementId);
    } else {
      existingSet.delete(this._elementId);
    }
    const nextPerms: IBoardPermissionConfig = {
      ...currentPerms,
      lockedElementIds: Array.from(existingSet),
    };
    return this._commandService.syncExecuteCommand(SetBoardPermissionCommand.id, {
      unitId: this._model.getUnitId(),
      permissions: nextPerms,
    });
  }

  canEdit(userId?: string): boolean {
    return canUserEditBoardElement(
      this._model.getSnapshot(),
      this._elementId,
      userId ?? this._currentUserId()
    );
  }

  canDelete(userId?: string): boolean {
    return this.canEdit(userId);
  }

  getFrameEditors(): string[] | undefined {
    const snap = this._model.getSnapshot();
    const el = snap.elements[this._elementId];
    if (!el) return undefined;
    const frameId = resolveElementGoverningFrameId(el, snap);
    if (!frameId) return undefined;
    const list = snap.permissions?.frameEditors?.[frameId];
    return list ? [...list] : undefined;
  }

  setFrameEditors(editorUserIds: string[] | null): boolean {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'frame') return false;
    const currentPerms: IBoardPermissionConfig = this._model.getPermissions() ?? {};
    const nextFrameEditors = { ...(currentPerms.frameEditors ?? {}) };
    if (editorUserIds === null) {
      delete nextFrameEditors[this._elementId];
    } else {
      nextFrameEditors[this._elementId] = [...editorUserIds];
    }
    return this._commandService.syncExecuteCommand(SetBoardPermissionCommand.id, {
      unitId: this._model.getUnitId(),
      permissions: {
        ...currentPerms,
        frameEditors: nextFrameEditors,
      },
    });
  }
}

export class FBoardPermission extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _injector: Injector
  ) {
    super();
  }

  private _currentUserId(): string {
    return this._injector.has(IBoardSelectionService)
      ? this._injector.get(IBoardSelectionService).getCurrentUserId()
      : 'user-local';
  }

  getConfig(): IBoardPermissionConfig {
    return this._model.getPermissions() ?? {};
  }

  setConfig(permissions: IBoardPermissionConfig | null): boolean {
    return this._commandService.syncExecuteCommand(SetBoardPermissionCommand.id, {
      unitId: this._model.getUnitId(),
      permissions,
    });
  }

  isReadOnly(): boolean {
    return Boolean(this._model.getPermissions()?.readOnly);
  }

  setReadOnly(readOnly: boolean): boolean {
    const current = this.getConfig();
    return this.setConfig({
      ...current,
      readOnly,
    });
  }

  getLockedElementIds(): string[] {
    return [...(this._model.getPermissions()?.lockedElementIds ?? [])];
  }

  lockElements(elementIds: string[]): boolean {
    const current = this.getConfig();
    const merged = Array.from(new Set([...(current.lockedElementIds ?? []), ...elementIds]));
    return this.setConfig({
      ...current,
      lockedElementIds: merged,
    });
  }

  unlockElements(elementIds: string[]): boolean {
    const current = this.getConfig();
    const unlockSet = new Set(elementIds);
    const remaining = (current.lockedElementIds ?? []).filter((id) => !unlockSet.has(id));
    return this.setConfig({
      ...current,
      lockedElementIds: remaining,
    });
  }

  getFrameEditors(frameId: string): string[] | undefined {
    const list = this._model.getPermissions()?.frameEditors?.[frameId];
    return list ? [...list] : undefined;
  }

  setFrameEditors(frameId: string, editorUserIds: string[] | null): boolean {
    const current = this.getConfig();
    const nextMap = { ...(current.frameEditors ?? {}) };
    if (editorUserIds === null) {
      delete nextMap[frameId];
    } else {
      nextMap[frameId] = [...editorUserIds];
    }
    return this.setConfig({
      ...current,
      frameEditors: nextMap,
    });
  }

  canEditBoard(): boolean {
    return !this.isReadOnly();
  }

  canEditElement(elementId: string, userId?: string): boolean {
    return canUserEditBoardElement(
      this._model.getSnapshot(),
      elementId,
      userId ?? this._currentUserId()
    );
  }

  getElementPermission(elementId: string): FBoardElementPermission {
    return new FBoardElementPermission(
      this._model,
      this._commandService,
      this._injector,
      elementId
    );
  }
}
