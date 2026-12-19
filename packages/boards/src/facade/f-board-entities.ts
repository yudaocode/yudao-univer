import {
  generateRandomId,
  type ICommandService,
  type IDocumentData,
  type Injector,
  Tools,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  type BoardChartType,
  BoardMindMapBranchLineType,
  type BoardMindMapNodeSide,
  BoardMindMapStructureKind,
  type BoardMindmapDirection,
  type BoardTableBorderDashEnum,
  type BoardTableBorderPresetEnum,
  type BoardUnitModel,
  canUserEditBoardElement,
  ChartTypeString,
  DeleteBoardElementsCommand,
  getBoardElementPermissionObjectId,
  getMindmapDescendantIds,
  type IBoardChartDataPayload,
  type IBoardChartElement,
  type IBoardChartSeries,
  type IBoardConnectorStyle,
  type IBoardElement,
  type IBoardMindMapMetadata,
  type IBoardMindmapElement,
  type IBoardPage,
  type IBoardPermissionConfig,
  IBoardSelectionService,
  type IBoardTableCellData,
  type IBoardTableCellStyle,
  type IBoardTableData,
  type IBoardTableElement,
  LayoutBoardMindmapCommand,
  resolveElementGoverningFrameId,
  SetBoardPermissionCommand,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
} from '@yudaocode/univer-boards';
import { buildMinimalDocumentData, FShapeRichTextValue } from './f-board-shape';

// ============================================================================
// 0. FBoardPage
// ============================================================================

export class FBoardPage extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _pageId: string
  ) {
    super();
  }

  get id(): string {
    return this._pageId;
  }

  getId(): string {
    return this._pageId;
  }

  getPageData(): IBoardPage | undefined {
    const snap = this._model.save();
    return snap.pages?.[this._pageId];
  }

  getName(): string {
    return this.getPageData()?.name ?? this._model.getName();
  }

  getElements(): Record<string, IBoardElement> {
    const page = this.getPageData();
    if (!page) return {};
    const ordered: Record<string, IBoardElement> = {};
    for (const id of page.elementOrder) {
      if (page.elements[id]) {
        ordered[id] = Tools.deepClone(page.elements[id]);
      }
    }
    for (const [id, el] of Object.entries(page.elements)) {
      if (!ordered[id]) {
        ordered[id] = Tools.deepClone(el);
      }
    }
    return ordered;
  }
}

// ============================================================================
// 1. FBoardMindMapNode & FBoardMindMap
// ============================================================================

export interface IBoardMindMapAddChildOptions {
  id?: string;
  text?: string;
  side?: BoardMindMapNodeSide;
}

export interface IBoardMindMapAddSiblingOptions {
  id?: string;
  text?: string;
  placement?: 'before' | 'after';
}

export class FBoardMindMapNode extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _nodeId: string
  ) {
    super();
  }

  get id(): string {
    return this._nodeId;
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

  getRichText(): FShapeRichTextValue {
    const data = this.getData();
    const existingDoc = data?.metadata?.richTextData as IDocumentData | undefined;
    return new FShapeRichTextValue(
      existingDoc ?? buildMinimalDocumentData(`${this._nodeId}-doc`, this.getText())
    );
  }

  setRichText(
    richText: string | IDocumentData | { getData(): IDocumentData }
  ): boolean {
    if (typeof richText === 'string') {
      return this.setText(richText);
    }
    const doc = 'getData' in richText ? richText.getData() : richText;
    const plain = (doc.body?.dataStream ?? '').replace(/\r\n/g, '').trim();
    const data = this.getData();
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._nodeId,
          patch: {
            text: plain,
            metadata: {
              ...(data?.metadata ?? {}),
              richTextData: Tools.deepClone(doc),
            },
          },
        },
      ],
    });
  }

  getStyle(): { fill?: string; textColor?: string; branchColor?: string } {
    const d = this.getData();
    return {
      fill: d?.fill,
      textColor: d?.textColor,
      branchColor: d?.branchColor,
    };
  }

  setStyle(style: { fill?: string; textColor?: string; branchColor?: string }): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, patch: { ...style } }],
    });
  }

  getIncomingConnectorStyle(): IBoardConnectorStyle {
    const d = this.getData();
    const stored = d?.metadata?.incomingConnectorStyle as IBoardConnectorStyle | undefined;
    return (
      stored ?? {
        stroke: d?.branchColor ?? '#2563EB',
        strokeWidth: 2.4,
      }
    );
  }

  setIncomingConnectorStyle(style: Partial<IBoardConnectorStyle>): boolean {
    const d = this.getData();
    if (!d) return false;
    const nextStyle: IBoardConnectorStyle = {
      ...this.getIncomingConnectorStyle(),
      ...style,
    };
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._nodeId,
          patch: {
            ...(style.stroke || style.color
              ? { branchColor: style.stroke ?? style.color }
              : {}),
            metadata: {
              ...(d.metadata ?? {}),
              incomingConnectorStyle: nextStyle,
            },
          },
        },
      ],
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

  getDescendants(): FBoardMindMapNode[] {
    const descIds = getMindmapDescendantIds(this._model.getElementsMap(), this._nodeId);
    return descIds.map((id) => new FBoardMindMapNode(this._model, this._commandService, id));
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

  addChild(optionsOrText?: string | IBoardMindMapAddChildOptions): FBoardMindMapNode | null {
    const isObj = typeof optionsOrText === 'object' && optionsOrText !== null;
    const text = isObj ? optionsOrText.text : optionsOrText;
    const childId = (isObj && optionsOrText.id) || `mindmap-${generateRandomId(6)}`;
    const side = isObj ? optionsOrText.side : undefined;
    const ok = this._commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
      unitId: this._model.getUnitId(),
      parentId: this._nodeId,
      id: childId,
      text,
    });
    if (!ok) return null;
    if (side === 'left' || side === 'right') {
      this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: this._model.getUnitId(),
        updates: [{ id: childId, patch: { direction: side } }],
      });
    }
    return new FBoardMindMapNode(this._model, this._commandService, childId);
  }

  addSibling(optionsOrText?: string | IBoardMindMapAddSiblingOptions): FBoardMindMapNode | null {
    const isObj = typeof optionsOrText === 'object' && optionsOrText !== null;
    const text = isObj ? optionsOrText.text : optionsOrText;
    const siblingId = (isObj && optionsOrText.id) || `mindmap-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
      unitId: this._model.getUnitId(),
      nodeId: this._nodeId,
      id: siblingId,
      text,
    });
    if (!ok) return null;
    const node = new FBoardMindMapNode(this._model, this._commandService, siblingId);
    if (isObj && optionsOrText.placement === 'before') {
      node.moveBefore(this._nodeId);
    } else if (isObj && optionsOrText.placement === 'after') {
      node.moveAfter(this._nodeId);
    }
    return node;
  }

  reparentTo(newParentIdOrNode: string | FBoardMindMapNode): boolean {
    const newParentId =
      typeof newParentIdOrNode === 'string' ? newParentIdOrNode : newParentIdOrNode.getId();
    if (newParentId === this._nodeId) return false;
    const desc = new Set(getMindmapDescendantIds(this._model.getElementsMap(), this._nodeId));
    if (desc.has(newParentId)) return false;
    const parentEl = this._model.getElement(newParentId);
    if (!parentEl || parentEl.type !== 'mindmap') return false;
    const ok = this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, patch: { parentId: newParentId } }],
    });
    if (ok) {
      this._commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
        unitId: this._model.getUnitId(),
      });
    }
    return ok;
  }

  promote(): boolean {
    const parent = this.getParent();
    const grandParent = parent?.getParent();
    if (!grandParent) return false;
    return this.reparentTo(grandParent.getId());
  }

  moveBefore(targetSiblingIdOrNode: string | FBoardMindMapNode): boolean {
    const targetId =
      typeof targetSiblingIdOrNode === 'string'
        ? targetSiblingIdOrNode
        : targetSiblingIdOrNode.getId();
    if (targetId === this._nodeId) return false;
    const order = this._model.getElementOrder().filter((id) => id !== this._nodeId);
    const targetIdx = order.indexOf(targetId);
    if (targetIdx === -1) return false;
    order.splice(targetIdx, 0, this._nodeId);
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { elementOrder: order },
    });
  }

  moveAfter(targetSiblingIdOrNode: string | FBoardMindMapNode): boolean {
    const targetId =
      typeof targetSiblingIdOrNode === 'string'
        ? targetSiblingIdOrNode
        : targetSiblingIdOrNode.getId();
    if (targetId === this._nodeId) return false;
    const order = this._model.getElementOrder().filter((id) => id !== this._nodeId);
    const targetIdx = order.indexOf(targetId);
    if (targetIdx === -1) return false;
    order.splice(targetIdx + 1, 0, this._nodeId);
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { elementOrder: order },
    });
  }

  detachAsMindMap(options?: { left?: number; top?: number }): FBoardMindMap | null {
    const d = this.getData();
    if (!d) return null;
    if (!d.parentId) {
      return new FBoardMindMap(this._model, this._commandService, this._nodeId);
    }
    const nextEl: IBoardMindmapElement = {
      ...d,
      fill: '#2563EB',
      textColor: '#FFFFFF',
      ...(typeof options?.left === 'number' ? { x: options.left } : {}),
      ...(typeof options?.top === 'number' ? { y: options.top } : {}),
    };
    delete nextEl.parentId;
    const ok = this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._nodeId, element: nextEl }],
    });
    if (!ok) return null;
    this._commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
      unitId: this._model.getUnitId(),
      rootId: this._nodeId,
    });
    return new FBoardMindMap(this._model, this._commandService, this._nodeId);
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

  get id(): string {
    return this._rootId;
  }

  getId(): string {
    return this._rootId;
  }

  getRoot(): FBoardMindMapNode {
    return new FBoardMindMapNode(this._model, this._commandService, this._rootId);
  }

  getRootNode(): FBoardMindMapNode {
    return this.getRoot();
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

  getNode(nodeId: string): FBoardMindMapNode | null {
    return this.getNodeById(nodeId);
  }

  getDescendants(nodeId?: string): FBoardMindMapNode[] {
    const target = nodeId ?? this._rootId;
    const descIds = getMindmapDescendantIds(this._model.getElementsMap(), target);
    return descIds.map((id) => new FBoardMindMapNode(this._model, this._commandService, id));
  }

  getBounds(): { left: number; top: number; width: number; height: number } {
    const nodes = this.getNodes()
      .map((n) => n.getData())
      .filter((d): d is IBoardMindmapElement => Boolean(d));
    if (nodes.length === 0) {
      return { left: 0, top: 0, width: 0, height: 0 };
    }
    const minX = Math.min(...nodes.map((n) => n.x));
    const minY = Math.min(...nodes.map((n) => n.y));
    const maxX = Math.max(...nodes.map((n) => n.x + n.width));
    const maxY = Math.max(...nodes.map((n) => n.y + n.height));
    return {
      left: minX,
      top: minY,
      width: maxX - minX,
      height: maxY - minY,
    };
  }

  getLayout(): IBoardMindMapMetadata {
    const snap = this._model.getSnapshot();
    const stored = snap.mindMaps?.[this._rootId];
    return (
      stored ?? {
        id: this._rootId,
        rootId: this._rootId,
        structureKind: BoardMindMapStructureKind.MindMapHorizontal,
        branchLineType: BoardMindMapBranchLineType.Curve,
        horizontalGap: 64,
        verticalGap: 20,
      }
    );
  }

  setLayout(
    layoutOrKind: BoardMindMapStructureKind | Partial<IBoardMindMapMetadata>
  ): boolean {
    const prev = this.getLayout();
    const nextMeta: IBoardMindMapMetadata =
      typeof layoutOrKind === 'string'
        ? { ...prev, structureKind: layoutOrKind }
        : { ...prev, ...layoutOrKind, id: this._rootId, rootId: this._rootId };
    const snap = this._model.save();
    const nextMindMaps = { ...(snap.mindMaps ?? {}), [this._rootId]: nextMeta };
    const ok = this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { mindMaps: nextMindMaps },
    });
    if (ok) {
      this.reflow({
        horizontalGap: nextMeta.horizontalGap,
        verticalGap: nextMeta.verticalGap,
      });
    }
    return ok;
  }

  setBranchLineType(branchLineType: BoardMindMapBranchLineType): boolean {
    return this.setLayout({ branchLineType });
  }

  layout(options?: { horizontalGap?: number; verticalGap?: number }): boolean {
    return this._commandService.syncExecuteCommand(LayoutBoardMindmapCommand.id, {
      unitId: this._model.getUnitId(),
      rootId: this._rootId,
      ...options,
    });
  }

  reflow(options?: { horizontalGap?: number; verticalGap?: number }): boolean {
    return this.layout(options);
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

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elementIds: [this._rootId],
    });
  }
}

// ============================================================================
// 2. FBoardTable
// ============================================================================

function ensureTableData(el: IBoardTableElement): IBoardTableData {
  const matrix = [el.headers ?? [], ...(el.rows ?? [])];
  const totalRows = Math.max(1, matrix.length);
  const totalCols = Math.max(1, el.headers?.length ?? 1);
  if (
    el.tableData &&
    el.tableData.cells.length === totalRows &&
    (el.tableData.cells[0]?.length ?? 0) === totalCols
  ) {
    const synced = Tools.deepClone(el.tableData);
    for (let r = 0; r < totalRows; r += 1) {
      for (let c = 0; c < totalCols; c += 1) {
        if (synced.cells[r]?.[c]) {
          synced.cells[r][c].text = matrix[r]?.[c] ?? '';
        }
      }
    }
    return synced;
  }

  const rowHeights = Array.from(
    { length: totalRows },
    (_, r) => el.tableData?.rowHeights?.[r] ?? Math.round(el.height / totalRows)
  );
  const columnWidths = Array.from(
    { length: totalCols },
    (_, c) => el.tableData?.columnWidths?.[c] ?? Math.round(el.width / totalCols)
  );
  const cells: IBoardTableCellData[][] = Array.from({ length: totalRows }, (_, r) =>
    Array.from({ length: totalCols }, (__, c) => ({
      text: matrix[r]?.[c] ?? '',
      rowSpan: el.tableData?.cells?.[r]?.[c]?.rowSpan ?? 1,
      colSpan: el.tableData?.cells?.[r]?.[c]?.colSpan ?? 1,
      ...(el.tableData?.cells?.[r]?.[c]?.mergedInto
        ? { mergedInto: { ...el.tableData.cells[r][c].mergedInto! } }
        : {}),
      ...(el.tableData?.cells?.[r]?.[c]?.style
        ? { style: Tools.deepClone(el.tableData.cells[r][c].style) }
        : {}),
      ...(el.tableData?.cells?.[r]?.[c]?.richText
        ? { richText: Tools.deepClone(el.tableData.cells[r][c].richText) }
        : {}),
    }))
  );
  return {
    id: el.tableId ?? el.id,
    rowHeights,
    columnWidths,
    cells,
    ...(el.tableData?.preset ? { preset: el.tableData.preset } : {}),
    ...(el.tableData?.borderPreset ? { borderPreset: el.tableData.borderPreset } : {}),
    ...(el.tableData?.borderStyle ? { borderStyle: { ...el.tableData.borderStyle } } : {}),
  };
}

export class FBoardTable extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _elementId: string
  ) {
    super();
  }

  get id(): string {
    return this._elementId;
  }

  getId(): string {
    return this._elementId;
  }

  getTableId(): string {
    const d = this.getData();
    return d?.tableId ?? this._elementId;
  }

  getData(): IBoardTableElement | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'table' ? Tools.deepClone(el) : undefined;
  }

  private _commitTableData(td: IBoardTableData, extraPatch?: Record<string, unknown>): boolean {
    const headers = (td.cells[0] ?? []).map((c) => c.text);
    const rows = td.cells.slice(1).map((row) => row.map((c) => c.text));
    const width = td.columnWidths.reduce((a, b) => a + b, 0);
    const height = td.rowHeights.reduce((a, b) => a + b, 0);
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            headers,
            rows,
            tableData: td,
            ...(width > 0 ? { width } : {}),
            ...(height > 0 ? { height } : {}),
            ...(extraPatch ?? {}),
          },
        },
      ],
    });
  }

  getStructure(): {
    rowCount: number;
    columnCount: number;
    rowHeights: number[];
    columnWidths: number[];
  } {
    const d = this.getData();
    if (!d) return { rowCount: 0, columnCount: 0, rowHeights: [], columnWidths: [] };
    const td = ensureTableData(d);
    return {
      rowCount: td.cells.length,
      columnCount: td.cells[0]?.length ?? 0,
      rowHeights: [...td.rowHeights],
      columnWidths: [...td.columnWidths],
    };
  }

  getValues(): string[][] {
    const d = this.getData();
    if (!d) return [];
    const td = ensureTableData(d);
    return td.cells.map((row) => row.map((c) => c.text));
  }

  setValues(values: string[][]): boolean {
    const d = this.getData();
    if (!d || values.length === 0) return false;
    const td = ensureTableData(d);
    const rowCount = values.length;
    const colCount = Math.max(1, ...values.map((r) => r.length));
    td.cells = Array.from({ length: rowCount }, (_, r) =>
      Array.from({ length: colCount }, (__, c) => ({
        ...(td.cells[r]?.[c] ?? { rowSpan: 1, colSpan: 1 }),
        text: String(values[r]?.[c] ?? ''),
      }))
    );
    td.rowHeights = Array.from(
      { length: rowCount },
      (_, r) => td.rowHeights[r] ?? 36
    );
    td.columnWidths = Array.from(
      { length: colCount },
      (_, c) => td.columnWidths[c] ?? 120
    );
    return this._commitTableData(td);
  }

  getRichTextValues(): FShapeRichTextValue[][] {
    const d = this.getData();
    if (!d) return [];
    const td = ensureTableData(d);
    return td.cells.map((row, r) =>
      row.map(
        (cell, c) =>
          new FShapeRichTextValue(
            cell.richText ??
              buildMinimalDocumentData(`${this._elementId}-${r}-${c}`, cell.text)
          )
      )
    );
  }

  setRichTextValues(
    values: Array<Array<string | IDocumentData | { getData(): IDocumentData }>>
  ): boolean {
    const d = this.getData();
    if (!d || values.length === 0) return false;
    const td = ensureTableData(d);
    const rowCount = values.length;
    const colCount = Math.max(1, ...values.map((r) => r.length));
    td.cells = Array.from({ length: rowCount }, (_, r) =>
      Array.from({ length: colCount }, (__, c) => {
        const raw = values[r]?.[c] ?? '';
        if (typeof raw === 'string') {
          return {
            ...(td.cells[r]?.[c] ?? { rowSpan: 1, colSpan: 1 }),
            text: raw,
          };
        }
        const doc = 'getData' in raw ? raw.getData() : raw;
        const plain = (doc.body?.dataStream ?? '').replace(/\r\n/g, '').trim();
        return {
          ...(td.cells[r]?.[c] ?? { rowSpan: 1, colSpan: 1 }),
          text: plain,
          richText: Tools.deepClone(doc),
        };
      })
    );
    td.rowHeights = Array.from({ length: rowCount }, (_, r) => td.rowHeights[r] ?? 36);
    td.columnWidths = Array.from({ length: colCount }, (_, c) => td.columnWidths[c] ?? 120);
    return this._commitTableData(td);
  }

  getCellInfo(
    row: number,
    col: number
  ): {
    row: number;
    col: number;
    text: string;
    rowSpan: number;
    colSpan: number;
    mergedInto?: { row: number; col: number };
    style?: IBoardTableCellStyle;
  } | null {
    const d = this.getData();
    if (!d) return null;
    const td = ensureTableData(d);
    const cell = td.cells[row]?.[col];
    if (!cell) return null;
    return {
      row,
      col,
      text: cell.text,
      rowSpan: cell.rowSpan ?? 1,
      colSpan: cell.colSpan ?? 1,
      ...(cell.mergedInto ? { mergedInto: { ...cell.mergedInto } } : {}),
      ...(cell.style ? { style: Tools.deepClone(cell.style) } : {}),
    };
  }

  setCellText(row: number, col: number, text: string): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    if (!td.cells[row]?.[col]) return false;
    td.cells[row][col].text = text;
    delete td.cells[row][col].richText;
    return this._commitTableData(td);
  }

  setCellTextData(row: number, col: number, textData: IDocumentData): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    if (!td.cells[row]?.[col]) return false;
    td.cells[row][col].richText = Tools.deepClone(textData);
    td.cells[row][col].text = (textData.body?.dataStream ?? '').replace(/\r\n/g, '').trim();
    return this._commitTableData(td);
  }

  getCellRichText(row: number, col: number): FShapeRichTextValue | null {
    const d = this.getData();
    if (!d) return null;
    const td = ensureTableData(d);
    const cell = td.cells[row]?.[col];
    if (!cell) return null;
    return new FShapeRichTextValue(
      cell.richText ?? buildMinimalDocumentData(`${this._elementId}-${row}-${col}`, cell.text)
    );
  }

  setCellRichText(
    row: number,
    col: number,
    richText: string | IDocumentData | { getData(): IDocumentData }
  ): boolean {
    if (typeof richText === 'string') {
      return this.setCellText(row, col, richText);
    }
    const doc = 'getData' in richText ? richText.getData() : richText;
    return this.setCellTextData(row, col, doc);
  }

  getCellStyle(row: number, col: number): IBoardTableCellStyle {
    const d = this.getData();
    if (!d) return {};
    const td = ensureTableData(d);
    return Tools.deepClone(td.cells[row]?.[col]?.style ?? {});
  }

  setCellStyle(row: number, col: number, style: Partial<IBoardTableCellStyle>): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    if (!td.cells[row]?.[col]) return false;
    td.cells[row][col].style = {
      ...(td.cells[row][col].style ?? {}),
      ...Tools.deepClone(style),
    };
    return this._commitTableData(td);
  }

  insertRows(rowIndex: number, count = 1): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    const colCount = Math.max(1, td.cells[0]?.length ?? 1);
    const idx = Math.max(0, Math.min(td.cells.length, rowIndex));
    const newRows: IBoardTableCellData[][] = Array.from({ length: count }, () =>
      Array.from({ length: colCount }, () => ({ text: '', rowSpan: 1, colSpan: 1 }))
    );
    td.cells.splice(idx, 0, ...newRows);
    td.rowHeights.splice(idx, 0, ...Array.from({ length: count }, () => 36));
    return this._commitTableData(td);
  }

  deleteRows(rowIndex: number, count = 1): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    if (rowIndex < 0 || rowIndex >= td.cells.length || td.cells.length - count < 1) {
      return false;
    }
    td.cells.splice(rowIndex, count);
    td.rowHeights.splice(rowIndex, count);
    return this._commitTableData(td);
  }

  insertColumns(colIndex: number, count = 1): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    const curCols = td.cells[0]?.length ?? 0;
    const idx = Math.max(0, Math.min(curCols, colIndex));
    for (const row of td.cells) {
      row.splice(
        idx,
        0,
        ...Array.from({ length: count }, () => ({ text: '', rowSpan: 1, colSpan: 1 }))
      );
    }
    td.columnWidths.splice(idx, 0, ...Array.from({ length: count }, () => 120));
    return this._commitTableData(td);
  }

  deleteColumns(colIndex: number, count = 1): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    const curCols = td.cells[0]?.length ?? 0;
    if (colIndex < 0 || colIndex >= curCols || curCols - count < 1) {
      return false;
    }
    for (const row of td.cells) {
      row.splice(colIndex, count);
    }
    td.columnWidths.splice(colIndex, count);
    return this._commitTableData(td);
  }

  moveRows(fromRow: number, count: number, toRow: number): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    if (fromRow < 0 || fromRow + count > td.cells.length) return false;
    const movedCells = td.cells.splice(fromRow, count);
    const movedHeights = td.rowHeights.splice(fromRow, count);
    const dest = Math.max(0, Math.min(td.cells.length, toRow));
    td.cells.splice(dest, 0, ...movedCells);
    td.rowHeights.splice(dest, 0, ...movedHeights);
    return this._commitTableData(td);
  }

  moveColumns(fromCol: number, count: number, toCol: number): boolean {
    const d = this.getData();
    if (!d || count <= 0) return false;
    const td = ensureTableData(d);
    const curCols = td.cells[0]?.length ?? 0;
    if (fromCol < 0 || fromCol + count > curCols) return false;
    const dest = Math.max(0, Math.min(curCols - count, toCol));
    for (const row of td.cells) {
      const moved = row.splice(fromCol, count);
      row.splice(dest, 0, ...moved);
    }
    const movedW = td.columnWidths.splice(fromCol, count);
    td.columnWidths.splice(dest, 0, ...movedW);
    return this._commitTableData(td);
  }

  resizeRows(rowIndex: number, height: number, count = 1): boolean {
    const d = this.getData();
    if (!d || height <= 0) return false;
    const td = ensureTableData(d);
    if (rowIndex < 0 || rowIndex >= td.rowHeights.length) return false;
    for (let i = 0; i < count && rowIndex + i < td.rowHeights.length; i += 1) {
      td.rowHeights[rowIndex + i] = height;
    }
    return this._commitTableData(td);
  }

  resizeColumns(colIndex: number, width: number, count = 1): boolean {
    const d = this.getData();
    if (!d || width <= 0) return false;
    const td = ensureTableData(d);
    if (colIndex < 0 || colIndex >= td.columnWidths.length) return false;
    for (let i = 0; i < count && colIndex + i < td.columnWidths.length; i += 1) {
      td.columnWidths[colIndex + i] = width;
    }
    return this._commitTableData(td);
  }

  mergeCells(startRow: number, startCol: number, endRow: number, endCol: number): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    const r0 = Math.min(startRow, endRow);
    const r1 = Math.max(startRow, endRow);
    const c0 = Math.min(startCol, endCol);
    const c1 = Math.max(startCol, endCol);
    if (r0 < 0 || c0 < 0 || r1 >= td.cells.length || c1 >= (td.cells[0]?.length ?? 0)) {
      return false;
    }
    for (let r = r0; r <= r1; r += 1) {
      for (let c = c0; c <= c1; c += 1) {
        if (r === r0 && c === c0) {
          td.cells[r][c].rowSpan = r1 - r0 + 1;
          td.cells[r][c].colSpan = c1 - c0 + 1;
          delete td.cells[r][c].mergedInto;
        } else {
          td.cells[r][c].rowSpan = 0;
          td.cells[r][c].colSpan = 0;
          td.cells[r][c].mergedInto = { row: r0, col: c0 };
        }
      }
    }
    return this._commitTableData(td);
  }

  unmergeCell(row: number, col: number): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    const target = td.cells[row]?.[col];
    if (!target) return false;
    const anchor = target.mergedInto ?? { row, col };
    const anchorCell = td.cells[anchor.row]?.[anchor.col];
    if (!anchorCell) return false;
    const rs = anchorCell.rowSpan ?? 1;
    const cs = anchorCell.colSpan ?? 1;
    for (let r = anchor.row; r < anchor.row + rs && r < td.cells.length; r += 1) {
      for (let c = anchor.col; c < anchor.col + cs && c < (td.cells[r]?.length ?? 0); c += 1) {
        td.cells[r][c].rowSpan = 1;
        td.cells[r][c].colSpan = 1;
        delete td.cells[r][c].mergedInto;
      }
    }
    return this._commitTableData(td);
  }

  setBorderPreset(
    preset: BoardTableBorderPresetEnum,
    style?: { color?: string; width?: number; dash?: BoardTableBorderDashEnum }
  ): boolean {
    const d = this.getData();
    if (!d) return false;
    const td = ensureTableData(d);
    td.borderPreset = preset;
    if (style) {
      td.borderStyle = { ...(td.borderStyle ?? {}), ...style };
    }
    return this._commitTableData(
      td,
      style?.color ? { borderColor: style.color } : undefined
    );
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
    if (
      rowIndex < 0 ||
      rowIndex >= data.rows.length ||
      colIndex < 0 ||
      colIndex >= data.headers.length
    ) {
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

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elementIds: [this._elementId],
    });
  }
}

// ============================================================================
// 3. FBoardChart & FBoardChartBuilder
// ============================================================================

export interface IBoardChartBuildSpec {
  id?: string;
  chartId?: string;
  chartType: BoardChartType;
  title: string;
  subtitle?: string;
  categories: string[];
  series: IBoardChartSeries[];
  left: number;
  top: number;
  width: number;
  height: number;
  parentId?: string;
  laneId?: string;
}

function normalizeBoardChartDataInput(
  input:
    | { categories?: string[]; series?: IBoardChartSeries[] }
    | Array<Array<string | number | boolean | null | undefined>>
    | Record<string, unknown>
): { categories: string[]; series: IBoardChartSeries[] } | null {
  if (Array.isArray(input)) {
    if (input.length === 0) return { categories: [], series: [] };
    const firstRow = Array.isArray(input[0]) ? input[0] : [];
    const hasHeaderRow =
      input.length > 1 && firstRow.slice(1).some((cell) => typeof cell === 'string' && isNaN(Number(cell)));
    const dataRows = hasHeaderRow ? input.slice(1) : input;
    const colCount = Math.max(2, ...input.map((r) => (Array.isArray(r) ? r.length : 0)));
    const categories = dataRows.map((r, idx) => String((Array.isArray(r) ? r[0] : undefined) ?? `Item ${idx + 1}`));
    const series: IBoardChartSeries[] = [];
    const palette = ['#2563EB', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#06B6D4'];
    for (let c = 1; c < colCount; c++) {
      const headerCell = hasHeaderRow ? firstRow[c] : undefined;
      series.push({
        name: headerCell != null && String(headerCell).trim() ? String(headerCell) : `Series ${c}`,
        values: dataRows.map((r) => {
          const raw = Array.isArray(r) ? r[c] : 0;
          const num = Number(raw);
          return Number.isFinite(num) ? num : 0;
        }),
        color: palette[(c - 1) % palette.length],
      });
    }
    return { categories, series };
  }
  if (input && typeof input === 'object') {
    const obj = input as { categories?: unknown; series?: unknown; data?: unknown };
    if (Array.isArray(obj.data)) {
      return normalizeBoardChartDataInput(
        obj.data as Array<Array<string | number | boolean | null | undefined>>
      );
    }
    if (Array.isArray(obj.categories) && Array.isArray(obj.series)) {
      return {
        categories: obj.categories.map((c) => String(c)),
        series: (obj.series as IBoardChartSeries[]).map((s, idx) => ({
          name: s?.name ?? `Series ${idx + 1}`,
          values: Array.isArray(s?.values) ? s.values.map((v) => Number(v) || 0) : [],
          ...(s?.color ? { color: s.color } : {}),
        })),
      };
    }
  }
  return null;
}

export class FBoardChartBuilder extends FBase {
  private _spec: IBoardChartBuildSpec & { extraConfig?: Record<string, unknown>; zOrder?: number };

  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    initial?: Partial<IBoardChartBuildSpec>
  ) {
    super();
    this._spec = {
      chartType: initial?.chartType || ChartTypeString.Column,
      title: initial?.title ?? 'Chart',
      ...(initial?.subtitle ? { subtitle: initial.subtitle } : {}),
      categories: Array.isArray(initial?.categories)
        ? [...initial.categories]
        : ['Q1', 'Q2', 'Q3', 'Q4'],
      series: Array.isArray(initial?.series)
        ? initial.series.map((s) => ({ ...s, values: Array.isArray(s.values) ? [...s.values] : [] }))
        : [{ name: 'Series 1', values: [24, 36, 30, 48], color: '#2563EB' }],
      left: initial?.left ?? 120,
      top: initial?.top ?? 120,
      width: initial?.width ?? 360,
      height: initial?.height ?? 240,
      ...(initial?.id ? { id: initial.id } : {}),
      ...(initial?.chartId ? { chartId: initial.chartId } : {}),
      ...(initial?.parentId ? { parentId: initial.parentId } : {}),
      ...(initial?.laneId ? { laneId: initial.laneId } : {}),
      extraConfig: {},
    };
  }

  private _patchExtra(key: string, value: unknown): this {
    this._spec.extraConfig = { ...(this._spec.extraConfig ?? {}), [key]: value };
    return this;
  }

  private _deleteExtra(key: string): this {
    if (this._spec.extraConfig) {
      delete this._spec.extraConfig[key];
    }
    return this;
  }

  getType(): BoardChartType {
    return this._spec.chartType;
  }

  setType(chartType: ChartTypeString | BoardChartType): this {
    this._spec.chartType = chartType || ChartTypeString.Column;
    return this;
  }

  setChartType(chartType: ChartTypeString | BoardChartType): this {
    return this.setType(chartType);
  }

  setTitle(title: string | { text?: string; [k: string]: unknown }): this {
    this._spec.title = typeof title === 'string' ? title : String(title?.text ?? '');
    return this._patchExtra('titleSpec', title);
  }

  clearTitle(): this {
    this._spec.title = '';
    return this._deleteExtra('titleSpec');
  }

  setSubtitle(subtitle: string | { text?: string; [k: string]: unknown }): this {
    this._spec.subtitle = typeof subtitle === 'string' ? subtitle : String(subtitle?.text ?? '');
    return this._patchExtra('subtitleSpec', subtitle);
  }

  clearSubtitle(): this {
    delete this._spec.subtitle;
    return this._deleteExtra('subtitleSpec');
  }

  setCategories(categories: string[]): this {
    this._spec.categories = [...categories];
    return this;
  }

  setSeries(series: IBoardChartSeries[] | number, style?: unknown): this {
    if (Array.isArray(series)) {
      this._spec.series = series.map((s) => ({ ...s, values: [...s.values] }));
      return this;
    }
    return this._patchExtra(`series_${series}`, style);
  }

  clearSeries(seriesIndex?: number): this {
    if (typeof seriesIndex === 'number') {
      return this._deleteExtra(`series_${seriesIndex}`);
    }
    this._spec.series = [];
    return this;
  }

  addSeries(seriesItem: IBoardChartSeries): this {
    this._spec.series.push({ ...seriesItem, values: [...seriesItem.values] });
    return this;
  }

  setDataSource(
    dataSource:
      | { categories: string[]; series: IBoardChartSeries[] }
      | Array<Array<string | number | boolean | null | undefined>>
      | Record<string, unknown>
  ): this {
    const normalized = normalizeBoardChartDataInput(dataSource);
    if (normalized) {
      this._spec.categories = normalized.categories;
      this._spec.series = normalized.series;
    } else {
      this._patchExtra('rawSource', dataSource);
    }
    return this;
  }

  setSource(
    source:
      | { categories: string[]; series: IBoardChartSeries[] }
      | Array<Array<string | number | boolean | null | undefined>>
      | Record<string, unknown>
  ): this {
    return this.setDataSource(source);
  }

  setData(
    data:
      | { categories: string[]; series: IBoardChartSeries[] }
      | Array<Array<string | number | boolean | null | undefined>>
      | Record<string, unknown>
  ): this {
    return this.setDataSource(data);
  }

  setPosition(left: number, top: number): this {
    this._spec.left = left;
    this._spec.top = top;
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    return this.setPosition(left, top);
  }

  setSize(width: number, height: number): this {
    this._spec.width = width;
    this._spec.height = height;
    return this;
  }

  setParent(parentId: string, laneId?: string): this {
    this._spec.parentId = parentId;
    this._spec.laneId = laneId;
    return this;
  }

  setContainer(containerId: string | null): this {
    if (!containerId) {
      delete this._spec.parentId;
      delete this._spec.laneId;
    } else {
      this._spec.parentId = containerId;
    }
    return this;
  }

  setLane(laneId: string | null): this {
    if (!laneId) {
      delete this._spec.laneId;
    } else {
      this._spec.laneId = laneId;
    }
    return this;
  }

  setZOrder(index: number): this {
    this._spec.zOrder = index;
    return this._patchExtra('zOrder', index);
  }

  setTheme(theme: string): this {
    return this._patchExtra('theme', theme);
  }

  clearTheme(): this {
    return this._deleteExtra('theme');
  }

  setPalette(palette: readonly string[]): this {
    if (Array.isArray(palette) && palette.length > 0) {
      this._spec.series = this._spec.series.map((s, idx) => ({
        ...s,
        color: palette[idx % palette.length],
      }));
    }
    return this._patchExtra('palette', palette);
  }

  clearPalette(): this {
    return this._deleteExtra('palette');
  }

  setLegend(legend: unknown): this {
    return this._patchExtra('legend', legend);
  }

  clearLegend(): this {
    return this._deleteExtra('legend');
  }

  setAppearance(targetOrSpec: unknown, spec?: unknown): this {
    return this._patchExtra('appearance', spec !== undefined ? { target: targetOrSpec, spec } : targetOrSpec);
  }

  clearAppearance(target?: unknown): this {
    return target !== undefined ? this._patchExtra('clearedAppearance', target) : this._deleteExtra('appearance');
  }

  setAllSeriesStyle(targetOrSpec: unknown, spec?: unknown): this {
    return this._patchExtra('allSeriesStyle', spec !== undefined ? { target: targetOrSpec, spec } : targetOrSpec);
  }

  clearAllSeriesStyle(target?: unknown): this {
    return target !== undefined ? this._patchExtra('clearedAllSeriesStyle', target) : this._deleteExtra('allSeriesStyle');
  }

  clearAllSeriesOverrides(): this {
    return this._deleteExtra('seriesOverrides');
  }

  setSeriesToCategory(enabled = true): this {
    return this._patchExtra('seriesToCategory', enabled);
  }

  setCategoryField(index: number): this {
    return this._patchExtra('categoryField', index);
  }

  clearCategoryField(): this {
    return this._deleteExtra('categoryField');
  }

  setCategoryFields(indexes: readonly number[]): this {
    return this._patchExtra('categoryFields', [...indexes]);
  }

  clearCategoryFields(): this {
    return this._deleteExtra('categoryFields');
  }

  setValueFields(indexes: readonly number[]): this {
    return this._patchExtra('valueFields', [...indexes]);
  }

  clearValueFields(): this {
    return this._deleteExtra('valueFields');
  }

  setAggregation(targetOrSpec: unknown, spec?: unknown): this {
    return this._patchExtra('aggregation', spec !== undefined ? { target: targetOrSpec, spec } : targetOrSpec);
  }

  clearAggregation(target?: unknown): this {
    return target !== undefined ? this._patchExtra('clearedAggregation', target) : this._deleteExtra('aggregation');
  }

  setInvalidValueStrategy(strategy: unknown): this {
    return this._patchExtra('invalidValueStrategy', strategy);
  }

  resetInvalidValueStrategy(): this {
    return this._deleteExtra('invalidValueStrategy');
  }

  setAutoGradientFill(enabled: boolean): this {
    return this._patchExtra('autoGradientFill', enabled);
  }

  resetAutoGradientFill(): this {
    return this._deleteExtra('autoGradientFill');
  }

  setXAxis(options: unknown): this {
    return this._patchExtra('xAxis', options);
  }

  clearXAxis(): this {
    return this._deleteExtra('xAxis');
  }

  setXAxisTitle(title: unknown): this {
    return this._patchExtra('xAxisTitle', title);
  }

  clearXAxisTitle(): this {
    return this._deleteExtra('xAxisTitle');
  }

  setYAxis(options: unknown): this {
    return this._patchExtra('yAxis', options);
  }

  clearYAxis(): this {
    return this._deleteExtra('yAxis');
  }

  setYAxisTitle(title: unknown): this {
    return this._patchExtra('yAxisTitle', title);
  }

  clearYAxisTitle(): this {
    return this._deleteExtra('yAxisTitle');
  }

  setRightYAxis(options: unknown): this {
    return this._patchExtra('rightYAxis', options);
  }

  clearRightYAxis(): this {
    return this._deleteExtra('rightYAxis');
  }

  setRightYAxisTitle(title: unknown): this {
    return this._patchExtra('rightYAxisTitle', title);
  }

  clearRightYAxisTitle(): this {
    return this._deleteExtra('rightYAxisTitle');
  }

  setAxisPointer(targetOrOptions: unknown, options?: unknown): this {
    return this._patchExtra('axisPointer', options !== undefined ? { target: targetOrOptions, options } : targetOrOptions);
  }

  clearAxisPointer(target?: unknown): this {
    return target !== undefined ? this._patchExtra('clearedAxisPointer', target) : this._deleteExtra('axisPointer');
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    return this._patchExtra('multiLevelCategoryAxis', enabled);
  }

  setUseDateAxis(enabled: boolean): this {
    return this._patchExtra('useDateAxis', enabled);
  }

  resetUseDateAxis(): this {
    return this._deleteExtra('useDateAxis');
  }

  setTrendline(seriesOrSpec: unknown, spec?: unknown): this {
    return this._patchExtra('trendline', spec !== undefined ? { series: seriesOrSpec, spec } : seriesOrSpec);
  }

  removeTrendline(selector?: unknown): this {
    if (selector === undefined) return this._deleteExtra('trendline');
    return this._patchExtra('removedTrendline', selector);
  }

  clearTrendlines(): this {
    return this._deleteExtra('trendline');
  }

  setErrorBars(seriesOrSpec: unknown, spec?: unknown): this {
    return this._patchExtra('errorBars', spec !== undefined ? { series: seriesOrSpec, spec } : seriesOrSpec);
  }

  clearErrorBars(selector?: unknown): this {
    if (selector === undefined) return this._deleteExtra('errorBars');
    return this._patchExtra('clearedErrorBars', selector);
  }

  setMarkLines(lines: unknown): this {
    return this._patchExtra('markLines', lines);
  }

  clearMarkLines(): this {
    return this._deleteExtra('markLines');
  }

  setBar(options: unknown): this {
    return this._patchExtra('bar', options);
  }

  clearBar(): this {
    return this._deleteExtra('bar');
  }

  toSpec(): IBoardChartBuildSpec {
    return Tools.deepClone(this._spec);
  }

  build(): IBoardChartBuildSpec {
    return this.toSpec();
  }

  insert(): FBoardChart | null {
    const id = this._spec.id || `chart-${generateRandomId(6)}`;
    const chartId = this._spec.chartId || id;
    const ok = this._commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elements: [
        {
          id,
          type: 'chart',
          chartId,
          chartType: this._spec.chartType,
          title: this._spec.title,
          ...(this._spec.subtitle ? { subtitle: this._spec.subtitle } : {}),
          categories: [...this._spec.categories],
          series: this._spec.series.map((s) => ({ ...s, values: [...s.values] })),
          x: this._spec.left,
          y: this._spec.top,
          width: this._spec.width,
          height: this._spec.height,
          transform: {
            left: this._spec.left,
            top: this._spec.top,
            width: this._spec.width,
            height: this._spec.height,
            rotation: 0,
          },
          ...(this._spec.parentId ? { parentId: this._spec.parentId } : {}),
          ...(this._spec.laneId ? { laneId: this._spec.laneId } : {}),
          ...(this._spec.extraConfig && Object.keys(this._spec.extraConfig).length > 0
            ? { chartConfig: Tools.deepClone(this._spec.extraConfig) }
            : {}),
        },
      ],
    });
    if (!ok) return null;
    const facade = new FBoardChart(this._model, this._commandService, id);
    if (typeof this._spec.zOrder === 'number' && Number.isFinite(this._spec.zOrder)) {
      facade.setZOrder(this._spec.zOrder);
    }
    return facade;
  }
}

export class FBoardChart extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _elementId: string
  ) {
    super();
  }

  private _patchChartConfig(updater: (cfg: Record<string, unknown>) => void, extraPatch?: Record<string, unknown>): this {
    const d = this.getData();
    if (!d) return this;
    const nextCfg: Record<string, unknown> = Tools.deepClone(d.chartConfig ?? {});
    updater(nextCfg);
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            chartConfig: nextCfg,
            ...(extraPatch ?? {}),
          },
        },
      ],
    });
    return this;
  }

  private _reorderInBoard(mode: 'front' | 'back' | 'forward' | 'backward' | number): this {
    const order = [...this._model.getElementOrder()];
    const idx = order.indexOf(this._elementId);
    if (idx === -1) return this;
    order.splice(idx, 1);
    let targetIdx = idx;
    if (mode === 'front') targetIdx = order.length;
    else if (mode === 'back') targetIdx = 0;
    else if (mode === 'forward') targetIdx = Math.min(order.length, idx + 1);
    else if (mode === 'backward') targetIdx = Math.max(0, idx - 1);
    else if (typeof mode === 'number') {
      targetIdx = Math.max(0, Math.min(order.length, Math.floor(mode)));
    }
    order.splice(targetIdx, 0, this._elementId);
    this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { elementOrder: order },
    });
    return this;
  }

  get id(): string {
    return this._elementId;
  }

  get elementId(): string {
    return this._elementId;
  }

  get chartId(): string {
    return this.getData()?.chartId ?? this._elementId;
  }

  get unitId(): string {
    return this._model.getUnitId();
  }

  getId(): string {
    return this._elementId;
  }

  getElementId(): string {
    return this._elementId;
  }

  getData(): IBoardChartElement | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'chart' ? Tools.deepClone(el) : undefined;
  }

  getElement(): IBoardChartElement | undefined {
    return this.getData();
  }

  get chart(): IBoardChartDataPayload | undefined {
    return this.getChart();
  }

  get dataSource(): { categories: string[]; series: IBoardChartSeries[] } {
    return this.getDataSource();
  }

  getChart(): IBoardChartDataPayload | undefined {
    const d = this.getData();
    if (!d) return undefined;
    return (
      d.chartData ?? {
        id: d.chartId ?? d.id,
        chartType: d.chartType,
        title: d.title,
        ...(d.subtitle ? { subtitle: d.subtitle } : {}),
        categories: [...d.categories],
        series: d.series.map((s) => ({ ...s, values: [...s.values] })),
      }
    );
  }

  getInfo(): {
    chartId: string;
    elementId: string;
    unitId: string;
    chartType: string;
    type: string;
    title: string;
    subtitle?: string;
    config: Record<string, unknown>;
    dataSource: { categories: string[]; series: IBoardChartSeries[] };
    bounds: { left: number; top: number; width: number; height: number };
  } {
    const d = this.getData();
    const chartType = d?.chartType ?? 'bar';
    return {
      chartId: this.chartId,
      elementId: this._elementId,
      unitId: this.unitId,
      chartType,
      type: chartType,
      title: d?.title ?? '',
      ...(d?.subtitle ? { subtitle: d.subtitle } : {}),
      config: {
        type: chartType,
        ...(d?.title ? { title: { text: d.title } } : {}),
        ...(d?.subtitle ? { subtitle: { text: d.subtitle } } : {}),
        ...(d?.chartConfig ? Tools.deepClone(d.chartConfig) : {}),
      },
      dataSource: this.getDataSource(),
      bounds: {
        left: d?.x ?? 0,
        top: d?.y ?? 0,
        width: d?.width ?? 0,
        height: d?.height ?? 0,
      },
    };
  }

  getType(): BoardChartType {
    return this.getChartType();
  }

  setType(type: ChartTypeString | BoardChartType): this {
    this.setChartType(type);
    return this;
  }

  getDataSource(): { categories: string[]; series: IBoardChartSeries[] } {
    return {
      categories: this.getCategories(),
      series: this.getSeries(),
    };
  }

  setDataSource(
    dataSource:
      | { categories: string[]; series: IBoardChartSeries[] }
      | Array<Array<string | number | boolean | null | undefined>>
      | Record<string, unknown>
  ): boolean {
    const normalized = normalizeBoardChartDataInput(dataSource);
    if (!normalized) return false;
    return this.updateData(normalized.categories, normalized.series);
  }

  getTitle(): string {
    return this.getData()?.title ?? '';
  }

  setTitle(title: string | { text?: string; [k: string]: unknown }): boolean {
    const nextTitle = typeof title === 'string' ? title : String(title?.text ?? '');
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { title: nextTitle } }],
    });
  }

  clearTitle(): this {
    return this._patchChartConfig(
      (cfg) => {
        delete cfg.titleSpec;
      },
      { title: '' }
    );
  }

  setSubtitle(subtitle: string | { text?: string; [k: string]: unknown }): boolean {
    const nextSubtitle = typeof subtitle === 'string' ? subtitle : String(subtitle?.text ?? '');
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { subtitle: nextSubtitle } }],
    });
  }

  clearSubtitle(): this {
    return this._patchChartConfig(
      (cfg) => {
        delete cfg.subtitleSpec;
      },
      { subtitle: undefined }
    );
  }

  setLegend(value: unknown): this {
    return this._patchChartConfig((cfg) => {
      cfg.legend = Tools.deepClone(value);
    });
  }

  clearLegend(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.legend;
    });
  }

  setTheme(name: string): this {
    return this._patchChartConfig((cfg) => {
      cfg.theme = name;
    });
  }

  clearTheme(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.theme;
    });
  }

  setPalette(colors: readonly string[]): this {
    const nextPalette = [...colors];
    const currentSeries = this.getSeries();
    const updatedSeries =
      nextPalette.length > 0
        ? currentSeries.map((s, idx) => ({
            ...s,
            values: [...s.values],
            color: nextPalette[idx % nextPalette.length],
          }))
        : currentSeries;
    return this._patchChartConfig(
      (cfg) => {
        cfg.palette = nextPalette;
      },
      nextPalette.length > 0 ? { series: updatedSeries } : undefined
    );
  }

  clearPalette(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.palette;
    });
  }

  setAppearance(value: Record<string, unknown>): this {
    return this._patchChartConfig((cfg) => {
      cfg.appearance = {
        ...((cfg.appearance as Record<string, unknown>) ?? {}),
        ...Tools.deepClone(value),
      };
    });
  }

  clearAppearance(target?: string): this {
    return this._patchChartConfig((cfg) => {
      if (!target) {
        delete cfg.appearance;
      } else if (cfg.appearance && typeof cfg.appearance === 'object') {
        delete (cfg.appearance as Record<string, unknown>)[target];
      }
    });
  }

  setAutoGradientFill(enabled: boolean): this {
    return this._patchChartConfig((cfg) => {
      cfg.autoGradientFill = Boolean(enabled);
    });
  }

  resetAutoGradientFill(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.autoGradientFill;
    });
  }

  setInvalidValueStrategy(strategy: unknown): this {
    return this._patchChartConfig((cfg) => {
      cfg.invalidValueStrategy = strategy;
    });
  }

  resetInvalidValueStrategy(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.invalidValueStrategy;
    });
  }

  setCategoryField(index: number): this {
    return this._patchChartConfig((cfg) => {
      cfg.categoryField = index;
      cfg.categoryFields = [index];
    });
  }

  clearCategoryField(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.categoryField;
      delete cfg.categoryFields;
    });
  }

  setCategoryFields(indexes: readonly number[]): this {
    return this._patchChartConfig((cfg) => {
      cfg.categoryFields = [...indexes];
    });
  }

  clearCategoryFields(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.categoryFields;
    });
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    return this._patchChartConfig((cfg) => {
      cfg.multiLevelCategoryAxis = Boolean(enabled);
    });
  }

  setSeriesToCategory(mapping: unknown): this {
    return this._patchChartConfig((cfg) => {
      cfg.seriesToCategory = Tools.deepClone(mapping);
    });
  }

  setValueFields(indexes: readonly number[]): this {
    return this._patchChartConfig((cfg) => {
      cfg.valueFields = [...indexes];
    });
  }

  clearValueFields(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.valueFields;
    });
  }

  setAggregation(value: Record<string, unknown>): this {
    return this._patchChartConfig((cfg) => {
      cfg.aggregation = {
        ...((cfg.aggregation as Record<string, unknown>) ?? {}),
        ...Tools.deepClone(value),
      };
    });
  }

  clearAggregation(target?: string): this {
    return this._patchChartConfig((cfg) => {
      if (!target) {
        delete cfg.aggregation;
      } else if (cfg.aggregation && typeof cfg.aggregation === 'object') {
        delete (cfg.aggregation as Record<string, unknown>)[target];
      }
    });
  }

  setErrorBars(errorBars: unknown): this {
    return this._patchChartConfig((cfg) => {
      cfg.errorBars = Tools.deepClone(errorBars);
    });
  }

  clearErrorBars(): this {
    return this._patchChartConfig((cfg) => {
      delete cfg.errorBars;
    });
  }

  bringToFront(): this {
    return this._reorderInBoard('front');
  }

  bringForward(): this {
    return this._reorderInBoard('forward');
  }

  sendBackward(): this {
    return this._reorderInBoard('backward');
  }

  sendToBack(): this {
    return this._reorderInBoard('back');
  }

  setZOrder(index: number): this {
    return this._reorderInBoard(index);
  }

  async exportImage(options?: {
    format?: 'svg' | 'png' | string;
    width?: number;
    height?: number;
  }): Promise<string> {
    const d = this.getData();
    const w = Math.max(80, Math.round(options?.width ?? d?.width ?? 480));
    const h = Math.max(60, Math.round(options?.height ?? d?.height ?? 288));
    const title = (d?.title ?? '').replace(/[<>&"]/g, '');
    const categories = d?.categories ?? [];
    const series = d?.series ?? [];
    const firstValues = series[0]?.values ?? [];
    const maxVal = Math.max(1, ...firstValues.map((v) => Math.abs(Number(v) || 0)));
    const plotLeft = 40;
    const plotTop = 36;
    const plotW = Math.max(20, w - 60);
    const plotH = Math.max(20, h - 64);
    const barSlot = categories.length > 0 ? plotW / categories.length : plotW;
    const barsSvg = firstValues
      .map((raw, idx) => {
        const val = Math.max(0, Number(raw) || 0);
        const bh = Math.round((val / maxVal) * plotH);
        const bx = Math.round(plotLeft + idx * barSlot + barSlot * 0.15);
        const bw = Math.max(4, Math.round(barSlot * 0.7));
        const by = plotTop + plotH - bh;
        const color = series[0]?.color || '#2563EB';
        return `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" fill="${color}" rx="2"/>`;
      })
      .join('');
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><rect width="${w}" height="${h}" fill="#FFFFFF"/><text x="16" y="24" font-family="sans-serif" font-size="14" font-weight="600" fill="#0F172A">${title}</text>${barsSvg}</svg>`;
    const fmt = String(options?.format ?? 'svg').trim().toLowerCase();
    const svgUri = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
    if (fmt === 'png' && typeof document !== 'undefined' && typeof Image !== 'undefined') {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          const pngUri = await new Promise<string | null>((resolve) => {
            const timer = setTimeout(() => resolve(null), 150);
            const img = new Image();
            img.onload = () => {
              clearTimeout(timer);
              try {
                ctx.fillStyle = '#FFFFFF';
                ctx.fillRect(0, 0, w, h);
                ctx.drawImage(img, 0, 0, w, h);
                const out = canvas.toDataURL('image/png');
                resolve(out.startsWith('data:image/png') ? out : null);
              } catch {
                resolve(null);
              }
            };
            img.onerror = () => {
              clearTimeout(timer);
              resolve(null);
            };
            img.src = svgUri;
          });
          if (pngUri) return pngUri;
        }
      } catch {
        // Fallback below
      }
    }
    return svgUri;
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

  setAbsolutePosition(left: number, top: number): boolean {
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { x: left, y: top } }],
    });
  }

  setSize(width: number, height: number): boolean {
    const d = this.getData();
    if (!d) return false;
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: {
            width,
            height,
            transform: { ...(d.transform ?? {}), width, height },
          },
        },
      ],
    });
  }

  update(
    patch: Partial<{
      chartType: BoardChartType;
      title: string;
      subtitle: string;
      categories: string[];
      series: IBoardChartSeries[];
      left: number;
      top: number;
      width: number;
      height: number;
      extraConfig: Record<string, unknown>;
      chartConfig: Record<string, unknown>;
    }>
  ): boolean {
    const elementPatch: Record<string, unknown> = {};
    if (patch.chartType !== undefined) elementPatch.chartType = patch.chartType;
    if (patch.title !== undefined) elementPatch.title = patch.title;
    if (patch.subtitle !== undefined) elementPatch.subtitle = patch.subtitle;
    if (patch.categories !== undefined) elementPatch.categories = [...patch.categories];
    if (patch.series !== undefined) {
      elementPatch.series = patch.series.map((s) => ({ ...s, values: [...s.values] }));
    }
    if (patch.left !== undefined) elementPatch.x = patch.left;
    if (patch.top !== undefined) elementPatch.y = patch.top;
    if (patch.width !== undefined) elementPatch.width = patch.width;
    if (patch.height !== undefined) elementPatch.height = patch.height;
    const cfg = patch.chartConfig ?? patch.extraConfig;
    if (cfg !== undefined) {
      elementPatch.chartConfig = Tools.deepClone(cfg);
    }
    return this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: elementPatch }],
    });
  }

  toBuilder(typeOverride?: ChartTypeString | BoardChartType): FBoardChartBuilder {
    const d = this.getData();
    const builder = new FBoardChartBuilder(this._model, this._commandService, {
      id: this._elementId,
      chartId: d?.chartId ?? this._elementId,
      chartType: typeOverride ?? d?.chartType ?? 'bar',
      title: d?.title ?? 'Chart',
      subtitle: d?.subtitle,
      categories: d?.categories ?? [],
      series: d?.series ?? [],
      left: d?.x ?? 120,
      top: d?.y ?? 120,
      width: d?.width ?? 360,
      height: d?.height ?? 240,
      parentId: d?.parentId,
      laneId: d?.laneId,
    });
    if (d?.chartConfig) {
      (builder as unknown as { _spec: { extraConfig?: Record<string, unknown> } })._spec.extraConfig =
        Tools.deepClone(d.chartConfig);
    }
    return builder;
  }

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elementIds: [this._elementId],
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

  getObjectId(): string {
    const activePageId =
      this._model.getSnapshot().activePageId ?? `${this._model.getUnitId()}-page-1`;
    return getBoardElementPermissionObjectId(activePageId, this._elementId);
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

  async setReadOnly(): Promise<boolean> {
    return this.setLocked(true);
  }

  async setEditable(): Promise<boolean> {
    return this.setLocked(false);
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

  setReadOnly(): Promise<void>;
  setReadOnly(readOnly: boolean): boolean;
  setReadOnly(readOnly?: boolean): boolean | Promise<void> {
    const current = this.getConfig();
    if (typeof readOnly === 'boolean') {
      return this.setConfig({
        ...current,
        readOnly,
      });
    }
    this.setConfig({
      ...current,
      readOnly: true,
    });
    return Promise.resolve();
  }

  async setEditable(): Promise<void> {
    const current = this.getConfig();
    this.setConfig({
      ...current,
      readOnly: false,
    });
  }

  canEdit(): boolean {
    return !this.isReadOnly();
  }

  getPoint(pointId: string): boolean {
    const perms = this.getConfig();
    if (perms.points && Object.prototype.hasOwnProperty.call(perms.points, pointId)) {
      return Boolean(perms.points[pointId]);
    }
    return !perms.readOnly;
  }

  async setPoint(pointId: string, value: boolean): Promise<boolean> {
    const current = this.getConfig();
    return this.setConfig({
      ...current,
      points: {
        ...(current.points ?? {}),
        [pointId]: value,
      },
    });
  }

  async setObjectPermissions(
    entries: Array<{ objectId: string; editable: boolean }>
  ): Promise<boolean> {
    const current = this.getConfig();
    const lockedSet = new Set<string>(current.lockedElementIds ?? []);
    const objectPerms = { ...(current.objectPermissions ?? {}) };
    for (const entry of entries) {
      objectPerms[entry.objectId] = { editable: entry.editable };
      const parts = entry.objectId.split(':');
      const maybeElementId = parts[parts.length - 1];
      if (maybeElementId && this._model.getElement(maybeElementId)) {
        if (entry.editable) {
          lockedSet.delete(maybeElementId);
        } else {
          lockedSet.add(maybeElementId);
        }
      }
    }
    return this.setConfig({
      ...current,
      lockedElementIds: Array.from(lockedSet),
      objectPermissions: objectPerms,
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
