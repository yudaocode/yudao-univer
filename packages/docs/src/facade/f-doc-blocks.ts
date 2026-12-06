import {
  type DocumentDataModel,
  ICommandService,
  Injector,
  Tools,
} from '@univerjs/core';
import {
  canRoleEditSdtControl,
  DeleteDocColumnGroupCommand,
  DeleteDocTableColumnCommand,
  DeleteDocTableRowCommand,
  type DocCalloutPreset,
  type DocEmbeddedChartType,
  type DocWorkMode,
  getColumnGroupConfigFromSnapshot,
  getDocAreasFromSnapshot,
  getDocTableCellProperties,
  getDocTitleEntriesFromSnapshot,
  type IDocCalloutBlock,
  type IDocColumnGroupConfig,
  type IDocColumnGroupOptions,
  type IDocEmbeddedChart,
  type IDocEmbeddedCodeBlockEntry,
  type IDocInsertCalloutSpec,
  type IDocInsertQuoteSpec,
  type IDocLatexFormulaSpec,
  type IDocQuoteBlock,
  IDocSdtService,
  type IDocTableSummary,
  InsertDocTableColumnCommand,
  InsertDocTableRowCommand,
  isOffsetReadonlyByArea,
  listDocCallouts,
  listDocCodeBlocks,
  listDocQuotes,
  listDocSdtControls,
  listDocTables,
  listLiveDocCharts,
  listLiveLatexFormulas,
  parseTableRowsInStream,
  RemoveDocCalloutCommand,
  RemoveDocChartCommand,
  RemoveDocCodeBlockCommand,
  RemoveDocLatexFormulaCommand,
  RemoveDocQuoteCommand,
  renderDocChartSvg,
  renderLatexToSvg,
  SetDocActiveRoleCommand,
  SetDocAreaPropertiesCommand,
  SetDocModeCommand,
  SetDocTableCellFormulaCommand,
  SetDocTableRepeatHeaderCommand,
  SetDocTitlePropertiesCommand,
  SortDocTableCommand,
  UpdateDocCalloutCommand,
  UpdateDocChartCommand,
  UpdateDocCodeBlockCommand,
  UpdateDocColumnGroupCommand,
  UpdateDocLatexFormulaCommand,
  UpdateDocQuoteCommand,
  UpdateDocSdtPropertiesCommand,
} from '@yudaocode/univer-docs';

const lastEditableModeByDocModel = new WeakMap<DocumentDataModel, DocWorkMode>();
const fallbackObjectLockByDocModel = new WeakMap<
  DocumentDataModel,
  Map<string, { readOnly: boolean; editableRoles?: string[] }>
>();

function getFallbackObjectLockMap(
  docModel: DocumentDataModel
): Map<string, { readOnly: boolean; editableRoles?: string[] }> {
  let map = fallbackObjectLockByDocModel.get(docModel);
  if (!map) {
    map = new Map();
    fallbackObjectLockByDocModel.set(docModel, map);
  }
  return map;
}

export class FDocumentCallout {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): IDocCalloutBlock | undefined {
    return listDocCallouts(this._docModel.getSnapshot()).find((c) => c.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocCalloutBlock | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getType(): DocCalloutPreset {
    return this._resolve()?.preset ?? 'info';
  }

  getTitle(): string {
    return this._resolve()?.title ?? '';
  }

  getText(): string {
    return this._resolve()?.text ?? '';
  }

  setTitle(title: string): boolean {
    return this.update({ title });
  }

  update(patch: Partial<IDocInsertCalloutSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocCalloutCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocCalloutCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FDocumentQuote {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): IDocQuoteBlock | undefined {
    return listDocQuotes(this._docModel.getSnapshot()).find((q) => q.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocQuoteBlock | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getText(): string {
    return this._resolve()?.text ?? '';
  }

  getCitation(): string | undefined {
    return this._resolve()?.citation;
  }

  update(patch: Partial<IDocInsertQuoteSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocQuoteCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocQuoteCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FDocumentCode {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): IDocEmbeddedCodeBlockEntry | undefined {
    return listDocCodeBlocks(this._docModel.getSnapshot()).find((cb) => cb.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocEmbeddedCodeBlockEntry | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getLanguage(): string {
    return this._resolve()?.language ?? 'typescript';
  }

  getCode(): string {
    return this._resolve()?.code ?? '';
  }

  update(patch: { language?: string; code?: string }): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocCodeBlockCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      language: patch.language,
      code: patch.code,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocCodeBlockCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FDocumentChart {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): (IDocEmbeddedChart & { id: string }) | undefined {
    return listLiveDocCharts(this._docModel.getSnapshot()).find((c) => c.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getData(): (IDocEmbeddedChart & { id: string }) | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getChartType(): DocEmbeddedChartType {
    return this._resolve()?.chartType ?? 'column';
  }

  getTitle(): string {
    return this._resolve()?.title ?? '';
  }

  toSvg(): string {
    const spec = this._resolve();
    if (!spec) return '';
    return renderDocChartSvg(spec);
  }

  update(patch: Partial<IDocEmbeddedChart>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocChartCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocChartCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FDocumentLatex {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): IDocLatexFormulaSpec | undefined {
    return listLiveLatexFormulas(this._docModel.getSnapshot()).find((f) => f.id === this._id);
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocLatexFormulaSpec | null {
    const hit = this._resolve();
    return hit ? Tools.deepClone(hit) : null;
  }

  getLatex(): string {
    return this._resolve()?.latex ?? '';
  }

  toSvg(): string {
    const spec = this._resolve();
    if (!spec) return '';
    return renderLatexToSvg(spec.latex, {
      displayMode: spec.displayMode,
      fontSize: spec.fontSize,
      color: spec.color,
    });
  }

  setLatex(latex: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocLatexFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      latex,
    });
  }

  update(patch: Partial<IDocLatexFormulaSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocLatexFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
      patch,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocLatexFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      id: this._id,
    });
  }
}

export class FDocumentColumnGroup {
  constructor(
    private readonly _id: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): IDocColumnGroupConfig | undefined {
    return getColumnGroupConfigFromSnapshot(this._docModel.getSnapshot());
  }

  getId(): string {
    return this._id;
  }

  getData(): IDocColumnGroupConfig | null {
    const cfg = this._resolve();
    return cfg ? Tools.deepClone(cfg) : null;
  }

  getColumnCount(): number {
    return this._resolve()?.columnCount ?? 1;
  }

  update(options: Partial<IDocColumnGroupConfig> & IDocColumnGroupOptions): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
      unitId: this._docModel.getUnitId(),
      patch: options,
    });
  }

  delete(): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocColumnGroupCommand.id, {
      unitId: this._docModel.getUnitId(),
    });
  }
}

export class FDocumentTableCell {
  constructor(
    private readonly _table: FDocumentTable,
    private readonly _row: number,
    private readonly _col: number,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  getRow(): number {
    return this._row;
  }

  getColumn(): number {
    return this._col;
  }

  getText(): string {
    const data = this._table.getData();
    return data?.rows?.[this._row]?.cellTexts?.[this._col] ?? '';
  }

  getFormula(): string | undefined {
    const snap = this._docModel.getSnapshot();
    const tableId = this._table.getId();
    const fromProps = getDocTableCellProperties(snap, tableId, this._row, this._col)?.formula;
    if (fromProps) {
      return fromProps;
    }

    const body = snap.body;
    const tblRef =
      body?.tables?.find((t) => t.tableId === tableId) ??
      body?.tables?.[this._table.getTableIndex()];
    if (!body || !tblRef) return undefined;

    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    const cellSpan = parsedRows[this._row]?.cells?.[this._col];
    if (!cellSpan) return undefined;

    for (const cr of body.customRanges ?? []) {
      if (cr.startIndex >= cellSpan.contentStart && cr.endIndex < cellSpan.textEndExclusive) {
        const props = cr.properties as Record<string, unknown> | undefined;
        if (props?.yudaoBlockKind === 'tableFormulaField') {
          const rawFormula = String(
            props.yudaoTableFormula ?? props.fieldInstr ?? ''
          ).trim();
          if (rawFormula) {
            return rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
          }
        }
      }
    }
    return undefined;
  }

  setFormula(expr: string): boolean {
    const targetTable = this._table.getId() || this._table.getTableIndex();
    return this._commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndexOrId: targetTable,
      rowIndex: this._row,
      colIndex: this._col,
      formula: expr,
    });
  }
}

export class FDocumentTable {
  constructor(
    private readonly _tableId: string,
    private readonly _fallbackIndex: number,
    private readonly _docModel: DocumentDataModel,
    private readonly _commandService: ICommandService
  ) {}

  private _resolve(): { index: number; summary: IDocTableSummary } | null {
    const tables = listDocTables(this._docModel.getSnapshot());
    if (this._tableId) {
      const idx = tables.findIndex((t) => t.tableId === this._tableId);
      if (idx >= 0) {
        return { index: idx, summary: tables[idx]! };
      }
    }
    const fallback = tables[this._fallbackIndex];
    if (fallback) {
      return { index: this._fallbackIndex, summary: fallback };
    }
    return null;
  }

  getId(): string {
    return this._resolve()?.summary.tableId ?? this._tableId;
  }

  getData(): IDocTableSummary | null {
    const resolved = this._resolve();
    return resolved ? Tools.deepClone(resolved.summary) : null;
  }

  getTableIndex(): number {
    return this._resolve()?.index ?? this._fallbackIndex;
  }

  getRowCount(): number {
    return this._resolve()?.summary.rowCount ?? 0;
  }

  getColumnCount(): number {
    return this._resolve()?.summary.colCount ?? 0;
  }

  getCell(row: number, col: number): FDocumentTableCell {
    return new FDocumentTableCell(this, row, col, this._docModel, this._commandService);
  }

  insertRow(atRow?: number, position?: 'above' | 'below'): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    const rowCount = resolved.summary.rowCount;
    let rowIndex: number;
    let effectivePos: 'above' | 'below';

    if (atRow === undefined) {
      rowIndex = Math.max(0, rowCount - 1);
      effectivePos = position ?? 'below';
    } else if (position !== undefined) {
      rowIndex = atRow;
      effectivePos = position;
    } else if (atRow >= rowCount) {
      rowIndex = Math.max(0, rowCount - 1);
      effectivePos = 'below';
    } else {
      rowIndex = Math.max(0, atRow);
      effectivePos = 'above';
    }

    return this._commandService.syncExecuteCommand(InsertDocTableRowCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      rowIndex,
      position: effectivePos,
    });
  }

  deleteRow(row: number): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    return this._commandService.syncExecuteCommand(DeleteDocTableRowCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      rowIndex: row,
    });
  }

  insertColumn(atCol?: number, position?: 'left' | 'right'): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    const colCount = resolved.summary.colCount;
    let colIndex: number;
    let effectivePos: 'left' | 'right';

    if (atCol === undefined) {
      colIndex = Math.max(0, colCount - 1);
      effectivePos = position ?? 'right';
    } else if (position !== undefined) {
      colIndex = atCol;
      effectivePos = position;
    } else if (atCol >= colCount) {
      colIndex = Math.max(0, colCount - 1);
      effectivePos = 'right';
    } else {
      colIndex = Math.max(0, atCol);
      effectivePos = 'left';
    }

    return this._commandService.syncExecuteCommand(InsertDocTableColumnCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      colIndex,
      position: effectivePos,
    });
  }

  deleteColumn(col: number): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    return this._commandService.syncExecuteCommand(DeleteDocTableColumnCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      colIndex: col,
    });
  }

  sortByColumn(
    col: number,
    asc: boolean | 'asc' | 'desc' = true,
    headerRowCount = 1
  ): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    const direction: 'asc' | 'desc' =
      typeof asc === 'string' ? asc : asc === false ? 'desc' : 'asc';
    return this._commandService.syncExecuteCommand(SortDocTableCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      columnIndex: col,
      direction,
      headerRowCount,
    });
  }

  setRepeatHeader(count: number): boolean {
    const resolved = this._resolve();
    if (!resolved) return false;
    return this._commandService.syncExecuteCommand(SetDocTableRepeatHeaderCommand.id, {
      unitId: this._docModel.getUnitId(),
      tableIndex: resolved.index,
      headerRowCount: count,
    });
  }
}

export class FDocumentPermission {
  constructor(
    private readonly _docModel: DocumentDataModel,
    private readonly _injector: Injector,
    private readonly _commandService: ICommandService
  ) {}

  getMode(): DocWorkMode {
    return this._injector.get(IDocSdtService).getDocMode(this._docModel.getUnitId());
  }

  setMode(mode: DocWorkMode): boolean {
    if (mode !== 'view') {
      lastEditableModeByDocModel.set(this._docModel, mode);
    }
    return this._commandService.syncExecuteCommand(SetDocModeCommand.id, {
      unitId: this._docModel.getUnitId(),
      mode,
    });
  }

  isReadOnly(): boolean {
    return this.getMode() === 'view' || Boolean(this._docModel.getSnapshot().disabled);
  }

  setReadOnly(ro: boolean): boolean {
    const curMode = this.getMode();
    if (ro) {
      if (curMode !== 'view') {
        lastEditableModeByDocModel.set(this._docModel, curMode);
      }
      return this.setMode('view');
    }
    if (curMode !== 'view' && !this._docModel.getSnapshot().disabled) {
      return true;
    }
    const targetMode = lastEditableModeByDocModel.get(this._docModel) ?? 'design';
    return this.setMode(targetMode);
  }

  getActiveRole(): string | undefined {
    return this._injector.get(IDocSdtService).getActiveRole(this._docModel.getUnitId());
  }

  setActiveRole(role?: string): boolean {
    return this._commandService.syncExecuteCommand(SetDocActiveRoleCommand.id, {
      unitId: this._docModel.getUnitId(),
      role,
    });
  }

  canEditArea(areaId: string): boolean {
    const globalMode = this.getMode();
    if (globalMode === 'view' || Boolean(this._docModel.getSnapshot().disabled)) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === areaId || a.name === areaId
    );
    if (!area || area.hide) {
      return false;
    }
    if (area.mode === 'readonly') {
      return false;
    }
    if (area.mode === 'edit') {
      return true;
    }
    const areaStart = area.startIndex ?? 0;
    const areaEnd = area.endIndex ?? -1;
    const controlsInArea = listDocSdtControls(snap).filter(
      (c) => !c.segmentId && c.startIndex >= areaStart && c.endIndex <= areaEnd
    );
    if (controlsInArea.length === 0) {
      return false;
    }
    const activeRole = this.getActiveRole();
    return controlsInArea.some(
      (c) =>
        c.kind !== 'group' &&
        c.lock !== 'contentLocked' &&
        c.lock !== 'sdtContentLocked' &&
        canRoleEditSdtControl(c, globalMode, activeRole)
    );
  }

  setAreaReadOnly(areaId: string, ro: boolean): boolean {
    const area = getDocAreasFromSnapshot(this._docModel.getSnapshot()).find(
      (a) => a.id === areaId || a.name === areaId
    );
    const resolvedId = area?.id ?? areaId;
    return this._commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
      unitId: this._docModel.getUnitId(),
      areaId: resolvedId,
      patch: { mode: ro ? 'readonly' : 'edit' },
    });
  }

  getObjectPermission(objectId: string): FDocumentObjectPermission {
    return new FDocumentObjectPermission(
      objectId,
      this._docModel,
      this._injector,
      this._commandService
    );
  }
}

export class FDocumentObjectPermission {
  private readonly _docPerm: FDocumentPermission;

  constructor(
    private readonly _objectId: string,
    private readonly _docModel: DocumentDataModel,
    private readonly _injector: Injector,
    private readonly _commandService: ICommandService
  ) {
    this._docPerm = new FDocumentPermission(_docModel, _injector, _commandService);
  }

  getObjectId(): string {
    return this._objectId;
  }

  getActiveRole(): string | undefined {
    return this._docPerm.getActiveRole();
  }

  setActiveRole(role?: string): boolean {
    return this._docPerm.setActiveRole(role);
  }

  canEditArea(areaId: string): boolean {
    return this._docPerm.canEditArea(areaId);
  }

  isReadOnly(): boolean {
    if (this._docPerm.isReadOnly()) {
      return true;
    }
    const snap = this._docModel.getSnapshot();
    const globalMode = this._docPerm.getMode();
    const activeRole = this._docPerm.getActiveRole();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      if (
        sdt.kind === 'group' ||
        sdt.lock === 'contentLocked' ||
        sdt.lock === 'sdtContentLocked'
      ) {
        return true;
      }
      if (!canRoleEditSdtControl(sdt, globalMode, activeRole)) {
        return true;
      }
      if (!sdt.segmentId && isOffsetReadonlyByArea(snap, sdt.startIndex, globalMode)) {
        return true;
      }
      return false;
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return !this._docPerm.canEditArea(area.id);
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return Boolean(title.disabled);
    }

    const fallback = getFallbackObjectLockMap(this._docModel).get(this._objectId);
    if (fallback) {
      if (fallback.readOnly) return true;
      if (fallback.editableRoles && fallback.editableRoles.length > 0) {
        if (!activeRole || !fallback.editableRoles.includes(activeRole)) {
          return true;
        }
      }
    }
    return false;
  }

  canEdit(): boolean {
    return !this.isReadOnly();
  }

  canDelete(): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const globalMode = this._docPerm.getMode();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      if (
        sdt.deletable === false ||
        sdt.lock === 'sdtLocked' ||
        sdt.lock === 'sdtContentLocked'
      ) {
        return false;
      }
      if (!sdt.segmentId && isOffsetReadonlyByArea(snap, sdt.startIndex, globalMode)) {
        return false;
      }
      return true;
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return area.deletable !== false;
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return title.deletable !== false;
    }

    return !this.isReadOnly();
  }

  setReadOnly(ro: boolean): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const unitId = this._docModel.getUnitId();

    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
        unitId,
        controlId: sdt.id,
        segmentId: sdt.segmentId,
        patch: { lock: ro ? 'contentLocked' : 'unlocked' },
      });
    }

    const area = getDocAreasFromSnapshot(snap).find(
      (a) => a.id === this._objectId || a.name === this._objectId
    );
    if (area) {
      return this._commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
        unitId,
        areaId: area.id,
        patch: { mode: ro ? 'readonly' : 'edit' },
      });
    }

    const title = getDocTitleEntriesFromSnapshot(snap).find(
      (t) =>
        t.id === this._objectId ||
        t.conceptId === this._objectId ||
        t.paragraphId === this._objectId
    );
    if (title) {
      return this._commandService.syncExecuteCommand(SetDocTitlePropertiesCommand.id, {
        unitId,
        idOrConceptId: title.id,
        patch: { disabled: ro },
      });
    }

    const lockMap = getFallbackObjectLockMap(this._docModel);
    const prev = lockMap.get(this._objectId);
    lockMap.set(this._objectId, {
      ...(prev ?? {}),
      readOnly: ro,
    });
    return true;
  }

  getEditableRoles(): string[] {
    const snap = this._docModel.getSnapshot();
    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return [...(sdt.editableRoles ?? [])];
    }
    const fallback = getFallbackObjectLockMap(this._docModel).get(this._objectId);
    return [...(fallback?.editableRoles ?? [])];
  }

  setEditableRoles(roles: string[]): boolean {
    if (this._docPerm.isReadOnly()) {
      return false;
    }
    const snap = this._docModel.getSnapshot();
    const sdt = listDocSdtControls(snap, { includeSegments: true }).find(
      (c) => c.id === this._objectId || c.tag === this._objectId
    );
    if (sdt) {
      return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
        unitId: this._docModel.getUnitId(),
        controlId: sdt.id,
        segmentId: sdt.segmentId,
        patch: { editableRoles: [...roles] },
      });
    }
    const lockMap = getFallbackObjectLockMap(this._docModel);
    const prev = lockMap.get(this._objectId);
    lockMap.set(this._objectId, {
      readOnly: prev?.readOnly ?? false,
      editableRoles: [...roles],
    });
    return true;
  }
}
