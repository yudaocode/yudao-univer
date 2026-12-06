import {
  generateRandomId,
  type ICommandService,
  type Injector,
  type IRange,
  Tools,
  type Workbook,
} from '@univerjs/core';
import {
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  cellCoordsToA1,
  colIndexToLetter,
  exportWorkbookChartSvg,
  extractSlicerMemberItems,
  extractTimelineBuckets,
  InsertChartSheetCommand,
  type ISheetFloatingChart,
  type ISheetSlicerConfig,
  type ISheetSlicerItemsResult,
  ISheetTemplateService,
  type ISheetTimelineBucket,
  type ISheetTimelineConfig,
  letterToColIndex,
  normalizeTimelineGranularity,
  parseA1Range,
  RemoveSheetChartCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  type SheetFloatingChartType,
  type SheetSlicerSelectionMode,
  type SheetTimelineGranularityInput,
  type SheetTimelineGranularityUpper,
  UpdateSheetChartCommand,
} from '@yudaocode/univer-sheets';

export interface IFSheetFacadeHost {
  getId(): string;
  getWorkbook(): Workbook;
  getInjector(): Injector;
  getCommandService(): ICommandService;
}

function formatRangeInputToA1(rangeInput: string | IRange): string {
  if (typeof rangeInput === 'string') {
    return rangeInput.trim();
  }
  const startRef = cellCoordsToA1(rangeInput.startRow, rangeInput.startColumn);
  const endRef = cellCoordsToA1(rangeInput.endRow, rangeInput.endColumn);
  return startRef === endRef ? startRef : `${startRef}:${endRef}`;
}

function splitSheetPrefixAndRange(rawRef: string): {
  sheetName?: string;
  sheetPrefix: string;
  rangePart: string;
} {
  const trimmed = rawRef.trim().replace(/^=/, '');
  const bangIdx = trimmed.indexOf('!');
  if (bangIdx < 0) {
    return { sheetPrefix: '', rangePart: trimmed };
  }
  const rawSheet = trimmed.slice(0, bangIdx);
  const sheetName = rawSheet.replace(/^'|'$/g, '').replace(/''/g, "'");
  return {
    sheetName,
    sheetPrefix: `${rawSheet}!`,
    rangePart: trimmed.slice(bangIdx + 1),
  };
}

function resolveSheetOnWorkbook(workbook: Workbook, idOrName?: string) {
  if (idOrName) {
    const direct = workbook.getSheetBySheetId(idOrName) ?? workbook.getSheetBySheetName(idOrName);
    if (direct) return direct;
  }
  return workbook.getActiveSheet() ?? workbook.getSheets()[0] ?? null;
}

function deriveCategoryAndValueRangesFromDataRange(
  workbook: Workbook,
  rawDataRange: string,
  options: {
    hasSeriesHeader?: boolean;
    multiLevelCategories?: boolean;
    fallbackSheetId?: string;
  }
): {
  sourceSheetId?: string;
  categoryRange: string;
  valueRange: string;
} {
  const { sheetName, sheetPrefix, rangePart } = splitSheetPrefixAndRange(rawDataRange);
  const targetSheet = resolveSheetOnWorkbook(workbook, sheetName ?? options.fallbackSheetId);
  const parsed = parseA1Range(rangePart);
  if (!parsed) {
    return {
      sourceSheetId: targetSheet?.getSheetId(),
      categoryRange: '',
      valueRange: rawDataRange,
    };
  }

  const hasHeader = options.hasSeriesHeader !== false && parsed.endRow > parsed.startRow;
  const dataStartRow = hasHeader ? parsed.startRow + 1 : parsed.startRow;
  const totalCols = parsed.endColumn - parsed.startColumn + 1;
  if (totalCols <= 1) {
    const singleRef = `${sheetPrefix}${colIndexToLetter(parsed.startColumn)}${dataStartRow + 1}:${colIndexToLetter(parsed.endColumn)}${parsed.endRow + 1}`;
    return {
      sourceSheetId: targetSheet?.getSheetId(),
      categoryRange: '',
      valueRange: singleRef,
    };
  }

  let catColSpan = 1;
  const cellData = targetSheet?.getConfig().cellData;
  if (cellData && totalCols >= 3) {
    let detectedLeadingTextCols = 0;
    for (let c = parsed.startColumn; c < parsed.endColumn; c++) {
      let hasText = false;
      let hasPureNumber = false;
      for (let r = dataStartRow; r <= Math.min(parsed.endRow, dataStartRow + 5); r++) {
        const v = cellData[r]?.[c]?.v;
        if (v === undefined || v === null || v === '') continue;
        if (typeof v === 'number' || (!Number.isNaN(Number(v)) && String(v).trim() !== '')) {
          hasPureNumber = true;
        } else {
          hasText = true;
        }
      }
      if (hasText && !hasPureNumber) {
        detectedLeadingTextCols++;
      } else {
        break;
      }
    }
    if (detectedLeadingTextCols >= 2 && detectedLeadingTextCols < totalCols) {
      catColSpan = detectedLeadingTextCols;
    } else if (options.multiLevelCategories && totalCols >= 3) {
      catColSpan = 2;
    }
  } else if (options.multiLevelCategories && totalCols >= 3) {
    catColSpan = 2;
  }

  const catEndCol = parsed.startColumn + catColSpan - 1;
  const valStartCol = catEndCol + 1;
  const categoryRange = `${sheetPrefix}${cellCoordsToA1(dataStartRow, parsed.startColumn)}:${cellCoordsToA1(parsed.endRow, catEndCol)}`;
  const valueRange = `${sheetPrefix}${cellCoordsToA1(dataStartRow, valStartCol)}:${cellCoordsToA1(parsed.endRow, parsed.endColumn)}`;
  return {
    sourceSheetId: targetSheet?.getSheetId(),
    categoryRange,
    valueRange,
  };
}

function resolveFieldColumnIndex(
  workbook: Workbook,
  sheetId: string | undefined,
  sourceRange: string | undefined,
  columnSpec: number | string | undefined,
  fieldName: string | undefined
): number {
  const { sheetName, rangePart } = splitSheetPrefixAndRange(sourceRange || 'A1:Z100');
  const parsed = parseA1Range(rangePart || 'A1:Z100');
  const startCol = parsed?.startColumn ?? 0;
  const headerRow = parsed?.startRow ?? 0;
  const endCol = parsed?.endColumn ?? 25;
  const sheet = resolveSheetOnWorkbook(workbook, sheetName ?? sheetId);
  const cells = sheet?.getConfig().cellData;

  if (fieldName && cells) {
    const targetName = fieldName.trim().toLowerCase();
    for (let c = startCol; c <= endCol; c++) {
      const hdr = String(cells[headerRow]?.[c]?.v ?? '').trim().toLowerCase();
      if (hdr === targetName) {
        return c;
      }
    }
  }

  if (typeof columnSpec === 'number' && Number.isFinite(columnSpec)) {
    return Math.max(0, Math.floor(columnSpec));
  }

  if (typeof columnSpec === 'string' && columnSpec.trim() !== '') {
    const trimmed = columnSpec.trim();
    if (/^\d+$/.test(trimmed)) {
      return Math.max(0, Number.parseInt(trimmed, 10));
    }
    if (cells) {
      const lower = trimmed.toLowerCase();
      for (let c = startCol; c <= endCol; c++) {
        const hdr = String(cells[headerRow]?.[c]?.v ?? '').trim().toLowerCase();
        if (hdr === lower) {
          return c;
        }
      }
    }
    if (/^[A-Za-z]{1,3}$/.test(trimmed)) {
      return Math.max(0, letterToColIndex(trimmed.toUpperCase()));
    }
  }

  return startCol;
}

function syncOwnConfigProps<T extends object>(instance: Record<string, any>, nextCfg: T): void {
  for (const key of Object.keys(instance)) {
    if (!(key in nextCfg)) {
      delete instance[key];
    }
  }
  Object.assign(instance, Tools.deepClone(nextCfg));
}

// ============================================================================
// 1. FSheetSlicer & FSheetSlicerBuilder
// ============================================================================

export interface FSheetSlicer extends ISheetSlicerConfig {}

export class FSheetSlicer {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _slicerId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetSlicerConfig) {
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_slicerId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  private _syncFromStore(): ISheetSlicerConfig {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getSlicerById(this._host.getId(), this._slicerId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetSlicerConfig;
  }

  getId(): string {
    return this._slicerId;
  }

  getConfig(): ISheetSlicerConfig {
    return this._syncFromStore();
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  getFieldColumn(): number {
    return this._syncFromStore().columnIndex;
  }

  getItems(options?: { start?: number; count?: number; search?: string }): ISheetSlicerItemsResult {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const { sheetName } = splitSheetPrefixAndRange(cfg.sourceRange || '');
    const sheet = resolveSheetOnWorkbook(wb, sheetName ?? cfg.sheetId);
    if (!sheet) {
      return { items: [], total: 0, start: options?.start ?? 0, count: 0 };
    }
    return extractSlicerMemberItems(sheet.getConfig(), cfg, options);
  }

  setSelection(
    params: { mode?: SheetSlicerSelectionMode; values: string[] } | string[]
  ): boolean {
    const values = Array.isArray(params) ? params : params.values;
    const mode = Array.isArray(params) ? undefined : params.mode;
    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetSlicerSelectionCommand.id,
      {
        unitId: this._host.getId(),
        slicerId: this._slicerId,
        selectedValues: values,
        selectionMode: mode,
      }
    );
    this._syncFromStore();
    return ok;
  }

  clearFilter(): boolean {
    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetSlicerSelectionCommand.id,
      {
        unitId: this._host.getId(),
        slicerId: this._slicerId,
        selectedValues: undefined,
        selectionMode: 'include',
      }
    );
    this._syncFromStore();
    return ok;
  }

  setPosition(left: number, top: number, width?: number, height?: number): boolean {
    return this.update({
      left,
      top,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
    });
  }

  update(patch: Partial<ISheetSlicerConfig>): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetSlicerConfig = {
      ...cur,
      ...Tools.deepClone(patch),
      id: this._slicerId,
    };
    const ok = this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
      unitId: this._host.getId(),
      slicer: nextCfg,
    });
    this._syncFromStore();
    return ok;
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetSlicerCommand.id, {
      unitId: this._host.getId(),
      slicerId: this._slicerId,
    });
  }

  toJSON(): ISheetSlicerConfig {
    return this.getConfig();
  }
}

export class FSheetSlicerBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _title?: string;
  private _sourceRange?: string;
  private _tableId?: string;
  private _pivotId?: string;
  private _linkedPivotSheetId?: string;
  private _fieldColumn?: number | string;
  private _fieldName?: string;
  private _left?: number;
  private _top?: number;
  private _width?: number;
  private _height?: number;
  private _selectionMode: SheetSlicerSelectionMode = 'include';
  private _selectedValues?: string[];
  private _columns?: number;

  constructor(private readonly _host: IFSheetFacadeHost) {}

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSheetId(sheetId: string): this {
    this._sheetId = sheetId;
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    return this;
  }

  setSourceRange(rangeA1OrIRange: string | IRange): this {
    const formatted = formatRangeInputToA1(rangeA1OrIRange);
    const { sheetName, rangePart } = splitSheetPrefixAndRange(formatted);
    if (sheetName) {
      const sh = resolveSheetOnWorkbook(this._host.getWorkbook(), sheetName);
      if (sh) this._sheetId = sh.getSheetId();
    }
    this._sourceRange = rangePart || formatted;
    return this;
  }

  setTableId(tableId: string): this {
    this._tableId = tableId;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this._host.getId());
    const table = (meta.structuredTables ?? []).find(
      (t) => t.id === tableId || t.name.toLowerCase() === tableId.toLowerCase()
    );
    if (table) {
      this._sheetId = this._sheetId || table.sheetId;
      this._sourceRange = this._sourceRange || table.range;
    }
    return this;
  }

  setPivotId(pivotId: string): this {
    this._pivotId = pivotId;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this._host.getId());
    const pivot = (meta.pivots ?? []).find(
      (p) => p.id === pivotId || p.targetSheetId === pivotId
    );
    const prov = meta.pivotSources?.[pivotId];
    if (pivot) {
      if (pivot.sourceSheetId) this._sheetId = this._sheetId || pivot.sourceSheetId;
      if (pivot.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(pivot.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      if (pivot.targetSheetId) this._linkedPivotSheetId = pivot.targetSheetId;
    } else if (prov) {
      this._sheetId = this._sheetId || prov.sourceSheetId;
      if (prov.config.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(prov.config.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      this._linkedPivotSheetId = pivotId;
    }
    return this;
  }

  setFieldColumn(columnOffsetOrLetter: number | string): this {
    this._fieldColumn = columnOffsetOrLetter;
    return this;
  }

  setFieldName(fieldName: string): this {
    this._fieldName = fieldName;
    return this;
  }

  setPosition(left: number, top: number, width?: number, height?: number): this {
    this._left = left;
    this._top = top;
    if (width !== undefined) this._width = width;
    if (height !== undefined) this._height = height;
    return this;
  }

  setSelectionMode(mode: SheetSlicerSelectionMode): this {
    this._selectionMode = mode === 'exclude' ? 'exclude' : 'include';
    return this;
  }

  setSelectedValues(values: string[]): this {
    this._selectedValues = Array.isArray(values) ? [...values] : undefined;
    return this;
  }

  setColumns(cols: number): this {
    this._columns = Math.max(1, Math.floor(cols));
    return this;
  }

  build(): ISheetSlicerConfig {
    const wb = this._host.getWorkbook();
    const targetSheet = resolveSheetOnWorkbook(wb, this._sheetId);
    const resolvedSheetId = targetSheet?.getSheetId() || this._sheetId || '';
    const resolvedSourceRange = this._sourceRange || 'A1:D20';
    const columnIndex = resolveFieldColumnIndex(
      wb,
      resolvedSheetId,
      resolvedSourceRange,
      this._fieldColumn,
      this._fieldName
    );

    let defaultTitle = this._title || this._fieldName || '';
    if (!defaultTitle && targetSheet) {
      const parsed = parseA1Range(resolvedSourceRange);
      if (parsed) {
        const hdrCell = targetSheet.getConfig().cellData?.[parsed.startRow]?.[columnIndex];
        if (hdrCell?.v !== undefined && hdrCell?.v !== null && String(hdrCell.v).trim() !== '') {
          defaultTitle = String(hdrCell.v).trim();
        }
      }
    }

    return {
      id: this._id || `slicer_${generateRandomId(6)}`,
      sheetId: resolvedSheetId,
      title: defaultTitle || 'Slicer',
      sourceRange: resolvedSourceRange,
      columnIndex,
      ...(this._fieldName ? { fieldName: this._fieldName } : {}),
      ...(this._tableId ? { tableId: this._tableId } : {}),
      ...(this._pivotId ? { pivotId: this._pivotId } : {}),
      ...(this._linkedPivotSheetId ? { linkedPivotSheetId: this._linkedPivotSheetId } : {}),
      ...(this._selectionMode ? { selectionMode: this._selectionMode } : {}),
      ...(this._selectedValues && this._selectedValues.length > 0
        ? { selectedValues: [...this._selectedValues] }
        : {}),
      ...(this._columns !== undefined ? { columns: this._columns } : {}),
      left: this._left ?? 520,
      top: this._top ?? 240,
      width: this._width ?? 220,
      height: this._height ?? 160,
    };
  }

  insert(): FSheetSlicer {
    const cfg = this.build();
    this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
      unitId: this._host.getId(),
      slicer: cfg,
    });
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const saved = tplSvc.getSlicerById(this._host.getId(), cfg.id) ?? cfg;
    return new FSheetSlicer(this._host, saved);
  }
}

// ============================================================================
// 2. FSheetTimeline & FSheetTimelineBuilder
// ============================================================================

export interface FSheetTimeline extends ISheetTimelineConfig {}

export class FSheetTimeline {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _timelineId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetTimelineConfig) {
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_timelineId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  private _syncFromStore(): ISheetTimelineConfig {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getTimelineById(this._host.getId(), this._timelineId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetTimelineConfig;
  }

  getId(): string {
    return this._timelineId;
  }

  getConfig(): ISheetTimelineConfig {
    return this._syncFromStore();
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  getGranularity(): SheetTimelineGranularityUpper {
    const g = normalizeTimelineGranularity(this._syncFromStore().granularity);
    return g.toUpperCase() as SheetTimelineGranularityUpper;
  }

  setGranularity(level: SheetTimelineGranularityInput): boolean {
    const normalized = normalizeTimelineGranularity(level);
    return this.update({ granularity: normalized });
  }

  getRange(): {
    startDate?: string;
    endDate?: string;
    startIso?: string;
    endIso?: string;
  } {
    const cfg = this._syncFromStore();
    return {
      startDate: cfg.startDate,
      endDate: cfg.endDate,
      startIso: cfg.startDate,
      endIso: cfg.endDate,
    };
  }

  setRange(startDateIso?: string, endDateIso?: string): boolean {
    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetTimelineFilterCommand.id,
      {
        unitId: this._host.getId(),
        timelineId: this._timelineId,
        startDate: startDateIso,
        endDate: endDateIso,
      }
    );
    this._syncFromStore();
    return ok;
  }

  clearFilter(): boolean {
    return this.setRange(undefined, undefined);
  }

  getBuckets(): ISheetTimelineBucket[] {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const { sheetName } = splitSheetPrefixAndRange(cfg.sourceRange || '');
    const sheet = resolveSheetOnWorkbook(wb, sheetName ?? cfg.sheetId);
    if (!sheet) return [];
    return extractTimelineBuckets(sheet.getConfig(), cfg);
  }

  setPosition(left: number, top: number, width?: number, height?: number): boolean {
    return this.update({
      left,
      top,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
    });
  }

  update(patch: Partial<ISheetTimelineConfig>): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetTimelineConfig = {
      ...cur,
      ...Tools.deepClone(patch),
      ...(patch.granularity
        ? { granularity: normalizeTimelineGranularity(patch.granularity) }
        : {}),
      id: this._timelineId,
    };
    const ok = this._host
      .getCommandService()
      .syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
        unitId: this._host.getId(),
        timeline: nextCfg,
      });
    this._syncFromStore();
    return ok;
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetTimelineCommand.id, {
      unitId: this._host.getId(),
      timelineId: this._timelineId,
    });
  }

  toJSON(): ISheetTimelineConfig {
    return this.getConfig();
  }
}

export class FSheetTimelineBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _title?: string;
  private _pivotId?: string;
  private _linkedPivotSheetId?: string;
  private _sourceRange?: string;
  private _dateFieldCol?: number | string;
  private _dateFieldName?: string;
  private _granularity: SheetTimelineGranularityInput = 'MONTH';
  private _startDate?: string;
  private _endDate?: string;
  private _left?: number;
  private _top?: number;
  private _width?: number;
  private _height?: number;

  constructor(private readonly _host: IFSheetFacadeHost) {}

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSheetId(sheetId: string): this {
    this._sheetId = sheetId;
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    return this;
  }

  setPivotId(pivotId: string): this {
    this._pivotId = pivotId;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this._host.getId());
    const pivot = (meta.pivots ?? []).find(
      (p) => p.id === pivotId || p.targetSheetId === pivotId
    );
    const prov = meta.pivotSources?.[pivotId];
    if (pivot) {
      if (pivot.sourceSheetId) this._sheetId = this._sheetId || pivot.sourceSheetId;
      if (pivot.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(pivot.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      if (pivot.targetSheetId) this._linkedPivotSheetId = pivot.targetSheetId;
    } else if (prov) {
      this._sheetId = this._sheetId || prov.sourceSheetId;
      if (prov.config.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(prov.config.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      this._linkedPivotSheetId = pivotId;
    }
    return this;
  }

  setSourceRange(rangeA1OrIRange: string | IRange): this {
    const formatted = formatRangeInputToA1(rangeA1OrIRange);
    const { sheetName, rangePart } = splitSheetPrefixAndRange(formatted);
    if (sheetName) {
      const sh = resolveSheetOnWorkbook(this._host.getWorkbook(), sheetName);
      if (sh) this._sheetId = sh.getSheetId();
    }
    this._sourceRange = rangePart || formatted;
    return this;
  }

  setDateFieldColumn(columnOffsetOrLetter: number | string): this {
    this._dateFieldCol = columnOffsetOrLetter;
    return this;
  }

  setDateFieldName(fieldName: string): this {
    this._dateFieldName = fieldName;
    return this;
  }

  setGranularity(level: SheetTimelineGranularityInput): this {
    this._granularity = level;
    return this;
  }

  setDateRange(startIso?: string, endIso?: string): this {
    this._startDate = startIso?.trim() || undefined;
    this._endDate = endIso?.trim() || undefined;
    return this;
  }

  setPosition(left: number, top: number, width?: number, height?: number): this {
    this._left = left;
    this._top = top;
    if (width !== undefined) this._width = width;
    if (height !== undefined) this._height = height;
    return this;
  }

  build(): ISheetTimelineConfig {
    const wb = this._host.getWorkbook();
    const targetSheet = resolveSheetOnWorkbook(wb, this._sheetId);
    const resolvedSheetId = targetSheet?.getSheetId() || this._sheetId || '';
    const resolvedSourceRange = this._sourceRange || 'A1:D20';
    const dateColumnIndex = resolveFieldColumnIndex(
      wb,
      resolvedSheetId,
      resolvedSourceRange,
      this._dateFieldCol,
      this._dateFieldName
    );

    let defaultTitle = this._title || this._dateFieldName || '';
    if (!defaultTitle && targetSheet) {
      const parsed = parseA1Range(resolvedSourceRange);
      if (parsed) {
        const hdrCell = targetSheet.getConfig().cellData?.[parsed.startRow]?.[dateColumnIndex];
        if (hdrCell?.v !== undefined && hdrCell?.v !== null && String(hdrCell.v).trim() !== '') {
          defaultTitle = String(hdrCell.v).trim();
        }
      }
    }

    return {
      id: this._id || `timeline_${generateRandomId(6)}`,
      sheetId: resolvedSheetId,
      title: defaultTitle || 'Date Timeline',
      sourceRange: resolvedSourceRange,
      dateColumnIndex,
      granularity: normalizeTimelineGranularity(this._granularity),
      ...(this._dateFieldName ? { dateFieldName: this._dateFieldName } : {}),
      ...(this._pivotId ? { pivotId: this._pivotId } : {}),
      ...(this._linkedPivotSheetId ? { linkedPivotSheetId: this._linkedPivotSheetId } : {}),
      ...(this._startDate ? { startDate: this._startDate } : {}),
      ...(this._endDate ? { endDate: this._endDate } : {}),
      left: this._left ?? 520,
      top: this._top ?? 400,
      width: this._width ?? 280,
      height: this._height ?? 116,
    };
  }

  insert(): FSheetTimeline {
    const cfg = this.build();
    this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
      unitId: this._host.getId(),
      timeline: cfg,
    });
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const saved = tplSvc.getTimelineById(this._host.getId(), cfg.id) ?? cfg;
    return new FSheetTimeline(this._host, saved);
  }
}

// ============================================================================
// 3. FChart & FChartBuilder
// ============================================================================

export interface FChart extends ISheetFloatingChart {}

export class FChart {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _chartId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetFloatingChart) {
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_chartId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  private _syncFromStore(): ISheetFloatingChart {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getCharts(this._host.getId()).find((c) => c.id === this._chartId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetFloatingChart;
  }

  getId(): string {
    return this._chartId;
  }

  getConfig(): ISheetFloatingChart {
    return this._syncFromStore();
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  getChartSheetId(): string | undefined {
    const cfg = this._syncFromStore();
    return cfg.isChartSheet ? cfg.sheetId : undefined;
  }

  setChartType(type: SheetFloatingChartType): boolean {
    return this.update({ chartType: type });
  }

  setTitle(title: string): boolean {
    return this.update({ title });
  }

  setDataRange(rangeA1OrIRange: string | IRange): boolean {
    const cur = this._syncFromStore();
    const formatted = formatRangeInputToA1(rangeA1OrIRange);
    const derived = deriveCategoryAndValueRangesFromDataRange(
      this._host.getWorkbook(),
      formatted,
      {
        hasSeriesHeader: cur.hasSeriesHeader,
        multiLevelCategories: Boolean(cur.multiLevelCategories ?? cur.multiLevelCategoryAxis),
        fallbackSheetId: cur.sourceSheetId ?? cur.sheetId,
      }
    );
    return this.update({
      dataRange: formatted,
      categoryRange: derived.categoryRange,
      valueRange: derived.valueRange,
      ...(derived.sourceSheetId ? { sourceSheetId: derived.sourceSheetId } : {}),
    });
  }

  setLogAxis(enabled: boolean, base = 10): boolean {
    if (!enabled) {
      return this.update({
        valueAxisScale: 'linear',
        yAxisScale: 'linear',
      });
    }
    const safeBase = Math.max(2, Number(base) || 10);
    return this.update({
      valueAxisScale: 'log',
      valueAxisLogBase: safeBase,
      yAxisScale: 'log',
      logBase: safeBase,
    });
  }

  setMultiLevelCategory(enabled: boolean): boolean {
    const cur = this._syncFromStore();
    const patch: Partial<ISheetFloatingChart> = {
      multiLevelCategories: enabled,
      multiLevelCategoryAxis: enabled,
    };
    if (cur.dataRange) {
      const derived = deriveCategoryAndValueRangesFromDataRange(
        this._host.getWorkbook(),
        cur.dataRange,
        {
          hasSeriesHeader: cur.hasSeriesHeader,
          multiLevelCategories: enabled,
          fallbackSheetId: cur.sourceSheetId ?? cur.sheetId,
        }
      );
      patch.categoryRange = derived.categoryRange;
      patch.valueRange = derived.valueRange;
    }
    return this.update(patch);
  }

  setThreeD(config: ISheetFloatingChart['threeD']): boolean {
    return this.update({ threeD: config });
  }

  setPosition(left: number, top: number, width?: number, height?: number): boolean {
    return this.update({
      left,
      top,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
    });
  }

  exportSvg(): string {
    const cfg = this._syncFromStore();
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const allCharts = tplSvc.getCharts(this._host.getId());
    const list = allCharts.some((c) => c.id === cfg.id) ? allCharts : [...allCharts, cfg];
    return exportWorkbookChartSvg(
      this._host.getWorkbook().save(),
      list,
      cfg.sheetId || this._host.getWorkbook().getActiveSheet()?.getSheetId() || '',
      cfg.id
    );
  }

  update(patch: Partial<ISheetFloatingChart>): boolean {
    const ok = this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
      patch,
    });
    this._syncFromStore();
    return ok;
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
    });
  }

  toJSON(): ISheetFloatingChart {
    return this.getConfig();
  }
}

export class FChartBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _sourceSheetId?: string;
  private _chartType: SheetFloatingChartType = 'column';
  private _title = '';
  private _dataRange?: string;
  private _categoryRange?: string;
  private _valueRange?: string;
  private _left = 240;
  private _top = 24;
  private _width = 480;
  private _height = 288;
  private _logEnabled?: boolean;
  private _logBase?: number;
  private _multiLevelCategories?: boolean;
  private _threeD?: ISheetFloatingChart['threeD'];
  private _extraPatch: Partial<ISheetFloatingChart> = {};

  constructor(private readonly _host: IFSheetFacadeHost) {}

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSheetId(sheetId: string): this {
    this._sheetId = sheetId;
    return this;
  }

  setSourceSheetId(sourceSheetId: string): this {
    this._sourceSheetId = sourceSheetId;
    return this;
  }

  setChartType(type: SheetFloatingChartType): this {
    this._chartType = type;
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    return this;
  }

  setDataRange(rangeA1OrIRange: string | IRange): this {
    this._dataRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setCategoryRange(rangeA1OrIRange: string | IRange): this {
    this._categoryRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setValueRange(rangeA1OrIRange: string | IRange): this {
    this._valueRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setPosition(left: number, top: number, width?: number, height?: number): this {
    this._left = left;
    this._top = top;
    if (width !== undefined) this._width = width;
    if (height !== undefined) this._height = height;
    return this;
  }

  setLogAxis(enabled: boolean, base = 10): this {
    this._logEnabled = enabled;
    this._logBase = Math.max(2, Number(base) || 10);
    return this;
  }

  setMultiLevelCategory(enabled: boolean): this {
    this._multiLevelCategories = enabled;
    return this;
  }

  setThreeD(config: ISheetFloatingChart['threeD']): this {
    this._threeD = config;
    return this;
  }

  setOptions(patch: Partial<ISheetFloatingChart>): this {
    this._extraPatch = { ...this._extraPatch, ...Tools.deepClone(patch) };
    return this;
  }

  build(): ISheetFloatingChart {
    const wb = this._host.getWorkbook();
    const targetSheet = resolveSheetOnWorkbook(wb, this._sheetId);
    const resolvedSheetId = targetSheet?.getSheetId() || this._sheetId || '';

    let categoryRange = this._categoryRange ?? '';
    let valueRange = this._valueRange ?? '';
    let resolvedSourceSheetId = this._sourceSheetId;

    if (this._dataRange && (!categoryRange || !valueRange)) {
      const derived = deriveCategoryAndValueRangesFromDataRange(wb, this._dataRange, {
        hasSeriesHeader: this._extraPatch.hasSeriesHeader,
        multiLevelCategories: this._multiLevelCategories,
        fallbackSheetId: this._sourceSheetId ?? resolvedSheetId,
      });
      if (!categoryRange) categoryRange = derived.categoryRange;
      if (!valueRange) valueRange = derived.valueRange;
      if (!resolvedSourceSheetId && derived.sourceSheetId) {
        resolvedSourceSheetId = derived.sourceSheetId;
      }
    }

    return {
      ...Tools.deepClone(this._extraPatch),
      id: this._id || `chart_${generateRandomId(6)}`,
      sheetId: resolvedSheetId,
      ...(resolvedSourceSheetId ? { sourceSheetId: resolvedSourceSheetId } : {}),
      title: this._title,
      chartType: this._chartType,
      ...(this._dataRange ? { dataRange: this._dataRange } : {}),
      categoryRange,
      valueRange,
      left: this._left,
      top: this._top,
      width: this._width,
      height: this._height,
      ...(this._logEnabled !== undefined
        ? this._logEnabled
          ? {
              valueAxisScale: 'log',
              valueAxisLogBase: this._logBase ?? 10,
              yAxisScale: 'log',
              logBase: this._logBase ?? 10,
            }
          : {
              valueAxisScale: 'linear',
              yAxisScale: 'linear',
            }
        : {}),
      ...(this._multiLevelCategories !== undefined
        ? {
            multiLevelCategories: this._multiLevelCategories,
            multiLevelCategoryAxis: this._multiLevelCategories,
          }
        : {}),
      ...(this._threeD !== undefined ? { threeD: this._threeD } : {}),
    };
  }

  insert(): FChart {
    const cfg = this.build();
    this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._host.getId(),
      chart: cfg,
    });
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const saved = tplSvc.getCharts(this._host.getId()).find((c) => c.id === cfg.id) ?? cfg;
    return new FChart(this._host, saved);
  }

  insertAsChartSheet(sheetName?: string): FChart {
    const cfg = this.build();
    let createdSheetId: string | null = null;
    this._host.getCommandService().syncExecuteCommand(InsertChartSheetCommand.id, {
      unitId: this._host.getId(),
      chart: {
        ...cfg,
        sourceSheetId: cfg.sourceSheetId || cfg.sheetId,
      },
      name: sheetName,
      onResult: (id: string | null) => {
        createdSheetId = id;
      },
    });
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const allCharts = tplSvc.getCharts(this._host.getId());
    const saved =
      allCharts.find((c) => c.id === cfg.id) ??
      (createdSheetId ? allCharts.find((c) => c.sheetId === createdSheetId) : undefined) ??
      { ...cfg, sheetId: createdSheetId || cfg.sheetId, isChartSheet: true };
    return new FChart(this._host, saved);
  }
}

export {
  FPivotTable,
  FSheetPivotChart,
  FSheetShape,
  FSparklineGroup,
  type ISheetShapeInsertInput,
  type SparklineGroupType,
} from './f-pivot-sparkline-shape';
