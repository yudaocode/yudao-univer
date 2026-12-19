import {
  generateRandomId,
  type ICommandService,
  type Injector,
  type IRange,
  type IWorkbookData,
  Tools,
  type Workbook,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import { FWorkbook, type FWorksheet } from '@univerjs/sheets/facade';
import {
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  BUILT_IN_SLICER_STYLE_NAMES,
  BUILT_IN_TIMELINE_STYLE_NAMES,
  cellCoordsToA1,
  type ChartTypeString,
  colIndexToLetter,
  compileTimelineCondition,
  compileTimelineRange,
  DateSystem,
  excelSerialToIsoDate,
  exportWorkbookChartPngDataUrl,
  exportWorkbookChartSvg,
  extractSlicerMemberItems,
  extractTimelineBuckets,
  FilterSelectionMode,
  InsertChartSheetCommand,
  type ISheetChartErrorBarConfig,
  type ISheetFloatingChart,
  type ISheetSlicerConfig,
  type ISheetSlicerItemsResult,
  ISheetTemplateService,
  type ISheetTimelineBucket,
  type ISheetTimelineConfig,
  isoDateToExcelSerial,
  letterToColIndex,
  normalizeChartTypeString,
  normalizeTimelineGranularity,
  parseA1Range,
  parseFlexibleSheetDate,
  RecordValueType,
  RemoveSheetChartCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  type SheetChartLegendPositionInput,
  type SheetFloatingChartType,
  type SheetSlicerSelectionMode,
  type SheetTimelineGranularityInput,
  type SheetTimelineGranularityUpper,
  SlicerSourceKind,
  SlicerTargetKind,
  TimelineLevel,
  UpdateSheetChartCommand,
  YUDAO_SHEETS_CHARTS,
} from '@yudaocode/univer-sheets';
import {
  type ChartAnchorSpec,
  createTypedChartBuilder,
  deriveChartRangesFromSourceSpec,
  type FChartBuilderBase,
  type ISheetChartInfo,
  resolveAnchorToPositionPx,
  type SheetChartRangeLike,
  type SheetChartSourceInput,
} from './f-chart-builders';
import { fireSheetsProEvent } from './f-enum-event';

export interface IFSheetFacadeHost {
  getId(): string;
  getWorkbook(): Workbook;
  getInjector(): Injector;
  getCommandService(): ICommandService;
}

export interface ISlicerTypedValue {
  type: RecordValueType | string;
  value?: string | number | boolean | null;
}

export interface IRecordSelectionInput {
  mode?: FilterSelectionMode | SheetSlicerSelectionMode | string;
  values?: Array<ISlicerTypedValue | string>;
}

export interface ISheetSlicerConnections {
  pivotTables?: Array<{ subUnitId?: string; pivotTableId: string } | string>;
  ownedPivotCharts?: Array<{ subUnitId?: string; pivotChartId: string } | string>;
}

export interface ISlicerConnectionCandidate {
  targetKind: SlicerTargetKind;
  targetId: string;
  subUnitId: string;
  name: string;
  connected: boolean;
}

export interface ISheetSlicerInfo extends ISheetSlicerConfig {
  viewId: string;
  unitId: string;
  subUnitId: string;
  drawingId: string;
  cacheId: string;
  name: string;
  source: {
    kind: SlicerSourceKind;
    unitId: string;
    subUnitId: string;
    fieldId: string;
    pivotTableId?: string;
    pivotChartId?: string;
    tableId?: string;
    sourceRange?: string;
  };
  settings: {
    caption: string;
    showCaption: boolean;
    columnCount: number;
    rowHeight: number;
    startItem: number;
    lockedPosition: boolean;
    style?: string;
  };
}

export interface ISheetTimelineInfo extends ISheetTimelineConfig {
  viewId: string;
  unitId: string;
  subUnitId: string;
  drawingId: string;
  cacheId: string;
  name: string;
  level: TimelineLevel;
  source: {
    kind: SlicerSourceKind;
    unitId: string;
    subUnitId: string;
    fieldId: string;
    pivotTableId?: string;
    pivotChartId?: string;
    sourceRange?: string;
  };
  settings: {
    caption: string;
    showHeader: boolean;
    showSelectionLabel: boolean;
    showTimeLevel: boolean;
    showHorizontalScrollbar: boolean;
    level: TimelineLevel;
    selectionLevel?: TimelineLevel;
    scrollPosition?: number;
    style?: string;
  };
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

  if (typeof columnSpec === 'string') {
    const srcFieldMatch = /^src_field_(\d+)$/i.exec(columnSpec.trim());
    if (srcFieldMatch) {
      return Math.max(0, Number.parseInt(srcFieldMatch[1], 10));
    }
    const tblColMatch = /^col_(\d+)$/i.exec(columnSpec.trim());
    if (tblColMatch) {
      return Math.max(0, Number.parseInt(tblColMatch[1], 10));
    }
  }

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

function hasReadonlyPrototypeMember(instance: object, key: string): boolean {
  let proto = Object.getPrototypeOf(instance);
  while (proto && proto !== Object.prototype) {
    const desc = Object.getOwnPropertyDescriptor(proto, key);
    if (desc) {
      if ((desc.get && !desc.set) || typeof desc.value === 'function') {
        return true;
      }
      return false;
    }
    proto = Object.getPrototypeOf(proto);
  }
  return false;
}

function markFBaseInternalsNonEnumerable(instance: object): void {
  for (const k of ['_disposed', '_collection']) {
    if (Object.prototype.hasOwnProperty.call(instance, k)) {
      Object.defineProperty(instance, k, {
        value: (instance as Record<string, unknown>)[k],
        enumerable: false,
        writable: true,
        configurable: true,
      });
    }
  }
}

function syncOwnConfigProps<T extends object>(instance: Record<string, any>, nextCfg: T): void {
  const cloned = Tools.deepClone(nextCfg) as Record<string, any>;
  Object.defineProperty(instance, '_rawConfigSnapshot', {
    value: Tools.deepClone(nextCfg),
    enumerable: false,
    writable: true,
    configurable: true,
  });
  for (const key of Object.keys(instance)) {
    if (key.startsWith('_')) {
      continue;
    }
    if (!(key in cloned)) {
      delete instance[key];
    }
  }
  for (const [key, val] of Object.entries(cloned)) {
    if (key.startsWith('_') || hasReadonlyPrototypeMember(instance, key)) {
      continue;
    }
    instance[key] = val;
  }
}

function granularityToTimelineLevel(raw?: string): TimelineLevel {
  const norm = normalizeTimelineGranularity((raw as SheetTimelineGranularityInput) || 'month');
  if (norm === 'year') return TimelineLevel.Year;
  if (norm === 'quarter') return TimelineLevel.Quarter;
  if (norm === 'day') return TimelineLevel.Day;
  return TimelineLevel.Month;
}

function timelineLevelToGranularity(
  level: TimelineLevel | SheetTimelineGranularityInput
): 'year' | 'quarter' | 'month' | 'day' {
  const lower = String(level).trim().toLowerCase();
  if (lower.startsWith('year') || lower === 'y') return 'year';
  if (lower.startsWith('quarter') || lower === 'q') return 'quarter';
  if (lower.startsWith('day') || lower === 'd') return 'day';
  return 'month';
}

function isControlNameUniqueInWorkbook(
  host: IFSheetFacadeHost,
  candidateName: string,
  excludeId?: string
): boolean {
  const trimmed = candidateName.trim().toLowerCase();
  if (!trimmed) return false;
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  for (const s of tplSvc.getSlicers(unitId)) {
    if (s.id === excludeId) continue;
    const nm = (s.name ?? s.title ?? '').trim().toLowerCase();
    if (nm && nm === trimmed) return false;
  }
  for (const t of tplSvc.getTimelines(unitId)) {
    if (t.id === excludeId) continue;
    const nm = (t.name ?? t.title ?? '').trim().toLowerCase();
    if (nm && nm === trimmed) return false;
  }
  return true;
}

// ============================================================================
// 1. FSheetSlicer & FSheetSlicerBuilder
// ============================================================================

export interface FSheetSlicer extends ISheetSlicerConfig {}

export class FSheetSlicer extends FBase {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _slicerId: string;
  declare private readonly _facadeMode: 'enterprise' | 'pro';
  declare protected readonly _injector: Injector;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetSlicerConfig,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super();
    markFBaseInternalsNonEnumerable(this);
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_injector', {
      value: host.getInjector(),
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_slicerId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_facadeMode', {
      value: facadeMode,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  get unitId(): string {
    return this._host.getId();
  }

  get subUnitId(): string {
    return this._syncFromStore().sheetId || '';
  }

  private _syncFromStore(): ISheetSlicerConfig {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getSlicerById(this._host.getId(), this._slicerId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {
      ...(((this as Record<string, any>)._rawConfigSnapshot as Record<string, any>) ?? {}),
    };
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetSlicerConfig;
  }

  private _applyInternalUpdate(patch: Partial<ISheetSlicerConfig>, clearStyleFlag = false): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetSlicerConfig = {
      ...cur,
      ...Tools.deepClone(patch),
      id: this._slicerId,
    };
    if (clearStyleFlag) {
      delete nextCfg.styleName;
    }
    const ok = this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
      unitId: this._host.getId(),
      slicer: nextCfg,
    });
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SlicerChanged', {
        unitId: this.unitId,
        subUnitId: updated.sheetId || '',
        viewId: this._slicerId,
        slicer: this,
      });
    }
    return ok;
  }

  private _reorderAmongSiblings(
    direction: 'front' | 'back' | 'forward' | 'backward' | number
  ): this {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const meta = tplSvc.getTemplateMetadata(unitId);
    const all = [...(meta.slicers ?? [])];
    const idx = all.findIndex((s) => s.id === this._slicerId);
    if (idx < 0) return this;
    const [item] = all.splice(idx, 1);
    let targetIdx = idx;
    if (direction === 'front') targetIdx = all.length;
    else if (direction === 'back') targetIdx = 0;
    else if (direction === 'forward') targetIdx = Math.min(all.length, idx + 1);
    else if (direction === 'backward') targetIdx = Math.max(0, idx - 1);
    else if (typeof direction === 'number') {
      targetIdx = Math.max(0, Math.min(all.length, Math.floor(direction)));
    }
    all.splice(targetIdx, 0, item);
    tplSvc.setTemplateMetadata(unitId, { ...meta, slicers: all });
    this._syncFromStore();
    return this;
  }

  getId(): string {
    return this._slicerId;
  }

  getDrawingId(): string {
    const cfg = this._syncFromStore();
    return cfg.drawingId || `drawing_${this._slicerId}`;
  }

  getDrawing(): Record<string, any> {
    const cfg = this._syncFromStore();
    return {
      drawingId: this.getDrawingId(),
      unitId: this.unitId,
      subUnitId: cfg.sheetId || '',
      transform: {
        left: cfg.left,
        top: cfg.top,
        width: cfg.width,
        height: cfg.height,
      },
    };
  }

  getCacheId(): string | undefined {
    const cfg = this._syncFromStore();
    return cfg.cacheId || `cache_${cfg.pivotId || cfg.tableId || cfg.sheetId}_${cfg.columnIndex}`;
  }

  getCache(): Record<string, any> | undefined {
    const cfg = this._syncFromStore();
    return {
      cacheId: this.getCacheId(),
      fieldId: cfg.fieldId ?? `src_field_${cfg.columnIndex}`,
      fieldName: cfg.fieldName ?? cfg.title,
      columnIndex: cfg.columnIndex,
      options: this.getCacheOptions(),
    };
  }

  getCacheOptions(): Record<string, any> {
    const cfg = this._syncFromStore();
    return Tools.deepClone(
      cfg.cacheOptions ?? {
        sortOrder: 'ascending',
        crossFilter: 'both',
        hideItemsWithNoData: false,
      }
    );
  }

  setCacheOptions(patch: Record<string, any>): Promise<boolean> {
    const curOpts = this.getCacheOptions();
    const nextOpts: Record<string, any> = { ...curOpts };
    for (const [k, v] of Object.entries(patch ?? {})) {
      if (v === undefined) delete nextOpts[k];
      else nextOpts[k] = Tools.deepClone(v);
    }
    const ok = this._applyInternalUpdate({ cacheOptions: nextOpts });
    return Promise.resolve(ok);
  }

  getConfig(): ISheetSlicerConfig {
    return this._syncFromStore();
  }

  getInfo(): ISheetSlicerInfo {
    const cfg = this._syncFromStore();
    const source = this.getSource()!;
    const settings = this.getSettings()!;
    return {
      ...Tools.deepClone(cfg),
      viewId: this._slicerId,
      unitId: this.unitId,
      subUnitId: cfg.sheetId || '',
      drawingId: this.getDrawingId(),
      cacheId: this.getCacheId() || `cache_${this._slicerId}`,
      name: cfg.name || cfg.title || this._slicerId,
      source,
      settings,
    };
  }

  getSource(): ISheetSlicerInfo['source'] | undefined {
    const cfg = this._syncFromStore();
    const kind = cfg.tableId ? SlicerSourceKind.Table : SlicerSourceKind.Pivot;
    return {
      kind,
      unitId: this.unitId,
      subUnitId: cfg.sourceSheetId || cfg.sheetId || '',
      fieldId: String(cfg.fieldId ?? `src_field_${cfg.columnIndex}`),
      ...(cfg.pivotId ? { pivotTableId: cfg.pivotId } : {}),
      ...(cfg.pivotChartId ? { pivotChartId: cfg.pivotChartId } : {}),
      ...(cfg.tableId ? { tableId: cfg.tableId } : {}),
      ...(cfg.sourceRange ? { sourceRange: cfg.sourceRange } : {}),
    };
  }

  async getSourceMetadata(): Promise<{
    fieldId: string;
    fieldName: string;
    columnIndex: number;
    totalCount: number;
  }> {
    const cfg = this._syncFromStore();
    const win = this._computeItemsWindow({ start: 0, count: 200 });
    return {
      fieldId: String(cfg.fieldId ?? `src_field_${cfg.columnIndex}`),
      fieldName: cfg.fieldName || cfg.title,
      columnIndex: cfg.columnIndex,
      totalCount: win.total,
    };
  }

  getSettings(): ISheetSlicerInfo['settings'] | undefined {
    const cfg = this._syncFromStore();
    return {
      caption: cfg.caption ?? cfg.title ?? 'Slicer',
      showCaption: cfg.showCaption ?? true,
      columnCount: cfg.columns ?? 1,
      rowHeight: cfg.rowHeight ?? 24,
      startItem: cfg.startItem ?? 0,
      lockedPosition: cfg.lockedPosition ?? false,
      ...(cfg.styleName ? { style: cfg.styleName } : {}),
    };
  }

  updateSettings(patch: Record<string, any>): Promise<boolean> {
    const mapped: Partial<ISheetSlicerConfig> = {};
    if (typeof patch.caption === 'string') {
      if (!patch.caption.trim() || patch.caption.length > 32767) return Promise.resolve(false);
      mapped.caption = patch.caption;
      mapped.title = patch.caption;
    }
    if (typeof patch.showCaption === 'boolean') mapped.showCaption = patch.showCaption;
    if (typeof patch.columnCount === 'number') {
      if (!Number.isInteger(patch.columnCount) || patch.columnCount < 1 || patch.columnCount > 20000) {
        return Promise.resolve(false);
      }
      mapped.columns = patch.columnCount;
    }
    if (typeof patch.rowHeight === 'number') {
      if (!Number.isFinite(patch.rowHeight) || patch.rowHeight <= 0) return Promise.resolve(false);
      const emu = Math.round(patch.rowHeight * 9525);
      mapped.rowHeight = emu / 9525;
    }
    if (typeof patch.startItem === 'number') {
      if (!Number.isInteger(patch.startItem) || patch.startItem < 0) return Promise.resolve(false);
      mapped.startItem = patch.startItem;
    }
    if (typeof patch.lockedPosition === 'boolean') mapped.lockedPosition = patch.lockedPosition;
    if (typeof patch.style === 'string') mapped.styleName = patch.style;
    return Promise.resolve(this._applyInternalUpdate(mapped));
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  getFieldColumn(): number {
    return this._syncFromStore().columnIndex;
  }

  private _computeItemsWindow(options?: {
    start?: number;
    count?: number;
    search?: string;
  }): ISheetSlicerItemsResult & {
    members: Array<{ value: ISlicerTypedValue; label: string; hasData: boolean; selected: boolean }>;
  } {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const { sheetName } = splitSheetPrefixAndRange(cfg.sourceRange || '');
    const sheet = resolveSheetOnWorkbook(wb, sheetName ?? cfg.sourceSheetId ?? cfg.sheetId);
    const boundedCount = options?.count !== undefined ? Math.min(200, Math.max(1, Math.floor(options.count))) : 100;
    const boundedStart = Math.max(0, Math.floor(options?.start ?? 0));
    if (!sheet) {
      return { items: [], members: [], total: 0, start: boundedStart, count: 0 };
    }
    const base = extractSlicerMemberItems(sheet.getConfig(), cfg, {
      start: boundedStart,
      count: options?.count !== undefined ? boundedCount : undefined,
      search: options?.search,
    });
    const members = base.items.map((it) => {
      const isBlank = it.value === '' || it.value === '(blank)';
      const numVal = Number(it.value);
      const isNum = !isBlank && it.value.trim() !== '' && Number.isFinite(numVal);
      const typedValue: ISlicerTypedValue = isBlank
        ? { type: RecordValueType.Blank }
        : isNum
          ? { type: RecordValueType.Number, value: numVal }
          : { type: RecordValueType.String, value: it.value };
      return {
        value: typedValue,
        label: it.value || '(blank)',
        hasData: it.count > 0,
        selected: it.selected,
      };
    });
    return {
      ...base,
      members,
    };
  }

  getItems(options?: {
    start?: number;
    count?: number;
    search?: string;
    signal?: AbortSignal;
  }): (ISheetSlicerItemsResult & {
    members: Array<{ value: ISlicerTypedValue; label: string; hasData: boolean; selected: boolean }>;
  }) &
    Promise<
      ISheetSlicerItemsResult & {
        members: Array<{
          value: ISlicerTypedValue;
          label: string;
          hasData: boolean;
          selected: boolean;
        }>;
      }
    > {
    if (options?.signal?.aborted) {
      return Promise.reject(new Error('Aborted')) as any;
    }
    if (
      options?.start !== undefined &&
      (!Number.isInteger(options.start) || options.start < 0)
    ) {
      if (this._facadeMode === 'pro') {
        return Promise.reject(new Error('Invalid window start')) as any;
      }
    }
    if (
      options?.count !== undefined &&
      (!Number.isInteger(options.count) || options.count <= 0)
    ) {
      if (this._facadeMode === 'pro') {
        return Promise.reject(new Error('Invalid window count')) as any;
      }
    }
    const res = this._computeItemsWindow(options);
    if (this._facadeMode === 'pro') {
      return Promise.resolve(res) as any;
    }
    return res as any;
  }

  getSelection():
    | {
        mode: FilterSelectionMode;
        values: ISlicerTypedValue[];
      }
    | undefined {
    const cfg = this._syncFromStore();
    if (!cfg.selectedValues || cfg.selectedValues.length === 0) {
      return {
        mode: FilterSelectionMode.All,
        values: [],
      };
    }
    const mode =
      cfg.selectionMode === 'exclude'
        ? FilterSelectionMode.Exclude
        : FilterSelectionMode.Include;
    const values: ISlicerTypedValue[] = cfg.selectedValues.map((raw) => {
      if (raw === '' || raw === '__BLANK__') {
        return { type: RecordValueType.Blank };
      }
      const n = Number(raw);
      if (raw.trim() !== '' && Number.isFinite(n)) {
        return { type: RecordValueType.Number, value: n };
      }
      return { type: RecordValueType.String, value: raw };
    });
    return { mode, values };
  }

  setSelection(params: IRecordSelectionInput | string[]): any {
    let rawMode: SheetSlicerSelectionMode | undefined;
    let stringValues: string[] | undefined;

    if (Array.isArray(params)) {
      stringValues = params.map((v) => String(v));
      rawMode = 'include';
    } else if (params && typeof params === 'object') {
      const m = String(params.mode ?? 'include').toLowerCase();
      if (m === 'all') {
        stringValues = undefined;
        rawMode = 'include';
      } else {
        rawMode = m === 'exclude' ? 'exclude' : 'include';
        stringValues = (params.values ?? []).map((entry) => {
          if (typeof entry === 'string') return entry;
          if (entry.type === RecordValueType.Blank || entry.type === 'blank') return '';
          return String(entry.value ?? '');
        });
      }
    }

    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetSlicerSelectionCommand.id,
      {
        unitId: this._host.getId(),
        slicerId: this._slicerId,
        selectedValues: stringValues,
        selectionMode: rawMode,
      }
    );
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SlicerChanged', {
        unitId: this.unitId,
        subUnitId: updated.sheetId || '',
        viewId: this._slicerId,
        slicer: this,
      });
    }
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  clearFilter(): any {
    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetSlicerSelectionCommand.id,
      {
        unitId: this._host.getId(),
        slicerId: this._slicerId,
        selectedValues: undefined,
        selectionMode: 'include',
      }
    );
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SlicerChanged', {
        unitId: this.unitId,
        subUnitId: updated.sheetId || '',
        viewId: this._slicerId,
        slicer: this,
      });
    }
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  setStyle(style: string): Promise<boolean> {
    const trimmed = String(style ?? '').trim();
    if (!trimmed) return Promise.resolve(false);
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const customStyles =
      ((tplSvc.getTemplateMetadata(this.unitId) as Record<string, any>).customSlicerStyles as
        | string[]
        | undefined) ?? [];
    const allowed = new Set<string>([...BUILT_IN_SLICER_STYLE_NAMES, ...customStyles]);
    if (!allowed.has(trimmed)) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ styleName: trimmed }));
  }

  clearStyle(): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({}, true));
  }

  setCaption(caption: string): Promise<boolean> {
    if (typeof caption !== 'string' || caption.length === 0 || caption.length > 32767) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ caption, title: caption }));
  }

  setShowCaption(visible: boolean): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ showCaption: Boolean(visible) }));
  }

  setColumnCount(count: number): Promise<boolean> {
    if (!Number.isInteger(count) || count < 1 || count > 20000) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ columns: count }));
  }

  setRowHeight(height: number): Promise<boolean> {
    if (!Number.isFinite(height) || height <= 0) {
      return Promise.resolve(false);
    }
    const persistedPx = Math.round(height * 9525) / 9525;
    return Promise.resolve(this._applyInternalUpdate({ rowHeight: persistedPx }));
  }

  setStartItem(index: number): Promise<boolean> {
    if (!Number.isInteger(index) || index < 0 || index > 4294967295) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ startItem: index }));
  }

  setLockedPosition(locked: boolean): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ lockedPosition: Boolean(locked) }));
  }

  getName(): string {
    return this.name ?? '';
  }

  setName(name: string): Promise<boolean> {
    const trimmed = String(name ?? '').trim();
    if (!trimmed || !isControlNameUniqueInWorkbook(this._host, trimmed, this._slicerId)) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ name: trimmed }));
  }

  async getConnectionCandidates(): Promise<ISlicerConnectionCandidate[]> {
    const cfg = this._syncFromStore();
    if (cfg.tableId) return [];
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this.unitId);
    const connectedIds = new Set<string>(
      ((cfg.connections ?? []) as Array<{ targetId: string }>)
        .map((c) => c.targetId)
        .concat(cfg.pivotId ? [cfg.pivotId] : [])
    );
    const candidates: ISlicerConnectionCandidate[] = [];
    for (const piv of meta.pivots ?? []) {
      const pid = piv.id || piv.targetSheetId || '';
      if (!pid) continue;
      candidates.push({
        targetKind: SlicerTargetKind.PivotTable,
        targetId: pid,
        subUnitId: piv.targetSheetId || piv.sourceSheetId || '',
        name: piv.name || pid,
        connected: connectedIds.has(pid),
      });
    }
    return candidates;
  }

  getConnections(): ISheetSlicerConnections | undefined {
    const cfg = this._syncFromStore();
    if (cfg.tableId) return undefined;
    const pivotTables: Array<{ subUnitId: string; pivotTableId: string }> = [];
    const ownedPivotCharts: Array<{ subUnitId: string; pivotChartId: string }> = [];
    if (cfg.connections && cfg.connections.length > 0) {
      for (const c of cfg.connections) {
        if (c.targetKind === SlicerTargetKind.OwnedPivotChart) {
          ownedPivotCharts.push({ subUnitId: cfg.sheetId || '', pivotChartId: c.targetId });
        } else {
          pivotTables.push({
            subUnitId: cfg.linkedPivotSheetId || cfg.sheetId || '',
            pivotTableId: c.targetId,
          });
        }
      }
    } else if (cfg.pivotId) {
      pivotTables.push({
        subUnitId: cfg.linkedPivotSheetId || cfg.sheetId || '',
        pivotTableId: cfg.pivotId,
      });
    }
    return { pivotTables, ownedPivotCharts };
  }

  setConnections(connections: ISheetSlicerConnections): Promise<boolean> {
    const cfg = this._syncFromStore();
    if (cfg.tableId) return Promise.resolve(false);
    const normalized: Array<{ targetKind: SlicerTargetKind; targetId: string }> = [];
    for (const p of connections?.pivotTables ?? []) {
      const id = typeof p === 'string' ? p : p.pivotTableId;
      if (id) normalized.push({ targetKind: SlicerTargetKind.PivotTable, targetId: id });
    }
    for (const pc of connections?.ownedPivotCharts ?? []) {
      const id = typeof pc === 'string' ? pc : pc.pivotChartId;
      if (id) normalized.push({ targetKind: SlicerTargetKind.OwnedPivotChart, targetId: id });
    }
    const primaryPivot = normalized.find((n) => n.targetKind === SlicerTargetKind.PivotTable)?.targetId;
    return Promise.resolve(
      this._applyInternalUpdate({
        connections: normalized,
        ...(primaryPivot ? { pivotId: primaryPivot } : {}),
      })
    );
  }

  bringForward(): this {
    return this._reorderAmongSiblings('forward');
  }

  bringToFront(): this {
    return this._reorderAmongSiblings('front');
  }

  sendBackward(): this {
    return this._reorderAmongSiblings('backward');
  }

  sendToBack(): this {
    return this._reorderAmongSiblings('back');
  }

  setZOrder(index: number): this {
    return this._reorderAmongSiblings(index);
  }

  setAbsolutePosition(x: number, y: number): this {
    if (!Number.isFinite(x) || !Number.isFinite(y)) {
      throw new Error('Coordinates must be finite numbers.');
    }
    this._applyInternalUpdate({ left: x, top: y });
    return this;
  }

  setSize(width: number, height: number): this {
    if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
      throw new Error('Width and height must be positive finite numbers.');
    }
    this._applyInternalUpdate({ width, height });
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): any {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      const ok = this._applyInternalUpdate({
        left: anchorOrLeft,
        top,
        ...(width !== undefined ? { width } : {}),
        ...(height !== undefined ? { height } : {}),
      });
      return this._facadeMode === 'pro' ? this : ok;
    }
    const cfg = this._syncFromStore();
    const pos = resolveAnchorToPositionPx(
      this._host.getWorkbook(),
      cfg.sheetId,
      anchorOrLeft as ChartAnchorSpec
    );
    this._applyInternalUpdate({ left: pos.left, top: pos.top });
    return this;
  }

  toBuilder(): FSheetSlicerBuilder {
    const cfg = this._syncFromStore();
    const b = new FSheetSlicerBuilder(this._host, cfg.fieldId ?? String(cfg.columnIndex));
    b.setId(cfg.id).setSheetId(cfg.sheetId).setCaption(cfg.caption ?? cfg.title);
    if (cfg.name) b.setName(cfg.name);
    if (cfg.pivotId) b.setPivotId(cfg.pivotId);
    if (cfg.pivotChartId) b.setPivotChartReference({ pivotChartId: cfg.pivotChartId });
    if (cfg.tableId) b.setTableId(cfg.tableId);
    if (cfg.sourceRange) b.setSourceRange(cfg.sourceRange);
    if (cfg.styleName) b.setStyle(cfg.styleName);
    if (cfg.columns) b.setColumnCount(cfg.columns);
    if (cfg.rowHeight) b.setRowHeight(cfg.rowHeight);
    if (cfg.showCaption !== undefined) b.setShowCaption(cfg.showCaption);
    if (cfg.lockedPosition !== undefined) b.setLockedPosition(cfg.lockedPosition);
    if (cfg.startItem !== undefined) b.setStartItem(cfg.startItem);
    b.setAbsolutePosition(cfg.left, cfg.top).setSize(cfg.width, cfg.height);
    b._lockSource();
    return b;
  }

  update(patch: Partial<ISheetSlicerInfo> | Partial<ISheetSlicerConfig>): any {
    const infoPatch = patch as Partial<ISheetSlicerInfo>;
    if (this._facadeMode === 'pro' && infoPatch?.source) {
      const curSource = this.getSource();
      if (
        curSource &&
        (infoPatch.source.kind !== curSource.kind ||
          (infoPatch.source.fieldId && infoPatch.source.fieldId !== curSource.fieldId) ||
          (infoPatch.source.pivotTableId ?? undefined) !== (curSource.pivotTableId ?? undefined) ||
          (infoPatch.source.tableId ?? undefined) !== (curSource.tableId ?? undefined))
      ) {
        return Promise.reject(new Error('Slicer source identity is locked on update.'));
      }
    }
    const normalizedPatch: Partial<ISheetSlicerConfig> = {
      ...Tools.deepClone(patch),
    };
    if (infoPatch?.settings) {
      if (infoPatch.settings.caption !== undefined) {
        normalizedPatch.caption = infoPatch.settings.caption;
        normalizedPatch.title = infoPatch.settings.caption;
      }
      if (infoPatch.settings.showCaption !== undefined) {
        normalizedPatch.showCaption = infoPatch.settings.showCaption;
      }
      if (infoPatch.settings.columnCount !== undefined) {
        normalizedPatch.columns = infoPatch.settings.columnCount;
      }
      if (infoPatch.settings.rowHeight !== undefined) {
        normalizedPatch.rowHeight = infoPatch.settings.rowHeight;
      }
      if (infoPatch.settings.startItem !== undefined) {
        normalizedPatch.startItem = infoPatch.settings.startItem;
      }
      if (infoPatch.settings.lockedPosition !== undefined) {
        normalizedPatch.lockedPosition = infoPatch.settings.lockedPosition;
      }
      if (infoPatch.settings.style !== undefined) {
        normalizedPatch.styleName = infoPatch.settings.style;
      }
    }
    const clearStyleFlag =
      Boolean(infoPatch?.settings && 'style' in infoPatch.settings && !infoPatch.settings.style) ||
      ('styleName' in normalizedPatch && normalizedPatch.styleName === undefined);
    const ok = this._applyInternalUpdate(normalizedPatch, clearStyleFlag);
    if (this._facadeMode === 'pro') {
      return ok ? Promise.resolve(this) : Promise.reject(new Error('Slicer update rejected.'));
    }
    return ok;
  }

  remove(): any {
    const cur = this._syncFromStore();
    const ok = this._host.getCommandService().syncExecuteCommand(RemoveSheetSlicerCommand.id, {
      unitId: this._host.getId(),
      slicerId: this._slicerId,
    });
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SlicerRemoved', {
        unitId: this.unitId,
        subUnitId: cur.sheetId || '',
        viewId: this._slicerId,
      });
    }
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  toJSON(): ISheetSlicerConfig {
    return this.getConfig();
  }
}

export class FSheetSlicerBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _sourceSheetId?: string;
  private _name?: string;
  private _title?: string;
  private _caption?: string;
  private _showCaption = true;
  private _sourceRange?: string;
  private _tableId?: string;
  private _pivotId?: string;
  private _pivotChartId?: string;
  private _linkedPivotSheetId?: string;
  private _fieldId?: string;
  private _fieldColumn?: number | string;
  private _fieldName?: string;
  private _left?: number;
  private _top?: number;
  private _anchorSpec?: ChartAnchorSpec;
  private _hasExplicitAbsPos = false;
  private _width?: number;
  private _height?: number;
  private _selectionMode: SheetSlicerSelectionMode = 'include';
  private _selectedValues?: string[];
  private _columns?: number;
  private _rowHeight?: number;
  private _startItem?: number;
  private _lockedPosition?: boolean;
  private _styleName?: string;
  private _locked = false;

  constructor(
    private readonly _host: IFSheetFacadeHost,
    fieldId?: string,
    defaultHostSheetId?: string
  ) {
    if (fieldId !== undefined) {
      this._fieldId = String(fieldId);
      this._fieldColumn = fieldId;
    }
    if (defaultHostSheetId) {
      this._sheetId = defaultHostSheetId;
    }
  }

  get unitId(): string {
    return this._host.getId();
  }

  _lockSource(): this {
    this._locked = true;
    return this;
  }

  private _assertSourceEditable(methodName: string): void {
    if (this._locked) {
      throw new Error(`Cannot call ${methodName} on a source-locked Slicer Builder.`);
    }
  }

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSheetId(sheetId: string): this {
    this._sheetId = sheetId;
    return this;
  }

  setName(name: string): this {
    this._name = name.trim();
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    this._caption = title;
    return this;
  }

  setCaption(caption: string): this {
    this._caption = caption;
    this._title = caption;
    return this;
  }

  setShowCaption(visible: boolean): this {
    this._showCaption = Boolean(visible);
    return this;
  }

  setColumnCount(count: number): this {
    this._columns = Math.max(1, Math.floor(count));
    return this;
  }

  setColumns(cols: number): this {
    return this.setColumnCount(cols);
  }

  setRowHeight(height: number): this {
    this._rowHeight = height;
    return this;
  }

  setStartItem(index: number): this {
    this._startItem = Math.max(0, Math.floor(index));
    return this;
  }

  setLockedPosition(locked: boolean): this {
    this._lockedPosition = Boolean(locked);
    return this;
  }

  setStyle(style: string): this {
    this._styleName = style.trim();
    return this;
  }

  clearStyle(): this {
    this._styleName = undefined;
    return this;
  }

  setSourceRange(rangeA1OrIRange: string | IRange): this {
    const formatted = formatRangeInputToA1(rangeA1OrIRange);
    const { sheetName, rangePart } = splitSheetPrefixAndRange(formatted);
    if (sheetName) {
      const sh = resolveSheetOnWorkbook(this._host.getWorkbook(), sheetName);
      if (sh) {
        this._sourceSheetId = sh.getSheetId();
        this._sheetId = this._sheetId || sh.getSheetId();
      }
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
      this._sourceSheetId = table.sheetId;
      this._sheetId = this._sheetId || table.sheetId;
      this._sourceRange = this._sourceRange || table.range;
    }
    return this;
  }

  setTableReference(ref: { unitId?: string; subUnitId?: string; tableId: string }): this {
    this._assertSourceEditable('setTableReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook Table reference is not supported: ${ref.unitId}`);
    }
    if (ref.subUnitId) this._sourceSheetId = ref.subUnitId;
    return this.setTableId(ref.tableId);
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
      if (pivot.sourceSheetId) {
        this._sourceSheetId = pivot.sourceSheetId;
        this._sheetId = this._sheetId || pivot.sourceSheetId;
      }
      if (pivot.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(pivot.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      if (pivot.targetSheetId) this._linkedPivotSheetId = pivot.targetSheetId;
    } else if (prov) {
      this._sourceSheetId = prov.sourceSheetId;
      this._sheetId = this._sheetId || prov.sourceSheetId;
      if (prov.config.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(prov.config.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      this._linkedPivotSheetId = pivotId;
    }
    return this;
  }

  setPivotTable(pivotTable: { getPivotTableId?: () => string; getId?: () => string; pivotTableId?: string }): this {
    this._assertSourceEditable('setPivotTable');
    const pid =
      pivotTable.getPivotTableId?.() ?? pivotTable.pivotTableId ?? pivotTable.getId?.() ?? '';
    return this.setPivotId(pid);
  }

  setPivotTableReference(ref: { unitId?: string; subUnitId?: string; pivotTableId: string }): this {
    this._assertSourceEditable('setPivotTableReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook PivotTable reference is not supported: ${ref.unitId}`);
    }
    if (ref.subUnitId) this._linkedPivotSheetId = ref.subUnitId;
    return this.setPivotId(ref.pivotTableId);
  }

  setPivotChart(pivotChart: {
    getId: () => string;
    getPivotId?: () => string;
    isLinkedToPivotTable?: () => boolean;
    getPivotTableReference?: () => { pivotTableId: string; subUnitId: string } | undefined;
    getSourceRangeInfo?: () => { subUnitId: string; range: IRange } | undefined;
  }): this {
    this._assertSourceEditable('setPivotChart');
    if (pivotChart.isLinkedToPivotTable?.()) {
      const ref = pivotChart.getPivotTableReference?.();
      if (ref?.pivotTableId) {
        if (ref.subUnitId) this._linkedPivotSheetId = ref.subUnitId;
        this.setPivotId(ref.pivotTableId);
        return this;
      }
    }
    this._pivotChartId = pivotChart.getId();
    const pid = pivotChart.getPivotId?.();
    if (pid) this.setPivotId(pid);
    const srcInfo = pivotChart.getSourceRangeInfo?.();
    if (srcInfo) {
      if (srcInfo.subUnitId) this._sourceSheetId = srcInfo.subUnitId;
      this._sourceRange = this._sourceRange || formatRangeInputToA1(srcInfo.range);
    }
    return this;
  }

  setPivotChartReference(ref: { unitId?: string; subUnitId?: string; pivotChartId: string }): this {
    this._assertSourceEditable('setPivotChartReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook PivotChart reference is not supported: ${ref.unitId}`);
    }
    this._pivotChartId = ref.pivotChartId;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const chart = tplSvc
      .getCharts(this._host.getId())
      .find((c) => c.id === ref.pivotChartId);
    if (chart?.pivotId) this.setPivotId(chart.pivotId);
    else if (chart?.dataRange) this.setSourceRange(chart.dataRange);
    return this;
  }

  setFieldId(fieldId: string): this {
    this._fieldId = String(fieldId);
    this._fieldColumn = fieldId;
    return this;
  }

  setFieldColumn(columnOffsetOrLetter: number | string): this {
    this._fieldColumn = columnOffsetOrLetter;
    return this;
  }

  setFieldName(fieldName: string): this {
    this._fieldName = fieldName;
    if (!this._fieldColumn) {
      this._fieldColumn = fieldName;
    }
    return this;
  }

  setAbsolutePosition(x: number, y: number): this {
    this._left = x;
    this._top = y;
    this._hasExplicitAbsPos = true;
    this._anchorSpec = undefined;
    return this;
  }

  setSize(width: number, height: number): this {
    this._width = width;
    this._height = height;
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): this {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      if (
        (width === undefined && height === undefined) ||
        (width !== undefined && height !== undefined && (width <= 0 || height <= 0))
      ) {
        this._anchorSpec = {
          row: Math.max(0, Math.floor(anchorOrLeft)),
          column: Math.max(0, Math.floor(top)),
          rowOffset: width ?? 0,
          columnOffset: height ?? 0,
        };
        this._hasExplicitAbsPos = false;
        return this;
      }
      this._left = anchorOrLeft;
      this._top = top;
      if (width !== undefined) this._width = width;
      if (height !== undefined) this._height = height;
      this._anchorSpec = undefined;
      return this;
    }
    this._anchorSpec = anchorOrLeft as ChartAnchorSpec;
    this._hasExplicitAbsPos = false;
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

  build(): ISheetSlicerInfo {
    const wb = this._host.getWorkbook();
    const hostSheet = resolveSheetOnWorkbook(wb, this._sheetId);
    const resolvedHostSheetId = hostSheet?.getSheetId() || this._sheetId || '';
    const sourceSheet = resolveSheetOnWorkbook(wb, this._sourceSheetId ?? resolvedHostSheetId);
    const resolvedSourceSheetId = sourceSheet?.getSheetId() || resolvedHostSheetId;
    const resolvedSourceRange = this._sourceRange || 'A1:Z100';
    const columnIndex = resolveFieldColumnIndex(
      wb,
      resolvedSourceSheetId,
      resolvedSourceRange,
      this._fieldColumn,
      this._fieldName
    );

    let defaultTitle = this._caption || this._title || this._fieldName || '';
    if (!defaultTitle && sourceSheet) {
      const parsed = parseA1Range(resolvedSourceRange);
      if (parsed) {
        const hdrCell = sourceSheet.getConfig().cellData?.[parsed.startRow]?.[columnIndex];
        if (hdrCell?.v !== undefined && hdrCell?.v !== null && String(hdrCell.v).trim() !== '') {
          defaultTitle = String(hdrCell.v).trim();
        }
      }
    }

    let left = this._left ?? 520;
    let top = this._top ?? 240;
    if (this._anchorSpec && !this._hasExplicitAbsPos) {
      const pos = resolveAnchorToPositionPx(wb, resolvedHostSheetId, this._anchorSpec);
      left = pos.left;
      top = pos.top;
    }

    const id = this._id || `slicer_${generateRandomId(6)}`;
    const caption = defaultTitle || 'Slicer';
    const name = this._name || `${caption} (${id})`;
    const drawingId = `drawing_${id}`;
    const cacheId = `cache_${this._pivotId || this._tableId || resolvedSourceSheetId}_${columnIndex}`;
    const fieldId = this._fieldId || `src_field_${columnIndex}`;
    const kind = this._tableId ? SlicerSourceKind.Table : SlicerSourceKind.Pivot;

    return {
      id,
      viewId: id,
      unitId: this._host.getId(),
      subUnitId: resolvedHostSheetId,
      drawingId,
      cacheId,
      name,
      sheetId: resolvedHostSheetId,
      sourceSheetId: resolvedSourceSheetId,
      title: caption,
      caption,
      showCaption: this._showCaption,
      sourceRange: resolvedSourceRange,
      columnIndex,
      fieldId,
      ...(this._fieldName ? { fieldName: this._fieldName } : {}),
      ...(this._tableId ? { tableId: this._tableId } : {}),
      ...(this._pivotId ? { pivotId: this._pivotId } : {}),
      ...(this._pivotChartId ? { pivotChartId: this._pivotChartId } : {}),
      ...(this._linkedPivotSheetId ? { linkedPivotSheetId: this._linkedPivotSheetId } : {}),
      ...(this._selectionMode ? { selectionMode: this._selectionMode } : {}),
      ...(this._selectedValues && this._selectedValues.length > 0
        ? { selectedValues: [...this._selectedValues] }
        : {}),
      ...(this._columns !== undefined ? { columns: this._columns } : {}),
      ...(this._rowHeight !== undefined ? { rowHeight: this._rowHeight } : {}),
      ...(this._startItem !== undefined ? { startItem: this._startItem } : {}),
      ...(this._lockedPosition !== undefined ? { lockedPosition: this._lockedPosition } : {}),
      ...(this._styleName ? { styleName: this._styleName } : {}),
      left,
      top,
      width: this._width ?? 220,
      height: this._height ?? 160,
      source: {
        kind,
        unitId: this._host.getId(),
        subUnitId: resolvedSourceSheetId,
        fieldId,
        ...(this._pivotId ? { pivotTableId: this._pivotId } : {}),
        ...(this._pivotChartId ? { pivotChartId: this._pivotChartId } : {}),
        ...(this._tableId ? { tableId: this._tableId } : {}),
        sourceRange: resolvedSourceRange,
      },
      settings: {
        caption,
        showCaption: this._showCaption,
        columnCount: this._columns ?? 1,
        rowHeight: this._rowHeight ?? 24,
        startItem: this._startItem ?? 0,
        lockedPosition: this._lockedPosition ?? false,
        ...(this._styleName ? { style: this._styleName } : {}),
      },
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
    const facade = new FSheetSlicer(this._host, saved, 'enterprise');
    fireSheetsProEvent(this._host.getInjector(), 'SlicerAdded', {
      unitId: this._host.getId(),
      subUnitId: saved.sheetId || '',
      viewId: saved.id,
      slicer: facade,
    });
    return facade;
  }
}

// ============================================================================
// 2. FSheetTimeline & FSheetTimelineBuilder
// ============================================================================

export interface FSheetTimeline extends ISheetTimelineConfig {}

export class FSheetTimeline extends FBase {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _timelineId: string;
  declare private readonly _facadeMode: 'enterprise' | 'pro';
  declare protected readonly _injector: Injector;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetTimelineConfig,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super();
    markFBaseInternalsNonEnumerable(this);
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_injector', {
      value: host.getInjector(),
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_timelineId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_facadeMode', {
      value: facadeMode,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  get unitId(): string {
    return this._host.getId();
  }

  get subUnitId(): string {
    return this._syncFromStore().sheetId || '';
  }

  private _resolveWorkbookDateSystem(): DateSystem {
    const wb = this._host.getWorkbook();
    const rawSnap = ((wb as unknown as { _snapshot?: Record<string, any> })._snapshot ??
      (wb.save() as Record<string, any>)) as Record<string, any>;
    if (
      rawSnap?.dateSystem === DateSystem.Date1904 ||
      rawSnap?.dateSystem === '1904' ||
      rawSnap?.date1904 === true ||
      rawSnap?.workbookPr?.date1904 === true
    ) {
      return DateSystem.Date1904;
    }
    return DateSystem.Date1900;
  }

  private _computeResolvedDateBounds(): {
    minDate?: number;
    maxDate?: number;
    dateSystem: DateSystem;
  } {
    const dateSystem = this._resolveWorkbookDateSystem();
    const offset1904 = dateSystem === DateSystem.Date1904 ? 1462 : 0;
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const { sheetName, rangePart } = splitSheetPrefixAndRange(cfg.sourceRange || '');
    const sheet = resolveSheetOnWorkbook(wb, sheetName ?? cfg.sourceSheetId ?? cfg.sheetId);
    const serials: number[] = [];

    if (sheet) {
      const parsed = parseA1Range(rangePart || cfg.sourceRange || 'A1:Z100');
      const cells = sheet.getConfig().cellData ?? {};
      const col = cfg.dateColumnIndex ?? 0;
      const startRow = parsed ? parsed.startRow + 1 : 1;
      const endRow = parsed
        ? parsed.endRow
        : Math.max(0, ...Object.keys(cells).map(Number).filter(Number.isFinite));
      for (let r = startRow; r <= endRow; r++) {
        const rawVal = cells[r]?.[col]?.v;
        if (rawVal === undefined || rawVal === null || rawVal === '') continue;
        if (typeof rawVal === 'number' && Number.isFinite(rawVal) && rawVal > 1000 && rawVal < 200000) {
          serials.push(rawVal);
          continue;
        }
        const flex = parseFlexibleSheetDate(rawVal);
        if (flex) {
          const iso = `${flex.year}-${String(flex.month).padStart(2, '0')}-${String(flex.day).padStart(2, '0')}`;
          const s = isoDateToExcelSerial(iso);
          if (s !== undefined && Number.isFinite(s)) {
            serials.push(s - offset1904);
          }
        }
      }
    }

    if (serials.length === 0) {
      for (const b of this.getBuckets()) {
        const s = isoDateToExcelSerial(b.startIso);
        const e = isoDateToExcelSerial(b.endIso);
        if (s !== undefined && Number.isFinite(s)) serials.push(s - offset1904);
        if (e !== undefined && Number.isFinite(e)) serials.push(e - offset1904);
      }
    }

    if (serials.length === 0) {
      const dr = this.getDateRange();
      if (dr) {
        serials.push(dr.startDate, Math.max(dr.startDate, dr.endDate - 1));
      }
    }

    if (serials.length === 0) {
      return { dateSystem };
    }
    return {
      minDate: Math.min(...serials),
      maxDate: Math.max(...serials),
      dateSystem,
    };
  }

  get minDate(): number | undefined {
    return this._computeResolvedDateBounds().minDate;
  }

  get maxDate(): number | undefined {
    return this._computeResolvedDateBounds().maxDate;
  }

  get dateSystem(): DateSystem {
    return this._computeResolvedDateBounds().dateSystem;
  }

  private _syncFromStore(): ISheetTimelineConfig {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getTimelineById(this._host.getId(), this._timelineId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {
      ...(((this as Record<string, any>)._rawConfigSnapshot as Record<string, any>) ?? {}),
    };
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetTimelineConfig;
  }

  private _applyInternalUpdate(
    patch: Partial<ISheetTimelineConfig>,
    clearStyleFlag = false
  ): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetTimelineConfig = {
      ...cur,
      ...Tools.deepClone(patch),
      ...(patch.granularity
        ? { granularity: normalizeTimelineGranularity(patch.granularity) }
        : {}),
      id: this._timelineId,
    };
    if (clearStyleFlag) {
      delete nextCfg.styleName;
    }
    const ok = this._host
      .getCommandService()
      .syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
        unitId: this._host.getId(),
        timeline: nextCfg,
      });
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'TimelineChanged', {
        unitId: this.unitId,
        subUnitId: updated.sheetId || '',
        viewId: this._timelineId,
        timeline: this,
      });
    }
    return ok;
  }

  private _reorderAmongSiblings(
    direction: 'front' | 'back' | 'forward' | 'backward' | number
  ): this {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const meta = tplSvc.getTemplateMetadata(unitId);
    const all = [...(meta.timelines ?? [])];
    const idx = all.findIndex((t) => t.id === this._timelineId);
    if (idx < 0) return this;
    const [item] = all.splice(idx, 1);
    let targetIdx = idx;
    if (direction === 'front') targetIdx = all.length;
    else if (direction === 'back') targetIdx = 0;
    else if (direction === 'forward') targetIdx = Math.min(all.length, idx + 1);
    else if (direction === 'backward') targetIdx = Math.max(0, idx - 1);
    else if (typeof direction === 'number') {
      targetIdx = Math.max(0, Math.min(all.length, Math.floor(direction)));
    }
    all.splice(targetIdx, 0, item);
    tplSvc.setTemplateMetadata(unitId, { ...meta, timelines: all });
    this._syncFromStore();
    return this;
  }

  getId(): string {
    return this._timelineId;
  }

  getDrawingId(): string {
    const cfg = this._syncFromStore();
    return cfg.drawingId || `drawing_${this._timelineId}`;
  }

  getDrawing(): Record<string, any> {
    const cfg = this._syncFromStore();
    return {
      drawingId: this.getDrawingId(),
      unitId: this.unitId,
      subUnitId: cfg.sheetId || '',
      transform: {
        left: cfg.left,
        top: cfg.top,
        width: cfg.width,
        height: cfg.height,
      },
    };
  }

  getCacheId(): string | undefined {
    const cfg = this._syncFromStore();
    return cfg.cacheId || `tcache_${cfg.pivotId || cfg.sheetId}_${cfg.dateColumnIndex}`;
  }

  getCache(): Record<string, any> | undefined {
    const cfg = this._syncFromStore();
    return {
      cacheId: this.getCacheId(),
      fieldId: cfg.fieldId ?? `src_field_${cfg.dateColumnIndex}`,
      dateColumnIndex: cfg.dateColumnIndex,
      granularity: cfg.granularity,
    };
  }

  getConfig(): ISheetTimelineConfig {
    return this._syncFromStore();
  }

  getInfo(): ISheetTimelineInfo {
    const cfg = this._syncFromStore();
    const level = granularityToTimelineLevel(cfg.granularity);
    return {
      ...Tools.deepClone(cfg),
      viewId: this._timelineId,
      unitId: this.unitId,
      subUnitId: cfg.sheetId || '',
      drawingId: this.getDrawingId(),
      cacheId: this.getCacheId() || `tcache_${this._timelineId}`,
      name: cfg.name || cfg.title || this._timelineId,
      level,
      source: this.getSource()!,
      settings: this.getSettings()!,
    };
  }

  getSource(): ISheetTimelineInfo['source'] | undefined {
    const cfg = this._syncFromStore();
    const kind = SlicerSourceKind.Pivot;
    return {
      kind,
      unitId: this.unitId,
      subUnitId: cfg.sourceSheetId || cfg.sheetId || '',
      fieldId: String(cfg.fieldId ?? `src_field_${cfg.dateColumnIndex}`),
      ...(cfg.pivotId ? { pivotTableId: cfg.pivotId } : {}),
      ...(cfg.pivotChartId ? { pivotChartId: cfg.pivotChartId } : {}),
      ...(cfg.sourceRange ? { sourceRange: cfg.sourceRange } : {}),
    };
  }

  async getSourceMetadata(): Promise<{
    fieldId: string;
    fieldName: string;
    dateColumnIndex: number;
    bounds: {
      minDate?: number;
      maxDate?: number;
      dateSystem: DateSystem;
      minSerial?: number;
      maxSerial?: number;
    };
  }> {
    const cfg = this._syncFromStore();
    const bounds = await this.getDateBounds();
    return {
      fieldId: String(cfg.fieldId ?? `src_field_${cfg.dateColumnIndex}`),
      fieldName: cfg.dateFieldName || cfg.title,
      dateColumnIndex: cfg.dateColumnIndex,
      bounds,
    };
  }

  getSettings(): ISheetTimelineInfo['settings'] | undefined {
    const cfg = this._syncFromStore();
    const level = granularityToTimelineLevel(cfg.granularity);
    return {
      caption: cfg.caption ?? cfg.title ?? 'Timeline',
      showHeader: cfg.showHeader ?? true,
      showSelectionLabel: cfg.showSelectionLabel ?? true,
      showTimeLevel: cfg.showTimeLevel ?? true,
      showHorizontalScrollbar: cfg.showHorizontalScrollbar ?? true,
      level,
      selectionLevel: (cfg.selectionLevel as TimelineLevel | undefined) ?? level,
      scrollPosition: cfg.scrollPosition ?? 0,
      ...(cfg.styleName ? { style: cfg.styleName } : {}),
    };
  }

  updateSettings(patch: Record<string, any>): Promise<boolean> {
    const mapped: Partial<ISheetTimelineConfig> = {};
    if (typeof patch.caption === 'string') {
      if (!patch.caption.trim() || patch.caption.length > 32767) return Promise.resolve(false);
      mapped.caption = patch.caption;
      mapped.title = patch.caption;
    }
    if (typeof patch.showHeader === 'boolean') mapped.showHeader = patch.showHeader;
    if (typeof patch.showSelectionLabel === 'boolean') {
      mapped.showSelectionLabel = patch.showSelectionLabel;
    }
    if (typeof patch.showTimeLevel === 'boolean') mapped.showTimeLevel = patch.showTimeLevel;
    if (typeof patch.showHorizontalScrollbar === 'boolean') {
      mapped.showHorizontalScrollbar = patch.showHorizontalScrollbar;
    }
    if (patch.level !== undefined) {
      mapped.granularity = timelineLevelToGranularity(patch.level);
    }
    if (patch.selectionLevel !== undefined) {
      mapped.selectionLevel = String(patch.selectionLevel);
    }
    if (typeof patch.scrollPosition === 'number' && Number.isFinite(patch.scrollPosition)) {
      mapped.scrollPosition = patch.scrollPosition;
    }
    if (typeof patch.style === 'string') mapped.styleName = patch.style;
    return Promise.resolve(this._applyInternalUpdate(mapped));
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
    return this._applyInternalUpdate({ granularity: normalized });
  }

  getLevel(): TimelineLevel {
    return granularityToTimelineLevel(this._syncFromStore().granularity);
  }

  setLevel(level: TimelineLevel | SheetTimelineGranularityInput): Promise<boolean> {
    return Promise.resolve(
      this._applyInternalUpdate({ granularity: timelineLevelToGranularity(level) })
    );
  }

  setSelectionLevel(level: TimelineLevel): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ selectionLevel: String(level) }));
  }

  setScrollPosition(pos: number): Promise<boolean> {
    if (!Number.isFinite(pos) || pos < 0) return Promise.resolve(false);
    return Promise.resolve(this._applyInternalUpdate({ scrollPosition: pos }));
  }

  setShowHeader(visible: boolean): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ showHeader: Boolean(visible) }));
  }

  setShowSelectionLabel(visible: boolean): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ showSelectionLabel: Boolean(visible) }));
  }

  setShowTimeLevel(visible: boolean): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({ showTimeLevel: Boolean(visible) }));
  }

  setShowHorizontalScrollbar(visible: boolean): Promise<boolean> {
    return Promise.resolve(
      this._applyInternalUpdate({ showHorizontalScrollbar: Boolean(visible) })
    );
  }

  setCaption(caption: string): Promise<boolean> {
    if (typeof caption !== 'string' || caption.length === 0 || caption.length > 32767) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ caption, title: caption }));
  }

  getName(): string {
    return this.name ?? '';
  }

  setName(name: string): Promise<boolean> {
    const trimmed = String(name ?? '').trim();
    if (!trimmed || !isControlNameUniqueInWorkbook(this._host, trimmed, this._timelineId)) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ name: trimmed }));
  }

  setStyle(style: string): Promise<boolean> {
    const trimmed = String(style ?? '').trim();
    if (!trimmed) return Promise.resolve(false);
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const customStyles =
      ((tplSvc.getTemplateMetadata(this.unitId) as Record<string, any>).customTimelineStyles as
        | string[]
        | undefined) ?? [];
    const allowed = new Set<string>([...BUILT_IN_TIMELINE_STYLE_NAMES, ...customStyles]);
    if (!allowed.has(trimmed)) {
      return Promise.resolve(false);
    }
    return Promise.resolve(this._applyInternalUpdate({ styleName: trimmed }));
  }

  clearStyle(): Promise<boolean> {
    return Promise.resolve(this._applyInternalUpdate({}, true));
  }

  async getDateBounds(): Promise<{
    minDate?: number;
    maxDate?: number;
    dateSystem: DateSystem;
    minSerial?: number;
    maxSerial?: number;
  }> {
    const resolved = this._computeResolvedDateBounds();
    return {
      ...resolved,
      ...(resolved.minDate !== undefined ? { minSerial: resolved.minDate } : {}),
      ...(resolved.maxDate !== undefined ? { maxSerial: resolved.maxDate } : {}),
    };
  }

  getDateRange():
    | {
        startDate: number;
        endDate: number;
        startIso?: string;
        endIso?: string;
      }
    | undefined {
    const cfg = this._syncFromStore();
    if (cfg.startSerial !== undefined && cfg.endSerial !== undefined) {
      return {
        startDate: cfg.startSerial,
        endDate: cfg.endSerial,
        startIso: cfg.startDate ?? excelSerialToIsoDate(cfg.startSerial),
        endIso: cfg.endDate ?? excelSerialToIsoDate(Math.max(cfg.startSerial, cfg.endSerial - 1)),
      };
    }
    if (cfg.startDate && cfg.endDate) {
      const s = isoDateToExcelSerial(cfg.startDate) ?? 0;
      const e = (isoDateToExcelSerial(cfg.endDate) ?? s) + 1;
      return {
        startDate: s,
        endDate: e,
        startIso: cfg.startDate,
        endIso: cfg.endDate,
      };
    }
    return undefined;
  }

  getSelection():
    | {
        startDate: number;
        endDate: number;
      }
    | undefined {
    const dr = this.getDateRange();
    if (!dr) return undefined;
    return { startDate: dr.startDate, endDate: dr.endDate };
  }

  hasSelection(): boolean {
    return this.getSelection() !== undefined;
  }

  clearSelection(): any {
    return this.clearFilter();
  }

  getDateCondition(): ReturnType<typeof compileTimelineCondition> | undefined {
    const dr = this.getDateRange();
    if (!dr) return undefined;
    return compileTimelineCondition({
      startDate: dr.startDate,
      endDate: dr.endDate,
      useWholeDay: false,
    });
  }

  setDateRange(
    input?: {
      startDate: number | string;
      endDate: number | string;
      useWholeDay?: boolean;
    }
  ): Promise<boolean> {
    if (input === undefined) {
      return Promise.resolve(this.setRange(undefined, undefined));
    }
    if (typeof input.startDate === 'string' && typeof input.endDate === 'string') {
      const ok = this.setRange(input.startDate, input.endDate);
      return Promise.resolve(ok);
    }
    const startNum = Number(input.startDate);
    const endNum = Number(input.endDate);
    if (!Number.isFinite(startNum) || !Number.isFinite(endNum) || endNum <= startNum) {
      return Promise.resolve(false);
    }
    const compiled = compileTimelineRange({
      startDate: startNum,
      endDate: endNum,
      useWholeDay: input.useWholeDay,
    });
    if (!compiled || compiled.startSerial === undefined || compiled.endSerial === undefined) {
      return Promise.resolve(false);
    }
    const startIso = excelSerialToIsoDate(compiled.startSerial);
    const endInclusiveSerial = Math.max(
      Math.floor(compiled.startSerial),
      Math.ceil(compiled.endSerial) - 1
    );
    const endIso = excelSerialToIsoDate(endInclusiveSerial);
    const ok = this._host.getCommandService().syncExecuteCommand(
      ApplySheetTimelineFilterCommand.id,
      {
        unitId: this._host.getId(),
        timelineId: this._timelineId,
        startDate: startIso,
        endDate: endIso,
      }
    );
    if (ok) {
      this._applyInternalUpdate({
        startDate: startIso,
        endDate: endIso,
        startSerial: compiled.startSerial,
        endSerial: compiled.endSerial,
      });
    }
    return Promise.resolve(ok);
  }

  setSelection(input: {
    startDate: number | string;
    endDate: number | string;
    useWholeDay?: boolean;
  }): Promise<boolean> {
    return this.setDateRange(input);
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
    if (ok && startDateIso === undefined && endDateIso === undefined) {
      const cur = this._syncFromStore();
      delete cur.startSerial;
      delete cur.endSerial;
      this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
        unitId: this._host.getId(),
        timeline: cur,
      });
    }
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'TimelineChanged', {
        unitId: this.unitId,
        subUnitId: updated.sheetId || '',
        viewId: this._timelineId,
        timeline: this,
      });
    }
    return ok;
  }

  clearFilter(): any {
    const ok = this.setRange(undefined, undefined);
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  getBuckets(): ISheetTimelineBucket[] {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const { sheetName } = splitSheetPrefixAndRange(cfg.sourceRange || '');
    const sheet = resolveSheetOnWorkbook(wb, sheetName ?? cfg.sourceSheetId ?? cfg.sheetId);
    if (!sheet) return [];
    return extractTimelineBuckets(sheet.getConfig(), cfg);
  }

  async getConnectionCandidates(): Promise<ISlicerConnectionCandidate[]> {
    const cfg = this._syncFromStore();
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this.unitId);
    const connectedIds = new Set<string>(
      ((cfg.connections ?? []) as Array<{ targetId: string }>)
        .map((c) => c.targetId)
        .concat(cfg.pivotId ? [cfg.pivotId] : [])
    );
    return (meta.pivots ?? [])
      .filter((p) => Boolean(p.id || p.targetSheetId))
      .map((piv) => {
        const pid = (piv.id || piv.targetSheetId)!;
        return {
          targetKind: SlicerTargetKind.PivotTable,
          targetId: pid,
          subUnitId: piv.targetSheetId || piv.sourceSheetId || '',
          name: piv.name || pid,
          connected: connectedIds.has(pid),
        };
      });
  }

  getConnections(): ISheetSlicerConnections {
    const cfg = this._syncFromStore();
    const pivotTables: Array<{ subUnitId: string; pivotTableId: string }> = [];
    const ownedPivotCharts: Array<{ subUnitId: string; pivotChartId: string }> = [];
    if (cfg.connections && cfg.connections.length > 0) {
      for (const c of cfg.connections) {
        if (c.targetKind === SlicerTargetKind.OwnedPivotChart) {
          ownedPivotCharts.push({ subUnitId: cfg.sheetId || '', pivotChartId: c.targetId });
        } else {
          pivotTables.push({
            subUnitId: cfg.linkedPivotSheetId || cfg.sheetId || '',
            pivotTableId: c.targetId,
          });
        }
      }
    } else if (cfg.pivotId) {
      pivotTables.push({
        subUnitId: cfg.linkedPivotSheetId || cfg.sheetId || '',
        pivotTableId: cfg.pivotId,
      });
    }
    return { pivotTables, ownedPivotCharts };
  }

  setConnections(connections: ISheetSlicerConnections): Promise<boolean> {
    const normalized: Array<{ targetKind: SlicerTargetKind; targetId: string }> = [];
    for (const p of connections?.pivotTables ?? []) {
      const id = typeof p === 'string' ? p : p.pivotTableId;
      if (id) normalized.push({ targetKind: SlicerTargetKind.PivotTable, targetId: id });
    }
    for (const pc of connections?.ownedPivotCharts ?? []) {
      const id = typeof pc === 'string' ? pc : pc.pivotChartId;
      if (id) normalized.push({ targetKind: SlicerTargetKind.OwnedPivotChart, targetId: id });
    }
    const primaryPivot = normalized.find((n) => n.targetKind === SlicerTargetKind.PivotTable)?.targetId;
    return Promise.resolve(
      this._applyInternalUpdate({
        connections: normalized,
        ...(primaryPivot ? { pivotId: primaryPivot } : {}),
      })
    );
  }

  bringForward(): this {
    return this._reorderAmongSiblings('forward');
  }

  bringToFront(): this {
    return this._reorderAmongSiblings('front');
  }

  sendBackward(): this {
    return this._reorderAmongSiblings('backward');
  }

  sendToBack(): this {
    return this._reorderAmongSiblings('back');
  }

  setZOrder(index: number): this {
    return this._reorderAmongSiblings(index);
  }

  setAbsolutePosition(x: number, y: number): this {
    if (!Number.isFinite(x) || !Number.isFinite(y)) {
      throw new Error('Coordinates must be finite numbers.');
    }
    this._applyInternalUpdate({ left: x, top: y });
    return this;
  }

  setSize(width: number, height: number): this {
    if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
      throw new Error('Width and height must be positive finite numbers.');
    }
    this._applyInternalUpdate({ width, height });
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): any {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      const ok = this._applyInternalUpdate({
        left: anchorOrLeft,
        top,
        ...(width !== undefined ? { width } : {}),
        ...(height !== undefined ? { height } : {}),
      });
      return this._facadeMode === 'pro' ? this : ok;
    }
    const cfg = this._syncFromStore();
    const pos = resolveAnchorToPositionPx(
      this._host.getWorkbook(),
      cfg.sheetId,
      anchorOrLeft as ChartAnchorSpec
    );
    this._applyInternalUpdate({ left: pos.left, top: pos.top });
    return this;
  }

  toBuilder(): FSheetTimelineBuilder {
    const cfg = this._syncFromStore();
    const b = new FSheetTimelineBuilder(this._host, cfg.fieldId ?? String(cfg.dateColumnIndex));
    b.setId(cfg.id).setSheetId(cfg.sheetId).setCaption(cfg.caption ?? cfg.title);
    if (cfg.name) b.setName(cfg.name);
    if (cfg.pivotId) b.setPivotId(cfg.pivotId);
    if (cfg.pivotChartId) b.setPivotChartReference({ pivotChartId: cfg.pivotChartId });
    if (cfg.sourceRange) b.setSourceRange(cfg.sourceRange);
    if (cfg.styleName) b.setStyle(cfg.styleName);
    b.setGranularity(cfg.granularity);
    if (cfg.selectionLevel) b.setSelectionLevel(cfg.selectionLevel as TimelineLevel);
    if (cfg.scrollPosition !== undefined) b.setScrollPosition(cfg.scrollPosition);
    if (cfg.showHeader !== undefined) b.setShowHeader(cfg.showHeader);
    if (cfg.showSelectionLabel !== undefined) b.setShowSelectionLabel(cfg.showSelectionLabel);
    if (cfg.showTimeLevel !== undefined) b.setShowTimeLevel(cfg.showTimeLevel);
    if (cfg.showHorizontalScrollbar !== undefined) {
      b.setShowHorizontalScrollbar(cfg.showHorizontalScrollbar);
    }
    b.setAbsolutePosition(cfg.left, cfg.top).setSize(cfg.width, cfg.height);
    b._lockSource();
    return b;
  }

  update(patch: Partial<ISheetTimelineInfo> | Partial<ISheetTimelineConfig>): any {
    const infoPatch = patch as Partial<ISheetTimelineInfo>;
    if (this._facadeMode === 'pro' && infoPatch?.source) {
      const curSource = this.getSource();
      if (
        curSource &&
        ((infoPatch.source.fieldId && infoPatch.source.fieldId !== curSource.fieldId) ||
          (infoPatch.source.pivotTableId ?? undefined) !== (curSource.pivotTableId ?? undefined))
      ) {
        return Promise.reject(new Error('Timeline source identity is locked on update.'));
      }
    }
    const normalizedPatch: Partial<ISheetTimelineConfig> = {
      ...Tools.deepClone(patch),
    };
    if (infoPatch?.settings) {
      if (infoPatch.settings.caption !== undefined) {
        normalizedPatch.caption = infoPatch.settings.caption;
        normalizedPatch.title = infoPatch.settings.caption;
      }
      if (infoPatch.settings.showHeader !== undefined) {
        normalizedPatch.showHeader = infoPatch.settings.showHeader;
      }
      if (infoPatch.settings.showSelectionLabel !== undefined) {
        normalizedPatch.showSelectionLabel = infoPatch.settings.showSelectionLabel;
      }
      if (infoPatch.settings.showTimeLevel !== undefined) {
        normalizedPatch.showTimeLevel = infoPatch.settings.showTimeLevel;
      }
      if (infoPatch.settings.showHorizontalScrollbar !== undefined) {
        normalizedPatch.showHorizontalScrollbar = infoPatch.settings.showHorizontalScrollbar;
      }
      if (infoPatch.settings.level !== undefined) {
        normalizedPatch.granularity = timelineLevelToGranularity(infoPatch.settings.level);
      }
      if (infoPatch.settings.selectionLevel !== undefined) {
        normalizedPatch.selectionLevel = String(infoPatch.settings.selectionLevel);
      }
      if (infoPatch.settings.scrollPosition !== undefined) {
        normalizedPatch.scrollPosition = infoPatch.settings.scrollPosition;
      }
      if (infoPatch.settings.style !== undefined) {
        normalizedPatch.styleName = infoPatch.settings.style;
      }
    }
    const clearStyleFlag =
      Boolean(infoPatch?.settings && 'style' in infoPatch.settings && !infoPatch.settings.style) ||
      ('styleName' in normalizedPatch && normalizedPatch.styleName === undefined);
    const ok = this._applyInternalUpdate(normalizedPatch, clearStyleFlag);
    if (this._facadeMode === 'pro') {
      return ok ? Promise.resolve(this) : Promise.reject(new Error('Timeline update rejected.'));
    }
    return ok;
  }

  remove(): any {
    const cur = this._syncFromStore();
    const ok = this._host.getCommandService().syncExecuteCommand(RemoveSheetTimelineCommand.id, {
      unitId: this._host.getId(),
      timelineId: this._timelineId,
    });
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'TimelineRemoved', {
        unitId: this.unitId,
        subUnitId: cur.sheetId || '',
        viewId: this._timelineId,
      });
    }
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  toJSON(): ISheetTimelineConfig {
    return this.getConfig();
  }
}

export class FSheetTimelineBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _sourceSheetId?: string;
  private _name?: string;
  private _title?: string;
  private _caption?: string;
  private _pivotId?: string;
  private _pivotChartId?: string;
  private _linkedPivotSheetId?: string;
  private _sourceRange?: string;
  private _fieldId?: string;
  private _dateFieldCol?: number | string;
  private _dateFieldName?: string;
  private _granularity: SheetTimelineGranularityInput = 'MONTH';
  private _selectionLevel?: TimelineLevel;
  private _scrollPosition?: number;
  private _showHeader = true;
  private _showSelectionLabel = true;
  private _showTimeLevel = true;
  private _showHorizontalScrollbar = true;
  private _styleName?: string;
  private _startDate?: string;
  private _endDate?: string;
  private _left?: number;
  private _top?: number;
  private _anchorSpec?: ChartAnchorSpec;
  private _hasExplicitAbsPos = false;
  private _width?: number;
  private _height?: number;
  private _lockedPosition?: boolean;
  private _locked = false;

  constructor(
    private readonly _host: IFSheetFacadeHost,
    fieldId?: string,
    defaultHostSheetId?: string
  ) {
    if (fieldId !== undefined) {
      this._fieldId = String(fieldId);
      this._dateFieldCol = fieldId;
    }
    if (defaultHostSheetId) {
      this._sheetId = defaultHostSheetId;
    }
  }

  get unitId(): string {
    return this._host.getId();
  }

  _lockSource(): this {
    this._locked = true;
    return this;
  }

  private _assertSourceEditable(methodName: string): void {
    if (this._locked) {
      throw new Error(`Cannot call ${methodName} on a source-locked Timeline Builder.`);
    }
  }

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSheetId(sheetId: string): this {
    this._sheetId = sheetId;
    return this;
  }

  setName(name: string): this {
    this._name = name.trim();
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    this._caption = title;
    return this;
  }

  setCaption(caption: string): this {
    this._caption = caption;
    this._title = caption;
    return this;
  }

  setLevel(level: TimelineLevel | SheetTimelineGranularityInput): this {
    this._granularity = timelineLevelToGranularity(level);
    return this;
  }

  setSelectionLevel(level: TimelineLevel): this {
    this._selectionLevel = level;
    return this;
  }

  setScrollPosition(pos: number): this {
    this._scrollPosition = pos;
    return this;
  }

  setShowHeader(visible: boolean): this {
    this._showHeader = Boolean(visible);
    return this;
  }

  setShowSelectionLabel(visible: boolean): this {
    this._showSelectionLabel = Boolean(visible);
    return this;
  }

  setShowTimeLevel(visible: boolean): this {
    this._showTimeLevel = Boolean(visible);
    return this;
  }

  setShowHorizontalScrollbar(visible: boolean): this {
    this._showHorizontalScrollbar = Boolean(visible);
    return this;
  }

  setStyle(style: string): this {
    this._styleName = style.trim();
    return this;
  }

  clearStyle(): this {
    this._styleName = undefined;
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
      if (pivot.sourceSheetId) {
        this._sourceSheetId = pivot.sourceSheetId;
        this._sheetId = this._sheetId || pivot.sourceSheetId;
      }
      if (pivot.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(pivot.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      if (pivot.targetSheetId) this._linkedPivotSheetId = pivot.targetSheetId;
    } else if (prov) {
      this._sourceSheetId = prov.sourceSheetId;
      this._sheetId = this._sheetId || prov.sourceSheetId;
      if (prov.config.sourceRange) {
        const { rangePart } = splitSheetPrefixAndRange(prov.config.sourceRange);
        this._sourceRange = this._sourceRange || rangePart;
      }
      this._linkedPivotSheetId = pivotId;
    }
    return this;
  }

  setPivotTable(pivotTable: { getPivotTableId?: () => string; getId?: () => string; pivotTableId?: string }): this {
    this._assertSourceEditable('setPivotTable');
    const pid =
      pivotTable.getPivotTableId?.() ?? pivotTable.pivotTableId ?? pivotTable.getId?.() ?? '';
    return this.setPivotId(pid);
  }

  setPivotTableReference(ref: { unitId?: string; subUnitId?: string; pivotTableId: string }): this {
    this._assertSourceEditable('setPivotTableReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook PivotTable reference is not supported: ${ref.unitId}`);
    }
    if (ref.subUnitId) this._linkedPivotSheetId = ref.subUnitId;
    return this.setPivotId(ref.pivotTableId);
  }

  setPivotChart(pivotChart: {
    getId: () => string;
    getPivotId?: () => string;
    isLinkedToPivotTable?: () => boolean;
    getPivotTableReference?: () => { pivotTableId: string; subUnitId: string } | undefined;
    getSourceRangeInfo?: () => { subUnitId: string; range: IRange } | undefined;
  }): this {
    this._assertSourceEditable('setPivotChart');
    if (pivotChart.isLinkedToPivotTable?.()) {
      const ref = pivotChart.getPivotTableReference?.();
      if (ref?.pivotTableId) {
        if (ref.subUnitId) this._linkedPivotSheetId = ref.subUnitId;
        this.setPivotId(ref.pivotTableId);
        return this;
      }
    }
    this._pivotChartId = pivotChart.getId();
    const pid = pivotChart.getPivotId?.();
    if (pid) this.setPivotId(pid);
    const srcInfo = pivotChart.getSourceRangeInfo?.();
    if (srcInfo) {
      if (srcInfo.subUnitId) this._sourceSheetId = srcInfo.subUnitId;
      this._sourceRange = this._sourceRange || formatRangeInputToA1(srcInfo.range);
    }
    return this;
  }

  setPivotChartReference(ref: { unitId?: string; subUnitId?: string; pivotChartId: string }): this {
    this._assertSourceEditable('setPivotChartReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook PivotChart reference is not supported: ${ref.unitId}`);
    }
    this._pivotChartId = ref.pivotChartId;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const chart = tplSvc
      .getCharts(this._host.getId())
      .find((c) => c.id === ref.pivotChartId);
    if (chart?.pivotId) this.setPivotId(chart.pivotId);
    else if (chart?.dataRange) this.setSourceRange(chart.dataRange);
    return this;
  }

  setSourceRange(rangeA1OrIRange: string | IRange): this {
    const formatted = formatRangeInputToA1(rangeA1OrIRange);
    const { sheetName, rangePart } = splitSheetPrefixAndRange(formatted);
    if (sheetName) {
      const sh = resolveSheetOnWorkbook(this._host.getWorkbook(), sheetName);
      if (sh) {
        this._sourceSheetId = sh.getSheetId();
        this._sheetId = this._sheetId || sh.getSheetId();
      }
    }
    this._sourceRange = rangePart || formatted;
    return this;
  }

  setFieldId(fieldId: string): this {
    if (/^col_/i.test(String(fieldId).trim())) {
      throw new Error('Table columns cannot be used as Timeline sources.');
    }
    this._fieldId = String(fieldId);
    this._dateFieldCol = fieldId;
    return this;
  }

  setFieldName(fieldName: string): this {
    return this.setDateFieldName(fieldName);
  }

  setDateFieldColumn(columnOffsetOrLetter: number | string): this {
    this._dateFieldCol = columnOffsetOrLetter;
    return this;
  }

  setDateFieldName(fieldName: string): this {
    this._dateFieldName = fieldName;
    if (!this._dateFieldCol) {
      this._dateFieldCol = fieldName;
    }
    return this;
  }

  setShowCaption(visible: boolean): this {
    return this.setShowHeader(visible);
  }

  setLockedPosition(locked: boolean): this {
    this._lockedPosition = Boolean(locked);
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

  setAbsolutePosition(x: number, y: number): this {
    this._left = x;
    this._top = y;
    this._hasExplicitAbsPos = true;
    this._anchorSpec = undefined;
    return this;
  }

  setSize(width: number, height: number): this {
    this._width = width;
    this._height = height;
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): this {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      if (
        (width === undefined && height === undefined) ||
        (width !== undefined && height !== undefined && (width <= 0 || height <= 0))
      ) {
        this._anchorSpec = {
          row: Math.max(0, Math.floor(anchorOrLeft)),
          column: Math.max(0, Math.floor(top)),
          rowOffset: width ?? 0,
          columnOffset: height ?? 0,
        };
        this._hasExplicitAbsPos = false;
        return this;
      }
      this._left = anchorOrLeft;
      this._top = top;
      if (width !== undefined) this._width = width;
      if (height !== undefined) this._height = height;
      this._anchorSpec = undefined;
      return this;
    }
    this._anchorSpec = anchorOrLeft as ChartAnchorSpec;
    this._hasExplicitAbsPos = false;
    return this;
  }

  build(): ISheetTimelineInfo {
    const wb = this._host.getWorkbook();
    const hostSheet = resolveSheetOnWorkbook(wb, this._sheetId);
    const resolvedHostSheetId = hostSheet?.getSheetId() || this._sheetId || '';
    const sourceSheet = resolveSheetOnWorkbook(wb, this._sourceSheetId ?? resolvedHostSheetId);
    const resolvedSourceSheetId = sourceSheet?.getSheetId() || resolvedHostSheetId;
    const resolvedSourceRange = this._sourceRange || 'A1:Z100';
    const dateColumnIndex = resolveFieldColumnIndex(
      wb,
      resolvedSourceSheetId,
      resolvedSourceRange,
      this._dateFieldCol,
      this._dateFieldName
    );

    let defaultTitle = this._caption || this._title || this._dateFieldName || '';
    if (!defaultTitle && sourceSheet) {
      const parsed = parseA1Range(resolvedSourceRange);
      if (parsed) {
        const hdrCell = sourceSheet.getConfig().cellData?.[parsed.startRow]?.[dateColumnIndex];
        if (hdrCell?.v !== undefined && hdrCell?.v !== null && String(hdrCell.v).trim() !== '') {
          defaultTitle = String(hdrCell.v).trim();
        }
      }
    }

    let left = this._left ?? 520;
    let top = this._top ?? 400;
    if (this._anchorSpec && !this._hasExplicitAbsPos) {
      const pos = resolveAnchorToPositionPx(wb, resolvedHostSheetId, this._anchorSpec);
      left = pos.left;
      top = pos.top;
    }

    const id = this._id || `timeline_${generateRandomId(6)}`;
    const caption = defaultTitle || 'Date Timeline';
    const name = this._name || `${caption} (${id})`;
    const granularity = normalizeTimelineGranularity(this._granularity);
    const level = granularityToTimelineLevel(granularity);
    const drawingId = `drawing_${id}`;
    const cacheId = `tcache_${this._pivotId || resolvedSourceSheetId}_${dateColumnIndex}`;
    const fieldId = this._fieldId || `src_field_${dateColumnIndex}`;

    return {
      id,
      viewId: id,
      unitId: this._host.getId(),
      subUnitId: resolvedHostSheetId,
      drawingId,
      cacheId,
      name,
      level,
      sheetId: resolvedHostSheetId,
      sourceSheetId: resolvedSourceSheetId,
      title: caption,
      caption,
      sourceRange: resolvedSourceRange,
      dateColumnIndex,
      fieldId,
      granularity,
      showHeader: this._showHeader,
      showSelectionLabel: this._showSelectionLabel,
      showTimeLevel: this._showTimeLevel,
      showHorizontalScrollbar: this._showHorizontalScrollbar,
      ...(this._selectionLevel ? { selectionLevel: this._selectionLevel } : {}),
      ...(this._scrollPosition !== undefined ? { scrollPosition: this._scrollPosition } : {}),
      ...(this._styleName ? { styleName: this._styleName } : {}),
      ...(this._dateFieldName ? { dateFieldName: this._dateFieldName } : {}),
      ...(this._pivotId ? { pivotId: this._pivotId } : {}),
      ...(this._pivotChartId ? { pivotChartId: this._pivotChartId } : {}),
      ...(this._linkedPivotSheetId ? { linkedPivotSheetId: this._linkedPivotSheetId } : {}),
      ...(this._startDate ? { startDate: this._startDate } : {}),
      ...(this._endDate ? { endDate: this._endDate } : {}),
      left,
      top,
      width: this._width ?? 420,
      height: this._height ?? 140,
      source: {
        kind: SlicerSourceKind.Pivot,
        unitId: this._host.getId(),
        subUnitId: resolvedSourceSheetId,
        fieldId,
        ...(this._pivotId ? { pivotTableId: this._pivotId } : {}),
        ...(this._pivotChartId ? { pivotChartId: this._pivotChartId } : {}),
        sourceRange: resolvedSourceRange,
      },
      settings: {
        caption,
        showHeader: this._showHeader,
        showSelectionLabel: this._showSelectionLabel,
        showTimeLevel: this._showTimeLevel,
        showHorizontalScrollbar: this._showHorizontalScrollbar,
        level,
        selectionLevel: this._selectionLevel ?? level,
        scrollPosition: this._scrollPosition ?? 0,
        ...(this._styleName ? { style: this._styleName } : {}),
      },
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
    const facade = new FSheetTimeline(this._host, saved, 'enterprise');
    fireSheetsProEvent(this._host.getInjector(), 'TimelineAdded', {
      unitId: this._host.getId(),
      subUnitId: saved.sheetId || '',
      viewId: saved.id,
      timeline: facade,
    });
    return facade;
  }
}

// ============================================================================
// 3. FChart, FSheetChart & FChartBuilder
// ============================================================================

export interface FChart extends ISheetFloatingChart {}

export class FChart extends FBase {
  declare protected readonly _host: IFSheetFacadeHost;
  declare protected readonly _chartId: string;
  declare protected readonly _facadeMode: 'enterprise' | 'pro';
  declare protected readonly _injector: Injector;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetFloatingChart,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super();
    markFBaseInternalsNonEnumerable(this);
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_injector', {
      value: host.getInjector(),
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_chartId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_facadeMode', {
      value: facadeMode,
      enumerable: false,
      configurable: true,
    });
    syncOwnConfigProps(this as Record<string, any>, initialConfig);
  }

  protected _findLiveChartInWorkbook(): ISheetFloatingChart | undefined {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this._host.getId());
    if (meta.charts !== undefined) {
      return meta.charts.find((c) => c.id === this._chartId);
    }
    const wb = this._host.getWorkbook();
    const internalSnap = (wb as unknown as { _snapshot?: IWorkbookData })._snapshot;
    const resources = internalSnap?.resources ?? wb.save().resources ?? [];
    const chartRes = resources.find((r) => r.name === YUDAO_SHEETS_CHARTS);
    if (chartRes?.data) {
      try {
        const parsed = JSON.parse(chartRes.data);
        if (Array.isArray(parsed)) {
          return (parsed as ISheetFloatingChart[]).find((c) => c.id === this._chartId);
        }
      } catch {
        // Ignore malformed JSON
      }
    }
    return undefined;
  }

  getWorksheet(): FWorksheet | null {
    const live = this._findLiveChartInWorkbook();
    if (!live || !live.sheetId) {
      return null;
    }
    const wb = this._host.getWorkbook();
    const ws = wb.getSheetBySheetId(live.sheetId) ?? wb.getSheetBySheetName(live.sheetId);
    if (!ws) {
      return null;
    }
    try {
      const fWorkbook = this._host.getInjector().createInstance(FWorkbook, wb);
      return fWorkbook.getSheetBySheetId(ws.getSheetId());
    } catch {
      return null;
    }
  }

  protected _syncFromStore(): ISheetFloatingChart {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const live = tplSvc.getCharts(this._host.getId()).find((c) => c.id === this._chartId);
    if (live) {
      syncOwnConfigProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {
      ...(((this as Record<string, any>)._rawConfigSnapshot as Record<string, any>) ?? {}),
    };
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetFloatingChart;
  }

  protected _applyChartPatch(patch: Partial<ISheetFloatingChart>): boolean {
    const ok = this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
      patch,
    });
    const updated = this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'ChartChanged', {
        unitId: this._host.getId(),
        subUnitId: updated.sheetId || '',
        chartId: this._chartId,
        chart: this,
      });
    }
    return ok;
  }

  protected _reorderAmongSiblings(
    direction: 'front' | 'back' | 'forward' | 'backward' | number
  ): this {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const all = [...tplSvc.getCharts(unitId)];
    const idx = all.findIndex((c) => c.id === this._chartId);
    if (idx < 0) return this;
    const [item] = all.splice(idx, 1);
    let targetIdx = idx;
    if (direction === 'front') targetIdx = all.length;
    else if (direction === 'back') targetIdx = 0;
    else if (direction === 'forward') targetIdx = Math.min(all.length, idx + 1);
    else if (direction === 'backward') targetIdx = Math.max(0, idx - 1);
    else if (typeof direction === 'number') {
      targetIdx = Math.max(0, Math.min(all.length, Math.floor(direction)));
    }
    all.splice(targetIdx, 0, item);
    tplSvc.setCharts(unitId, all);
    this._syncFromStore();
    return this;
  }

  getId(): string {
    return this._chartId;
  }

  getConfig(): ISheetFloatingChart {
    return this._syncFromStore();
  }

  getInfo(): ISheetChartInfo {
    const cfg = this._syncFromStore();
    return {
      ...Tools.deepClone(cfg),
      type: (cfg.proChartType ?? cfg.chartType) as ChartTypeString,
      config: Tools.deepClone((cfg.proSpec as Record<string, any>) ?? {}),
    };
  }

  getType(): ChartTypeString | SheetFloatingChartType {
    const cfg = this._syncFromStore();
    return (cfg.proChartType ?? cfg.chartType) as ChartTypeString | SheetFloatingChartType;
  }

  setType(type: ChartTypeString | SheetFloatingChartType | string): this {
    const chartType = normalizeChartTypeString(String(type));
    this._applyChartPatch({
      chartType,
      proChartType: String(type),
    });
    return this;
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  getChartSheetId(): string | undefined {
    const cfg = this._syncFromStore();
    return cfg.isChartSheet ? cfg.sheetId : undefined;
  }

  setChartType(type: SheetFloatingChartType | string): boolean {
    const chartType = normalizeChartTypeString(String(type));
    return this._applyChartPatch({
      chartType,
      proChartType: String(type),
    });
  }

  setTitle(
    title: string | { text?: string; position?: string; visible?: boolean }
  ): any {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    let nextTitle = '';
    if (typeof title === 'string') {
      nextTitle = title;
      spec.title = { ...(spec.title ?? {}), text: title, visible: true };
    } else {
      nextTitle = title.text ?? cur.title ?? '';
      spec.title = { ...(spec.title ?? {}), ...Tools.deepClone(title) };
    }
    const ok = this._applyChartPatch({ title: nextTitle, proSpec: spec });
    return this._facadeMode === 'pro' ? this : ok;
  }

  clearTitle(): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    delete spec.title;
    this._applyChartPatch({ title: '', proSpec: spec });
    return this;
  }

  getChartId(): string {
    return this._chartId;
  }

  getSubtitle(): string | undefined {
    const cur = this._syncFromStore();
    return cur.subtitle ?? ((cur.proSpec as Record<string, any>)?.subtitle?.text as string | undefined);
  }

  setSubtitle(val: string | { text?: string; visible?: boolean }): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    const subtitleText = typeof val === 'string' ? val : (val.text ?? '');
    spec.subtitle = typeof val === 'string' ? { text: val, visible: true } : Tools.deepClone(val);
    this._applyChartPatch({ subtitle: subtitleText, proSpec: spec });
    return this;
  }

  clearSubtitle(): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    delete spec.subtitle;
    this._applyChartPatch({ subtitle: undefined, proSpec: spec });
    return this;
  }

  setLegend(val: boolean | SheetChartLegendPositionInput | Record<string, any>): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    if (typeof val === 'boolean') {
      spec.legend = { ...(spec.legend ?? {}), visible: val };
      this._applyChartPatch({ showLegend: val, proSpec: spec });
    } else if (typeof val === 'string') {
      const hidden = val === 'none' || (val as string) === 'hidden';
      spec.legend = { ...(spec.legend ?? {}), visible: !hidden, position: val };
      this._applyChartPatch({
        showLegend: !hidden,
        legendPosition: hidden ? 'none' : (val as any),
        proSpec: spec,
      });
    } else {
      const visible = val.visible !== false && val.position !== 'none';
      spec.legend = { ...(spec.legend ?? {}), ...Tools.deepClone(val) };
      this._applyChartPatch({
        showLegend: visible,
        ...(val.position ? { legendPosition: val.position } : {}),
        proSpec: spec,
      });
    }
    return this;
  }

  clearLegend(): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    delete spec.legend;
    this._applyChartPatch({ showLegend: undefined, legendPosition: undefined, proSpec: spec });
    return this;
  }

  setPalette(colors: readonly string[]): this {
    this._applyChartPatch({ palette: [...colors] });
    return this;
  }

  clearPalette(): this {
    this._applyChartPatch({ palette: undefined });
    return this;
  }

  setTheme(name: string): this {
    this._applyChartPatch({ theme: name });
    return this;
  }

  clearTheme(): this {
    this._applyChartPatch({ theme: undefined });
    return this;
  }

  setAppearance(appearance: Record<string, unknown>): this {
    const cur = this._syncFromStore();
    this._applyChartPatch({
      appearance: { ...(cur.appearance ?? {}), ...Tools.deepClone(appearance) },
    });
    return this;
  }

  clearAppearance(target?: string): this {
    if (!target) {
      this._applyChartPatch({ appearance: undefined });
    } else {
      const cur = Tools.deepClone(this._syncFromStore().appearance ?? {});
      delete cur[target];
      this._applyChartPatch({ appearance: cur });
    }
    return this;
  }

  setAggregation(aggregation: Record<string, unknown>): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.aggregation = { ...(spec.aggregation ?? {}), ...Tools.deepClone(aggregation) };
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  clearAggregation(target?: string): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    if (!target) delete spec.aggregation;
    else if (spec.aggregation) delete spec.aggregation[target];
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  setCategoryField(index: number): this {
    return this.setCategoryFields([index]);
  }

  clearCategoryField(): this {
    return this.clearCategoryFields();
  }

  setCategoryFields(indices: readonly number[]): this {
    const cur = this._syncFromStore();
    const categoryFields = indices.map((n) => Math.max(0, Math.floor(n)));
    const patch: Partial<ISheetFloatingChart> = { categoryFields };
    if (cur.dataRange) {
      const derived = deriveChartRangesFromSourceSpec({
        workbook: this._host.getWorkbook(),
        fallbackSheetId: cur.sheetId,
        sourceSheetId: cur.sourceSheetId,
        dataRange: cur.dataRange,
        orientation: cur.seriesOrientation,
        hasSeriesHeader: cur.hasSeriesHeader,
        categoryFields,
        valueFields: cur.valueFields,
        multiLevelCategoryAxis: Boolean(cur.multiLevelCategories ?? cur.multiLevelCategoryAxis),
      });
      patch.categoryRange = derived.categoryRange;
      if (!cur.valueFields?.length) patch.valueRange = derived.valueRange;
    }
    this._applyChartPatch(patch);
    return this;
  }

  clearCategoryFields(): this {
    this._applyChartPatch({ categoryFields: undefined });
    return this;
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    this.setMultiLevelCategory(enabled);
    return this;
  }

  setValueFields(indices: readonly number[]): this {
    const cur = this._syncFromStore();
    const valueFields = indices.map((n) => Math.max(0, Math.floor(n)));
    const patch: Partial<ISheetFloatingChart> = { valueFields };
    if (cur.dataRange) {
      const derived = deriveChartRangesFromSourceSpec({
        workbook: this._host.getWorkbook(),
        fallbackSheetId: cur.sheetId,
        sourceSheetId: cur.sourceSheetId,
        dataRange: cur.dataRange,
        orientation: cur.seriesOrientation,
        hasSeriesHeader: cur.hasSeriesHeader,
        categoryFields: cur.categoryFields,
        valueFields,
        multiLevelCategoryAxis: Boolean(cur.multiLevelCategories ?? cur.multiLevelCategoryAxis),
      });
      patch.valueRange = derived.valueRange;
    }
    this._applyChartPatch(patch);
    return this;
  }

  clearValueFields(): this {
    this._applyChartPatch({ valueFields: undefined });
    return this;
  }

  setSeriesToCategory(
    spec: { enabled: boolean; categoryName?: string } | boolean | Record<number, number[]>
  ): this {
    const normalized =
      typeof spec === 'boolean' ? { enabled: spec } : (Tools.deepClone(spec) as any);
    this._applyChartPatch({ seriesToCategory: normalized });
    return this;
  }

  setErrorBars(
    config: ISheetChartErrorBarConfig | ISheetChartErrorBarConfig[]
  ): this {
    const normalized = Array.isArray(config) ? Tools.deepClone(config) : [Tools.deepClone(config)];
    this._applyChartPatch({ errorBars: normalized });
    return this;
  }

  clearErrorBars(): this {
    this._applyChartPatch({ errorBars: undefined });
    return this;
  }

  setAutoGradientFill(enabled: boolean): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.autoGradientFill = Boolean(enabled);
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  resetAutoGradientFill(): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    delete spec.autoGradientFill;
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  setInvalidValueStrategy(strategy: string): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.invalidValueStrategy = strategy;
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  resetInvalidValueStrategy(): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    delete spec.invalidValueStrategy;
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  setDataSource(source: SheetChartSourceInput): this {
    if (typeof source === 'string' || ('startRow' in (source as any) && 'endRow' in (source as any))) {
      this.setDataRange(source as string | IRange);
      return this;
    }
    const obj = source as {
      sheetId?: string;
      sheetName?: string;
      range: string | IRange;
      orientation?: string;
      hasHeader?: boolean;
    };
    const formatted = formatRangeInputToA1(obj.range);
    const orientation: 'columns' | 'rows' | undefined =
      String(obj.orientation ?? '').toLowerCase() === 'rows'
        ? 'rows'
        : String(obj.orientation ?? '').toLowerCase() === 'columns'
          ? 'columns'
          : undefined;
    const cur = this._syncFromStore();
    const derived = deriveChartRangesFromSourceSpec({
      workbook: this._host.getWorkbook(),
      fallbackSheetId: cur.sheetId,
      sourceSheetId: obj.sheetId ?? obj.sheetName ?? cur.sourceSheetId,
      dataRange: formatted,
      orientation,
      hasSeriesHeader: obj.hasHeader ?? cur.hasSeriesHeader,
      categoryFields: cur.categoryFields,
      valueFields: cur.valueFields,
    });
    this._applyChartPatch({
      dataRange: formatted,
      categoryRange: derived.categoryRange,
      valueRange: derived.valueRange,
      ...(derived.sourceSheetId ? { sourceSheetId: derived.sourceSheetId } : {}),
      ...(orientation ? { seriesOrientation: orientation } : {}),
      ...(obj.hasHeader !== undefined ? { hasSeriesHeader: obj.hasHeader } : {}),
    });
    return this;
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
    return this._applyChartPatch({
      dataRange: formatted,
      categoryRange: derived.categoryRange,
      valueRange: derived.valueRange,
      ...(derived.sourceSheetId ? { sourceSheetId: derived.sourceSheetId } : {}),
    });
  }

  setLogAxis(enabled: boolean, base = 10): boolean {
    if (!enabled) {
      return this._applyChartPatch({
        valueAxisScale: 'linear',
        yAxisScale: 'linear',
      });
    }
    const safeBase = Math.max(2, Number(base) || 10);
    return this._applyChartPatch({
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
    return this._applyChartPatch(patch);
  }

  setThreeD(config: ISheetFloatingChart['threeD']): boolean {
    return this._applyChartPatch({ threeD: config });
  }

  setAbsolutePosition(left: number, top: number): this {
    this._applyChartPatch({ left, top });
    return this;
  }

  setSize(width: number, height: number): this {
    this._applyChartPatch({ width, height });
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): any {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      const ok = this._applyChartPatch({
        left: anchorOrLeft,
        top,
        ...(width !== undefined ? { width } : {}),
        ...(height !== undefined ? { height } : {}),
      });
      return this._facadeMode === 'pro' ? this : ok;
    }
    const cfg = this._syncFromStore();
    const pos = resolveAnchorToPositionPx(
      this._host.getWorkbook(),
      cfg.sheetId,
      anchorOrLeft as ChartAnchorSpec
    );
    this._applyChartPatch({ left: pos.left, top: pos.top });
    return this;
  }

  bringForward(): this {
    return this._reorderAmongSiblings('forward');
  }

  bringToFront(): this {
    return this._reorderAmongSiblings('front');
  }

  sendBackward(): this {
    return this._reorderAmongSiblings('backward');
  }

  sendToBack(): this {
    return this._reorderAmongSiblings('back');
  }

  setZOrder(index: number): this {
    return this._reorderAmongSiblings(index);
  }

  exportSvg(options?: { width?: number; height?: number }): string {
    const cfg = this._syncFromStore();
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const allCharts = tplSvc.getCharts(this._host.getId());
    const list = allCharts.some((c) => c.id === cfg.id) ? allCharts : [...allCharts, cfg];
    return exportWorkbookChartSvg(
      this._host.getWorkbook().save(),
      list,
      cfg.sheetId || this._host.getWorkbook().getActiveSheet()?.getSheetId() || '',
      cfg.id,
      options
    );
  }

  async exportImage(options?: {
    format?: 'svg' | 'png' | string;
    width?: number;
    height?: number;
  }): Promise<string> {
    const cfg = this._syncFromStore();
    const fmt = String(options?.format ?? 'svg').trim().toLowerCase();
    const targetWidth =
      options?.width !== undefined && Number.isFinite(options.width) && options.width > 0
        ? Math.max(1, Math.round(options.width))
        : Math.max(1, Math.round(cfg.width || 480));
    const targetHeight =
      options?.height !== undefined && Number.isFinite(options.height) && options.height > 0
        ? Math.max(1, Math.round(options.height))
        : Math.max(1, Math.round(cfg.height || 288));

    if (fmt === 'png') {
      const tplSvc = this._host.getInjector().get(ISheetTemplateService);
      const allCharts = tplSvc.getCharts(this._host.getId());
      const list = allCharts.some((c) => c.id === cfg.id) ? allCharts : [...allCharts, cfg];
      const sheetId =
        cfg.sheetId || this._host.getWorkbook().getActiveSheet()?.getSheetId() || '';
      const svgForPng = exportWorkbookChartSvg(this._host.getWorkbook().save(), list, sheetId, cfg.id, {
        width: targetWidth,
        height: targetHeight,
      });

      const isHeadlessDom =
        typeof navigator !== 'undefined' &&
        /jsdom|happy-dom/i.test(String(navigator.userAgent ?? ''));
      if (
        !isHeadlessDom &&
        typeof document !== 'undefined' &&
        typeof Image !== 'undefined' &&
        svgForPng
      ) {
        try {
          const canvas = document.createElement('canvas');
          canvas.width = targetWidth;
          canvas.height = targetHeight;
          const ctx = canvas.getContext('2d');
          if (ctx) {
            const canvasUri = await new Promise<string | null>((resolve) => {
              let settled = false;
              const finish = (val: string | null) => {
                if (!settled) {
                  settled = true;
                  resolve(val);
                }
              };
              const timer = setTimeout(() => finish(null), 150);
              const img = new Image();
              img.onload = () => {
                clearTimeout(timer);
                try {
                  ctx.fillStyle = '#FFFFFF';
                  ctx.fillRect(0, 0, targetWidth, targetHeight);
                  ctx.drawImage(img, 0, 0, targetWidth, targetHeight);
                  const out = canvas.toDataURL('image/png');
                  finish(out && out.startsWith('data:image/png;base64,') ? out : null);
                } catch {
                  finish(null);
                }
              };
              img.onerror = () => {
                clearTimeout(timer);
                finish(null);
              };
              img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgForPng)}`;
            });
            if (canvasUri) {
              return canvasUri;
            }
          }
        } catch {
          // Fall through to pure-TS PNG encoder
        }
      }

      return exportWorkbookChartPngDataUrl(
        this._host.getWorkbook().save(),
        list,
        sheetId,
        cfg.id,
        {
          width: targetWidth,
          height: targetHeight,
        }
      );
    }

    const svg = this.exportSvg({
      width: options?.width,
      height: options?.height,
    });
    return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  }

  toBuilder(typeOverride?: ChartTypeString | SheetFloatingChartType | string): FChartBuilderBase {
    const info = this.getInfo();
    return createTypedChartBuilder(typeOverride ?? info.type, this._host, info.sheetId, info);
  }

  async createCommentAsync(
    options: { content: string; authorId?: string; id?: string } | string,
    extraOptions?: { authorId?: string; id?: string }
  ): Promise<boolean> {
    const content = typeof options === 'string' ? options : options.content;
    if (!content || !content.trim()) {
      throw new Error('Comment content must not be empty.');
    }
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    const list = Array.isArray(spec.comments) ? [...spec.comments] : [];
    const commentId =
      (typeof options === 'object' ? options.id : extraOptions?.id) ||
      `comment_${generateRandomId(6)}`;
    const authorId = (typeof options === 'object' && options.authorId) || 'current-user';
    list.push({
      unitId: this._host.getId(),
      subUnitId: cur.sheetId || '',
      threadId: commentId,
      anchorKind: 'SHEET_DRAWING',
      anchor: { kind: 'SHEET_DRAWING', elementId: this._chartId },
      resolved: false,
      root: {
        id: commentId,
        content,
        authorId,
        createdAt: Date.now(),
      },
      children: [],
    });
    spec.comments = list;
    return this._applyChartPatch({ proSpec: spec });
  }

  getComments(query?: { resolved?: boolean; authorIds?: string[] }): any[] {
    const cur = this._syncFromStore();
    const spec = (cur.proSpec as Record<string, any>) ?? {};
    let list: any[] = Array.isArray(spec.comments) ? Tools.deepClone(spec.comments) : [];
    if (query?.resolved !== undefined) {
      list = list.filter((c) => Boolean(c.resolved) === query.resolved);
    }
    if (query?.authorIds && query.authorIds.length > 0) {
      const authors = new Set(query.authorIds);
      list = list.filter((c) => authors.has(c.root?.authorId));
    }
    return list;
  }

  async listCommentsAsync(query?: { resolved?: boolean; authorIds?: string[] }): Promise<any[]> {
    return this.getComments(query);
  }

  update(patch: Partial<ISheetFloatingChart> | Partial<ISheetChartInfo>): any {
    const ok = this._applyChartPatch(patch);
    return this._facadeMode === 'pro' ? Promise.resolve(this) : ok;
  }

  remove(): any {
    const cur = this._syncFromStore();
    const ok = this._host.getCommandService().syncExecuteCommand(RemoveSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
    });
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'ChartRemoved', {
        unitId: this._host.getId(),
        subUnitId: cur.sheetId || '',
        chartId: this._chartId,
      });
    }
    return this._facadeMode === 'pro' ? Promise.resolve(ok) : ok;
  }

  toJSON(): ISheetFloatingChart {
    return this.getConfig();
  }
}

export interface IFSheetChartHostMixin {
  getWorksheet(): FWorksheet | null;
  isPrimary(): boolean;
  moveTo(targetSheet: string | { getSheetId(): string }): Promise<FSheetChart>;
}

export class FSheetChart extends FChart implements IFSheetChartHostMixin {
  constructor(host: IFSheetFacadeHost, initialConfig: ISheetFloatingChart) {
    super(host, initialConfig, 'pro');
  }

  get unitId(): string {
    return this._host.getId();
  }

  get subUnitId(): string {
    return this._syncFromStore().sheetId || '';
  }

  get chartId(): string {
    return this._chartId;
  }

  getRange():
    | {
        rangeInfo: { unitId: string; subUnitId: string; range: IRange };
        isRowDirection: boolean;
        header?: Record<string, any>;
      }
    | undefined {
    const cfg = this._syncFromStore();
    const rawRange = cfg.dataRange || cfg.categoryRange || cfg.valueRange || '';
    const { sheetName, rangePart } = splitSheetPrefixAndRange(rawRange);
    const wb = this._host.getWorkbook();
    const srcSheet = resolveSheetOnWorkbook(
      wb,
      sheetName ?? cfg.sourceSheetId ?? cfg.sheetId
    );
    const parsed = parseA1Range(rangePart || rawRange);
    if (!parsed) {
      return undefined;
    }
    const spec = (cfg.proSpec as Record<string, any>) ?? {};
    return {
      rangeInfo: {
        unitId: this._host.getId(),
        subUnitId: srcSheet?.getSheetId() || cfg.sourceSheetId || cfg.sheetId || '',
        range: parsed,
      },
      isRowDirection: cfg.seriesOrientation === 'rows',
      ...(spec.header ? { header: Tools.deepClone(spec.header) } : {}),
    };
  }

  setHeader(titles: Record<string, any> | string[]): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.header = {
      ...(spec.header ?? {}),
      titles: Tools.deepClone(titles),
    };
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  isPrimary(): boolean {
    const live = this._findLiveChartInWorkbook();
    if (!live) return false;
    return Boolean(live.isChartSheet && live.isPrimaryChart !== false);
  }

  getPlotVisibleOnly(): boolean {
    const cfg = this._syncFromStore();
    return cfg.plotVisibleOnly ?? true;
  }

  setPlotVisibleOnly(visibleOnly: boolean): this {
    this._applyChartPatch({ plotVisibleOnly: Boolean(visibleOnly) });
    return this;
  }

  async moveTo(targetSheet: string | { getSheetId(): string }): Promise<this> {
    const live = this._findLiveChartInWorkbook();
    if (!live) {
      throw new Error('Cannot move a removed chart.');
    }
    const oldSheetId = live.sheetId;
    const wasPrimary = this.isPrimary();
    if (wasPrimary) {
      const tplSvc = this._host.getInjector().get(ISheetTemplateService);
      const hasChildren = tplSvc
        .getCharts(this._host.getId())
        .some((c) => c.id !== this._chartId && c.sheetId === oldSheetId);
      if (hasChildren) {
        throw new Error('Primary chart of a Chart Sheet cannot be moved while child charts remain.');
      }
    }
    const rawIdOrName =
      typeof targetSheet === 'string' ? targetSheet : targetSheet.getSheetId();
    const wb = this._host.getWorkbook();
    const dest = resolveSheetOnWorkbook(wb, rawIdOrName);
    if (!dest) {
      throw new Error(`Target sheet not found: ${rawIdOrName}`);
    }
    const destId = dest.getSheetId();
    if (destId === oldSheetId) {
      return this;
    }
    const isDestChartSheet = (dest.getConfig() as Record<string, any>).type === 1;
    this._applyChartPatch({
      sheetId: destId,
      sourceSheetId: live.sourceSheetId || oldSheetId,
      isChartSheet: isDestChartSheet,
      isPrimaryChart: false,
    });
    if (wasPrimary && oldSheetId && wb.getSheetBySheetId(oldSheetId)) {
      try {
        const fWorkbook = this._host.getInjector().createInstance(FWorkbook, wb);
        fWorkbook.deleteSheet(oldSheetId);
      } catch {
        wb.removeSheet(oldSheetId);
      }
    }
    return this;
  }
}

export class FSheetChartHostMixin extends FSheetChart {}

export class FChartBuilder {
  private _id?: string;
  private _sheetId?: string;
  private _sourceSheetId?: string;
  private _chartType: SheetFloatingChartType = 'column';
  private _proChartType?: string;
  private _title = '';
  private _subtitle?: string;
  private _dataRange?: string;
  private _categoryRange?: string;
  private _valueRange?: string;
  private _orientation?: 'columns' | 'rows';
  private _hasSeriesHeader?: boolean;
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

  setChartType(type: SheetFloatingChartType | ChartTypeString | string): this {
    this._chartType = normalizeChartTypeString(String(type));
    this._proChartType = String(type);
    return this;
  }

  setTitle(title: string): this {
    this._title = title;
    return this;
  }

  setSubtitle(subtitle: string): this {
    this._subtitle = subtitle;
    return this;
  }

  setLegend(val: boolean | SheetChartLegendPositionInput | string): this {
    if (typeof val === 'boolean') {
      this._extraPatch.showLegend = val;
    } else {
      const hidden = val === 'none' || val === 'hidden';
      this._extraPatch.showLegend = !hidden;
      this._extraPatch.legendPosition = hidden ? 'none' : (val as SheetChartLegendPositionInput);
    }
    return this;
  }

  setPalette(colors: readonly string[]): this {
    this._extraPatch.palette = [...colors];
    return this;
  }

  setTheme(theme: string): this {
    this._extraPatch.theme = theme;
    return this;
  }

  setSource(source: SheetChartSourceInput): this {
    if (typeof source === 'string' || ('startRow' in (source as any) && 'endRow' in (source as any))) {
      this._dataRange = formatRangeInputToA1(source as string | IRange);
      return this;
    }
    const obj = source as {
      sheetId?: string;
      sheetName?: string;
      range: string | IRange;
      orientation?: string;
      hasHeader?: boolean;
    };
    if (obj.sheetId) this._sourceSheetId = obj.sheetId;
    else if (obj.sheetName) this._sourceSheetId = obj.sheetName;
    this._dataRange = formatRangeInputToA1(obj.range);
    const orient = String(obj.orientation ?? '').toLowerCase();
    if (orient === 'rows') this._orientation = 'rows';
    else if (orient === 'columns') this._orientation = 'columns';
    if (obj.hasHeader !== undefined) this._hasSeriesHeader = obj.hasHeader;
    return this;
  }

  setDataRange(rangeA1OrIRange: string | IRange): this {
    this._dataRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setRange(rangeInput: SheetChartRangeLike): this {
    if (
      rangeInput &&
      typeof rangeInput === 'object' &&
      'getRange' in rangeInput &&
      typeof (rangeInput as { getRange?: unknown }).getRange === 'function'
    ) {
      return this.setDataRange((rangeInput as { getRange(): IRange }).getRange());
    }
    return this.setSource(rangeInput as SheetChartSourceInput);
  }

  setDataSource(source: SheetChartRangeLike): this {
    return this.setRange(source);
  }

  addRange(rangeInput: SheetChartRangeLike): this {
    return this.setRange(rangeInput);
  }

  setCategoryRange(rangeA1OrIRange: string | IRange): this {
    this._categoryRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setValueRange(rangeA1OrIRange: string | IRange): this {
    this._valueRange = formatRangeInputToA1(rangeA1OrIRange);
    return this;
  }

  setCategoryField(index: number): this {
    this._extraPatch.categoryFields = [Math.max(0, Math.floor(index))];
    return this;
  }

  setCategoryFields(indices: readonly number[]): this {
    this._extraPatch.categoryFields = indices.map((i) => Math.max(0, Math.floor(i)));
    return this;
  }

  setValueFields(indices: readonly number[]): this {
    this._extraPatch.valueFields = indices.map((i) => Math.max(0, Math.floor(i)));
    return this;
  }

  setSeriesToCategory(spec: { enabled: boolean; categoryName?: string } | boolean): this {
    this._extraPatch.seriesToCategory = typeof spec === 'boolean' ? { enabled: spec } : spec;
    return this;
  }

  setErrorBars(
    config: ISheetChartErrorBarConfig | ISheetChartErrorBarConfig[]
  ): this {
    this._extraPatch.errorBars = Array.isArray(config)
      ? Tools.deepClone(config)
      : [Tools.deepClone(config)];
    return this;
  }

  setPlotVisibleOnly(visibleOnly: boolean): this {
    this._extraPatch.plotVisibleOnly = Boolean(visibleOnly);
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._left = left;
    this._top = top;
    return this;
  }

  setSize(width: number, height: number): this {
    this._width = width;
    this._height = height;
    return this;
  }

  setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): this {
    if (typeof anchorOrLeft === 'number' && typeof top === 'number') {
      this._left = anchorOrLeft;
      this._top = top;
      if (width !== undefined) this._width = width;
      if (height !== undefined) this._height = height;
      return this;
    }
    const pos = resolveAnchorToPositionPx(
      this._host.getWorkbook(),
      this._sheetId,
      anchorOrLeft as ChartAnchorSpec
    );
    this._left = pos.left;
    this._top = pos.top;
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
      if (
        this._orientation === 'rows' ||
        this._extraPatch.categoryFields?.length ||
        this._extraPatch.valueFields?.length
      ) {
        const derived = deriveChartRangesFromSourceSpec({
          workbook: wb,
          fallbackSheetId: resolvedSheetId,
          sourceSheetId: this._sourceSheetId,
          dataRange: this._dataRange,
          orientation: this._orientation,
          hasSeriesHeader: this._hasSeriesHeader ?? this._extraPatch.hasSeriesHeader,
          categoryFields: this._extraPatch.categoryFields,
          valueFields: this._extraPatch.valueFields,
          multiLevelCategoryAxis: this._multiLevelCategories,
        });
        if (!categoryRange) categoryRange = derived.categoryRange;
        if (!valueRange) valueRange = derived.valueRange;
        if (!resolvedSourceSheetId && derived.sourceSheetId) {
          resolvedSourceSheetId = derived.sourceSheetId;
        }
      } else {
        const derived = deriveCategoryAndValueRangesFromDataRange(wb, this._dataRange, {
          hasSeriesHeader: this._hasSeriesHeader ?? this._extraPatch.hasSeriesHeader,
          multiLevelCategories: this._multiLevelCategories,
          fallbackSheetId: this._sourceSheetId ?? resolvedSheetId,
        });
        if (!categoryRange) categoryRange = derived.categoryRange;
        if (!valueRange) valueRange = derived.valueRange;
        if (!resolvedSourceSheetId && derived.sourceSheetId) {
          resolvedSourceSheetId = derived.sourceSheetId;
        }
      }
    }

    return {
      ...Tools.deepClone(this._extraPatch),
      id: this._id || `chart_${generateRandomId(6)}`,
      sheetId: resolvedSheetId,
      ...(resolvedSourceSheetId ? { sourceSheetId: resolvedSourceSheetId } : {}),
      title: this._title,
      ...(this._subtitle ? { subtitle: this._subtitle } : {}),
      chartType: this._chartType,
      ...(this._proChartType ? { proChartType: this._proChartType } : {}),
      ...(this._dataRange ? { dataRange: this._dataRange } : {}),
      ...(this._orientation ? { seriesOrientation: this._orientation } : {}),
      ...(this._hasSeriesHeader !== undefined ? { hasSeriesHeader: this._hasSeriesHeader } : {}),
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
    const facade = new FChart(this._host, saved, 'enterprise');
    fireSheetsProEvent(this._host.getInjector(), 'ChartAdded', {
      unitId: this._host.getId(),
      subUnitId: saved.sheetId || '',
      chartId: saved.id,
      chart: facade,
    });
    return facade;
  }

  insertAsChartSheet(sheetName?: string): FChart {
    const cfg = this.build();
    let createdSheetId: string | null = null;
    this._host.getCommandService().syncExecuteCommand(InsertChartSheetCommand.id, {
      unitId: this._host.getId(),
      chart: {
        ...cfg,
        isPrimaryChart: true,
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
      { ...cfg, sheetId: createdSheetId || cfg.sheetId, isChartSheet: true, isPrimaryChart: true };
    return new FChart(this._host, saved, 'enterprise');
  }
}

export {
  FPivotChart,
  FPivotTable,
  FSheetPivotChart,
  FSheetShape,
  FSparklineGroup,
  type ISheetShapeInsertInput,
  type SparklineGroupType,
} from './f-pivot-sparkline-shape';
