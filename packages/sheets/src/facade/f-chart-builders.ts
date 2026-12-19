import { generateRandomId, type IRange, Tools, type Workbook } from '@univerjs/core';
import {
  a1ToCellCoords,
  anchorCellToSheetPx,
  cellCoordsToA1,
  type ChartRadarShape,
  ChartSourceOrientation,
  ChartTypeString,
  colIndexToLetter,
  type ISheetChartErrorBarConfig,
  type ISheetFloatingChart,
  normalizeChartTypeString,
  parseA1Range,
  type SheetChartLegendPositionInput,
  type SheetFloatingChartType,
} from '@yudaocode/univer-sheets';

export interface IFSheetChartBuilderHost {
  getId(): string;
  getWorkbook(): Workbook;
}

export type ChartAnchorSpec =
  | string
  | {
      row?: number;
      col?: number;
      column?: number;
      rowOffset?: number;
      colOffset?: number;
      columnOffset?: number;
      left?: number;
      top?: number;
    };

export type SheetChartSourceInput =
  | string
  | IRange
  | {
      sheetId?: string;
      sheetName?: string;
      range: string | IRange;
      orientation?: ChartSourceOrientation | 'columns' | 'rows' | 'auto' | string;
      hasHeader?: boolean;
    };

export type SheetChartRangeLike =
  | SheetChartSourceInput
  | {
      getRange(): IRange;
      getSheetId?: () => string;
      getSheetName?: () => string;
      getA1Notation?: (withSheet?: boolean) => string;
    };

export interface IChartDataPointStyle {
  color?: string;
  fillOpacity?: number;
  borderColor?: string;
  borderWidth?: number;
  [key: string]: unknown;
}

export interface IAxisThreeDSeriesStyleOptions {
  color?: string;
  fillOpacity?: number;
  borderColor?: string;
  borderWidth?: number;
  label?: Record<string, unknown>;
  dataPoints?: Record<number, { color?: string; fillOpacity?: number } & Record<string, unknown>>;
  [key: string]: unknown;
}

export interface IAxisThreeDChartBuilderOptions extends Partial<ISheetFloatingChart> {
  dataPoints?: Record<number, { color?: string; fillOpacity?: number } & Record<string, unknown>>;
  seriesStyle?: IAxisThreeDSeriesStyleOptions;
  seriesStyles?: Record<number | string, IAxisThreeDSeriesStyleOptions>;
  config?: Record<string, any>;
}

export interface ISheetChartInfo extends ISheetFloatingChart {
  type: ChartTypeString | SheetFloatingChartType | string;
  config: Record<string, any>;
}

function resolveSheetConfig(wb: Workbook | undefined, idOrName?: string) {
  if (!wb) return undefined;
  if (idOrName) {
    const sh = wb.getSheetBySheetId(idOrName) ?? wb.getSheetBySheetName(idOrName);
    if (sh) return sh;
  }
  return wb.getActiveSheet() ?? wb.getSheets()[0] ?? undefined;
}

export function resolveAnchorToPositionPx(
  wb: Workbook | undefined,
  sheetId: string | undefined,
  anchor: ChartAnchorSpec
): { left: number; top: number } {
  const sheetCfg = resolveSheetConfig(wb, sheetId)?.getConfig() ?? {};
  if (typeof anchor === 'string') {
    const bang = anchor.indexOf('!');
    const a1Part = bang >= 0 ? anchor.slice(bang + 1) : anchor;
    const coords = a1ToCellCoords(a1Part.split(':')[0] || 'A1') ?? { row: 0, col: 0 };
    const pt = anchorCellToSheetPx(sheetCfg, {
      row: coords.row,
      col: coords.col,
      rowOffEmu: 0,
      colOffEmu: 0,
    });
    return { left: pt.x, top: pt.y };
  }
  if (anchor && typeof anchor === 'object') {
    if (typeof anchor.left === 'number' && typeof anchor.top === 'number') {
      return { left: anchor.left, top: anchor.top };
    }
    const row = Math.max(0, Math.floor(anchor.row ?? 0));
    const col = Math.max(0, Math.floor(anchor.column ?? anchor.col ?? 0));
    const rowOffPx = anchor.rowOffset ?? 0;
    const colOffPx = anchor.columnOffset ?? anchor.colOffset ?? 0;
    const pt = anchorCellToSheetPx(sheetCfg, {
      row,
      col,
      rowOffEmu: Math.round(rowOffPx * 9525),
      colOffEmu: Math.round(colOffPx * 9525),
    });
    return { left: pt.x, top: pt.y };
  }
  return { left: 240, top: 24 };
}

function formatRangeToA1(range: string | IRange): string {
  if (typeof range === 'string') return range.trim();
  const s = cellCoordsToA1(range.startRow, range.startColumn);
  const e = cellCoordsToA1(range.endRow, range.endColumn);
  return s === e ? s : `${s}:${e}`;
}

function normalizeChartSeriesSelectorKey(selector: unknown): string {
  if (typeof selector === 'number' || typeof selector === 'string') {
    return String(selector).trim();
  }
  if (selector && typeof selector === 'object') {
    const sObj = selector as Record<string, unknown>;
    if (sObj.seriesIndex !== undefined) return String(sObj.seriesIndex);
    if (sObj.index !== undefined) return String(sObj.index);
    if (sObj.seriesId !== undefined) return String(sObj.seriesId);
    if (sObj.id !== undefined) return String(sObj.id);
    return JSON.stringify(selector);
  }
  return String(selector ?? '0');
}

function matchesTrendlineSpec(candidate: unknown, matcher: unknown): boolean {
  if (matcher === undefined || matcher === null) return true;
  if (typeof matcher === 'string') {
    if (typeof candidate === 'string') return candidate === matcher;
    if (candidate && typeof candidate === 'object') {
      const cObj = candidate as Record<string, unknown>;
      return cObj.id === matcher || cObj.type === matcher || cObj.name === matcher;
    }
    return false;
  }
  if (typeof matcher === 'object') {
    const mObj = matcher as Record<string, unknown>;
    const entries = Object.entries(mObj).filter(([, v]) => v !== undefined);
    if (entries.length === 0) return true;
    if (typeof candidate === 'string') {
      return entries.every(([k, v]) => k === 'type' && candidate === v);
    }
    if (candidate && typeof candidate === 'object') {
      const cObj = candidate as Record<string, unknown>;
      return entries.every(([k, v]) => cObj[k] === v);
    }
    return false;
  }
  return candidate === matcher;
}

export function deriveChartRangesFromSourceSpec(params: {
  workbook?: Workbook;
  fallbackSheetId?: string;
  sourceSheetId?: string;
  dataRange?: string;
  orientation?: 'columns' | 'rows';
  hasSeriesHeader?: boolean;
  categoryFields?: number[];
  valueFields?: number[];
  multiLevelCategoryAxis?: boolean;
}): {
  sourceSheetId?: string;
  categoryRange: string;
  valueRange: string;
} {
  const raw = (params.dataRange ?? '').trim().replace(/^=/, '');
  if (!raw) {
    return {
      sourceSheetId: params.sourceSheetId ?? params.fallbackSheetId,
      categoryRange: '',
      valueRange: '',
    };
  }
  const bangIdx = raw.indexOf('!');
  const sheetPrefix = bangIdx >= 0 ? raw.slice(0, bangIdx + 1) : '';
  const refSheetName =
    bangIdx >= 0 ? raw.slice(0, bangIdx).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
  const rangeBody = bangIdx >= 0 ? raw.slice(bangIdx + 1) : raw;
  const targetSheet = resolveSheetConfig(
    params.workbook,
    params.sourceSheetId ?? refSheetName ?? params.fallbackSheetId
  );
  const resolvedSourceSheetId = targetSheet?.getSheetId() ?? params.sourceSheetId;
  const parsed = parseA1Range(rangeBody);
  if (!parsed) {
    return {
      sourceSheetId: resolvedSourceSheetId,
      categoryRange: '',
      valueRange: raw,
    };
  }

  const effectivePrefix =
    sheetPrefix ||
    (targetSheet && params.fallbackSheetId && targetSheet.getSheetId() !== params.fallbackSheetId
      ? `'${targetSheet.getName().replace(/'/g, "''")}'!`
      : '');

  if (params.orientation === 'rows') {
    const hasColHdr = params.hasSeriesHeader !== false && parsed.endColumn > parsed.startColumn;
    const dataStartCol = hasColHdr ? parsed.startColumn + 1 : parsed.startColumn;
    const catRowSpan =
      params.categoryFields && params.categoryFields.length > 0
        ? params.categoryFields.length
        : 1;
    const catEndRow = Math.min(parsed.endRow, parsed.startRow + catRowSpan - 1);
    const valStartRow = Math.min(parsed.endRow, catEndRow + 1);
    return {
      sourceSheetId: resolvedSourceSheetId,
      categoryRange:
        parsed.endRow > parsed.startRow
          ? `${effectivePrefix}${cellCoordsToA1(parsed.startRow, dataStartCol)}:${cellCoordsToA1(catEndRow, parsed.endColumn)}`
          : '',
      valueRange: `${effectivePrefix}${cellCoordsToA1(valStartRow, dataStartCol)}:${cellCoordsToA1(parsed.endRow, parsed.endColumn)}`,
    };
  }

  const hasHeader = params.hasSeriesHeader !== false && parsed.endRow > parsed.startRow;
  const dataStartRow = hasHeader ? parsed.startRow + 1 : parsed.startRow;
  const totalCols = parsed.endColumn - parsed.startColumn + 1;
  if (totalCols <= 1) {
    return {
      sourceSheetId: resolvedSourceSheetId,
      categoryRange: '',
      valueRange: `${effectivePrefix}${colIndexToLetter(parsed.startColumn)}${dataStartRow + 1}:${colIndexToLetter(parsed.endColumn)}${parsed.endRow + 1}`,
    };
  }

  let catStartCol = parsed.startColumn;
  let catEndCol = parsed.startColumn;
  if (params.categoryFields && params.categoryFields.length > 0) {
    const sorted = [...params.categoryFields].sort((a, b) => a - b);
    catStartCol = parsed.startColumn + sorted[0];
    catEndCol = Math.min(parsed.endColumn, parsed.startColumn + sorted[sorted.length - 1]);
  } else if (params.multiLevelCategoryAxis && totalCols >= 3) {
    catEndCol = parsed.startColumn + 1;
  }

  let valStartCol = Math.min(parsed.endColumn, catEndCol + 1);
  let valEndCol = parsed.endColumn;
  if (params.valueFields && params.valueFields.length > 0) {
    const sortedV = [...params.valueFields].sort((a, b) => a - b);
    valStartCol = Math.min(parsed.endColumn, parsed.startColumn + sortedV[0]);
    valEndCol = Math.min(parsed.endColumn, parsed.startColumn + sortedV[sortedV.length - 1]);
  }

  return {
    sourceSheetId: resolvedSourceSheetId,
    categoryRange: `${effectivePrefix}${cellCoordsToA1(dataStartRow, catStartCol)}:${cellCoordsToA1(parsed.endRow, catEndCol)}`,
    valueRange: `${effectivePrefix}${cellCoordsToA1(dataStartRow, valStartCol)}:${cellCoordsToA1(parsed.endRow, valEndCol)}`,
  };
}

// ============================================================================
// 1. FChartBuilderBase (31 Pro methods + Sheet positioning)
// ============================================================================

export class FChartBuilderBase<TType extends string = ChartTypeString> {
  protected _id?: string;
  protected _sheetId?: string;
  protected _sourceSheetId?: string;
  protected _rawType: TType;
  protected _title = '';
  protected _subtitle?: string;
  protected _dataRange?: string;
  protected _categoryRange?: string;
  protected _valueRange?: string;
  protected _orientation?: 'columns' | 'rows';
  protected _hasSeriesHeader?: boolean;
  protected _left = 240;
  protected _top = 24;
  protected _width = 480;
  protected _height = 288;
  protected _palette?: string[];
  protected _theme?: string;
  protected _showLegend?: boolean;
  protected _legendPosition?: SheetChartLegendPositionInput;
  protected _appearance?: Record<string, unknown>;
  protected _categoryFields?: number[];
  protected _valueFields?: number[];
  protected _multiLevelCategoryAxis?: boolean;
  protected _seriesToCategory?: Record<number, number[]>;
  protected _plotVisibleOnly?: boolean;
  protected _errorBars?: ISheetChartErrorBarConfig[];
  protected _threeD?: ISheetFloatingChart['threeD'];
  protected _radarShape?: 'polygon' | 'circle';
  protected _radarFill?: boolean;
  protected _yAxisScale?: 'linear' | 'log';
  protected _logBase?: number;
  protected _addedRanges: string[] = [];
  protected _configSpec: Record<string, any> = { axes: {}, series: [] };

  constructor(
    type: TType,
    protected readonly _host?: IFSheetChartBuilderHost,
    defaultSheetId?: string,
    initialInfo?: Partial<ISheetFloatingChart>
  ) {
    this._rawType = type;
    this._sheetId = defaultSheetId;
    if (initialInfo) {
      this._hydrateFromInfo(initialInfo);
    }
  }

  private _hydrateFromInfo(info: Partial<ISheetFloatingChart> & { config?: Record<string, any> }): void {
    if (info.id) this._id = info.id;
    if (info.sheetId) this._sheetId = info.sheetId;
    if (info.sourceSheetId) this._sourceSheetId = info.sourceSheetId;
    if (info.title !== undefined) this._title = info.title;
    if (info.subtitle !== undefined) this._subtitle = info.subtitle;
    if (info.dataRange !== undefined) this._dataRange = info.dataRange;
    if (info.categoryRange !== undefined) this._categoryRange = info.categoryRange;
    if (info.valueRange !== undefined) this._valueRange = info.valueRange;
    if (info.seriesOrientation) this._orientation = info.seriesOrientation;
    if (info.hasSeriesHeader !== undefined) this._hasSeriesHeader = info.hasSeriesHeader;
    if (typeof info.left === 'number') this._left = info.left;
    if (typeof info.top === 'number') this._top = info.top;
    if (typeof info.width === 'number') this._width = info.width;
    if (typeof info.height === 'number') this._height = info.height;
    if (info.palette) this._palette = [...info.palette];
    if (info.theme) this._theme = info.theme;
    if (info.showLegend !== undefined) this._showLegend = info.showLegend;
    if (info.legendPosition) this._legendPosition = info.legendPosition;
    if (info.appearance) this._appearance = Tools.deepClone(info.appearance);
    if (info.categoryFields) this._categoryFields = [...info.categoryFields];
    if (info.valueFields) this._valueFields = [...info.valueFields];
    if (info.multiLevelCategoryAxis !== undefined || info.multiLevelCategories !== undefined) {
      this._multiLevelCategoryAxis = Boolean(
        info.multiLevelCategoryAxis ?? info.multiLevelCategories
      );
    }
    if (info.seriesToCategory) this._seriesToCategory = Tools.deepClone(info.seriesToCategory);
    if (info.plotVisibleOnly !== undefined) this._plotVisibleOnly = info.plotVisibleOnly;
    if (Array.isArray(info.errorBars)) this._errorBars = Tools.deepClone(info.errorBars);
    if (info.threeD) this._threeD = Tools.deepClone(info.threeD);
    if (info.radarShape) this._radarShape = info.radarShape;
    if (info.radarFill !== undefined) this._radarFill = info.radarFill;
    if (info.valueAxisScale || info.yAxisScale) {
      this._yAxisScale = info.valueAxisScale ?? info.yAxisScale;
    }
    if (info.valueAxisLogBase ?? info.logBase) {
      this._logBase = info.valueAxisLogBase ?? info.logBase;
    }
    if (info.proSpec || info.config) {
      this._configSpec = {
        axes: {},
        series: [],
        ...Tools.deepClone((info.config ?? info.proSpec ?? {}) as Record<string, any>),
      };
    }
  }

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setChartType(type: ChartTypeString | SheetFloatingChartType | string): this {
    this._rawType = type as TType;
    return this;
  }

  setType(type: ChartTypeString | SheetFloatingChartType | string): this {
    return this.setChartType(type);
  }

  private _unwrapRangeLike(rangeInput: SheetChartRangeLike): SheetChartSourceInput {
    if (
      rangeInput &&
      typeof rangeInput === 'object' &&
      typeof (rangeInput as { getRange?: unknown }).getRange === 'function'
    ) {
      const fRange = rangeInput as {
        getRange(): IRange;
        getSheetId?: () => string;
        getSheetName?: () => string;
      };
      const sid = fRange.getSheetId?.();
      const sname = fRange.getSheetName?.();
      return {
        ...(sid ? { sheetId: sid } : {}),
        ...(sname ? { sheetName: sname } : {}),
        range: fRange.getRange(),
      };
    }
    return rangeInput as SheetChartSourceInput;
  }

  setSource(source: SheetChartRangeLike): this {
    const unwrapped = this._unwrapRangeLike(source);
    if (typeof unwrapped === 'string') {
      this._dataRange = unwrapped.trim();
      return this;
    }
    if ('startRow' in unwrapped && typeof unwrapped.startRow === 'number') {
      this._dataRange = formatRangeToA1(unwrapped);
      return this;
    }
    const spec = unwrapped as Exclude<SheetChartSourceInput, string | IRange>;
    if (spec.sheetId) this._sourceSheetId = spec.sheetId;
    else if (spec.sheetName && this._host) {
      const sh = this._host.getWorkbook().getSheetBySheetName(spec.sheetName);
      if (sh) this._sourceSheetId = sh.getSheetId();
    }
    const rawRangeStr = formatRangeToA1(spec.range);
    this._dataRange = rawRangeStr;
    if (spec.orientation) {
      const o = String(spec.orientation).toLowerCase();
      if (o === 'row' || o === 'rows' || o === 'rowsasseries') {
        this._orientation = 'rows';
      } else if (o === 'column' || o === 'columns' || o === 'columnsasseries') {
        this._orientation = 'columns';
      }
    }
    if (spec.hasHeader !== undefined) {
      this._hasSeriesHeader = spec.hasHeader;
    }
    return this;
  }

  setDataSource(source: SheetChartRangeLike): this {
    this._addedRanges = [];
    return this.setSource(source);
  }

  setRange(rangeInput: SheetChartRangeLike): this {
    this._addedRanges = [];
    return this.setSource(rangeInput);
  }

  addRange(rangeInput: SheetChartRangeLike): this {
    const prevRanges = [...this._addedRanges];
    this.setSource(rangeInput);
    if (this._dataRange) {
      prevRanges.push(this._dataRange);
    }
    this._addedRanges = prevRanges;
    this._configSpec.ranges = [...prevRanges];
    if (prevRanges.length >= 2) {
      // First added range serves as category column/range, subsequent ranges as value range(s)
      const firstBody = prevRanges[0].includes('!')
        ? prevRanges[0].split('!').pop()!
        : prevRanges[0];
      const firstPrefix = prevRanges[0].includes('!')
        ? prevRanges[0].slice(0, prevRanges[0].indexOf('!') + 1)
        : '';
      const firstParsed = parseA1Range(firstBody);
      if (firstParsed) {
        const hasHdr =
          this._hasSeriesHeader !== false && firstParsed.endRow > firstParsed.startRow;
        const catStartRow = hasHdr ? firstParsed.startRow + 1 : firstParsed.startRow;
        this._categoryRange = `${firstPrefix}${cellCoordsToA1(catStartRow, firstParsed.startColumn)}:${cellCoordsToA1(firstParsed.endRow, firstParsed.endColumn)}`;
      }
      const lastRange = prevRanges[prevRanges.length - 1];
      const lastBody = lastRange.includes('!') ? lastRange.split('!').pop()! : lastRange;
      const lastPrefix = lastRange.includes('!')
        ? lastRange.slice(0, lastRange.indexOf('!') + 1)
        : '';
      const lastParsed = parseA1Range(lastBody);
      if (lastParsed) {
        const hasHdr = this._hasSeriesHeader !== false && lastParsed.endRow > lastParsed.startRow;
        const valStartRow = hasHdr ? lastParsed.startRow + 1 : lastParsed.startRow;
        this._valueRange = `${lastPrefix}${cellCoordsToA1(valStartRow, lastParsed.startColumn)}:${cellCoordsToA1(lastParsed.endRow, lastParsed.endColumn)}`;
      }
      this._dataRange = prevRanges[0];
    }
    return this;
  }

  setDataRange(rangeA1OrIRange: string | IRange): this {
    this._dataRange = formatRangeToA1(rangeA1OrIRange);
    return this;
  }

  setPosition(anchor: ChartAnchorSpec): this;
  setPosition(row: number, column: number, rowOffset?: number, columnOffset?: number): this;
  setPosition(
    anchorOrRow: ChartAnchorSpec | number,
    column?: number,
    rowOffset = 0,
    columnOffset = 0
  ): this {
    const resolvedAnchor: ChartAnchorSpec =
      typeof anchorOrRow === 'number'
        ? {
            row: Math.max(0, Math.floor(anchorOrRow)),
            column: Math.max(0, Math.floor(column ?? 0)),
            rowOffset,
            columnOffset,
          }
        : anchorOrRow;
    const pt = resolveAnchorToPositionPx(
      this._host?.getWorkbook(),
      this._sheetId,
      resolvedAnchor
    );
    this._left = pt.left;
    this._top = pt.top;
    this._configSpec.anchor = resolvedAnchor;
    return this;
  }

  setAbsolutePosition(x: number, y: number): this {
    this._left = x;
    this._top = y;
    return this;
  }

  setSize(width: number, height: number): this {
    this._width = Math.max(1, width);
    this._height = Math.max(1, height);
    return this;
  }

  setTitle(value: string | { text?: string; visible?: boolean; position?: string; alignment?: string }): this {
    if (typeof value === 'string') {
      this._title = value;
      this._configSpec.title = { text: value, visible: true };
    } else {
      if (value.visible === false || value.position === 'hide') {
        this._title = '';
      } else if (value.text !== undefined) {
        this._title = value.text;
      }
      this._configSpec.title = Tools.deepClone(value);
    }
    return this;
  }

  clearTitle(): this {
    this._title = '';
    delete this._configSpec.title;
    return this;
  }

  setSubtitle(value: string | { text?: string; visible?: boolean }): this {
    if (typeof value === 'string') {
      this._subtitle = value;
      this._configSpec.subtitle = { text: value, visible: true };
    } else {
      this._subtitle = value.visible === false ? undefined : value.text;
      this._configSpec.subtitle = Tools.deepClone(value);
    }
    return this;
  }

  clearSubtitle(): this {
    this._subtitle = undefined;
    delete this._configSpec.subtitle;
    return this;
  }

  setLegend(
    value:
      | boolean
      | {
          visible?: boolean;
          position?: SheetChartLegendPositionInput | string;
          selectMode?: string;
        }
  ): this {
    if (typeof value === 'boolean') {
      this._showLegend = value;
    } else {
      const pos = value.position;
      if (value.visible === false || pos === 'none' || pos === 'hide') {
        this._showLegend = false;
        this._legendPosition = 'none';
      } else {
        this._showLegend = true;
        if (pos) this._legendPosition = pos as SheetChartLegendPositionInput;
      }
      this._configSpec.legend = Tools.deepClone(value);
    }
    return this;
  }

  clearLegend(): this {
    this._showLegend = undefined;
    this._legendPosition = undefined;
    delete this._configSpec.legend;
    return this;
  }

  setPalette(colors: readonly string[]): this {
    this._palette = [...colors];
    return this;
  }

  clearPalette(): this {
    this._palette = undefined;
    return this;
  }

  setTheme(name: string): this {
    this._theme = name;
    return this;
  }

  clearTheme(): this {
    this._theme = undefined;
    return this;
  }

  setAppearance(value: Record<string, unknown>): this {
    this._appearance = { ...(this._appearance ?? {}), ...Tools.deepClone(value) };
    return this;
  }

  clearAppearance(target?: string): this {
    if (!target) {
      this._appearance = undefined;
    } else if (this._appearance) {
      delete this._appearance[target];
    }
    return this;
  }

  setAggregation(value: Record<string, unknown>): this {
    this._configSpec.aggregation = {
      ...(this._configSpec.aggregation ?? {}),
      ...Tools.deepClone(value),
    };
    return this;
  }

  clearAggregation(target?: string): this {
    if (!target) delete this._configSpec.aggregation;
    else if (this._configSpec.aggregation) delete this._configSpec.aggregation[target];
    return this;
  }

  setAutoGradientFill(value: boolean): this {
    this._configSpec.autoGradientFill = value;
    return this;
  }

  resetAutoGradientFill(): this {
    delete this._configSpec.autoGradientFill;
    return this;
  }

  setInvalidValueStrategy(value: string): this {
    this._configSpec.invalidValueStrategy = value;
    return this;
  }

  resetInvalidValueStrategy(): this {
    delete this._configSpec.invalidValueStrategy;
    return this;
  }

  setCategoryField(index: number): this {
    this._categoryFields = [Math.max(0, Math.floor(index))];
    return this;
  }

  clearCategoryField(): this {
    this._categoryFields = undefined;
    return this;
  }

  setCategoryFields(indexes: readonly number[]): this {
    this._categoryFields = indexes.map((i) => Math.max(0, Math.floor(i)));
    return this;
  }

  clearCategoryFields(): this {
    this._categoryFields = undefined;
    return this;
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    this._multiLevelCategoryAxis = enabled;
    return this;
  }

  setValueFields(indexes: readonly number[]): this {
    this._valueFields = indexes.map((i) => Math.max(0, Math.floor(i)));
    return this;
  }

  clearValueFields(): this {
    this._valueFields = undefined;
    return this;
  }

  setSeriesToCategory(mapping: Record<number, number[]>): this {
    if (!mapping || Object.keys(mapping).length === 0) {
      this._seriesToCategory = undefined;
    } else {
      this._seriesToCategory = Tools.deepClone(mapping);
    }
    return this;
  }

  setPlotVisibleOnly(visibleOnly: boolean): this {
    this._plotVisibleOnly = visibleOnly;
    return this;
  }

  setTrendline(
    selector: number | string | Record<string, unknown>,
    value: Record<string, any> | string
  ): this {
    this._configSpec.trendlines = this._configSpec.trendlines ?? {};
    const key = normalizeChartSeriesSelectorKey(selector);
    this._configSpec.trendlines[key] = Tools.deepClone(value);
    return this;
  }

  addTrendline(
    selector: number | string | Record<string, unknown>,
    value: Record<string, any> | string
  ): this {
    this._configSpec.trendlines = this._configSpec.trendlines ?? {};
    const key = normalizeChartSeriesSelectorKey(selector);
    const cur = this._configSpec.trendlines[key];
    const cloned = Tools.deepClone(value);
    if (cur === undefined) {
      this._configSpec.trendlines[key] = [cloned];
    } else if (Array.isArray(cur)) {
      cur.push(cloned);
    } else {
      this._configSpec.trendlines[key] = [cur, cloned];
    }
    return this;
  }

  getTrendlines(selector?: number | string | Record<string, unknown>): any {
    if (selector === undefined) {
      return Tools.deepClone(this._configSpec.trendlines ?? {});
    }
    const key = normalizeChartSeriesSelectorKey(selector);
    const cur = this._configSpec.trendlines?.[key];
    return cur !== undefined ? Tools.deepClone(cur) : undefined;
  }

  removeTrendline(
    selector: number | string | Record<string, unknown>,
    trendline?: unknown
  ): this {
    if (!this._configSpec.trendlines) return this;
    const key = normalizeChartSeriesSelectorKey(selector);
    const cur = this._configSpec.trendlines[key];
    if (cur === undefined) return this;

    if (trendline === undefined) {
      delete this._configSpec.trendlines[key];
    } else if (Array.isArray(cur)) {
      const next =
        typeof trendline === 'number'
          ? cur.filter((_, idx) => idx !== trendline)
          : cur.filter((item) => !matchesTrendlineSpec(item, trendline));
      if (next.length === 0) {
        delete this._configSpec.trendlines[key];
      } else {
        this._configSpec.trendlines[key] = next;
      }
    } else if (matchesTrendlineSpec(cur, trendline)) {
      delete this._configSpec.trendlines[key];
    }

    if (Object.keys(this._configSpec.trendlines).length === 0) {
      delete this._configSpec.trendlines;
    }
    return this;
  }

  clearTrendlines(selector?: number | string | Record<string, unknown>): this {
    if (selector === undefined) {
      delete this._configSpec.trendlines;
    } else if (this._configSpec.trendlines) {
      const key = normalizeChartSeriesSelectorKey(selector);
      delete this._configSpec.trendlines[key];
      if (Object.keys(this._configSpec.trendlines).length === 0) {
        delete this._configSpec.trendlines;
      }
    }
    return this;
  }

  build(): ISheetChartInfo {
    const wb = this._host?.getWorkbook();
    const resolvedSheetId =
      this._sheetId ?? wb?.getActiveSheet()?.getSheetId() ?? wb?.getSheets()[0]?.getSheetId() ?? '';
    const normType: SheetFloatingChartType = normalizeChartTypeString(String(this._rawType));

    const derived = deriveChartRangesFromSourceSpec({
      workbook: wb,
      fallbackSheetId: resolvedSheetId,
      sourceSheetId: this._sourceSheetId,
      dataRange: this._dataRange,
      orientation: this._orientation,
      hasSeriesHeader: this._hasSeriesHeader,
      categoryFields: this._categoryFields,
      valueFields: this._valueFields,
      multiLevelCategoryAxis: this._multiLevelCategoryAxis,
    });

    const categoryRange = this._categoryRange ?? derived.categoryRange;
    const valueRange = this._valueRange ?? derived.valueRange;
    const sourceSheetId = this._sourceSheetId ?? derived.sourceSheetId;
    const clonedConfig = Tools.deepClone(this._configSpec);

    let materializedSeries: Array<Record<string, any>> | undefined;
    const overrides = clonedConfig.seriesOverrides as Record<string, any> | undefined;
    const baseStyle = clonedConfig.allSeriesStyle as Record<string, any> | undefined;
    if (overrides || baseStyle) {
      const idxEntries: Array<[number, Record<string, any>]> = [];
      let maxIdx = baseStyle ? 0 : -1;
      for (const [k, v] of Object.entries(overrides ?? {})) {
        const m = /^(?:index:)?(\d+)$/.exec(k);
        if (m && v && typeof v === 'object') {
          const idx = Number.parseInt(m[1], 10);
          maxIdx = Math.max(maxIdx, idx);
          idxEntries.push([idx, v as Record<string, any>]);
        }
      }
      if (maxIdx >= 0) {
        materializedSeries = Array.from({ length: maxIdx + 1 }, () =>
          baseStyle ? Tools.deepClone(baseStyle) : {}
        );
        for (const [idx, overrideObj] of idxEntries) {
          const prev = materializedSeries[idx] ?? {};
          materializedSeries[idx] = {
            ...prev,
            ...Tools.deepClone(overrideObj),
            ...(prev.dataPoints || overrideObj.dataPoints
              ? {
                  dataPoints: {
                    ...(prev.dataPoints ?? {}),
                    ...(Tools.deepClone(overrideObj.dataPoints) ?? {}),
                  },
                }
              : {}),
          };
        }
      }
    }

    return {
      id: this._id || `chart_${generateRandomId(6)}`,
      sheetId: resolvedSheetId,
      ...(sourceSheetId ? { sourceSheetId } : {}),
      title: this._title,
      ...(this._subtitle !== undefined ? { subtitle: this._subtitle } : {}),
      type: this._rawType,
      chartType: normType,
      ...(this._dataRange ? { dataRange: this._dataRange } : {}),
      categoryRange,
      valueRange,
      ...(materializedSeries ? { series: materializedSeries as any } : {}),
      ...(this._orientation ? { seriesOrientation: this._orientation } : {}),
      ...(this._hasSeriesHeader !== undefined ? { hasSeriesHeader: this._hasSeriesHeader } : {}),
      left: this._left,
      top: this._top,
      width: this._width,
      height: this._height,
      ...(this._palette ? { palette: [...this._palette] } : {}),
      ...(this._theme ? { theme: this._theme } : {}),
      ...(this._showLegend !== undefined ? { showLegend: this._showLegend } : {}),
      ...(this._legendPosition ? { legendPosition: this._legendPosition } : {}),
      ...(this._appearance ? { appearance: Tools.deepClone(this._appearance) } : {}),
      ...(this._categoryFields ? { categoryFields: [...this._categoryFields] } : {}),
      ...(this._valueFields ? { valueFields: [...this._valueFields] } : {}),
      ...(this._multiLevelCategoryAxis !== undefined
        ? {
            multiLevelCategoryAxis: this._multiLevelCategoryAxis,
            multiLevelCategories: this._multiLevelCategoryAxis,
          }
        : {}),
      ...(this._seriesToCategory
        ? { seriesToCategory: Tools.deepClone(this._seriesToCategory) }
        : {}),
      ...(this._plotVisibleOnly !== undefined ? { plotVisibleOnly: this._plotVisibleOnly } : {}),
      ...(this._errorBars ? { errorBars: Tools.deepClone(this._errorBars) } : {}),
      ...(this._threeD ? { threeD: Tools.deepClone(this._threeD) } : {}),
      ...(this._radarShape ? { radarShape: this._radarShape } : {}),
      ...(this._radarFill !== undefined ? { radarFill: this._radarFill } : {}),
      ...(this._yAxisScale
        ? this._yAxisScale === 'log'
          ? {
              yAxisScale: 'log',
              valueAxisScale: 'log',
              logBase: this._logBase ?? 10,
              valueAxisLogBase: this._logBase ?? 10,
            }
          : {
              yAxisScale: 'linear',
              valueAxisScale: 'linear',
            }
        : {}),
      proSpec: clonedConfig,
      config: clonedConfig,
    };
  }
}

// ============================================================================
// 2. 28 Typed *ChartBuilder Subclasses
// ============================================================================

export class FAxisChartBuilder<TType extends string = ChartTypeString> extends FChartBuilderBase<TType> {
  private _applyAxisSpec(axisKey: 'x' | 'y' | 'rightY', value: Record<string, any>): this {
    this._configSpec.axes = this._configSpec.axes ?? {};
    this._configSpec.axes[axisKey] = {
      ...(this._configSpec.axes[axisKey] ?? {}),
      ...Tools.deepClone(value),
    };
    if (value.scaleType === 'log') {
      this._yAxisScale = 'log';
      const base = Number(value.logBase);
      this._logBase = Number.isFinite(base) ? Math.min(1000, Math.max(2, base)) : 10;
    } else if (value.scaleType === 'linear') {
      this._yAxisScale = 'linear';
      this._logBase = undefined;
    }
    return this;
  }

  private _clearAxisSpec(axisKey: 'x' | 'y' | 'rightY', target?: string): this {
    if (!this._configSpec.axes?.[axisKey]) return this;
    if (!target) delete this._configSpec.axes[axisKey];
    else delete this._configSpec.axes[axisKey][target];
    return this;
  }

  setXAxis(value: Record<string, any>): this {
    return this._applyAxisSpec('x', value);
  }

  clearXAxis(target?: string): this {
    return this._clearAxisSpec('x', target);
  }

  setXAxisTitle(value: string): this {
    return this._applyAxisSpec('x', { title: value });
  }

  clearXAxisTitle(): this {
    return this._clearAxisSpec('x', 'title');
  }

  setYAxis(value: Record<string, any>): this {
    return this._applyAxisSpec('y', value);
  }

  clearYAxis(target?: string): this {
    return this._clearAxisSpec('y', target);
  }

  setYAxisTitle(value: string): this {
    return this._applyAxisSpec('y', { title: value });
  }

  clearYAxisTitle(): this {
    return this._clearAxisSpec('y', 'title');
  }

  setRightYAxis(value: Record<string, any>): this {
    return this._applyAxisSpec('rightY', value);
  }

  clearRightYAxis(target?: string): this {
    return this._clearAxisSpec('rightY', target);
  }

  setRightYAxisTitle(value: string): this {
    return this._applyAxisSpec('rightY', { title: value });
  }

  clearRightYAxisTitle(): this {
    return this._clearAxisSpec('rightY', 'title');
  }

  setMarkLines(lines: readonly Record<string, unknown>[]): this {
    this._configSpec.markLines = Tools.deepClone(lines);
    return this;
  }

  clearMarkLines(): this {
    delete this._configSpec.markLines;
    return this;
  }

  setUseDateAxis(value: boolean): this {
    this._configSpec.useDateAxis = value;
    return this;
  }

  resetUseDateAxis(): this {
    delete this._configSpec.useDateAxis;
    return this;
  }
}

export class FCartesianChartBuilder<TType extends string = ChartTypeString> extends FAxisChartBuilder<TType> {
  setAllSeriesStyle(style: IAxisThreeDSeriesStyleOptions): this {
    const prev = (this._configSpec.allSeriesStyle ?? {}) as IAxisThreeDSeriesStyleOptions;
    const cloned = Tools.deepClone(style);
    this._configSpec.allSeriesStyle = {
      ...prev,
      ...cloned,
      ...(prev.dataPoints || cloned.dataPoints
        ? {
            dataPoints: {
              ...(prev.dataPoints ?? {}),
              ...(cloned.dataPoints ?? {}),
            },
          }
        : {}),
    };
    return this;
  }

  clearAllSeriesStyle(target?: string): this {
    if (!target) delete this._configSpec.allSeriesStyle;
    else if (this._configSpec.allSeriesStyle) delete this._configSpec.allSeriesStyle[target];
    return this;
  }

  setSeries(
    selector: number | string | Record<string, unknown>,
    patch: IAxisThreeDSeriesStyleOptions
  ): this {
    this._configSpec.seriesOverrides = this._configSpec.seriesOverrides ?? {};
    const key = normalizeChartSeriesSelectorKey(selector);
    const prev = (this._configSpec.seriesOverrides[key] ?? {}) as IAxisThreeDSeriesStyleOptions;
    const cloned = Tools.deepClone(patch);
    this._configSpec.seriesOverrides[key] = {
      ...prev,
      ...cloned,
      ...(prev.dataPoints || cloned.dataPoints
        ? {
            dataPoints: {
              ...(prev.dataPoints ?? {}),
              ...(cloned.dataPoints ?? {}),
            },
          }
        : {}),
    };
    return this;
  }

  setSeriesStyle(style: IAxisThreeDSeriesStyleOptions): this;
  setSeriesStyle(
    selector: number | string | Record<string, unknown>,
    style: IAxisThreeDSeriesStyleOptions
  ): this;
  setSeriesStyle(
    selectorOrStyle: number | string | Record<string, unknown> | IAxisThreeDSeriesStyleOptions,
    maybeStyle?: IAxisThreeDSeriesStyleOptions
  ): this {
    if (maybeStyle === undefined) {
      if (selectorOrStyle && typeof selectorOrStyle === 'object') {
        return this.setAllSeriesStyle(selectorOrStyle as IAxisThreeDSeriesStyleOptions);
      }
      return this;
    }
    return this.setSeries(
      selectorOrStyle as number | string | Record<string, unknown>,
      maybeStyle
    );
  }

  getSeriesStyle(
    selector?: number | string | Record<string, unknown>
  ): IAxisThreeDSeriesStyleOptions | undefined {
    if (selector === undefined) {
      return this._configSpec.allSeriesStyle
        ? Tools.deepClone(this._configSpec.allSeriesStyle)
        : undefined;
    }
    const key = normalizeChartSeriesSelectorKey(selector);
    const hit = this._configSpec.seriesOverrides?.[key];
    return hit ? Tools.deepClone(hit) : undefined;
  }

  clearSeriesStyle(
    selector?: number | string | Record<string, unknown>,
    target?: string
  ): this {
    if (selector === undefined) {
      return this.clearAllSeriesStyle(target);
    }
    return this.clearSeries(selector as number | Record<string, unknown>, target);
  }

  clearSeries(selector: number | string | Record<string, unknown>, target?: string): this {
    const key = normalizeChartSeriesSelectorKey(selector);
    if (!this._configSpec.seriesOverrides?.[key]) return this;
    if (!target) delete this._configSpec.seriesOverrides[key];
    else delete this._configSpec.seriesOverrides[key][target];
    return this;
  }

  clearAllSeriesOverrides(): this {
    delete this._configSpec.seriesOverrides;
    return this;
  }

  setAxisPointer(value: Record<string, unknown>): this {
    this._configSpec.axisPointer = {
      ...(this._configSpec.axisPointer ?? {}),
      ...Tools.deepClone(value),
    };
    return this;
  }

  clearAxisPointer(target?: string): this {
    if (!target) delete this._configSpec.axisPointer;
    else if (this._configSpec.axisPointer) delete this._configSpec.axisPointer[target];
    return this;
  }

  setBar(value: Record<string, unknown>): this {
    this._configSpec.bar = Tools.deepClone(value);
    return this;
  }

  clearBar(): this {
    delete this._configSpec.bar;
    return this;
  }

  setErrorBars(errorBars: readonly ISheetChartErrorBarConfig[]): this {
    this._errorBars = Tools.deepClone(errorBars) as ISheetChartErrorBarConfig[];
    return this;
  }

  clearErrorBars(): this {
    this._errorBars = undefined;
    return this;
  }
}

export class FAreaChartBuilder extends FCartesianChartBuilder {
  setAreaLineStyle(value: string): this {
    this._configSpec.areaLineStyle = value;
    return this;
  }
  clearAreaLineStyle(): this {
    delete this._configSpec.areaLineStyle;
    return this;
  }
}

export class FLineChartBuilder extends FCartesianChartBuilder {
  setLineStyle(value: Record<string, unknown>): this {
    this._configSpec.lineStyle = Tools.deepClone(value);
    return this;
  }
  clearLineStyle(): this {
    delete this._configSpec.lineStyle;
    return this;
  }
}

export class FPieChartBuilder extends FChartBuilderBase {
  setDoughnutHole(value: number): this { this._configSpec.doughnutHole = value; return this; }
  clearDoughnutHole(): this { delete this._configSpec.doughnutHole; return this; }
  setExplosion(value: number): this { this._configSpec.explosion = value; return this; }
  resetExplosion(): this { delete this._configSpec.explosion; return this; }
  setHalfPie(value: boolean): this { this._configSpec.halfPie = value; return this; }
  resetHalfPie(): this { delete this._configSpec.halfPie; return this; }
  setRosePie(value: boolean): this { this._configSpec.rosePie = value; return this; }
  resetRosePie(): this { delete this._configSpec.rosePie; return this; }
  setLabelLineVisible(value: boolean): this { this._configSpec.labelLineVisible = value; return this; }
  resetLabelLineVisible(): this { delete this._configSpec.labelLineVisible; return this; }
  setPaddingAngleEnabled(value: boolean): this { this._configSpec.paddingAngleEnabled = value; return this; }
  resetPaddingAngleEnabled(): this { delete this._configSpec.paddingAngleEnabled; return this; }
  setValueScale(value: number): this { this._configSpec.valueScale = value; return this; }
  resetValueScale(): this { delete this._configSpec.valueScale; return this; }
  setPieComposite(value: Record<string, unknown>): this { this._configSpec.pieComposite = Tools.deepClone(value); return this; }
  clearPieComposite(): this { delete this._configSpec.pieComposite; return this; }
  setPieLabel(value: Record<string, unknown>): this { this._configSpec.pieLabel = Tools.deepClone(value); return this; }
  clearPieLabel(): this { delete this._configSpec.pieLabel; return this; }
  setSliceBorderColor(value: string): this { this._configSpec.sliceBorderColor = value; return this; }
  clearSliceBorderColor(): this { delete this._configSpec.sliceBorderColor; return this; }
  setSliceStyle(index: number, value: Record<string, unknown>): this {
    this._configSpec.sliceStyles = this._configSpec.sliceStyles ?? {};
    this._configSpec.sliceStyles[index] = Tools.deepClone(value);
    return this;
  }
  clearSliceStyle(index: number): this {
    if (this._configSpec.sliceStyles) delete this._configSpec.sliceStyles[index];
    return this;
  }
}

export class FBubbleChartBuilder extends FCartesianChartBuilder {
  setBubbleMapping(value: Record<string, unknown>): this {
    this._configSpec.bubbleMapping = Tools.deepClone(value);
    return this;
  }
  clearBubbleMapping(): this {
    delete this._configSpec.bubbleMapping;
    return this;
  }
}

export class FScatterChartBuilder extends FCartesianChartBuilder {}

export class FRadarChartBuilder extends FChartBuilderBase {
  setShape(value: ChartRadarShape | 'polygon' | 'circle'): this {
    this._radarShape = value === 'circle' ? 'circle' : 'polygon';
    return this;
  }
  resetShape(): this {
    this._radarShape = undefined;
    return this;
  }
  setFill(value: boolean): this {
    this._radarFill = value;
    return this;
  }
  resetFill(): this {
    this._radarFill = undefined;
    return this;
  }
  setRadarAxisLabel(value: Record<string, unknown>): this {
    this._configSpec.radarAxisLabel = Tools.deepClone(value);
    return this;
  }
  resetRadarAxisLabel(): this {
    delete this._configSpec.radarAxisLabel;
    return this;
  }
}

export class FCombinationChartBuilder extends FCartesianChartBuilder {
  setSeriesAxis(selector: number | Record<string, unknown>, value: string): this {
    this._configSpec.seriesAxes = this._configSpec.seriesAxes ?? {};
    this._configSpec.seriesAxes[String(selector)] = value;
    return this;
  }
  resetSeriesAxis(selector: number | Record<string, unknown>): this {
    if (this._configSpec.seriesAxes) delete this._configSpec.seriesAxes[String(selector)];
    return this;
  }
  setSeriesType(selector: number | Record<string, unknown>, value: string): this {
    this._configSpec.seriesTypes = this._configSpec.seriesTypes ?? {};
    this._configSpec.seriesTypes[String(selector)] = value;
    return this;
  }
  resetSeriesType(selector: number | Record<string, unknown>): this {
    if (this._configSpec.seriesTypes) delete this._configSpec.seriesTypes[String(selector)];
    return this;
  }
}

export class FHistogramChartBuilder extends FCartesianChartBuilder {
  setHistogramField(index: number): this { this._configSpec.histogramField = index; return this; }
  clearHistogramField(): this { delete this._configSpec.histogramField; return this; }
  setBinCount(count: number): this { this._configSpec.binCount = count; return this; }
  setBinWidth(width: number): this { this._configSpec.binWidth = width; return this; }
  resetBinning(): this { delete this._configSpec.binCount; delete this._configSpec.binWidth; return this; }
  setBinGap(value: number): this { this._configSpec.binGap = value; return this; }
  resetBinGap(): this { delete this._configSpec.binGap; return this; }
  setOverflowThreshold(value: number): this { this._configSpec.overflowThreshold = value; return this; }
  clearOverflowThreshold(): this { delete this._configSpec.overflowThreshold; return this; }
  setUnderflowThreshold(value: number): this { this._configSpec.underflowThreshold = value; return this; }
  clearUnderflowThreshold(): this { delete this._configSpec.underflowThreshold; return this; }
}

export class FBoxplotChartBuilder extends FCartesianChartBuilder {}

export class FParetoChartBuilder extends FCartesianChartBuilder {
  setBarStyle(value: Record<string, unknown>): this { this._configSpec.paretoBarStyle = Tools.deepClone(value); return this; }
  clearBarStyle(): this { delete this._configSpec.paretoBarStyle; return this; }
  setCumulativeLineStyle(value: Record<string, unknown>): this { this._configSpec.cumulativeLineStyle = Tools.deepClone(value); return this; }
  clearCumulativeLineStyle(): this { delete this._configSpec.cumulativeLineStyle; return this; }
  setIncludeZeroValues(value: boolean): this { this._configSpec.includeZeroValues = value; return this; }
  resetIncludeZeroValues(): this { delete this._configSpec.includeZeroValues; return this; }
}

export class FCandlestickChartBuilder extends FAxisChartBuilder {
  setCandlestickFields(fields: Record<string, unknown>): this { this._configSpec.candlestickFields = Tools.deepClone(fields); return this; }
  clearCandlestickFields(): this { delete this._configSpec.candlestickFields; return this; }
  setCandleWidth(width: number): this { this._configSpec.candleWidth = width; return this; }
  resetCandleWidth(): this { delete this._configSpec.candleWidth; return this; }
  setRisingStyle(style: Record<string, unknown>): this { this._configSpec.risingStyle = Tools.deepClone(style); return this; }
  clearRisingStyle(): this { delete this._configSpec.risingStyle; return this; }
  setFallingStyle(style: Record<string, unknown>): this { this._configSpec.fallingStyle = Tools.deepClone(style); return this; }
  clearFallingStyle(): this { delete this._configSpec.fallingStyle; return this; }
  setDojiStyle(style: Record<string, unknown>): this { this._configSpec.dojiStyle = Tools.deepClone(style); return this; }
  clearDojiStyle(): this { delete this._configSpec.dojiStyle; return this; }
  setCloseMarkerStyle(style: Record<string, unknown>): this { this._configSpec.closeMarkerStyle = Tools.deepClone(style); return this; }
  clearCloseMarkerStyle(): this { delete this._configSpec.closeMarkerStyle; return this; }
  setHighLowLineStyle(style: Record<string, unknown>): this { this._configSpec.highLowLineStyle = Tools.deepClone(style); return this; }
  clearHighLowLineStyle(): this { delete this._configSpec.highLowLineStyle; return this; }
}

export class FTreemapChartBuilder extends FChartBuilderBase {
  setHierarchyFields(indexes: readonly number[]): this { return this.setCategoryFields(indexes); }
  setValueField(index: number): this { return this.setValueFields([index]); }
  setParentLabelLayout(layout: string): this { this._configSpec.parentLabelLayout = layout; return this; }
  resetParentLabelLayout(): this { delete this._configSpec.parentLabelLayout; return this; }
  setTreemapLabel(label: Record<string, unknown>): this { this._configSpec.treemapLabel = Tools.deepClone(label); return this; }
  resetTreemapLabel(): this { delete this._configSpec.treemapLabel; return this; }
}

export class FSunburstChartBuilder extends FChartBuilderBase {
  setHierarchyFields(indexes: readonly number[]): this { return this.setCategoryFields(indexes); }
  setValueField(index: number): this { return this.setValueFields([index]); }
  setCenterLabel(centerLabel: Record<string, unknown>): this { this._configSpec.centerLabel = Tools.deepClone(centerLabel); return this; }
  resetCenterLabel(): this { delete this._configSpec.centerLabel; return this; }
  setSunburstLabel(label: Record<string, unknown>): this { this._configSpec.sunburstLabel = Tools.deepClone(label); return this; }
  resetSunburstLabel(): this { delete this._configSpec.sunburstLabel; return this; }
}

export class FFunnelChartBuilder extends FChartBuilderBase {
  setGap(value: number): this { this._configSpec.funnelGap = value; return this; }
  resetGap(): this { delete this._configSpec.funnelGap; return this; }
  setUseAbsoluteValue(value: boolean): this { this._configSpec.useAbsoluteValue = value; return this; }
  resetUseAbsoluteValue(): this { delete this._configSpec.useAbsoluteValue; return this; }
}

export class FWaterfallChartBuilder extends FCartesianChartBuilder {
  setConnector(value: boolean | Record<string, unknown>): this { this._configSpec.connector = Tools.deepClone(value); return this; }
  clearConnector(): this { delete this._configSpec.connector; return this; }
  setPointRoles(roles: readonly Record<string, unknown>[]): this { this._configSpec.pointRoles = Tools.deepClone(roles); return this; }
  setStackType(value: string): this { this._configSpec.stackType = value; return this; }
  resetStackType(): this { delete this._configSpec.stackType; return this; }
  setUseSubtotal(value: boolean): this { this._configSpec.useSubtotal = value; return this; }
  resetUseSubtotal(): this { delete this._configSpec.useSubtotal; return this; }

  private _setRoleStyle(
    chartKey: 'positiveStyle' | 'negativeStyle' | 'subtotalStyle',
    mapKey: 'positiveStylesBySeries' | 'negativeStylesBySeries' | 'subtotalStylesBySeries',
    selectorOrValue: unknown,
    maybeValue?: Record<string, unknown>
  ): this {
    if (maybeValue === undefined) {
      if (selectorOrValue && typeof selectorOrValue === 'object') {
        this._configSpec[chartKey] = Tools.deepClone(selectorOrValue as Record<string, unknown>);
      }
      return this;
    }
    if (selectorOrValue === undefined || selectorOrValue === null) {
      this._configSpec[chartKey] = Tools.deepClone(maybeValue);
      return this;
    }
    const key = normalizeChartSeriesSelectorKey(selectorOrValue);
    this._configSpec[mapKey] = this._configSpec[mapKey] ?? {};
    this._configSpec[mapKey][key] = Tools.deepClone(maybeValue);
    return this;
  }

  private _getRoleStyle(
    chartKey: 'positiveStyle' | 'negativeStyle' | 'subtotalStyle',
    mapKey: 'positiveStylesBySeries' | 'negativeStylesBySeries' | 'subtotalStylesBySeries',
    selector?: unknown
  ): Record<string, unknown> | undefined {
    if (selector !== undefined && selector !== null) {
      const key = normalizeChartSeriesSelectorKey(selector);
      const hit = this._configSpec[mapKey]?.[key];
      if (hit !== undefined) {
        return Tools.deepClone(hit);
      }
    }
    return this._configSpec[chartKey] ? Tools.deepClone(this._configSpec[chartKey]) : undefined;
  }

  private _clearRoleStyle(
    chartKey: 'positiveStyle' | 'negativeStyle' | 'subtotalStyle',
    mapKey: 'positiveStylesBySeries' | 'negativeStylesBySeries' | 'subtotalStylesBySeries',
    selector?: unknown
  ): this {
    if (selector === undefined || selector === null) {
      delete this._configSpec[chartKey];
      delete this._configSpec[mapKey];
      return this;
    }
    if (this._configSpec[mapKey]) {
      const key = normalizeChartSeriesSelectorKey(selector);
      delete this._configSpec[mapKey][key];
      if (Object.keys(this._configSpec[mapKey]).length === 0) {
        delete this._configSpec[mapKey];
      }
    }
    return this;
  }

  setPositiveStyle(
    selectorOrValue: unknown,
    value?: Record<string, unknown>
  ): this {
    return this._setRoleStyle('positiveStyle', 'positiveStylesBySeries', selectorOrValue, value);
  }

  getPositiveStyle(selector?: unknown): Record<string, unknown> | undefined {
    return this._getRoleStyle('positiveStyle', 'positiveStylesBySeries', selector);
  }

  clearPositiveStyle(selector?: unknown): this {
    return this._clearRoleStyle('positiveStyle', 'positiveStylesBySeries', selector);
  }

  setNegativeStyle(
    selectorOrValue: unknown,
    value?: Record<string, unknown>
  ): this {
    return this._setRoleStyle('negativeStyle', 'negativeStylesBySeries', selectorOrValue, value);
  }

  getNegativeStyle(selector?: unknown): Record<string, unknown> | undefined {
    return this._getRoleStyle('negativeStyle', 'negativeStylesBySeries', selector);
  }

  clearNegativeStyle(selector?: unknown): this {
    return this._clearRoleStyle('negativeStyle', 'negativeStylesBySeries', selector);
  }

  setSubtotalStyle(
    selectorOrValue: unknown,
    value?: Record<string, unknown>
  ): this {
    return this._setRoleStyle('subtotalStyle', 'subtotalStylesBySeries', selectorOrValue, value);
  }

  getSubtotalStyle(selector?: unknown): Record<string, unknown> | undefined {
    return this._getRoleStyle('subtotalStyle', 'subtotalStylesBySeries', selector);
  }

  clearSubtotalStyle(selector?: unknown): this {
    return this._clearRoleStyle('subtotalStyle', 'subtotalStylesBySeries', selector);
  }
}

export class FRelationChartBuilder extends FChartBuilderBase {
  setLayout(value: string): this { this._configSpec.layout = value; return this; }
  resetLayout(): this { delete this._configSpec.layout; return this; }
  setForce(value: Record<string, unknown>): this { this._configSpec.force = Tools.deepClone(value); return this; }
  clearForce(): this { delete this._configSpec.force; return this; }
  setNodeShape(value: string): this { this._configSpec.nodeShape = value; return this; }
  resetNodeShape(): this { delete this._configSpec.nodeShape; return this; }
  setCircularLabelRotation(value: boolean): this { this._configSpec.circularLabelRotation = value; return this; }
  resetCircularLabelRotation(): this { delete this._configSpec.circularLabelRotation; return this; }
  setEmphasisEnabled(value: boolean): this { this._configSpec.emphasisEnabled = value; return this; }
  resetEmphasisEnabled(): this { delete this._configSpec.emphasisEnabled; return this; }
  setUseValueAsSymbolSize(value: boolean): this { this._configSpec.useValueAsSymbolSize = value; return this; }
  resetUseValueAsSymbolSize(): this { delete this._configSpec.useValueAsSymbolSize; return this; }
}

export class FChordChartBuilder extends FChartBuilderBase {
  setChordMapping(value: Record<string, unknown>): this { this._configSpec.chordMapping = Tools.deepClone(value); return this; }
  setChordNode(value: Record<string, unknown>): this { this._configSpec.chordNode = Tools.deepClone(value); return this; }
  resetChordNode(): this { delete this._configSpec.chordNode; return this; }
  setChordRibbon(value: Record<string, unknown>): this { this._configSpec.chordRibbon = Tools.deepClone(value); return this; }
  resetChordRibbon(): this { delete this._configSpec.chordRibbon; return this; }
  setChordLabel(value: Record<string, unknown>): this { this._configSpec.chordLabel = Tools.deepClone(value); return this; }
  resetChordLabel(): this { delete this._configSpec.chordLabel; return this; }
  setChordEmphasis(value: Record<string, unknown>): this { this._configSpec.chordEmphasis = Tools.deepClone(value); return this; }
  resetChordEmphasis(): this { delete this._configSpec.chordEmphasis; return this; }
  setChordLayout(value: Record<string, unknown>): this { this._configSpec.chordLayout = Tools.deepClone(value); return this; }
  resetChordLayout(): this { delete this._configSpec.chordLayout; return this; }
}

export class FHeatmapChartBuilder extends FAxisChartBuilder {
  setVisualMapType(value: string): this { this._configSpec.visualMapType = value; return this; }
  resetVisualMapType(): this { delete this._configSpec.visualMapType; return this; }
  setValueRange(min: number, max: number): this { this._configSpec.heatmapValueRange = { min, max }; return this; }
  clearValueRange(): this { delete this._configSpec.heatmapValueRange; return this; }
  setValueUnit(value: string): this { this._configSpec.valueUnit = value; return this; }
  clearValueUnit(): this { delete this._configSpec.valueUnit; return this; }
  setCellLabel(value: Record<string, unknown>): this { this._configSpec.cellLabel = Tools.deepClone(value); return this; }
  clearCellLabel(): this { delete this._configSpec.cellLabel; return this; }
}

export class FWordCloudChartBuilder extends FChartBuilderBase {
  setShape(value: string): this { this._configSpec.wordCloudShape = value; return this; }
  resetShape(): this { delete this._configSpec.wordCloudShape; return this; }
  setMaskImage(resourceId: string): this { this._configSpec.maskImage = resourceId; return this; }
  clearMaskImage(): this { delete this._configSpec.maskImage; return this; }
  setRepeat(value: boolean): this { this._configSpec.repeat = value; return this; }
  resetRepeat(): this { delete this._configSpec.repeat; return this; }
}

export class FGaugeChartBuilder extends FChartBuilderBase {
  setGaugeValueField(index: number): this { return this.setValueFields([index]); }
  setGaugeMode(value: string): this { this._configSpec.gaugeMode = value; return this; }
  resetGaugeMode(): this { delete this._configSpec.gaugeMode; return this; }
  setGaugeAngles(value: Record<string, unknown>): this { this._configSpec.gaugeAngles = Tools.deepClone(value); return this; }
  resetGaugeAngles(): this { delete this._configSpec.gaugeAngles; return this; }
  setGaugeScale(value: Record<string, unknown>): this { this._configSpec.gaugeScale = Tools.deepClone(value); return this; }
  resetGaugeScale(): this { delete this._configSpec.gaugeScale; return this; }
  setGaugeRanges(value: readonly Record<string, unknown>[]): this { this._configSpec.gaugeRanges = Tools.deepClone(value); return this; }
  resetGaugeRanges(): this { delete this._configSpec.gaugeRanges; return this; }
  setGaugePointer(value: Record<string, unknown>): this { this._configSpec.gaugePointer = Tools.deepClone(value); return this; }
  resetGaugePointer(): this { delete this._configSpec.gaugePointer; return this; }
  setGaugeProgress(value: Record<string, unknown>): this { this._configSpec.gaugeProgress = Tools.deepClone(value); return this; }
  resetGaugeProgress(): this { delete this._configSpec.gaugeProgress; return this; }
  setGaugeAnchor(value: Record<string, unknown>): this { this._configSpec.gaugeAnchor = Tools.deepClone(value); return this; }
  resetGaugeAnchor(): this { delete this._configSpec.gaugeAnchor; return this; }
  setGaugeAxisLine(value: Record<string, unknown>): this { this._configSpec.gaugeAxisLine = Tools.deepClone(value); return this; }
  resetGaugeAxisLine(): this { delete this._configSpec.gaugeAxisLine; return this; }
  setGaugeAxisTick(value: Record<string, unknown>): this { this._configSpec.gaugeAxisTick = Tools.deepClone(value); return this; }
  resetGaugeAxisTick(): this { delete this._configSpec.gaugeAxisTick; return this; }
  setGaugeSplitLine(value: Record<string, unknown>): this { this._configSpec.gaugeSplitLine = Tools.deepClone(value); return this; }
  resetGaugeSplitLine(): this { delete this._configSpec.gaugeSplitLine; return this; }
  setGaugeAxisLabel(value: Record<string, unknown>): this { this._configSpec.gaugeAxisLabel = Tools.deepClone(value); return this; }
  resetGaugeAxisLabel(): this { delete this._configSpec.gaugeAxisLabel; return this; }
  setGaugeTitle(value: Record<string, unknown>): this { this._configSpec.gaugeTitle = Tools.deepClone(value); return this; }
  resetGaugeTitle(): this { delete this._configSpec.gaugeTitle; return this; }
  setGaugeDetail(value: Record<string, unknown>): this { this._configSpec.gaugeDetail = Tools.deepClone(value); return this; }
  resetGaugeDetail(): this { delete this._configSpec.gaugeDetail; return this; }
  setGaugeTicks(value: Record<string, unknown>): this { this._configSpec.gaugeTicks = Tools.deepClone(value); return this; }
}

export class FThreeDChartBuilder<TType extends string = ChartTypeString> extends FChartBuilderBase<TType> {
  setThreeD(value: Record<string, any>): this {
    const view = value?.view ?? value ?? {};
    this._threeD = {
      ...(typeof view.rotX === 'number' ? { rotX: view.rotX } : {}),
      ...(typeof view.rotY === 'number' ? { rotY: view.rotY } : {}),
      ...(typeof view.perspective === 'number' ? { perspective: view.perspective } : {}),
      ...(typeof value?.gapDepth === 'number' ? { gapDepth: value.gapDepth } : {}),
    };
    this._configSpec.threeD = Tools.deepClone(value);
    return this;
  }

  clearThreeD(): this {
    this._threeD = undefined;
    delete this._configSpec.threeD;
    return this;
  }
}

export class FAxisThreeDChartBuilder<TType extends string = ChartTypeString> extends FThreeDChartBuilder<TType> {
  constructor(
    type: TType,
    host?: IFSheetChartBuilderHost,
    defaultSheetId?: string,
    initialInfo?: IAxisThreeDChartBuilderOptions,
    options?: IAxisThreeDChartBuilderOptions
  ) {
    super(type, host, defaultSheetId, initialInfo);
    const mergedOpts: IAxisThreeDChartBuilderOptions | undefined =
      options ?? initialInfo;
    if (mergedOpts?.seriesStyle) {
      this.setAllSeriesStyle(mergedOpts.seriesStyle);
    }
    if (mergedOpts?.dataPoints) {
      this.setAllSeriesStyle({ dataPoints: Tools.deepClone(mergedOpts.dataPoints) });
    }
    if ((mergedOpts as Record<string, any> | undefined)?.seriesStyles) {
      const map = (mergedOpts as Record<string, any>).seriesStyles as Record<
        string,
        IAxisThreeDSeriesStyleOptions
      >;
      for (const [k, v] of Object.entries(map)) {
        if (v) this.setSeries(k, v);
      }
    }
  }

  setXAxis(value: Record<string, unknown>): this {
    this._configSpec.axes = this._configSpec.axes ?? {};
    this._configSpec.axes.x = Tools.deepClone(value);
    return this;
  }
  clearXAxis(target?: string): this {
    if (!target) delete this._configSpec.axes?.x;
    else if (this._configSpec.axes?.x) delete this._configSpec.axes.x[target];
    return this;
  }
  setYAxis(value: Record<string, unknown>): this {
    this._configSpec.axes = this._configSpec.axes ?? {};
    this._configSpec.axes.y = Tools.deepClone(value);
    return this;
  }
  clearYAxis(target?: string): this {
    if (!target) delete this._configSpec.axes?.y;
    else if (this._configSpec.axes?.y) delete this._configSpec.axes.y[target];
    return this;
  }
  setDepthAxis(value: Record<string, unknown>): this {
    this._configSpec.depthAxis = Tools.deepClone(value);
    return this;
  }
  clearDepthAxis(): this {
    delete this._configSpec.depthAxis;
    return this;
  }
  setAllSeriesStyle(value: IAxisThreeDSeriesStyleOptions): this {
    const prev = (this._configSpec.allSeriesStyle ?? {}) as IAxisThreeDSeriesStyleOptions;
    const cloned = Tools.deepClone(value);
    this._configSpec.allSeriesStyle = {
      ...prev,
      ...cloned,
      ...(prev.dataPoints || cloned.dataPoints
        ? {
            dataPoints: {
              ...(prev.dataPoints ?? {}),
              ...(cloned.dataPoints ?? {}),
            },
          }
        : {}),
    };
    return this;
  }
  clearAllSeriesStyle(target?: string): this {
    if (!target) delete this._configSpec.allSeriesStyle;
    else if (this._configSpec.allSeriesStyle) delete this._configSpec.allSeriesStyle[target];
    return this;
  }
  setSeries(
    selector: number | string | Record<string, unknown>,
    value: IAxisThreeDSeriesStyleOptions
  ): this {
    this._configSpec.seriesOverrides = this._configSpec.seriesOverrides ?? {};
    const key = normalizeChartSeriesSelectorKey(selector);
    const prev = (this._configSpec.seriesOverrides[key] ?? {}) as IAxisThreeDSeriesStyleOptions;
    const cloned = Tools.deepClone(value);
    this._configSpec.seriesOverrides[key] = {
      ...prev,
      ...cloned,
      ...(prev.dataPoints || cloned.dataPoints
        ? {
            dataPoints: {
              ...(prev.dataPoints ?? {}),
              ...(cloned.dataPoints ?? {}),
            },
          }
        : {}),
    };
    return this;
  }
  setSeriesStyle(style: IAxisThreeDSeriesStyleOptions): this;
  setSeriesStyle(
    selector: number | string | Record<string, unknown>,
    style: IAxisThreeDSeriesStyleOptions
  ): this;
  setSeriesStyle(
    selectorOrStyle: number | string | Record<string, unknown> | IAxisThreeDSeriesStyleOptions,
    maybeStyle?: IAxisThreeDSeriesStyleOptions
  ): this {
    if (maybeStyle === undefined) {
      if (selectorOrStyle && typeof selectorOrStyle === 'object') {
        return this.setAllSeriesStyle(selectorOrStyle as IAxisThreeDSeriesStyleOptions);
      }
      return this;
    }
    return this.setSeries(
      selectorOrStyle as number | string | Record<string, unknown>,
      maybeStyle
    );
  }
  getSeriesStyle(
    selector?: number | string | Record<string, unknown>
  ): IAxisThreeDSeriesStyleOptions | undefined {
    if (selector === undefined) {
      return this._configSpec.allSeriesStyle
        ? Tools.deepClone(this._configSpec.allSeriesStyle)
        : undefined;
    }
    const key = normalizeChartSeriesSelectorKey(selector);
    const hit = this._configSpec.seriesOverrides?.[key];
    return hit ? Tools.deepClone(hit) : undefined;
  }
  clearSeriesStyle(
    selector?: number | string | Record<string, unknown>,
    target?: string
  ): this {
    if (selector === undefined) {
      return this.clearAllSeriesStyle(target);
    }
    return this.clearSeries(selector, target);
  }
  clearSeries(selector: number | string | Record<string, unknown>, target?: string): this {
    const key = normalizeChartSeriesSelectorKey(selector);
    if (!this._configSpec.seriesOverrides?.[key]) return this;
    if (!target) delete this._configSpec.seriesOverrides[key];
    else delete this._configSpec.seriesOverrides[key][target];
    return this;
  }
  clearAllSeriesOverrides(): this {
    delete this._configSpec.seriesOverrides;
    return this;
  }
}

export class FColumnThreeDChartBuilder extends FAxisThreeDChartBuilder {
  setBar(value: Record<string, unknown>): this { this._configSpec.bar = Tools.deepClone(value); return this; }
  clearBar(): this { delete this._configSpec.bar; return this; }
}

export class FLineThreeDChartBuilder extends FAxisThreeDChartBuilder {
  setLineStyle(value: Record<string, unknown>): this { this._configSpec.lineStyle = Tools.deepClone(value); return this; }
  clearLineStyle(): this { delete this._configSpec.lineStyle; return this; }
}

export class FAreaThreeDChartBuilder extends FAxisThreeDChartBuilder {
  setAreaLineStyle(value: string): this { this._configSpec.areaLineStyle = value; return this; }
  clearAreaLineStyle(): this { delete this._configSpec.areaLineStyle; return this; }
}

export class FPieThreeDChartBuilder extends FThreeDChartBuilder {
  setExplosion(value: number): this { this._configSpec.explosion = value; return this; }
  resetExplosion(): this { delete this._configSpec.explosion; return this; }
  setLabelLineVisible(value: boolean): this { this._configSpec.labelLineVisible = value; return this; }
  resetLabelLineVisible(): this { delete this._configSpec.labelLineVisible; return this; }
  setPieLabel(value: Record<string, unknown>): this { this._configSpec.pieLabel = Tools.deepClone(value); return this; }
  clearPieLabel(): this { delete this._configSpec.pieLabel; return this; }
  setSliceBorderColor(value: string): this { this._configSpec.sliceBorderColor = value; return this; }
  clearSliceBorderColor(): this { delete this._configSpec.sliceBorderColor; return this; }
  setSliceStyle(index: number, value: Record<string, unknown>): this {
    this._configSpec.sliceStyles = this._configSpec.sliceStyles ?? {};
    this._configSpec.sliceStyles[index] = Tools.deepClone(value);
    return this;
  }
  clearSliceStyle(index: number): this {
    if (this._configSpec.sliceStyles) delete this._configSpec.sliceStyles[index];
    return this;
  }
}

export function createTypedChartBuilder<T extends string = ChartTypeString>(
  rawType?: T,
  host?: IFSheetChartBuilderHost,
  defaultSheetId?: string,
  initialInfo?: Partial<ISheetFloatingChart>
): any {
  const effectiveType = (rawType ?? ChartTypeString.Column) as ChartTypeString;
  const norm = normalizeChartTypeString(effectiveType);

  switch (norm) {
    case 'pie3d':
      return new FPieThreeDChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'column3d':
    case 'columnStacked3d':
    case 'columnPercentStacked3d':
    case 'bar3d':
    case 'barStacked3d':
    case 'barPercentStacked3d':
      return new FColumnThreeDChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'line3d':
      return new FLineThreeDChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'area3d':
    case 'areaStacked3d':
    case 'areaPercentStacked3d':
      return new FAreaThreeDChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'pie':
    case 'doughnut':
    case 'pieOfPie':
    case 'barOfPie':
    case 'rose':
      return new FPieChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'area':
    case 'areaStacked':
    case 'areaPercentStacked':
      return new FAreaChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'line':
    case 'lineStacked':
    case 'linePercentStacked':
    case 'lineSmooth':
    case 'lineStackedSmooth':
    case 'linePercentStackedSmooth':
      return new FLineChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'bubble':
      return new FBubbleChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'scatter':
      return new FScatterChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'radar':
      return new FRadarChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'combo':
    case 'dualAxis':
      return new FCombinationChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'histogram':
      return new FHistogramChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'boxplot':
      return new FBoxplotChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'pareto':
      return new FParetoChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'candlestick':
      return new FCandlestickChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'treemap':
      return new FTreemapChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'sunburst':
      return new FSunburstChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'funnel':
      return new FFunnelChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'waterfall':
      return new FWaterfallChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'relation':
    case 'sankey':
      return new FRelationChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'chord':
      return new FChordChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'heatmap':
      return new FHeatmapChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'wordcloud':
      return new FWordCloudChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    case 'gauge':
      return new FGaugeChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
    default:
      return new FCartesianChartBuilder(effectiveType, host, defaultSheetId, initialInfo);
  }
}
