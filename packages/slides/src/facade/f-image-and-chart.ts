import { generateRandomId, type ICommandService, type Injector, Tools } from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  ChartTypeString,
  type IBasicShapeData,
  type IChartErrorBars,
  type IShapeData,
  type IShapeLineStyle,
  type ISlideChartDataSource,
  type ISlideChartElement,
  type ISlideChartInfo,
  type ISlideChartSeries,
  type ISlideDrawingTransform,
  type ISlideImageBuilderInfo,
  type ISlideImageElement,
  type ISlidePlaceholderData,
  renderSlideChartToSvg,
  ShapeFillEnum,
  type ShapeLineDashEnum,
  ShapeLineTypeEnum,
  type ShapeTypeEnum,
  SLIDE_THEME_PRESETS,
  type SlideChartType,
  type SlideUnitModel,
} from '@yudaocode/univer-slides';
import { FPageElement } from './f-page-element';

export class FImageBuilder extends FBase {
  private _info: ISlideImageBuilderInfo;

  constructor(unitId: string, subUnitId: string, initial?: ISlideImageBuilderInfo) {
    super();
    this._info = initial
      ? Tools.deepClone(initial)
      : {
          unitId,
          subUnitId,
          elementId: `el-${generateRandomId(6)}`,
          source: '',
          imageSourceType: 'URL',
          transform: {
            left: 100,
            top: 100,
            width: 320,
            height: 200,
            rotation: 0,
          },
        };
  }

  get unitId(): string {
    return this._info.unitId;
  }

  get subUnitId(): string {
    return this._info.subUnitId;
  }

  get elementId(): string {
    return this._info.elementId;
  }

  set elementId(val: string) {
    this._info.elementId = val;
  }

  get source(): string {
    return this._info.source;
  }

  set source(val: string) {
    this._info.source = val;
  }

  get imageSourceType(): string | number | undefined {
    return this._info.imageSourceType;
  }

  set imageSourceType(val: string | number | undefined) {
    this._info.imageSourceType = val;
  }

  get transform(): ISlideDrawingTransform {
    return this._info.transform;
  }

  set transform(val: ISlideDrawingTransform) {
    this._info.transform = Tools.deepClone(val);
  }

  get crop(): { left?: number; top?: number; right?: number; bottom?: number } | undefined {
    return this._info.crop;
  }

  set crop(val: { left?: number; top?: number; right?: number; bottom?: number } | undefined) {
    this._info.crop = val ? Tools.deepClone(val) : undefined;
  }

  get prstGeom(): ShapeTypeEnum | string | undefined {
    return this._info.prstGeom;
  }

  set prstGeom(val: ShapeTypeEnum | string | undefined) {
    this._info.prstGeom = val;
  }

  get adjustValues(): Record<string, number> | undefined {
    return this._info.adjustValues;
  }

  set adjustValues(val: Record<string, number> | undefined) {
    this._info.adjustValues = val ? Tools.deepClone(val) : undefined;
  }

  get shapeData(): (Partial<IBasicShapeData> & Record<string, unknown>) | undefined {
    return this._info.shapeData;
  }

  set shapeData(val: (Partial<IBasicShapeData> & Record<string, unknown>) | undefined) {
    this._info.shapeData = val ? Tools.deepClone(val) : undefined;
  }

  setSource(source: string, sourceType?: string | number): this {
    this._info.source = source;
    if (sourceType !== undefined) {
      this._info.imageSourceType = sourceType;
    } else if (source.startsWith('data:')) {
      this._info.imageSourceType = 'BASE64';
    } else {
      this._info.imageSourceType = 'URL';
    }
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._info.transform.left = left;
    this._info.transform.top = top;
    return this;
  }

  setSize(width: number, height: number): this {
    this._info.transform.width = Math.max(1, width);
    this._info.transform.height = Math.max(1, height);
    return this;
  }

  setRotation(rotation: number): this {
    this._info.transform.rotation = rotation;
    return this;
  }

  setTransform(transform: Partial<ISlideDrawingTransform>): this {
    this._info.transform = {
      ...this._info.transform,
      ...transform,
    };
    return this;
  }

  setCrop(crop?: { left?: number; top?: number; right?: number; bottom?: number }): this {
    this._info.crop = crop ? Tools.deepClone(crop) : undefined;
    return this;
  }

  setPrstGeom(prstGeom: ShapeTypeEnum | string): this {
    this._info.prstGeom = prstGeom;
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      shapeType: prstGeom,
    };
    return this;
  }

  setAdjustValues(adjustValues: Record<string, number>): this {
    this._info.adjustValues = Tools.deepClone(adjustValues);
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      adjustValues: Tools.deepClone(adjustValues),
    };
    return this;
  }

  setClipShape(prstGeom: ShapeTypeEnum | string, adjustValues?: Record<string, number>): this {
    this._info.prstGeom = prstGeom;
    if (adjustValues !== undefined) {
      this._info.adjustValues = Tools.deepClone(adjustValues);
    }
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      shapeType: prstGeom,
      ...(adjustValues !== undefined ? { adjustValues: Tools.deepClone(adjustValues) } : {}),
    };
    return this;
  }

  setShapeData(shapeData: Record<string, unknown> | Partial<IBasicShapeData>): this {
    const cloned = Tools.deepClone(shapeData) as Partial<IBasicShapeData> & Record<string, unknown>;
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      ...cloned,
    };
    if (typeof cloned.shapeType === 'string' && cloned.shapeType) {
      this._info.prstGeom = cloned.shapeType;
    } else if (typeof cloned.prstGeom === 'string' && cloned.prstGeom) {
      this._info.prstGeom = cloned.prstGeom;
    }
    if (cloned.adjustValues && typeof cloned.adjustValues === 'object') {
      this._info.adjustValues = Tools.deepClone(cloned.adjustValues as Record<string, number>);
    }
    return this;
  }

  setBorderColor(color: string): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      stroke: {
        ...(this._info.shapeData?.stroke ?? { lineStrokeType: ShapeLineTypeEnum.SolidLine, width: 1 }),
        color,
      },
    };
    return this;
  }

  setBorderWidth(width: number): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      stroke: {
        ...(this._info.shapeData?.stroke ?? { lineStrokeType: ShapeLineTypeEnum.SolidLine }),
        width: Math.max(0, width),
      },
    };
    return this;
  }

  setBorderDash(dashType: ShapeLineDashEnum): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      stroke: {
        ...(this._info.shapeData?.stroke ?? { lineStrokeType: ShapeLineTypeEnum.SolidLine }),
        dashType,
      },
    };
    return this;
  }

  setBackgroundColor(color: string, opacity = 1): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      fill: { fillType: ShapeFillEnum.SolidFill, color, opacity },
    };
    return this;
  }

  setOuterShadow(shadow: { color: string; blur: number; distance: number; angle: number }): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      outerShadow: Tools.deepClone(shadow),
    };
    return this;
  }

  setGlow(glow: { color: string; radius: number }): this {
    this._info.shapeData = {
      ...(this._info.shapeData ?? {}),
      glow: Tools.deepClone(glow),
    };
    return this;
  }

  build(): ISlideImageBuilderInfo {
    return Tools.deepClone(this._info);
  }
}

export { FImageBuilder as FSlideImageBuilder };

export class FImage extends FPageElement {
  constructor(
    model: SlideUnitModel,
    commandService: ICommandService,
    slideId: string,
    elementId: string,
    injector?: Injector
  ) {
    super(model, commandService, slideId, elementId, undefined, injector);
  }

  getImageData(): ISlideImageElement | undefined {
    const el = this.getData();
    return el && el.type === 'image' ? el : undefined;
  }

  getSource(): string {
    return this.getImageData()?.src ?? '';
  }

  setSource(source: string): this {
    this._patchElement({ src: source } as Partial<ISlideImageElement>);
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    return this.setTransform({ left, top });
  }

  setSize(width: number, height: number): this {
    return this.setTransform({ width: Math.max(1, width), height: Math.max(1, height) });
  }

  override setRotation(deg: number): this {
    super.setRotation(deg);
    return this;
  }

  getCrop(): { left?: number; top?: number; right?: number; bottom?: number } | undefined {
    const img = this.getImageData();
    return img?.crop ? Tools.deepClone(img.crop) : undefined;
  }

  setCrop(crop?: { left?: number; top?: number; right?: number; bottom?: number }): this {
    this._patchElement({ crop: crop ? Tools.deepClone(crop) : undefined } as Partial<ISlideImageElement>);
    return this;
  }

  getClipShape(): ShapeTypeEnum | string | undefined {
    const img = this.getImageData();
    return img?.prstGeom ?? img?.shapeData?.shapeType;
  }

  getPrstGeom(): ShapeTypeEnum | string | undefined {
    return this.getClipShape();
  }

  getAdjustValues(): Record<string, number> | undefined {
    const img = this.getImageData();
    const adj = img?.adjustValues ?? img?.shapeData?.adjustValues;
    return adj ? Tools.deepClone(adj) : undefined;
  }

  setClipShape(prstGeom: ShapeTypeEnum | string, adjustValues?: Record<string, number>): this {
    const img = this.getImageData();
    const nextShapeData: IShapeData = {
      ...(img?.shapeData ? Tools.deepClone(img.shapeData) : {}),
      shapeType: prstGeom,
      ...(adjustValues !== undefined ? { adjustValues: Tools.deepClone(adjustValues) } : {}),
    };
    this._patchElement({
      prstGeom,
      ...(adjustValues !== undefined ? { adjustValues: Tools.deepClone(adjustValues) } : {}),
      shapeData: nextShapeData,
    } as Partial<ISlideImageElement>);
    return this;
  }

  getShapeData(): IShapeData | undefined {
    const img = this.getImageData();
    return img?.shapeData ? Tools.deepClone(img.shapeData) : undefined;
  }

  setShapeData(shapeData: Partial<IShapeData> | Record<string, unknown>): this {
    const img = this.getImageData();
    const cloned = Tools.deepClone(shapeData) as Partial<IBasicShapeData> & Record<string, unknown>;
    const merged = {
      ...(img?.shapeData ? Tools.deepClone(img.shapeData) : {}),
      ...cloned,
    } as IShapeData;
    const patch: Partial<ISlideImageElement> = {
      shapeData: merged,
    };
    if (typeof cloned.shapeType === 'string' && cloned.shapeType) {
      patch.prstGeom = cloned.shapeType;
    } else if (typeof cloned.prstGeom === 'string' && cloned.prstGeom) {
      patch.prstGeom = cloned.prstGeom;
    }
    if (cloned.adjustValues && typeof cloned.adjustValues === 'object') {
      patch.adjustValues = Tools.deepClone(cloned.adjustValues as Record<string, number>);
    }
    this._patchElement(patch);
    return this;
  }

  bringForward(): this {
    this._reorderLayer('forward');
    return this;
  }

  bringToFront(): this {
    this._reorderLayer('front');
    return this;
  }

  sendBackward(): this {
    this._reorderLayer('backward');
    return this;
  }

  sendToBack(): this {
    this._reorderLayer('back');
    return this;
  }

  setZOrder(index: number): this {
    this._setLayerIndex(index);
    return this;
  }

  toBuilder(): FImageBuilder {
    const img = this.getImageData();
    const info: ISlideImageBuilderInfo = {
      unitId: this.getUnitId(),
      subUnitId: this._slideId,
      elementId: this._elementId,
      source: img?.src ?? '',
      imageSourceType: img?.imageSourceType ?? 'URL',
      transform: this.getTransform(),
      crop: img?.crop ? Tools.deepClone(img.crop) : undefined,
      prstGeom: img?.prstGeom,
      adjustValues: img?.adjustValues ? Tools.deepClone(img.adjustValues) : undefined,
      shapeData: img?.shapeData
        ? (Tools.deepClone(img.shapeData) as Partial<IBasicShapeData> & Record<string, unknown>)
        : undefined,
    };
    return new FImageBuilder(this.getUnitId(), this._slideId, info);
  }
}

export function extractChartSeriesFromDataSource(
  source: ISlideChartDataSource | undefined,
  categoryFields?: number[],
  valueFields?: number[]
): { categories: string[]; series: ISlideChartSeries[] } | null {
  if (
    source &&
    !Array.isArray(source) &&
    Array.isArray(source.categories) &&
    Array.isArray(source.series)
  ) {
    return {
      categories: [...source.categories],
      series: source.series.map((s) => ({
        name: s.name,
        values: [...s.values],
        ...(s.color ? { color: s.color } : {}),
      })),
    };
  }
  const rows = Array.isArray(source) ? source : source?.values;
  if (!rows || rows.length < 2) return null;
  const header = rows[0] ?? [];
  const dataRows = rows.slice(1);
  const catCol = categoryFields?.[0] ?? 0;
  const categories = dataRows.map((r) => String(r?.[catCol] ?? ''));

  const candidateCols =
    valueFields && valueFields.length > 0
      ? valueFields
      : Array.from({ length: header.length }, (_, idx) => idx).filter((idx) => idx !== catCol);

  const series: ISlideChartSeries[] = candidateCols.map((colIdx, sIdx) => ({
    name: String(header[colIdx] ?? `Series ${sIdx + 1}`),
    values: dataRows.map((r) => {
      const v = Number(r?.[colIdx] ?? 0);
      return Number.isFinite(v) ? v : 0;
    }),
  }));

  return { categories, series };
}

export function mapChartTypeStringToSlideChartType(type: string): SlideChartType {
  const map: Record<string, SlideChartType> = {
    columnStackedPercent: 'columnStacked',
    barStackedPercent: 'barStacked',
    areaStacked: 'area',
    areaStackedPercent: 'area',
    pieOfPie: 'pie',
    barOfPie: 'pie',
    stock: 'candlestick',
  };
  return (map[type] ?? type ?? 'column') as SlideChartType;
}

export class FSlideChartBuilder extends FBase {
  private _info: ISlideChartInfo;

  constructor(
    unitId: string,
    subUnitId: string,
    initialType: ChartTypeString | SlideChartType | string = ChartTypeString.Column,
    existingInfo?: ISlideChartInfo
  ) {
    super();
    this._info = existingInfo
      ? Tools.deepClone(existingInfo)
      : {
          unitId,
          subUnitId,
          elementId: `el-${generateRandomId(6)}`,
          chartId: `chart-${generateRandomId(6)}`,
          type: initialType || ChartTypeString.Column,
          transform: {
            left: 80,
            top: 120,
            width: 560,
            height: 320,
            rotation: 0,
          },
          legend: { visible: true, position: 'bottom' },
        };
  }

  setType(type: ChartTypeString | SlideChartType | string): this {
    this._info.type = type;
    return this;
  }

  get dataSource(): ISlideChartDataSource | undefined {
    return this._info.source ? Tools.deepClone(this._info.source) : undefined;
  }

  getDataSource(): ISlideChartDataSource | undefined {
    return this.dataSource;
  }

  setDataSource(source: ISlideChartDataSource): this {
    this._info.source = Tools.deepClone(source);
    return this;
  }

  setTitle(title: string | { text?: string; visible?: boolean }): this {
    this._info.title = Tools.deepClone(title);
    return this;
  }

  setSubtitle(subtitle: string | { text?: string; visible?: boolean }): this {
    this._info.subtitle = Tools.deepClone(subtitle);
    return this;
  }

  setLegend(legend: { visible?: boolean; position?: 'top' | 'bottom' | 'left' | 'right' }): this {
    this._info.legend = { ...(this._info.legend ?? {}), ...Tools.deepClone(legend) };
    return this;
  }

  setPalette(palette: string[]): this {
    this._info.palette = [...palette];
    return this;
  }

  setTheme(theme: string): this {
    this._info.theme = theme;
    return this;
  }

  setAppearance(appearance: Record<string, unknown>): this {
    this._info.appearance = { ...(this._info.appearance ?? {}), ...Tools.deepClone(appearance) };
    return this;
  }

  setCategoryField(columnIndex: number): this {
    this._info.categoryFields = [columnIndex];
    return this;
  }

  setCategoryFields(columnIndexes: number[]): this {
    this._info.categoryFields = [...columnIndexes];
    return this;
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    this._info.multiLevelCategoryAxis = enabled;
    return this;
  }

  setValueFields(columnIndexes: number[]): this {
    this._info.valueFields = [...columnIndexes];
    return this;
  }

  setSeriesToCategory(mapping: Record<number, number[]>): this {
    this._info.seriesToCategory = Tools.deepClone(mapping);
    return this;
  }

  setAggregation(aggregation: Record<string, unknown>): this {
    this._info.aggregation = Tools.deepClone(aggregation);
    return this;
  }

  setErrorBars(errorBars: IChartErrorBars[]): this {
    this._info.errorBars = Tools.deepClone(errorBars);
    return this;
  }

  setInvalidValueStrategy(strategy: string): this {
    this._info.invalidValueStrategy = strategy;
    return this;
  }

  setAutoGradientFill(enabled = true): this {
    this._info.autoGradientFill = enabled;
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._info.transform = {
      ...(this._info.transform ?? { left: 80, top: 120, width: 560, height: 320 }),
      left,
      top,
    };
    return this;
  }

  setSize(width: number, height: number): this {
    this._info.transform = {
      ...(this._info.transform ?? { left: 80, top: 120, width: 560, height: 320 }),
      width: Math.max(20, width),
      height: Math.max(20, height),
    };
    return this;
  }

  setRotation(rotation: number): this {
    this._info.transform = {
      ...(this._info.transform ?? { left: 80, top: 120, width: 560, height: 320 }),
      rotation,
    };
    return this;
  }

  setPlaceholder(placeholder: ISlidePlaceholderData): this {
    this._info.placeholder = Tools.deepClone(placeholder);
    return this;
  }

  setStroke(stroke: IShapeLineStyle): this {
    this._info.stroke = Tools.deepClone(stroke);
    return this;
  }

  setZOrder(zOrder: number): this {
    this._info.zOrder = zOrder;
    return this;
  }

  build(): ISlideChartInfo {
    return Tools.deepClone(this._info);
  }
}

export class FSlideChart extends FPageElement {
  constructor(
    model: SlideUnitModel,
    commandService: ICommandService,
    slideId: string,
    elementId: string,
    private readonly _legacyBooleanReturn = false,
    injector?: Injector
  ) {
    super(model, commandService, slideId, elementId, undefined, injector);
  }

  override get unitId(): string {
    return this.getUnitId();
  }

  get chart(): ISlideChartInfo {
    return this.getInfo();
  }

  get dataSource(): ISlideChartDataSource | undefined {
    return this.getDataSource();
  }

  getChart(): ISlideChartInfo {
    return this.getInfo();
  }

  getDataSource(): ISlideChartDataSource | undefined {
    const info = this._readChartInfo();
    if (info.source) {
      return Tools.deepClone(info.source);
    }
    const ch = this.getChartData();
    if (!ch) return undefined;
    const categories = [...(ch.categories ?? [])];
    const series = Tools.deepClone(ch.series ?? []);
    const values: Array<Array<string | number | boolean | null>> = [
      ['Category', ...series.map((s) => s.name)],
      ...categories.map((cat, idx) => [cat, ...series.map((s) => s.values[idx] ?? 0)]),
    ];
    return {
      values,
      categories,
      series,
    };
  }

  getChartData(): ISlideChartElement | undefined {
    const el = this.getData();
    return el && el.type === 'chart' ? el : undefined;
  }

  getChartType(): SlideChartType {
    return this.getChartData()?.chartType ?? 'column';
  }

  getType(): SlideChartType {
    return this.getChartType();
  }

  setChartType(type: SlideChartType): boolean {
    if (!this.getChartData()) return false;
    return this._patchElement({ chartType: type } as Partial<ISlideChartElement>);
  }

  setType(type: ChartTypeString | SlideChartType | string): this {
    const mapped = mapChartTypeStringToSlideChartType(String(type));
    const info = this._readChartInfo();
    info.type = type;
    this._patchElement({
      chartType: mapped,
      chartInfo: info,
    } as Partial<ISlideChartElement>);
    return this;
  }

  getTitle(): string {
    return this.getChartData()?.title ?? '';
  }

  setTitle(title: string): boolean & this {
    const chart = this.getChartData();
    if (!chart) return (this._legacyBooleanReturn ? false : this) as boolean & this;
    const info = this._readChartInfo();
    info.title = { text: title, visible: true };
    const ok = this._patchElement({
      title,
      chartInfo: info,
    } as Partial<ISlideChartElement>);
    return (this._legacyBooleanReturn ? ok : this) as boolean & this;
  }

  clearTitle(): this {
    const info = this._readChartInfo();
    delete info.title;
    this._patchElement({ title: '', chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setSubtitle(subtitle: string): this {
    const info = this._readChartInfo();
    info.subtitle = { text: subtitle, visible: true };
    this._patchElement({ subtitle, chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  clearSubtitle(): this {
    const info = this._readChartInfo();
    delete info.subtitle;
    this._patchElement({ subtitle: undefined, chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setLegend(legend: { visible?: boolean; position?: 'top' | 'bottom' | 'left' | 'right' }): this {
    const info = this._readChartInfo();
    info.legend = { ...(info.legend ?? {}), ...Tools.deepClone(legend) };
    this._patchElement({
      ...(legend.visible !== undefined ? { showLegend: legend.visible } : {}),
      ...(legend.position !== undefined ? { legendPosition: legend.position } : {}),
      chartInfo: info,
    } as Partial<ISlideChartElement>);
    return this;
  }

  clearLegend(): this {
    return this.setLegend({ visible: false });
  }

  setAppearance(appearance: Record<string, unknown>): this {
    const info = this._readChartInfo();
    info.appearance = { ...(info.appearance ?? {}), ...Tools.deepClone(appearance) };
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  clearAppearance(): this {
    const info = this._readChartInfo();
    delete info.appearance;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setPalette(palette: string[]): this {
    const info = this._readChartInfo();
    info.palette = [...palette];
    this._patchElement({
      colors: [...palette],
      chartInfo: info,
    } as Partial<ISlideChartElement>);
    return this;
  }

  clearPalette(): this {
    const info = this._readChartInfo();
    delete info.palette;
    this._patchElement({ colors: undefined, chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setTheme(theme: string): this {
    const info = this._readChartInfo();
    info.theme = theme;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  clearTheme(): this {
    const info = this._readChartInfo();
    delete info.theme;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setAutoGradientFill(enabled = true): this {
    const info = this._readChartInfo();
    info.autoGradientFill = enabled;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  resetAutoGradientFill(): this {
    return this.setAutoGradientFill(false);
  }

  setDataSource(source: ISlideChartDataSource): this {
    const info = this._readChartInfo();
    info.source = Tools.deepClone(source);
    const parsed = extractChartSeriesFromDataSource(
      source,
      info.categoryFields,
      info.valueFields
    );
    this._patchElement({
      chartInfo: info,
      ...(parsed ? { categories: parsed.categories, series: parsed.series } : {}),
    } as Partial<ISlideChartElement>);
    return this;
  }

  setCategoryField(columnIndex: number): this {
    return this.setCategoryFields([columnIndex]);
  }

  clearCategoryField(): this {
    return this.clearCategoryFields();
  }

  setCategoryFields(columnIndexes: number[]): this {
    const info = this._readChartInfo();
    info.categoryFields = [...columnIndexes];
    const parsed = extractChartSeriesFromDataSource(
      info.source,
      info.categoryFields,
      info.valueFields
    );
    this._patchElement({
      chartInfo: info,
      ...(parsed ? { categories: parsed.categories, series: parsed.series } : {}),
    } as Partial<ISlideChartElement>);
    return this;
  }

  clearCategoryFields(): this {
    const info = this._readChartInfo();
    delete info.categoryFields;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setMultiLevelCategoryAxis(enabled: boolean): this {
    const info = this._readChartInfo();
    info.multiLevelCategoryAxis = enabled;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setValueFields(columnIndexes: number[]): this {
    const info = this._readChartInfo();
    info.valueFields = [...columnIndexes];
    const parsed = extractChartSeriesFromDataSource(
      info.source,
      info.categoryFields,
      info.valueFields
    );
    this._patchElement({
      chartInfo: info,
      ...(parsed ? { categories: parsed.categories, series: parsed.series } : {}),
    } as Partial<ISlideChartElement>);
    return this;
  }

  clearValueFields(): this {
    const info = this._readChartInfo();
    delete info.valueFields;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setSeriesToCategory(mapping: Record<number, number[]>): this {
    const info = this._readChartInfo();
    info.seriesToCategory = Tools.deepClone(mapping);
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setAggregation(aggregation: Record<string, unknown>): this {
    const info = this._readChartInfo();
    info.aggregation = Tools.deepClone(aggregation);
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  clearAggregation(): this {
    const info = this._readChartInfo();
    delete info.aggregation;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setErrorBars(errorBars: IChartErrorBars[]): this {
    const info = this._readChartInfo();
    info.errorBars = Tools.deepClone(errorBars);
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  clearErrorBars(): this {
    const info = this._readChartInfo();
    delete info.errorBars;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setInvalidValueStrategy(strategy: string): this {
    const info = this._readChartInfo();
    info.invalidValueStrategy = strategy;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  resetInvalidValueStrategy(): this {
    const info = this._readChartInfo();
    delete info.invalidValueStrategy;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  getPlaceholder(): ISlidePlaceholderData | undefined {
    const ch = this.getChartData();
    return ch?.placeholder ? Tools.deepClone(ch.placeholder) : undefined;
  }

  setPlaceholder(placeholder?: ISlidePlaceholderData): this {
    this._patchElement({ placeholder: placeholder ? Tools.deepClone(placeholder) : undefined });
    return this;
  }

  getStroke(): IShapeLineStyle | undefined {
    const ch = this.getChartData();
    return ch?.shapeData?.stroke ? Tools.deepClone(ch.shapeData.stroke) : ch?.chartInfo?.stroke;
  }

  setStroke(stroke?: IShapeLineStyle): this {
    const info = this._readChartInfo();
    info.stroke = stroke ? Tools.deepClone(stroke) : undefined;
    this._patchElement({ chartInfo: info } as Partial<ISlideChartElement>);
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    return this.setTransform({ left, top });
  }

  setSize(width: number, height: number): this {
    return this.setTransform({ width: Math.max(20, width), height: Math.max(20, height) });
  }

  override setRotation(deg: number): this {
    super.setRotation(deg);
    return this;
  }

  bringForward(): this {
    this._reorderLayer('forward');
    return this;
  }

  bringToFront(): this {
    this._reorderLayer('front');
    return this;
  }

  sendBackward(): this {
    this._reorderLayer('backward');
    return this;
  }

  sendToBack(): this {
    this._reorderLayer('back');
    return this;
  }

  setZOrder(index: number): this {
    this._setLayerIndex(index);
    return this;
  }

  getCategories(): string[] {
    return [...(this.getChartData()?.categories ?? [])];
  }

  getSeries(): ISlideChartSeries[] {
    return Tools.deepClone(this.getChartData()?.series ?? []);
  }

  setSeries(categories: string[], series: ISlideChartSeries[]): boolean {
    if (!this.getChartData()) return false;
    return this._patchElement({
      categories: [...categories],
      series: Tools.deepClone(series),
    } as Partial<ISlideChartElement>);
  }

  getInfo(): ISlideChartInfo {
    return this._readChartInfo();
  }

  toBuilder(): FSlideChartBuilder {
    const info = this._readChartInfo();
    return new FSlideChartBuilder(this.getUnitId(), this._slideId, info.type, info);
  }

  update(info: Partial<ISlideChartInfo>): this {
    if (info.type !== undefined) this.setType(info.type);
    if (info.source !== undefined) this.setDataSource(info.source);
    if (info.title !== undefined) {
      this.setTitle(typeof info.title === 'string' ? info.title : (info.title.text ?? ''));
    }
    if (info.subtitle !== undefined) {
      this.setSubtitle(typeof info.subtitle === 'string' ? info.subtitle : (info.subtitle.text ?? ''));
    }
    if (info.legend !== undefined) this.setLegend(info.legend);
    if (info.palette !== undefined) this.setPalette(info.palette);
    if (info.transform !== undefined) this.setTransform(info.transform);
    return this;
  }

  async exportImage(): Promise<string> {
    const ch = this.getChartData();
    if (!ch) return '';
    const theme = this._model.save().theme ?? SLIDE_THEME_PRESETS[0];
    const svg = renderSlideChartToSvg(ch, theme);
    return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  }

  private _readChartInfo(): ISlideChartInfo {
    const ch = this.getChartData();
    if (ch?.chartInfo) {
      return {
        ...Tools.deepClone(ch.chartInfo),
        unitId: this.getUnitId(),
        subUnitId: this._slideId,
        elementId: this._elementId,
        transform: this.getTransform(),
      };
    }
    return {
      unitId: this.getUnitId(),
      subUnitId: this._slideId,
      elementId: this._elementId,
      chartId: ch?.chartId ?? `chart-${this._elementId}`,
      type: ch?.chartType ?? 'column',
      title: ch?.title ? { text: ch.title, visible: true } : undefined,
      subtitle: ch?.subtitle ? { text: ch.subtitle, visible: true } : undefined,
      legend: { visible: ch?.showLegend !== false, position: ch?.legendPosition ?? 'bottom' },
      palette: ch?.colors ? [...ch.colors] : undefined,
      transform: this.getTransform(),
    };
  }
}
