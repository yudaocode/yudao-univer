import {
  generateRandomId,
  type HorizontalAlign,
  type ITextStyle,
  type IWorkbookData,
  RichTextBuilder,
  RichTextValue,
  Tools,
  type VerticalAlign,
  type Workbook,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddOrUpdateSheetShapeCommand,
  anchorCellToSheetPx,
  FormulaShapeResultStatus,
  type IBasicShapeData,
  type ICxnShapeData,
  type ICustomShapeTextData,
  ImageFillModeEnum,
  type ImageSourceTypeEnum,
  type IPresetShapeConfig,
  isConnectorShapeType,
  isFormulaErrorToken,
  type IShapeData,
  type IShapeLineStyle,
  type IShapeRelationItem,
  type IShapeText,
  type ISheetFloatingShape,
  ISheetTemplateService,
  type ISmartArtData,
  type ISmartArtDataNode,
  type ISmartArtPresentationShape,
  RemoveSheetShapeCommand,
  resolveShapeDisplayText,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  type ShapeGradientTypeEnum,
  type ShapeLineCapEnum,
  type ShapeLineDashEnum,
  type ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  SheetDrawingAnchorType,
  type SheetFloatingShapeType,
  sheetPxToAnchorCell,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  YUDAO_SHEETS_SHAPES,
} from '@yudaocode/univer-sheets';
import type { IFSheetFacadeHost } from './f-slicer-timeline-chart';

export type ISheetShapeInsertInput = Omit<Partial<ISheetFloatingShape>, 'shapeType'> & {
  shapeType?: SheetFloatingShapeType | ShapeTypeEnum | string;
  transform?: {
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    rotation?: number;
    flipX?: boolean;
    flipY?: boolean;
  };
  shapeData?: IShapeData | Record<string, unknown>;
  name?: string;
  description?: string;
  visible?: boolean;
  selectable?: boolean;
};

export interface IShapePoint {
  x: number;
  y: number;
}

export interface IShapeConnectionSite {
  index: number;
  x: number;
  y: number;
  angle: number;
}

export interface IShapeAdjustItemResolved {
  name: string;
  value: number;
  x: number;
  y: number;
}

export interface IShapeGradientStop {
  position: number;
  color: string;
  opacity?: number;
}

export interface IShapeImageFillOptions {
  imageFillMode?: ImageFillModeEnum;
  opacity?: number;
  rotateWithShape?: boolean;
}

export interface IShapeTextBoxOptions {
  autoFitType?: ShapeTextAutoFitType;
  textDirection?: ShapeTextDirection;
  textWrap?: ShapeTextWrapType;
  padding?: { left?: number; top?: number; right?: number; bottom?: number };
}

export interface IResolvedShapeTextBoxOptions {
  autoFitType: ShapeTextAutoFitType;
  textDirection: ShapeTextDirection;
  textWrap: ShapeTextWrapType;
  padding: { left: number; top: number; right: number; bottom: number };
}

export interface ISetShapeFormulaOptions {
  formula: string;
  externalReferences?: Array<{
    qualifier: string;
    sourceUnitId: string;
    sourceUnitType?: number;
  }>;
  numberFormat?: string | { pattern: string };
  animationEnabled?: boolean;
}

export interface IFormulaShapeResult {
  status: FormulaShapeResultStatus;
  value: unknown;
  displayText: string;
}

export interface IConnectorEndpoint {
  point: IShapePoint;
  binding?: IShapeRelationItem | null;
}

export interface IConnectorArrow {
  type: ShapeArrowTypeEnum;
  size: ShapeArrowSizeEnum;
}

export interface ISheetDrawingMarker {
  row: number;
  column: number;
  rowOffset: number;
  columnOffset: number;
}

export type ISheetDrawingPlacement =
  | {
      kind: SheetDrawingAnchorType.Position | '0';
      from: ISheetDrawingMarker;
      width: number;
      height: number;
    }
  | {
      kind: SheetDrawingAnchorType.Both | '1';
      from: ISheetDrawingMarker;
      to: ISheetDrawingMarker;
    }
  | {
      kind: SheetDrawingAnchorType.None | '2';
      left: number;
      top: number;
      width: number;
      height: number;
    };

export type ISheetDrawingPlacementInput =
  | ISheetDrawingPlacement
  | {
      kind: SheetDrawingAnchorType | string;
      bounds: { left: number; top: number; width: number; height: number };
    };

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

function syncOwnProps<T extends object>(instance: Record<string, any>, nextCfg: T): void {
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

function readRawWorkbookResources(workbook: Workbook): Array<{ name: string; data: string }> {
  const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
  return internalSnap?.resources ?? workbook.save().resources ?? [];
}

function resolveWorksheetOnWorkbook(workbook: Workbook, idOrName?: string) {
  if (idOrName) {
    const direct = workbook.getSheetBySheetId(idOrName) ?? workbook.getSheetBySheetName(idOrName);
    if (direct) return direct;
  }
  return workbook.getActiveSheet() ?? workbook.getSheets()[0] ?? null;
}

export function collectWorkbookShapesWithResourceFallback(
  host: IFSheetFacadeHost,
  subUnitId?: string
): ISheetFloatingShape[] {
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  let all = tplSvc.getShapes(unitId);
  if (all.length === 0 && tplSvc.getTemplateMetadata(unitId).shapes === undefined) {
    const shapeRes = readRawWorkbookResources(host.getWorkbook()).find(
      (r) => r.name === YUDAO_SHEETS_SHAPES
    );
    if (shapeRes?.data) {
      try {
        const parsed = JSON.parse(shapeRes.data);
        const list: ISheetFloatingShape[] = Array.isArray(parsed)
          ? parsed
          : Object.values(parsed ?? {}).flatMap((v) => (Array.isArray(v) ? v : []));
        if (list.length > 0) {
          tplSvc.setShapes(unitId, list);
          all = tplSvc.getShapes(unitId);
        }
      } catch {
        // Ignore malformed JSON
      }
    }
  }
  return subUnitId ? all.filter((s) => s.sheetId === subUnitId) : all;
}

export function normalizeShapeCreateInput(
  input: ISheetShapeInsertInput,
  defaultSheetId: string
): ISheetFloatingShape {
  const id = input.id?.trim() || `shape_${generateRandomId(6)}`;
  const sheetId = input.sheetId || defaultSheetId;
  const rawType = (input.shapeType ??
    (input.shapeData as IBasicShapeData | undefined)?.shapeType ??
    ShapeTypeEnum.Rect) as SheetFloatingShapeType;
  const tf = input.transform ?? {};
  const left = input.left ?? tf.left ?? 120;
  const top = input.top ?? tf.top ?? 60;
  const width = input.width ?? tf.width ?? 160;
  const height = input.height ?? tf.height ?? 64;
  const rotation = input.rotation ?? tf.rotation;

  const shapeDataObj: IBasicShapeData = Tools.deepClone(
    (input.shapeData as IBasicShapeData | undefined) ?? {}
  );
  shapeDataObj.shapeType = shapeDataObj.shapeType ?? rawType;

  const fillColor =
    input.fillColor ??
    (shapeDataObj.fill?.fillType !== ShapeFillEnum.NoFill ? shapeDataObj.fill?.color : undefined);
  const strokeColor =
    input.strokeColor ??
    (shapeDataObj.stroke?.lineStrokeType !== ShapeLineTypeEnum.NoLine
      ? shapeDataObj.stroke?.color
      : undefined);
  const strokeWidth = input.strokeWidth ?? shapeDataObj.stroke?.width;

  const textFromShapeData =
    (shapeDataObj.shapeText as IShapeText | undefined)?.text ?? undefined;
  const text = input.text ?? textFromShapeData;
  const formula = input.formula ?? shapeDataObj.formulaBinding?.formula;

  if (text !== undefined) {
    shapeDataObj.shapeText = {
      ...((shapeDataObj.shapeText as IShapeText | undefined) ?? {}),
      text,
    };
  }
  if (formula) {
    shapeDataObj.formulaBinding = {
      ...(shapeDataObj.formulaBinding ?? { formula }),
      formula,
    };
  }

  return {
    ...Tools.deepClone(input as Partial<ISheetFloatingShape>),
    id,
    sheetId,
    shapeType: rawType,
    left,
    top,
    width,
    height,
    ...(rotation !== undefined ? { rotation } : {}),
    ...(fillColor !== undefined ? { fillColor } : {}),
    ...(strokeColor !== undefined ? { strokeColor } : {}),
    ...(strokeWidth !== undefined ? { strokeWidth } : {}),
    ...(text !== undefined ? { text } : {}),
    ...(formula !== undefined ? { formula } : {}),
    shapeData: shapeDataObj as Record<string, unknown>,
  };
}

// ============================================================================
// 1. FShapeText
// ============================================================================

export class FShapeText {
  constructor(private readonly _shape: FShape) {}

  private _readTextSpec(): IShapeText & ICustomShapeTextData {
    const cfg = this._shape.getConfig();
    const sd = (cfg.shapeData ?? {}) as IBasicShapeData;
    const st = (sd.shapeText ?? {}) as IShapeText & ICustomShapeTextData;
    return {
      ...st,
      text: st.text ?? cfg.text,
      ...(cfg.fontSize !== undefined && st.fontSize === undefined ? { fontSize: cfg.fontSize } : {}),
      ...(cfg.textColor !== undefined && st.color === undefined ? { color: cfg.textColor } : {}),
    };
  }

  private _writeTextSpec(
    patch: Partial<IShapeText & ICustomShapeTextData & { fill?: Record<string, unknown> }>
  ): this {
    const cfg = this._shape.getConfig();
    const sd = Tools.deepClone((cfg.shapeData ?? {}) as IBasicShapeData);
    const nextText: Record<string, unknown> = {
      ...((sd.shapeText as Record<string, unknown> | undefined) ?? {}),
      ...Tools.deepClone(patch),
    };
    sd.shapeText = nextText as IShapeText;

    const topPatch: Partial<ISheetFloatingShape> = {
      shapeData: sd as Record<string, unknown>,
    };
    if ('text' in patch) {
      topPatch.text = patch.text ?? '';
    }
    if (typeof patch.fontSize === 'number') {
      topPatch.fontSize = patch.fontSize;
    }
    if (typeof patch.color === 'string') {
      topPatch.textColor = patch.color;
    }
    this._shape._applyInternalPatch(topPatch);
    return this;
  }

  getPlainText(): string | null {
    const spec = this._readTextSpec();
    if (spec.text !== undefined) return spec.text;
    const ds = spec.dataModel?.dataStream;
    if (typeof ds === 'string') {
      return ds.replace(/\r\n/g, '').replace(/\r$/g, '');
    }
    return '';
  }

  getRichText(): RichTextValue | null {
    const plain = this.getPlainText() ?? '';
    try {
      const builder = new RichTextBuilder(RichTextBuilder.newEmptyData());
      builder.insertText(plain);
      return builder;
    } catch {
      return null;
    }
  }

  setRichText(value: RichTextValue | RichTextBuilder): this {
    const docData =
      typeof (value as RichTextValue)?.getData === 'function'
        ? (value as RichTextValue).getData()
        : (value as unknown as { body?: { dataStream?: string; textRuns?: any[] } });
    const rawStream = docData?.body?.dataStream ?? '';
    const plain = rawStream.replace(/\r\n/g, '').replace(/\r$/g, '');
    return this._writeTextSpec({
      text: plain,
      dataModel: {
        dataStream: rawStream,
        textRuns: docData?.body?.textRuns ?? [],
      },
    });
  }

  getTextBoxOptions(): IResolvedShapeTextBoxOptions | null {
    const spec = this._readTextSpec();
    return {
      autoFitType: spec.autoFitType ?? ShapeTextAutoFitType.NoAutoFit,
      textDirection: spec.textDirection ?? ShapeTextDirection.Horz,
      textWrap: spec.textWrap ?? ShapeTextWrapType.Square,
      padding: {
        left: spec.padding?.left ?? 8,
        top: spec.padding?.top ?? 4,
        right: spec.padding?.right ?? 8,
        bottom: spec.padding?.bottom ?? 4,
      },
    };
  }

  setTextBoxOptions(options: IShapeTextBoxOptions): this {
    const cur = this.getTextBoxOptions()!;
    return this._writeTextSpec({
      ...(options.autoFitType !== undefined ? { autoFitType: options.autoFitType } : {}),
      ...(options.textDirection !== undefined ? { textDirection: options.textDirection } : {}),
      ...(options.textWrap !== undefined ? { textWrap: options.textWrap } : {}),
      ...(options.padding
        ? {
            padding: {
              left: options.padding.left ?? cur.padding.left,
              top: options.padding.top ?? cur.padding.top,
              right: options.padding.right ?? cur.padding.right,
              bottom: options.padding.bottom ?? cur.padding.bottom,
            },
          }
        : {}),
    });
  }

  setText(text: string): this {
    return this._writeTextSpec({ text });
  }

  isBold(): boolean {
    return Boolean(this._readTextSpec().bold);
  }

  isItalic(): boolean {
    return Boolean(this._readTextSpec().italic);
  }

  setBold(bold: boolean): this {
    return this._writeTextSpec({ bold });
  }

  setItalic(italic: boolean): this {
    return this._writeTextSpec({ italic });
  }

  setUnderline(underline: boolean): this {
    return this._writeTextSpec({ underline });
  }

  setStrikethrough(strikethrough: boolean): this {
    return this._writeTextSpec({ strikethrough });
  }

  setFontSize(fontSize: number): this {
    return this._writeTextSpec({ fontSize });
  }

  setFontFamily(fontFamily: string): this {
    return this._writeTextSpec({ fontFamily });
  }

  setColor(color: string, opacity?: number): this {
    return this._writeTextSpec({
      color,
      ...(opacity !== undefined ? { opacity } : {}),
    });
  }

  setGradientFill(
    gradientType: ShapeGradientTypeEnum,
    stops: IShapeGradientStop[],
    angle?: number
  ): this {
    return this._writeTextSpec({
      fill: {
        fillType: ShapeFillEnum.GradientFill,
        gradientType,
        gradientStops: Tools.deepClone(stops),
        ...(angle !== undefined ? { gradientAngle: angle } : {}),
      },
    });
  }

  setImageFill(
    source: string,
    sourceType?: ImageSourceTypeEnum,
    options?: IShapeImageFillOptions
  ): this {
    return this._writeTextSpec({
      fill: {
        fillType: ShapeFillEnum.PictureFill,
        fillImageSource: source,
        ...(sourceType !== undefined ? { fillImageSourceType: sourceType } : {}),
        ...(options?.imageFillMode !== undefined ? { imageFillMode: options.imageFillMode } : {}),
        ...(options?.opacity !== undefined ? { imageOpacity: options.opacity } : {}),
      },
    });
  }

  setNoneFill(): this {
    return this._writeTextSpec({
      fill: { fillType: ShapeFillEnum.NoFill },
    });
  }

  setHorizontalAlign(align: HorizontalAlign): this {
    return this._writeTextSpec({ hAlign: align });
  }

  setVerticalAlign(align: VerticalAlign): this {
    return this._writeTextSpec({ vAlign: align });
  }

  setTextStyle(style: ITextStyle): this {
    const patch: Partial<IShapeText> = {};
    if (style.bl !== undefined) patch.bold = Boolean(style.bl);
    if (style.it !== undefined) patch.italic = Boolean(style.it);
    if (style.ul !== undefined) patch.underline = Boolean(style.ul.s);
    if (style.st !== undefined) patch.strikethrough = Boolean(style.st.s);
    if (style.fs !== undefined) patch.fontSize = style.fs;
    if (style.ff) patch.fontFamily = style.ff;
    if (style.cl?.rgb) patch.color = style.cl.rgb;
    return this._writeTextSpec(patch);
  }
}

// ============================================================================
// 2. FShape (73 methods)
// ============================================================================

export interface FShape extends ISheetFloatingShape {}

export class FShape extends FBase {
  declare protected readonly _host: IFSheetFacadeHost;
  declare protected readonly _shapeId: string;
  declare protected readonly _facadeMode: 'enterprise' | 'pro';

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetFloatingShape,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super();
    for (const internalKey of ['_disposed', '_collection']) {
      if (Object.prototype.hasOwnProperty.call(this, internalKey)) {
        Object.defineProperty(this, internalKey, {
          value: (this as Record<string, unknown>)[internalKey],
          enumerable: false,
          writable: true,
          configurable: true,
        });
      }
    }
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_shapeId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_facadeMode', {
      value: facadeMode,
      enumerable: false,
      configurable: true,
    });
    syncOwnProps(this as Record<string, any>, initialConfig);
  }

  protected _syncFromStore(): ISheetFloatingShape {
    const live = collectWorkbookShapesWithResourceFallback(this._host).find(
      (s) => s.id === this._shapeId
    );
    if (live) {
      syncOwnProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {
      ...(((this as Record<string, any>)._rawConfigSnapshot as Record<string, any>) ?? {}),
    };
    for (const k of Object.keys(this)) {
      if (k.startsWith('_')) continue;
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetFloatingShape;
  }

  /** @internal */
  _applyInternalPatch(patch: Partial<ISheetFloatingShape>): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetFloatingShape = {
      ...cur,
      ...Tools.deepClone(patch),
      id: this._shapeId,
    };
    if ('formula' in patch && !patch.formula) {
      delete nextCfg.formula;
    }
    const ok = this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
      unitId: this._host.getId(),
      shape: nextCfg,
    });
    this._syncFromStore();
    return ok;
  }

  getId(): string {
    return this._shapeId;
  }

  public override ensureNotDisposed(): void {
    super.ensureNotDisposed();
  }

  getHostType(): 'sheets' {
    return 'sheets';
  }

  getConfig(): ISheetFloatingShape {
    return this._syncFromStore();
  }

  getSnapshot(): Record<string, unknown> | null {
    const live = collectWorkbookShapesWithResourceFallback(this._host).find(
      (s) => s.id === this._shapeId
    );
    if (!live) return null;
    return {
      ...Tools.deepClone(live),
      transform: this.getTransform(),
      shapeData: this.getShapeData(),
    };
  }

  getName(): string | undefined {
    return this._syncFromStore().name;
  }

  setName(name?: string): this {
    this._applyInternalPatch({ name });
    return this;
  }

  getDescription(): string | undefined {
    return this._syncFromStore().description;
  }

  setDescription(description?: string): this {
    this._applyInternalPatch({ description });
    return this;
  }

  isVisible(): boolean {
    return this._syncFromStore().visible !== false;
  }

  setVisible(visible: boolean): this {
    this._applyInternalPatch({ visible });
    return this;
  }

  isSelectable(): boolean {
    return this._syncFromStore().selectable !== false;
  }

  setSelectable(selectable: boolean): this {
    this._applyInternalPatch({ selectable });
    return this;
  }

  isConnectorShape(): boolean {
    return isConnectorShapeType(this._syncFromStore().shapeType);
  }

  isCustomShape(): boolean {
    const sd = (this._syncFromStore().shapeData ?? {}) as IBasicShapeData;
    return Boolean(sd.isCustom || sd.customGeometry);
  }

  getShapeType(): any {
    return this._syncFromStore().shapeType ?? null;
  }

  setShapeType(shapeType: ShapeTypeEnum | SheetFloatingShapeType): this {
    const cur = this._syncFromStore();
    const sd = Tools.deepClone((cur.shapeData ?? {}) as IBasicShapeData);
    sd.shapeType = shapeType;
    this._applyInternalPatch({
      shapeType: shapeType as SheetFloatingShapeType,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  getShapeData(): IShapeData | null {
    const cur = this._syncFromStore();
    const sd = Tools.deepClone((cur.shapeData ?? {}) as IBasicShapeData);
    sd.shapeType = sd.shapeType ?? cur.shapeType;
    if (cur.fillColor && !sd.fill) {
      sd.fill = { fillType: ShapeFillEnum.SolidFill, color: cur.fillColor };
    }
    if ((cur.strokeColor || cur.strokeWidth !== undefined) && !sd.stroke) {
      sd.stroke = {
        lineStrokeType: ShapeLineTypeEnum.SolidLine,
        ...(cur.strokeColor ? { color: cur.strokeColor } : {}),
        ...(cur.strokeWidth !== undefined ? { width: cur.strokeWidth } : {}),
      };
    }
    return sd;
  }

  setShapeData(shapeData: IShapeData): this {
    const cloned = Tools.deepClone(shapeData) as IBasicShapeData;
    const patch: Partial<ISheetFloatingShape> = {
      shapeData: cloned as Record<string, unknown>,
    };
    if (cloned.shapeType) {
      patch.shapeType = cloned.shapeType as SheetFloatingShapeType;
    }
    if (cloned.fill?.color) {
      patch.fillColor = cloned.fill.color;
    }
    if (cloned.stroke?.color) {
      patch.strokeColor = cloned.stroke.color;
    }
    if (cloned.stroke?.width !== undefined) {
      patch.strokeWidth = cloned.stroke.width;
    }
    this._applyInternalPatch(patch);
    return this;
  }

  getTransform(): {
    left: number;
    top: number;
    width: number;
    height: number;
    rotation: number;
    flipX: boolean;
    flipY: boolean;
  } | null {
    const cur = this._syncFromStore() as ISheetFloatingShape & {
      flipX?: boolean;
      flipY?: boolean;
    };
    return {
      left: cur.left ?? 0,
      top: cur.top ?? 0,
      width: cur.width ?? 160,
      height: cur.height ?? 64,
      rotation: cur.rotation ?? 0,
      flipX: Boolean(cur.flipX),
      flipY: Boolean(cur.flipY),
    };
  }

  setTransform(transform: {
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    rotation?: number;
    flipX?: boolean;
    flipY?: boolean;
  }): this {
    this._applyInternalPatch(transform as Partial<ISheetFloatingShape>);
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._applyInternalPatch({ left, top });
    return this;
  }

  setSize(width: number, height: number): this {
    this._applyInternalPatch({
      width: Math.max(1, width),
      height: Math.max(1, height),
    });
    return this;
  }

  getRotation(): number {
    return this._syncFromStore().rotation ?? 0;
  }

  setRotation(rotation: number): this {
    this._applyInternalPatch({ rotation });
    return this;
  }

  // Z-Order
  private _reorderAmongSiblings(mode: 'front' | 'back' | 'forward' | 'backward' | number): this {
    const cur = this._syncFromStore();
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const all = [...collectWorkbookShapesWithResourceFallback(this._host)];
    const idx = all.findIndex((s) => s.id === this._shapeId);
    if (idx >= 0) {
      const [item] = all.splice(idx, 1);
      let targetIdx = idx;
      if (mode === 'front') targetIdx = all.length;
      else if (mode === 'back') targetIdx = 0;
      else if (mode === 'forward') targetIdx = Math.min(all.length, idx + 1);
      else if (mode === 'backward') targetIdx = Math.max(0, idx - 1);
      else targetIdx = Math.max(0, Math.min(all.length, Math.floor(mode)));
      item.zIndex = targetIdx;
      all.splice(targetIdx, 0, item);
      all.forEach((s, i) => {
        s.zIndex = i;
      });
      tplSvc.setShapes(this._host.getId(), all);
      this._syncFromStore();
    } else {
      this._applyInternalPatch({ zIndex: typeof mode === 'number' ? mode : (cur.zIndex ?? 0) });
    }
    return this;
  }

  bringToFront(): this {
    return this._reorderAmongSiblings('front');
  }

  sendToBack(): this {
    return this._reorderAmongSiblings('back');
  }

  bringForward(): this {
    return this._reorderAmongSiblings('forward');
  }

  sendBackward(): this {
    return this._reorderAmongSiblings('backward');
  }

  setZOrder(index: number): this {
    return this._reorderAmongSiblings(index);
  }

  // Geometry, Adjust Handles & Connection Sites
  getAdjustHandles(): IShapeAdjustItemResolved[] {
    const cur = this._syncFromStore();
    const sd = (cur.shapeData ?? {}) as IBasicShapeData;
    const adj = sd.adjustValues ?? {};
    return Object.entries(adj).map(([name, value], idx) => ({
      name,
      value: Number(value) || 0,
      x: (cur.left ?? 0) + (idx + 1) * 12,
      y: cur.top ?? 0,
    }));
  }

  setAdjustValues(adjustValues: Record<string, number>): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.adjustValues = { ...(sd.adjustValues ?? {}), ...adjustValues };
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  resetAdjustValues(): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    delete sd.adjustValues;
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  getCustomGeometry(): IPresetShapeConfig | null {
    const sd = (this.getShapeData() ?? {}) as IBasicShapeData;
    return sd.customGeometry ? Tools.deepClone(sd.customGeometry) : null;
  }

  setCustomGeometry(customGeometry: IPresetShapeConfig): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.isCustom = true;
    sd.customGeometry = Tools.deepClone(customGeometry);
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  setCustomGeometryFromSvgPath(options: {
    path: string;
    viewBox?: { width: number; height: number };
  }): this {
    return this.setCustomGeometry({
      pathLst: [
        {
          w: options.viewBox?.width ?? this.getConfig().width,
          h: options.viewBox?.height ?? this.getConfig().height,
          data: options.path,
          stroke: true,
          fill: 'norm',
        },
      ],
    });
  }

  getConnectionSites(): IShapeConnectionSite[] {
    const tf = this.getTransform()!;
    const cx = tf.left + tf.width / 2;
    const cy = tf.top + tf.height / 2;
    return [
      { index: 0, x: cx, y: tf.top, angle: 270 },
      { index: 1, x: tf.left + tf.width, y: cy, angle: 0 },
      { index: 2, x: cx, y: tf.top + tf.height, angle: 90 },
      { index: 3, x: tf.left, y: cy, angle: 180 },
    ];
  }

  getStartConnectInfo(): IShapeRelationItem | null {
    const cur = this._syncFromStore();
    const cxn = (cur.shapeData ?? {}) as ICxnShapeData;
    if (cxn.relation?.from) return Tools.deepClone(cxn.relation.from);
    if (cur.startShapeId) return { shapeId: cur.startShapeId, connectionSiteIndex: 0 };
    return null;
  }

  getEndConnectInfo(): IShapeRelationItem | null {
    const cur = this._syncFromStore();
    const cxn = (cur.shapeData ?? {}) as ICxnShapeData;
    if (cxn.relation?.to) return Tools.deepClone(cxn.relation.to);
    if (cur.endShapeId) return { shapeId: cur.endShapeId, connectionSiteIndex: 0 };
    return null;
  }

  // Fill & Stroke
  setSolidFill(color: string, opacity?: number): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.fill = {
      fillType: ShapeFillEnum.SolidFill,
      color,
      ...(opacity !== undefined ? { opacity } : {}),
    };
    this._applyInternalPatch({
      fillColor: color,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  getFillType(): ShapeFillEnum {
    const cur = this._syncFromStore();
    const sd = (cur.shapeData ?? {}) as IBasicShapeData;
    if (sd.fill?.fillType !== undefined) {
      return sd.fill.fillType;
    }
    return cur.fillColor ? ShapeFillEnum.SolidFill : ShapeFillEnum.NoFill;
  }

  setGradientFill(
    gradientType: ShapeGradientTypeEnum,
    colorStops: IShapeGradientStop[],
    gradientAngleOrOptions?: number | { angle?: number }
  ): this {
    const gradientAngle =
      typeof gradientAngleOrOptions === 'number'
        ? gradientAngleOrOptions
        : gradientAngleOrOptions?.angle;
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.fill = {
      fillType: ShapeFillEnum.GradientFill,
      gradientType,
      gradientStops: Tools.deepClone(colorStops),
      ...(gradientAngle !== undefined ? { gradientAngle } : {}),
    };
    this._applyInternalPatch({
      fillColor: colorStops[0]?.color,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  setImageFill(
    source: string,
    imageSourceType?: ImageSourceTypeEnum,
    options?: IShapeImageFillOptions
  ): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.fill = {
      fillType: ShapeFillEnum.PictureFill,
      fillImageSource: source,
      ...(imageSourceType !== undefined ? { fillImageSourceType: imageSourceType } : {}),
      imageFillMode: options?.imageFillMode ?? ImageFillModeEnum.Stretch,
      ...(options?.opacity !== undefined ? { imageOpacity: options.opacity } : {}),
      ...(options?.rotateWithShape !== undefined
        ? { imageRotateWithShape: options.rotateWithShape }
        : {}),
    };
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  setNoneFill(): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.fill = { fillType: ShapeFillEnum.NoFill };
    this._applyInternalPatch({
      fillColor: undefined,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  setStroke(stroke: IShapeLineStyle): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    sd.stroke = { ...(sd.stroke ?? {}), ...Tools.deepClone(stroke) };
    this._applyInternalPatch({
      ...(stroke.color !== undefined ? { strokeColor: stroke.color } : {}),
      ...(stroke.width !== undefined ? { strokeWidth: stroke.width } : {}),
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  setStrokeColor(color: string): this {
    return this.setStroke({ color, lineStrokeType: ShapeLineTypeEnum.SolidLine });
  }

  setStrokeWidth(width: number): this {
    return this.setStroke({ width });
  }

  setStrokeOpacity(opacity: number): this {
    return this.setStroke({ opacity });
  }

  setStrokeLineType(lineType: ShapeLineTypeEnum): this {
    return this.setStroke({ lineStrokeType: lineType });
  }

  setStrokeLineDashType(lineDashType: ShapeLineDashEnum): this {
    return this.setStroke({ dashType: lineDashType });
  }

  setStrokeLineCapType(lineCapType: ShapeLineCapEnum): this {
    return this.setStroke({ capType: lineCapType });
  }

  setStrokeLineJoinType(lineJoinType: ShapeLineJoinEnum): this {
    return this.setStroke({ lineJoinType });
  }

  // Text
  getShapeText(): FShapeText {
    return new FShapeText(this);
  }

  getText(): any {
    if (this._facadeMode === 'pro') {
      return new FShapeText(this);
    }
    return this._syncFromStore().text ?? '';
  }

  setText(text: string): any {
    const ok = this._applyInternalPatch({
      text,
      shapeData: {
        ...((this.getShapeData() as Record<string, unknown>) ?? {}),
        shapeText: {
          ...(((this.getShapeData() as IBasicShapeData | null)?.shapeText as object) ?? {}),
          text,
        },
      },
    });
    return this._facadeMode === 'pro' ? this : ok;
  }

  getDisplayText(): string {
    const cfg = this._syncFromStore();
    const sheet = resolveWorksheetOnWorkbook(this._host.getWorkbook(), cfg.sheetId);
    if (!sheet) return cfg.text ?? '';
    return resolveShapeDisplayText(sheet.getConfig(), cfg);
  }

  getResolvedText(): string {
    return this.getDisplayText();
  }

  // Formula-bound Shape APIs
  isFormulaShape(): boolean {
    const cur = this._syncFromStore();
    const fb = ((cur.shapeData ?? {}) as IBasicShapeData).formulaBinding;
    return Boolean(cur.formula || fb?.formula);
  }

  getFormula(): any {
    const cur = this._syncFromStore();
    const fb = ((cur.shapeData ?? {}) as IBasicShapeData).formulaBinding;
    const raw = cur.formula ?? fb?.formula;
    if (this._facadeMode === 'pro') {
      return raw ?? null;
    }
    return raw;
  }

  setFormula(optionsOrFormula: ISetShapeFormulaOptions | string): any {
    if (typeof optionsOrFormula === 'string') {
      const trimmed = optionsOrFormula.trim();
      const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
      if (trimmed === '') {
        delete sd.formulaBinding;
      } else {
        sd.formulaBinding = {
          ...(sd.formulaBinding ?? { formula: trimmed }),
          formula: trimmed,
        };
      }
      const ok = this._applyInternalPatch({
        formula: trimmed === '' ? undefined : trimmed,
        shapeData: sd as Record<string, unknown>,
      });
      return this._facadeMode === 'pro' ? this : ok;
    }

    const formula = optionsOrFormula.formula.trim();
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    const pattern =
      typeof optionsOrFormula.numberFormat === 'string'
        ? optionsOrFormula.numberFormat
        : optionsOrFormula.numberFormat?.pattern;
    sd.formulaBinding = {
      formula,
      ...(optionsOrFormula.animationEnabled !== undefined
        ? { animationEnabled: optionsOrFormula.animationEnabled }
        : {}),
      ...(pattern ? { numberFormat: { pattern } } : {}),
      ...(optionsOrFormula.externalReferences
        ? { externalReferences: Tools.deepClone(optionsOrFormula.externalReferences) }
        : {}),
    };
    this._applyInternalPatch({
      formula,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  removeFormula(): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    delete sd.formulaBinding;
    this._applyInternalPatch({
      formula: undefined,
      shapeData: sd as Record<string, unknown>,
    });
    return this;
  }

  getFormulaResult(): IFormulaShapeResult | null {
    if (!this.isFormulaShape()) return null;
    const displayText = this.getDisplayText();
    if (!displayText) {
      return { status: FormulaShapeResultStatus.EMPTY, value: null, displayText: '' };
    }
    if (isFormulaErrorToken(displayText)) {
      return { status: FormulaShapeResultStatus.ERROR, value: displayText, displayText };
    }
    const asNum = Number(displayText);
    const val = !Number.isNaN(asNum) && displayText.trim() !== '' ? asNum : displayText;
    return {
      status: FormulaShapeResultStatus.SUCCESS,
      value: val,
      displayText,
    };
  }

  getFormulaNumberFormat(): string | null {
    const fb = ((this.getShapeData() ?? {}) as IBasicShapeData).formulaBinding;
    return fb?.numberFormat?.pattern ?? null;
  }

  setFormulaNumberFormat(pattern: string): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    const f = this._syncFromStore().formula ?? sd.formulaBinding?.formula ?? '';
    sd.formulaBinding = {
      ...(sd.formulaBinding ?? { formula: f }),
      numberFormat: { pattern },
    };
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  isFormulaAnimationEnabled(): boolean {
    const fb = ((this.getShapeData() ?? {}) as IBasicShapeData).formulaBinding;
    return Boolean(fb?.animationEnabled);
  }

  setFormulaAnimationEnabled(enabled: boolean): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as IBasicShapeData);
    const f = this._syncFromStore().formula ?? sd.formulaBinding?.formula ?? '';
    sd.formulaBinding = {
      ...(sd.formulaBinding ?? { formula: f }),
      animationEnabled: enabled,
    };
    this._applyInternalPatch({ shapeData: sd as Record<string, unknown> });
    return this;
  }

  // SmartArt manipulation
  isSmartArt(): boolean {
    const cur = this._syncFromStore();
    const sd = (cur.shapeData ?? {}) as { smartArt?: ISmartArtData; shapeType?: string };
    return cur.shapeType === (ShapeTypeEnum.SmartArt as any) || Boolean(sd.smartArt);
  }

  getSmartArtData(): ISmartArtData | null {
    const sd = (this._syncFromStore().shapeData ?? {}) as { smartArt?: ISmartArtData };
    return sd.smartArt ? Tools.deepClone(sd.smartArt) : null;
  }

  setSmartArtData(data: ISmartArtData): this {
    const sd = Tools.deepClone((this.getShapeData() ?? {}) as Record<string, unknown>);
    sd.shapeType = ShapeTypeEnum.SmartArt;
    sd.smartArt = Tools.deepClone(data);
    this._applyInternalPatch({
      shapeType: ShapeTypeEnum.SmartArt as unknown as SheetFloatingShapeType,
      shapeData: sd,
    });
    return this;
  }

  setSmartArtDirection(direction: SmartArtDirectionEnum): this {
    const cur = this.getSmartArtData() ?? { layoutId: 'basicProcess', nodes: [] };
    cur.direction = direction;
    return this.setSmartArtData(cur);
  }

  setSmartArtLayout(id: string, category?: SmartArtCategoryEnum): this {
    const cur = this.getSmartArtData() ?? { layoutId: id, nodes: [] };
    cur.layoutId = id;
    if (category !== undefined) cur.category = category;
    return this.setSmartArtData(cur);
  }

  insertSmartArtNode(options: {
    targetNodeId?: string;
    position?: SmartArtInsertPositionEnum | 'before' | 'after' | 'child';
    node?: Partial<ISmartArtDataNode>;
    text?: string;
  }): this {
    const cur = this.getSmartArtData() ?? { layoutId: 'basicProcess', nodes: [] };
    const newNode: ISmartArtDataNode = {
      id: options.node?.id || `sa_node_${generateRandomId(5)}`,
      text: options.text ?? options.node?.text ?? '',
      ...(options.node?.role ? { role: options.node.role } : {}),
      ...(options.node?.fontSizeMode ? { fontSizeMode: options.node.fontSizeMode } : {}),
    };
    const posStr = String(options.position ?? '');
    if (
      (options.position === SmartArtInsertPositionEnum.Child ||
        options.position === SmartArtInsertPositionEnum.Below ||
        options.position === SmartArtInsertPositionEnum.Assistant ||
        posStr === 'child' ||
        posStr === 'below' ||
        posStr === 'assistant') &&
      options.targetNodeId
    ) {
      newNode.parentId = options.targetNodeId;
      if (
        (options.position === SmartArtInsertPositionEnum.Assistant || posStr === 'assistant') &&
        !newNode.role
      ) {
        newNode.role = SmartArtNodeRoleEnum.Assistant;
      }
    }
    const idx = options.targetNodeId
      ? cur.nodes.findIndex((n) => n.id === options.targetNodeId)
      : -1;
    if (
      idx >= 0 &&
      (options.position === SmartArtInsertPositionEnum.Before ||
        options.position === SmartArtInsertPositionEnum.Above ||
        posStr === 'before' ||
        posStr === 'above')
    ) {
      cur.nodes.splice(idx, 0, newNode);
    } else if (idx >= 0) {
      cur.nodes.splice(idx + 1, 0, newNode);
    } else {
      cur.nodes.push(newNode);
    }
    return this.setSmartArtData(cur);
  }

  deleteSmartArtNode(nodeId: string): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    cur.nodes = cur.nodes.filter((n) => n.id !== nodeId && n.parentId !== nodeId);
    return this.setSmartArtData(cur);
  }

  moveSmartArtNode(options: {
    nodeId: string;
    targetNodeId: string;
    position?: SmartArtInsertPositionEnum | 'before' | 'after' | 'child';
  }): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    const nodeIdx = cur.nodes.findIndex((n) => n.id === options.nodeId);
    if (nodeIdx < 0) return this;
    const [moved] = cur.nodes.splice(nodeIdx, 1);
    const movePos = String(options.position ?? '');
    if (
      options.position === SmartArtInsertPositionEnum.Child ||
      options.position === SmartArtInsertPositionEnum.Below ||
      options.position === SmartArtInsertPositionEnum.Assistant ||
      movePos === 'child' ||
      movePos === 'below' ||
      movePos === 'assistant'
    ) {
      moved.parentId = options.targetNodeId;
      if (options.position === SmartArtInsertPositionEnum.Assistant || movePos === 'assistant') {
        moved.role = SmartArtNodeRoleEnum.Assistant;
      }
    }
    const targetIdx = cur.nodes.findIndex((n) => n.id === options.targetNodeId);
    if (targetIdx < 0) {
      cur.nodes.push(moved);
    } else if (
      options.position === SmartArtInsertPositionEnum.Before ||
      options.position === SmartArtInsertPositionEnum.Above ||
      movePos === 'before' ||
      movePos === 'above'
    ) {
      cur.nodes.splice(targetIdx, 0, moved);
    } else {
      cur.nodes.splice(targetIdx + 1, 0, moved);
    }
    return this.setSmartArtData(cur);
  }

  promoteSmartArtNode(nodeId: string): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    const node = cur.nodes.find((n) => n.id === nodeId);
    if (node?.parentId) {
      const parent = cur.nodes.find((n) => n.id === node.parentId);
      node.parentId = parent?.parentId;
    }
    return this.setSmartArtData(cur);
  }

  demoteSmartArtNode(nodeId: string): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    const idx = cur.nodes.findIndex((n) => n.id === nodeId);
    if (idx > 0) {
      cur.nodes[idx].parentId = cur.nodes[idx - 1].id;
    }
    return this.setSmartArtData(cur);
  }

  updateSmartArtNode(
    nodeId: string,
    update: Partial<Pick<ISmartArtDataNode, 'fontSizeMode' | 'role' | 'text'>>
  ): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    const hit = cur.nodes.find((n) => n.id === nodeId);
    if (hit) Object.assign(hit, update);
    return this.setSmartArtData(cur);
  }

  updateSmartArtPresentationShape(
    presentationShapeId: string,
    update: Partial<Pick<ISmartArtPresentationShape, 'shapeData' | 'transform'>>
  ): this {
    const cur = this.getSmartArtData();
    if (!cur) return this;
    cur.presentationShapes = cur.presentationShapes ?? [];
    const hit = cur.presentationShapes.find((p) => p.id === presentationShapeId);
    if (hit) {
      Object.assign(hit, Tools.deepClone(update));
    } else {
      cur.presentationShapes.push({ id: presentationShapeId, ...Tools.deepClone(update) });
    }
    return this.setSmartArtData(cur);
  }

  convertSmartArtToShapes(): FShape[] {
    const cur = this.getSmartArtData();
    const cfg = this._syncFromStore();
    if (!cur || cur.nodes.length === 0) return [this];
    const created: FShape[] = [];
    const stepW = Math.max(80, Math.floor((cfg.width || 320) / cur.nodes.length));
    cur.nodes.forEach((node, idx) => {
      const childCfg = normalizeShapeCreateInput(
        {
          sheetId: cfg.sheetId,
          shapeType: ShapeTypeEnum.RoundRect,
          text: node.text ?? '',
          left: (cfg.left ?? 80) + idx * (stepW + 12),
          top: cfg.top ?? 80,
          width: stepW,
          height: cfg.height ?? 64,
        },
        cfg.sheetId
      );
      this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
        unitId: this._host.getId(),
        shape: childCfg,
      });
      created.push(new FSheetShape(this._host, childCfg, this._facadeMode));
    });
    this.remove();
    return created;
  }

  // Comments
  async createCommentAsync(
    content: string | Record<string, unknown>,
    options?: { id?: string; author?: string }
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const comments = [...(cur.comments ?? [])];
    const text =
      typeof content === 'string'
        ? content
        : String((content as any)?.text ?? (content as any)?.body?.dataStream ?? '');
    comments.push({
      id: options?.id || `cmt_${generateRandomId(6)}`,
      shapeId: this._shapeId,
      text,
      content,
      author: options?.author ?? 'User',
      createdAt: Date.now(),
    });
    return this._applyInternalPatch({ comments });
  }

  getComments(): Array<Record<string, unknown>> {
    return Tools.deepClone(this._syncFromStore().comments ?? []);
  }

  async listCommentsAsync(): Promise<Array<Record<string, unknown>>> {
    return this.getComments();
  }

  update(input: ISheetShapeInsertInput): any {
    const cur = this._syncFromStore();
    const merged: Partial<ISheetFloatingShape> = {
      ...Tools.deepClone(input as Partial<ISheetFloatingShape>),
    };
    if (input.transform) {
      if (input.transform.left !== undefined) merged.left = input.transform.left;
      if (input.transform.top !== undefined) merged.top = input.transform.top;
      if (input.transform.width !== undefined) merged.width = input.transform.width;
      if (input.transform.height !== undefined) merged.height = input.transform.height;
      if (input.transform.rotation !== undefined) merged.rotation = input.transform.rotation;
    }
    if (input.shapeData) {
      merged.shapeData = {
        ...(cur.shapeData ?? {}),
        ...Tools.deepClone(input.shapeData as Record<string, unknown>),
      };
    }
    const ok = this._applyInternalPatch(merged);
    return this._facadeMode === 'pro' ? this : ok;
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetShapeCommand.id, {
      unitId: this._host.getId(),
      shapeId: this._shapeId,
    });
  }

  toJSON(): ISheetFloatingShape {
    return this.getConfig();
  }
}

// ============================================================================
// 3. Sheet Placement Helpers + FSheetShape & FConnectorShape
// ============================================================================

function computeSheetShapePlacement(
  host: IFSheetFacadeHost,
  shapeId: string
): ISheetDrawingPlacement | null {
  const live = collectWorkbookShapesWithResourceFallback(host).find((s) => s.id === shapeId);
  if (!live) return null;
  if (live.placement) {
    return Tools.deepClone(live.placement as unknown as ISheetDrawingPlacement);
  }
  const sheet = resolveWorksheetOnWorkbook(host.getWorkbook(), live.sheetId);
  const sheetCfg = sheet?.getConfig() ?? {};
  const fromAnchor = sheetPxToAnchorCell(sheetCfg, live.left ?? 0, live.top ?? 0);
  return {
    kind: SheetDrawingAnchorType.Position,
    from: {
      row: fromAnchor.row,
      column: fromAnchor.col,
      rowOffset: Math.round((fromAnchor.rowOffEmu / 9525) * 100) / 100,
      columnOffset: Math.round((fromAnchor.colOffEmu / 9525) * 100) / 100,
    },
    width: live.width ?? 160,
    height: live.height ?? 64,
  };
}

function applySheetShapePlacement(
  shape: FShape,
  host: IFSheetFacadeHost,
  placement: ISheetDrawingPlacementInput
): boolean {
  const cur = shape.getConfig();
  const sheet = resolveWorksheetOnWorkbook(host.getWorkbook(), cur.sheetId);
  const sheetCfg = sheet?.getConfig() ?? {};

  if ('bounds' in placement) {
    const b = placement.bounds;
    const fromA = sheetPxToAnchorCell(sheetCfg, b.left, b.top);
    const toA = sheetPxToAnchorCell(sheetCfg, b.left + b.width, b.top + b.height);
    const resolved: ISheetDrawingPlacement =
      placement.kind === SheetDrawingAnchorType.Both || placement.kind === '1'
        ? {
            kind: SheetDrawingAnchorType.Both,
            from: {
              row: fromA.row,
              column: fromA.col,
              rowOffset: Math.round((fromA.rowOffEmu / 9525) * 100) / 100,
              columnOffset: Math.round((fromA.colOffEmu / 9525) * 100) / 100,
            },
            to: {
              row: toA.row,
              column: toA.col,
              rowOffset: Math.round((toA.rowOffEmu / 9525) * 100) / 100,
              columnOffset: Math.round((toA.colOffEmu / 9525) * 100) / 100,
            },
          }
        : placement.kind === SheetDrawingAnchorType.None || placement.kind === '2'
          ? {
              kind: SheetDrawingAnchorType.None,
              left: b.left,
              top: b.top,
              width: b.width,
              height: b.height,
            }
          : {
              kind: SheetDrawingAnchorType.Position,
              from: {
                row: fromA.row,
                column: fromA.col,
                rowOffset: Math.round((fromA.rowOffEmu / 9525) * 100) / 100,
                columnOffset: Math.round((fromA.colOffEmu / 9525) * 100) / 100,
              },
              width: b.width,
              height: b.height,
            };
    return shape._applyInternalPatch({
      left: b.left,
      top: b.top,
      width: b.width,
      height: b.height,
      placement: resolved as unknown as Record<string, unknown>,
    });
  }

  if (placement.kind === SheetDrawingAnchorType.None || String(placement.kind) === '2') {
    const nonePlc = placement as { left: number; top: number; width: number; height: number };
    return shape._applyInternalPatch({
      left: nonePlc.left,
      top: nonePlc.top,
      width: nonePlc.width,
      height: nonePlc.height,
      placement: Tools.deepClone(placement) as unknown as Record<string, unknown>,
    });
  }

  const anchoredPlc = placement as {
    kind: SheetDrawingAnchorType;
    from: { row: number; column: number; rowOffset: number; columnOffset: number };
    to?: { row: number; column: number; rowOffset: number; columnOffset: number };
    width?: number;
    height?: number;
  };
  const startPx = anchorCellToSheetPx(sheetCfg, {
    col: anchoredPlc.from.column,
    row: anchoredPlc.from.row,
    colOffEmu: Math.round(anchoredPlc.from.columnOffset * 9525),
    rowOffEmu: Math.round(anchoredPlc.from.rowOffset * 9525),
  });

  if (
    (anchoredPlc.kind === SheetDrawingAnchorType.Both || String(anchoredPlc.kind) === '1') &&
    anchoredPlc.to
  ) {
    const endPx = anchorCellToSheetPx(sheetCfg, {
      col: anchoredPlc.to.column,
      row: anchoredPlc.to.row,
      colOffEmu: Math.round(anchoredPlc.to.columnOffset * 9525),
      rowOffEmu: Math.round(anchoredPlc.to.rowOffset * 9525),
    });
    return shape._applyInternalPatch({
      left: startPx.x,
      top: startPx.y,
      width: Math.max(1, endPx.x - startPx.x),
      height: Math.max(1, endPx.y - startPx.y),
      placement: Tools.deepClone(placement) as unknown as Record<string, unknown>,
    });
  }

  return shape._applyInternalPatch({
    left: startPx.x,
    top: startPx.y,
    width: anchoredPlc.width ?? 160,
    height: anchoredPlc.height ?? 64,
    placement: Tools.deepClone(placement) as unknown as Record<string, unknown>,
  });
}

export class FSheetShape extends FShape {
  getPlacement(): ISheetDrawingPlacement | null {
    return computeSheetShapePlacement(this._host, this._shapeId);
  }

  setPlacement(placement: ISheetDrawingPlacementInput): boolean {
    return applySheetShapePlacement(this, this._host, placement);
  }

  /**
   * Dual-mode `setPosition`:
   * - In official `FWorksheet` Pro mode (`(anchorRowPos, anchorColPos, rowOffset, columnOffset)`):
   *   anchors the shape to `(row, col)` + pixel offsets and returns `this`.
   * - In `FEnterpriseWorkbook` mode (`(left, top, width?, height?)`):
   *   updates pixel rectangle and returns `boolean` (`true`).
   */
  setPosition(
    arg0: number,
    arg1: number,
    arg2?: number,
    arg3?: number
  ): any {
    if (this._facadeMode === 'pro') {
      const cur = this._syncFromStore();
      const row = Math.max(0, Math.floor(arg0));
      const col = Math.max(0, Math.floor(arg1));
      const rowOffset = arg2 ?? 0;
      const colOffset = arg3 ?? 0;
      this.setPlacement({
        kind: SheetDrawingAnchorType.Position,
        from: { row, column: col, rowOffset, columnOffset: colOffset },
        width: cur.width ?? 160,
        height: cur.height ?? 64,
      });
      return this;
    }

    return this._applyInternalPatch({
      left: arg0,
      top: arg1,
      ...(arg2 !== undefined ? { width: arg2 } : {}),
      ...(arg3 !== undefined ? { height: arg3 } : {}),
    });
  }
}

export class FConnectorShape extends FShape {
  override isConnectorShape(): boolean {
    return true;
  }

  getPlacement(): ISheetDrawingPlacement | null {
    return computeSheetShapePlacement(this._host, this._shapeId);
  }

  setPlacement(placement: ISheetDrawingPlacementInput): boolean {
    return applySheetShapePlacement(this, this._host, placement);
  }

  setPosition(
    anchorRowPos: number,
    anchorColPos: number,
    rowOffset = 0,
    columnOffset = 0
  ): this {
    const cur = this._syncFromStore();
    this.setPlacement({
      kind: SheetDrawingAnchorType.Position,
      from: {
        row: Math.max(0, Math.floor(anchorRowPos)),
        column: Math.max(0, Math.floor(anchorColPos)),
        rowOffset,
        columnOffset,
      },
      width: cur.width ?? 160,
      height: cur.height ?? 64,
    });
    return this;
  }

  private _readCxnData(): ICxnShapeData {
    return Tools.deepClone((this.getShapeData() ?? {}) as ICxnShapeData);
  }

  private _resolveBoundPoint(binding: IShapeRelationItem | undefined): IShapePoint | null {
    if (!binding?.shapeId) return null;
    const targetCfg = collectWorkbookShapesWithResourceFallback(this._host).find(
      (s) => s.id === binding.shapeId
    );
    if (!targetCfg) return null;
    const targetShape = new FSheetShape(this._host, targetCfg, 'pro');
    const sites = targetShape.getConnectionSites();
    const hit = sites.find((s) => s.index === binding.connectionSiteIndex) ?? sites[0];
    return hit ? { x: hit.x, y: hit.y } : null;
  }

  private _recomputeConnectorBoundsAndRoute(cxn: ICxnShapeData): Partial<ISheetFloatingShape> {
    const cur = this._syncFromStore();
    const startPt =
      this._resolveBoundPoint(cxn.relation?.from) ??
      cxn.points?.[0] ?? { x: cur.left ?? 0, y: cur.top ?? 0 };
    const endPt =
      this._resolveBoundPoint(cxn.relation?.to) ??
      (cxn.points && cxn.points.length > 1
        ? cxn.points[cxn.points.length - 1]
        : { x: (cur.left ?? 0) + (cur.width ?? 120), y: (cur.top ?? 0) + (cur.height ?? 60) });

    const sType = String(cxn.shapeType ?? cur.shapeType ?? '');
    let points: IShapePoint[];
    if (sType.toLowerCase().includes('bent')) {
      const midX = Math.round(((startPt.x + endPt.x) / 2) * 10) / 10;
      points = [startPt, { x: midX, y: startPt.y }, { x: midX, y: endPt.y }, endPt];
    } else {
      points = [startPt, endPt];
    }
    cxn.points = points;

    const left = Math.min(startPt.x, endPt.x);
    const top = Math.min(startPt.y, endPt.y);
    const width = Math.max(1, Math.abs(endPt.x - startPt.x));
    const height = Math.max(1, Math.abs(endPt.y - startPt.y));

    return {
      left,
      top,
      width,
      height,
      startShapeId: cxn.relation?.from?.shapeId,
      endShapeId: cxn.relation?.to?.shapeId,
      arrowEnd:
        cxn.ln?.endArrow?.type !== undefined && cxn.ln.endArrow.type !== ShapeArrowTypeEnum.None,
      shapeData: cxn as Record<string, unknown>,
    };
  }

  bindStart(targetShapeId: string, connectionSiteIndex = 0): this {
    const cxn = this._readCxnData();
    cxn.relation = {
      ...(cxn.relation ?? {}),
      from: { shapeId: targetShapeId, connectionSiteIndex },
    };
    this._applyInternalPatch(this._recomputeConnectorBoundsAndRoute(cxn));
    return this;
  }

  bindEnd(targetShapeId: string, connectionSiteIndex = 0): this {
    const cxn = this._readCxnData();
    cxn.relation = {
      ...(cxn.relation ?? {}),
      to: { shapeId: targetShapeId, connectionSiteIndex },
    };
    this._applyInternalPatch(this._recomputeConnectorBoundsAndRoute(cxn));
    return this;
  }

  unbindStart(): this {
    const cxn = this._readCxnData();
    if (cxn.relation) delete cxn.relation.from;
    this._applyInternalPatch({
      startShapeId: undefined,
      shapeData: cxn as Record<string, unknown>,
    });
    return this;
  }

  unbindEnd(): this {
    const cxn = this._readCxnData();
    if (cxn.relation) delete cxn.relation.to;
    this._applyInternalPatch({
      endShapeId: undefined,
      shapeData: cxn as Record<string, unknown>,
    });
    return this;
  }

  getStartEndpoint(): IConnectorEndpoint | null {
    const cur = this._syncFromStore();
    const cxn = this._readCxnData();
    const binding = cxn.relation?.from ?? null;
    const point =
      (binding ? this._resolveBoundPoint(binding) : null) ??
      cxn.points?.[0] ?? { x: cur.left ?? 0, y: cur.top ?? 0 };
    return { point, binding };
  }

  getEndEndpoint(): IConnectorEndpoint | null {
    const cur = this._syncFromStore();
    const cxn = this._readCxnData();
    const binding = cxn.relation?.to ?? null;
    const pts = cxn.points ?? [];
    const point =
      (binding ? this._resolveBoundPoint(binding) : null) ??
      (pts.length > 1
        ? pts[pts.length - 1]
        : { x: (cur.left ?? 0) + (cur.width ?? 120), y: (cur.top ?? 0) + (cur.height ?? 60) });
    return { point, binding };
  }

  setStartPoint(point: IShapePoint): this {
    const cxn = this._readCxnData();
    if (cxn.relation) delete cxn.relation.from;
    const endEp = this.getEndEndpoint()!.point;
    cxn.points = [Tools.deepClone(point), endEp];
    this._applyInternalPatch(this._recomputeConnectorBoundsAndRoute(cxn));
    return this;
  }

  setEndPoint(point: IShapePoint): this {
    const cxn = this._readCxnData();
    if (cxn.relation) delete cxn.relation.to;
    const startEp = this.getStartEndpoint()!.point;
    cxn.points = [startEp, Tools.deepClone(point)];
    this._applyInternalPatch(this._recomputeConnectorBoundsAndRoute(cxn));
    return this;
  }

  getStartArrow(): IConnectorArrow | null {
    const cxn = this._readCxnData();
    const arr = cxn.ln?.startArrow;
    return {
      type: arr?.type ?? ShapeArrowTypeEnum.None,
      size: arr?.size ?? ShapeArrowSizeEnum.Medium,
    };
  }

  getEndArrow(): IConnectorArrow | null {
    const cur = this._syncFromStore();
    const cxn = this._readCxnData();
    const arr = cxn.ln?.endArrow;
    return {
      type:
        arr?.type ?? (cur.arrowEnd ? ShapeArrowTypeEnum.Arrow : ShapeArrowTypeEnum.None),
      size: arr?.size ?? ShapeArrowSizeEnum.Medium,
    };
  }

  setStartArrow(type: ShapeArrowTypeEnum, size: ShapeArrowSizeEnum = ShapeArrowSizeEnum.Medium): this {
    const cxn = this._readCxnData();
    cxn.ln = {
      ...(cxn.ln ?? {}),
      startArrow: { type, size },
    };
    this._applyInternalPatch({ shapeData: cxn as Record<string, unknown> });
    return this;
  }

  setEndArrow(type: ShapeArrowTypeEnum, size: ShapeArrowSizeEnum = ShapeArrowSizeEnum.Medium): this {
    const cxn = this._readCxnData();
    cxn.ln = {
      ...(cxn.ln ?? {}),
      endArrow: { type, size },
    };
    this._applyInternalPatch({
      arrowEnd: type !== ShapeArrowTypeEnum.None,
      shapeData: cxn as Record<string, unknown>,
    });
    return this;
  }

  getRoutePoints(): IShapePoint[] | null {
    const cxn = this._readCxnData();
    if (cxn.points && cxn.points.length > 0) {
      return Tools.deepClone(cxn.points);
    }
    const s = this.getStartEndpoint()!.point;
    const e = this.getEndEndpoint()!.point;
    return [s, e];
  }

  setRoutePoints(points: IShapePoint[]): this {
    const cxn = this._readCxnData();
    cxn.points = Tools.deepClone(points);
    this._applyInternalPatch({ shapeData: cxn as Record<string, unknown> });
    return this;
  }

  override setShapeData(shapeData: IShapeData): this {
    return super.setShapeData(shapeData);
  }

  override setShapeType(shapeType: ShapeTypeEnum | SheetFloatingShapeType): this {
    return super.setShapeType(shapeType);
  }
}

export function instantiateProSheetShape(
  host: IFSheetFacadeHost,
  config: ISheetFloatingShape
): FSheetShape | FConnectorShape {
  if (isConnectorShapeType(config.shapeType)) {
    return new FConnectorShape(host, config, 'pro');
  }
  return new FSheetShape(host, config, 'pro');
}
