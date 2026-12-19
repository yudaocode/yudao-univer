import {
  BooleanNumber,
  generateRandomId,
  HorizontalAlign,
  type ICommandService,
  type IDocumentData,
  type Injector,
  type ITextStyle,
  Tools,
  VerticalAlign,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  AddSlideElementCommand,
  createInitialSmartArtData,
  DeleteSlideElementsCommand,
  documentDataToPlainText,
  type IBasicShapeData,
  type IConnectorEndpointInput,
  type IConnectorPoint,
  type ICustomShapePath,
  type ICxnShapeData,
  type IPresetShapeConfig,
  type IShapeAdjustHandle,
  type IShapeConnectInfo,
  type IShapeConnectionSite,
  type IShapeData,
  type IShapeGradientFill,
  type IShapeImageFill,
  type IShapeLineStyle,
  type IShapeTextBoxOptions,
  type IShapeTextData,
  type ISlideConnectorElement,
  type ISlideDrawingTransform,
  type ISlideElement,
  type ISlideShapeElement,
  type ISlideSmartArtElement,
  type ISlideTextElement,
  type ISmartArtData,
  type ISmartArtNode,
  type ISmartArtPresentationShape,
  type ISmartArtShapeData,
  mapInternalShapeToPreset,
  mapPresetToInternalShape,
  plainTextToDocumentData,
  rebuildSmartArtPresentationShapes,
  resolveSmartArtCategoryAndLayout,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  type ShapeLineCapEnum,
  type ShapeLineDashEnum,
  type ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeTextVerticalAlign,
  ShapeTypeEnum,
  type SlideUnitModel,
  type SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtPresentationShapeRoleEnum,
  SmartArtTextFontSizeModeEnum,
  smartArtDataToItems,
  smartArtItemsToData,
} from '@yudaocode/univer-slides';
import { FPageElement } from './f-page-element';

export class FShapeText extends FBase {
  constructor(private readonly _shape: FShape) {
    super();
  }

  private _readTextData(): IShapeTextData {
    const el = this._shape.getData();
    if (!el) {
      return { isRichText: false, isHorizontal: true, text: '' };
    }
    const existing = el.shapeData?.shapeText;
    const plain =
      el.type === 'text' || el.type === 'shape'
        ? (el.text ?? existing?.text ?? '')
        : el.type === 'connector'
          ? (el.label ?? existing?.text ?? '')
          : (existing?.text ?? '');
    return {
      ...(existing ? Tools.deepClone(existing) : {}),
      isRichText: existing?.isRichText ?? Boolean(existing?.dataModel?.doc),
      isHorizontal: existing?.isHorizontal ?? true,
      text: plain,
    };
  }

  private _commitTextData(next: IShapeTextData, extraPatch?: Partial<ISlideElement>): this {
    const el = this._shape.getData();
    if (!el) return this;
    const shapeData: IShapeData = {
      ...(el.shapeData ? Tools.deepClone(el.shapeData) : {}),
      shapeText: next,
    };
    const patch: Record<string, unknown> = {
      shapeData,
      ...(extraPatch ?? {}),
    };
    if (el.type === 'text' || el.type === 'shape') {
      patch.text = next.text ?? '';
    } else if (el.type === 'connector') {
      patch.label = next.text ?? '';
    }
    this._shape.update(patch as Partial<ISlideElement>);
    return this;
  }

  getPlainText(): string {
    return this._readTextData().text ?? '';
  }

  getRichText(): IDocumentData | undefined {
    const td = this._readTextData();
    if (td.dataModel?.doc) return Tools.deepClone(td.dataModel.doc);
    return plainTextToDocumentData(td.text ?? '', td.style);
  }

  getTextBoxOptions(): IShapeTextBoxOptions {
    const td = this._readTextData();
    return (
      td.textBoxOptions ?? {
        textDirection: td.textDirection,
        autoFitType: td.autoFitType,
        textWrap: td.textWrap,
      }
    );
  }

  setText(text: string): this {
    const td = this._readTextData();
    td.text = String(text ?? '');
    td.isRichText = false;
    td.dataModel = { doc: plainTextToDocumentData(td.text, td.style) };
    return this._commitTextData(td);
  }

  setRichText(doc: IDocumentData): this {
    const td = this._readTextData();
    td.isRichText = true;
    td.dataModel = { doc: Tools.deepClone(doc) };
    td.text = documentDataToPlainText(doc);
    return this._commitTextData(td);
  }

  setTextStyle(style: ITextStyle): this {
    const td = this._readTextData();
    td.style = { ...(td.style ?? {}), ...Tools.deepClone(style) };
    const extra: Record<string, unknown> = {};
    if (style.fs !== undefined) {
      td.fontSize = style.fs;
      extra.fontSize = style.fs;
    }
    if (style.ff !== undefined) {
      td.fontFamily = style.ff ?? undefined;
      extra.fontFamily = style.ff ?? undefined;
    }
    if (style.bl !== undefined) {
      const isBold = style.bl === BooleanNumber.TRUE || Boolean(style.bl);
      td.bold = isBold;
      extra.bold = isBold;
    }
    if (style.it !== undefined) {
      const isIt = style.it === BooleanNumber.TRUE || Boolean(style.it);
      td.italic = isIt;
      extra.italic = isIt;
    }
    if (style.ul?.s !== undefined) {
      td.underline = style.ul.s === BooleanNumber.TRUE;
      extra.underline = td.underline;
    }
    if (style.st?.s !== undefined) {
      td.strikethrough = style.st.s === BooleanNumber.TRUE;
      extra.strikethrough = td.strikethrough;
    }
    if (style.cl?.rgb) {
      td.color = style.cl.rgb;
      const el = this._shape.getData();
      if (el?.type === 'shape') extra.textColor = style.cl.rgb;
      else extra.color = style.cl.rgb;
    }
    return this._commitTextData(td, extra as Partial<ISlideElement>);
  }

  setBold(bold = true): this {
    return this.setTextStyle({ bl: bold ? BooleanNumber.TRUE : BooleanNumber.FALSE });
  }

  setItalic(italic = true): this {
    return this.setTextStyle({ it: italic ? BooleanNumber.TRUE : BooleanNumber.FALSE });
  }

  setUnderline(underline = true): this {
    return this.setTextStyle({ ul: { s: underline ? BooleanNumber.TRUE : BooleanNumber.FALSE } });
  }

  setStrikethrough(strike = true): this {
    return this.setTextStyle({ st: { s: strike ? BooleanNumber.TRUE : BooleanNumber.FALSE } });
  }

  setFontSize(fontSize: number): this {
    return this.setTextStyle({ fs: Math.max(1, fontSize) });
  }

  setFontFamily(fontFamily: string): this {
    return this.setTextStyle({ ff: fontFamily });
  }

  setColor(color: string, opacity?: number): this {
    const td = this._readTextData();
    td.color = color;
    if (opacity !== undefined) td.opacity = opacity;
    td.textFill = {
      fillType: ShapeFillEnum.SolidFill,
      color,
      opacity,
    };
    const el = this._shape.getData();
    const extra: Record<string, unknown> =
      el?.type === 'shape' ? { textColor: color } : { color };
    td.style = { ...(td.style ?? {}), cl: { rgb: color } };
    return this._commitTextData(td, extra as Partial<ISlideElement>);
  }

  setGradientFill(
    gradient:
      | IShapeGradientFill
      | { stops: Array<{ offset?: number; position?: number; color: string; opacity?: number }>; angle?: number; gradientType?: ShapeGradientTypeEnum }
  ): this {
    const td = this._readTextData();
    td.textFill = {
      fillType: ShapeFillEnum.GradientFill,
      gradientType: gradient.gradientType ?? ShapeGradientTypeEnum.Linear,
      gradientAngle: gradient.angle ?? 0,
      gradientStops: gradient.stops.map((s) => ({
        position: s.position ?? s.offset ?? 0,
        color: s.color,
        opacity: s.opacity,
      })),
    };
    return this._commitTextData(td);
  }

  setImageFill(
    imageUrl: string | IShapeImageFill,
    fillMode = ShapeImageFillModeEnum.Stretch
  ): this {
    const td = this._readTextData();
    const src = typeof imageUrl === 'string' ? imageUrl : imageUrl.imageUrl;
    const resolvedMode =
      typeof imageUrl === 'string' ? fillMode : (imageUrl.fillMode ?? fillMode);
    td.textFill = {
      fillType: ShapeFillEnum.PictureFill,
      fillImageSource: src,
      fillMode: resolvedMode,
      imageFillMode: resolvedMode,
    };
    return this._commitTextData(td);
  }

  setNoneFill(): this {
    const td = this._readTextData();
    td.textFill = { fillType: ShapeFillEnum.NoFill };
    return this._commitTextData(td);
  }

  setHorizontalAlign(
    align: HorizontalAlign | 'left' | 'center' | 'right' | 'justify'
  ): this {
    const td = this._readTextData();
    const mapped: 'left' | 'center' | 'right' | 'justify' =
      align === HorizontalAlign.CENTER || align === 'center'
        ? 'center'
        : align === HorizontalAlign.RIGHT || align === 'right'
          ? 'right'
          : align === HorizontalAlign.JUSTIFIED || align === 'justify'
            ? 'justify'
            : 'left';
    const enumAlign =
      mapped === 'center'
        ? HorizontalAlign.CENTER
        : mapped === 'right'
          ? HorizontalAlign.RIGHT
          : mapped === 'justify'
            ? HorizontalAlign.JUSTIFIED
            : HorizontalAlign.LEFT;
    td.horizontalAlign = enumAlign;
    return this._commitTextData(td, {
      align: mapped === 'justify' ? 'left' : mapped,
    } as Partial<ISlideTextElement>);
  }

  setVerticalAlign(
    align: VerticalAlign | ShapeTextVerticalAlign | 'top' | 'middle' | 'bottom'
  ): this {
    const td = this._readTextData();
    const mapped: 'top' | 'middle' | 'bottom' =
      align === VerticalAlign.MIDDLE || String(align) === 'middle'
        ? 'middle'
        : align === VerticalAlign.BOTTOM || String(align) === 'bottom'
          ? 'bottom'
          : 'top';
    td.verticalAlign =
      mapped === 'middle'
        ? VerticalAlign.MIDDLE
        : mapped === 'bottom'
          ? VerticalAlign.BOTTOM
          : VerticalAlign.TOP;
    return this._commitTextData(td, { verticalAlign: mapped } as Partial<ISlideTextElement>);
  }

  setTextBoxOptions(options: IShapeTextBoxOptions): this {
    const td = this._readTextData();
    td.textBoxOptions = { ...(td.textBoxOptions ?? {}), ...Tools.deepClone(options) };
    if (options.textDirection !== undefined) td.textDirection = options.textDirection;
    if (options.autoFitType !== undefined) td.autoFitType = options.autoFitType;
    if (options.textWrap !== undefined) td.textWrap = options.textWrap;
    return this._commitTextData(td);
  }
}

export class FShape extends FPageElement {
  constructor(
    model: SlideUnitModel,
    commandService: ICommandService,
    slideId: string,
    elementId: string,
    detachedSnapshot?: ISlideElement,
    injector?: Injector
  ) {
    super(model, commandService, slideId, elementId, detachedSnapshot, injector);
  }

  getHostType(): 'slide' {
    return 'slide';
  }

  override getName(): string {
    return this.getData()?.name ?? '';
  }

  override setName(name: string): this {
    this._patchElement({ name });
    return this;
  }

  override getDescription(): string {
    const el = this.getData();
    return el?.description ?? el?.altText ?? '';
  }

  override setDescription(description: string): this {
    this._patchElement({ description, altText: description });
    return this;
  }

  override isVisible(): boolean {
    const el = this.getData();
    if (!el) return false;
    return el.visible !== false && !el.hidden;
  }

  override setVisible(visible: boolean): this {
    this._patchElement({ visible, hidden: !visible });
    return this;
  }

  override isSelectable(): boolean {
    const el = this.getData();
    if (!el) return false;
    return el.selectable !== false && !el.locked;
  }

  override setSelectable(selectable: boolean): this {
    this._patchElement({ selectable, locked: !selectable });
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

  update(patch: Partial<ISlideElement>): this {
    this._patchElement(patch);
    return this;
  }

  getShapeType(): ShapeTypeEnum {
    const el = this.getData();
    if (!el) return ShapeTypeEnum.Rect;
    if (el.shapeData?.shapeType) return el.shapeData.shapeType as ShapeTypeEnum;
    if (el.type === 'smartArt') return ShapeTypeEnum.SmartArt;
    if (el.type === 'shape') return mapInternalShapeToPreset(el.shapeType);
    if (el.type === 'connector') {
      const rt = el.routing ?? el.connectorType;
      return rt === 'elbow'
        ? ShapeTypeEnum.BentConnector3
        : rt === 'curved'
          ? ShapeTypeEnum.CurvedConnector3
          : ShapeTypeEnum.StraightConnector1;
    }
    return ShapeTypeEnum.Rect;
  }

  setShapeType(shapeType: ShapeTypeEnum): this {
    const el = this.getData();
    if (!el) return this;
    const nextShapeData: IShapeData = {
      ...(el.shapeData ? Tools.deepClone(el.shapeData) : {}),
      shapeType,
    } as IShapeData;
    const patch: Record<string, unknown> = { shapeData: nextShapeData };
    if (el.type === 'shape') {
      patch.shapeType = mapPresetToInternalShape(shapeType);
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  getShapeData(): IShapeData {
    const el = this.getData();
    if (!el) return { shapeType: ShapeTypeEnum.Rect };
    if (el.shapeData) return Tools.deepClone(el.shapeData);
    if (el.type === 'smartArt') {
      const sa = this.getSmartArtData();
      if (sa) {
        return {
          shapeType: ShapeTypeEnum.SmartArt,
          smartArt: sa,
        } satisfies ISmartArtShapeData;
      }
    }
    return {
      shapeType: this.getShapeType(),
      ...(el.type === 'shape'
        ? {
            fill: {
              fillType: ShapeFillEnum.SolidFill,
              color: el.fillColor,
              opacity: el.fillOpacity,
            },
            stroke: {
              lineStrokeType: ShapeLineTypeEnum.SolidLine,
              color: el.strokeColor,
              width: el.strokeWidth,
            },
            shapeText: el.text
              ? { isRichText: false, isHorizontal: true, text: el.text }
              : undefined,
          }
        : {}),
    };
  }

  setShapeData(shapeData: Partial<IShapeData>): this {
    const cur = this.getShapeData();
    const merged = { ...cur, ...Tools.deepClone(shapeData) } as IShapeData;
    const patch: Record<string, unknown> = { shapeData: merged };
    if (merged.shapeType && this.getData()?.type === 'shape') {
      patch.shapeType = mapPresetToInternalShape(merged.shapeType);
    }
    if (
      merged.fill?.fillType === ShapeFillEnum.SolidFill &&
      merged.fill.color &&
      this.getData()?.type === 'shape'
    ) {
      patch.fillColor = merged.fill.color;
    }
    if (merged.stroke?.color && this.getData()?.type === 'shape') {
      patch.strokeColor = merged.stroke.color;
    }
    if (merged.stroke?.width !== undefined && this.getData()?.type === 'shape') {
      patch.strokeWidth = merged.stroke.width;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    return this.setTransform({ left, top });
  }

  override setSize(width: number, height: number): this {
    return this.setTransform({ width: Math.max(1, width), height: Math.max(1, height) });
  }

  override setRotation(deg: number): this {
    super.setRotation(deg);
    return this;
  }

  isCustomShape(): boolean {
    const el = this.getData();
    if (!el) return false;
    return (
      this.getShapeType() === ShapeTypeEnum.CustomShape ||
      Boolean(el.shapeData?.isCustom) ||
      Boolean(el.shapeData?.customGeometry?.pathLst?.length) ||
      Boolean(el.type === 'shape' && el.shapeType === 'custom')
    );
  }

  getCustomGeometry(): IPresetShapeConfig | undefined {
    const el = this.getData();
    if (el?.shapeData?.customGeometry) {
      return Tools.deepClone(el.shapeData.customGeometry);
    }
    if (el?.type === 'shape' && el.customPath) {
      return {
        pathLst: [{ w: el.width, h: el.height, data: el.customPath }],
      };
    }
    return undefined;
  }

  setCustomGeometry(geometry: IPresetShapeConfig | ICustomShapePath[]): this {
    const presetCfg: IPresetShapeConfig = Array.isArray(geometry)
      ? {
          pathLst: geometry.map((p) => ({
            w: p.width ?? this.width,
            h: p.height ?? this.height,
            fill: p.fill,
            stroke: p.stroke,
            data: p.pathData,
          })),
        }
      : Tools.deepClone(geometry);
    const combinedPath = (presetCfg.pathLst ?? [])
      .map((p) => p.data)
      .filter(Boolean)
      .join(' ');
    const cur = this.getShapeData() as IBasicShapeData;
    cur.shapeType = ShapeTypeEnum.CustomShape;
    cur.isCustom = true;
    cur.customGeometry = presetCfg;
    this._patchElement({
      shapeData: cur,
      ...(this.getData()?.type === 'shape'
        ? { shapeType: 'custom', customPath: combinedPath }
        : {}),
    } as Partial<ISlideShapeElement>);
    return this;
  }

  setCustomGeometryFromSvgPath(svgPath: string, width?: number, height?: number): this {
    return this.setCustomGeometry([
      {
        pathData: svgPath,
        width: width ?? this.width,
        height: height ?? this.height,
      },
    ]);
  }

  getAdjustHandles(): IShapeAdjustHandle[] {
    const sd = this.getShapeData();
    const adj = sd.adjustValues ?? {};
    const keys = Object.keys(adj);
    if (keys.length > 0) {
      return keys.map((name) => ({ name, value: adj[name] }));
    }
    if (this.getShapeType() === ShapeTypeEnum.RoundRect) {
      return [{ name: 'adj', value: adj.adj ?? 16667, min: 0, max: 50000 }];
    }
    return [];
  }

  setAdjustValues(adjustValues: Record<string, number>): this {
    const sd = this.getShapeData();
    sd.adjustValues = { ...(sd.adjustValues ?? {}), ...adjustValues };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'shape' && adjustValues.adj !== undefined) {
      patch.cornerRadius = Math.max(
        0,
        Math.round((adjustValues.adj / 50000) * (Math.min(this.width, this.height) / 2))
      );
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  resetAdjustValues(): this {
    const sd = this.getShapeData();
    delete sd.adjustValues;
    this._patchElement({ shapeData: sd });
    return this;
  }

  getConnectionSites(): IShapeConnectionSite[] {
    const tf = this.getTransform();
    const left = tf.left ?? this.x;
    const top = tf.top ?? this.y;
    const width = tf.width ?? this.width;
    const height = tf.height ?? this.height;
    return [
      { index: 0, x: left + width / 2, y: top, angle: -90 },
      { index: 1, x: left, y: top + height / 2, angle: 180 },
      { index: 2, x: left + width / 2, y: top + height, angle: 90 },
      { index: 3, x: left + width, y: top + height / 2, angle: 0 },
    ];
  }

  isConnectorShape(): boolean {
    const el = this.getData();
    if (el?.type === 'connector') return true;
    const st = String(this.getShapeType());
    return st.toLowerCase().includes('connector') || st === ShapeTypeEnum.Line;
  }

  getStartConnectInfo(): IShapeConnectInfo | undefined {
    const el = this.getData();
    const cxn = el?.shapeData as ICxnShapeData | undefined;
    if (cxn?.relation?.from) {
      return {
        targetShapeId: cxn.relation.from.shapeId,
        connectionSiteIndex: cxn.relation.from.cxnIndex,
      };
    }
    if (el?.type === 'connector' && el.fromElementId) {
      const idxMap = { top: 0, left: 1, bottom: 2, right: 3 } as const;
      return {
        targetShapeId: el.fromElementId,
        connectionSiteIndex: el.fromPort ? idxMap[el.fromPort] : 0,
      };
    }
    return undefined;
  }

  getEndConnectInfo(): IShapeConnectInfo | undefined {
    const el = this.getData();
    const cxn = el?.shapeData as ICxnShapeData | undefined;
    if (cxn?.relation?.to) {
      return {
        targetShapeId: cxn.relation.to.shapeId,
        connectionSiteIndex: cxn.relation.to.cxnIndex,
      };
    }
    if (el?.type === 'connector' && el.toElementId) {
      const idxMap = { top: 0, left: 1, bottom: 2, right: 3 } as const;
      return {
        targetShapeId: el.toElementId,
        connectionSiteIndex: el.toPort ? idxMap[el.toPort] : 2,
      };
    }
    return undefined;
  }

  // Fill & Stroke
  setSolidFill(color: string, opacity = 1): this {
    const sd = this.getShapeData();
    sd.fill = { fillType: ShapeFillEnum.SolidFill, color, opacity };
    this._patchElement({
      shapeData: sd,
      ...(this.getData()?.type === 'shape' ? { fillColor: color, fillOpacity: opacity } : {}),
    } as Partial<ISlideShapeElement>);
    return this;
  }

  setGradientFill(
    gradient:
      | IShapeGradientFill
      | { stops: Array<{ offset?: number; position?: number; color: string; opacity?: number }>; angle?: number; gradientType?: ShapeGradientTypeEnum }
  ): this {
    const sd = this.getShapeData();
    sd.fill = {
      fillType: ShapeFillEnum.GradientFill,
      gradientType: gradient.gradientType ?? ShapeGradientTypeEnum.Linear,
      gradientAngle: gradient.angle ?? 0,
      gradientStops: gradient.stops.map((s) => ({
        position: s.position ?? s.offset ?? 0,
        color: s.color,
        opacity: s.opacity,
      })),
    };
    const firstColor = gradient.stops[0]?.color;
    this._patchElement({
      shapeData: sd,
      ...(firstColor && this.getData()?.type === 'shape' ? { fillColor: firstColor } : {}),
    } as Partial<ISlideShapeElement>);
    return this;
  }

  setImageFill(
    imageUrl: string | IShapeImageFill,
    fillMode = ShapeImageFillModeEnum.Stretch
  ): this {
    const sd = this.getShapeData();
    const src = typeof imageUrl === 'string' ? imageUrl : imageUrl.imageUrl;
    const mode = typeof imageUrl === 'string' ? fillMode : (imageUrl.fillMode ?? fillMode);
    sd.fill = {
      fillType: ShapeFillEnum.PictureFill,
      fillImageSource: src,
      imageFillMode: mode,
    };
    this._patchElement({ shapeData: sd });
    return this;
  }

  setNoneFill(): this {
    const sd = this.getShapeData();
    sd.fill = { fillType: ShapeFillEnum.NoFill };
    this._patchElement({
      shapeData: sd,
      ...(this.getData()?.type === 'shape' ? { fillColor: 'transparent', fillOpacity: 0 } : {}),
    } as Partial<ISlideShapeElement>);
    return this;
  }

  setStroke(stroke: IShapeLineStyle): this {
    const sd = this.getShapeData();
    sd.stroke = { ...(sd.stroke ?? {}), ...Tools.deepClone(stroke) };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'shape' || this.getData()?.type === 'connector') {
      if (stroke.color !== undefined) patch.strokeColor = stroke.color;
      if (stroke.width !== undefined) patch.strokeWidth = stroke.width;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  setStrokeColor(color: string): this {
    return this.setStroke({ color, lineStrokeType: ShapeLineTypeEnum.SolidLine });
  }

  setStrokeWidth(width: number): this {
    return this.setStroke({ width: Math.max(0, width) });
  }

  setStrokeOpacity(opacity: number): this {
    return this.setStroke({ opacity: Math.max(0, Math.min(1, opacity)) });
  }

  setStrokeLineType(type: ShapeLineTypeEnum): this {
    return this.setStroke({ lineStrokeType: type });
  }

  setStrokeLineDashType(dashType: ShapeLineDashEnum): this {
    const dashVal = String(dashType).toLowerCase().includes('dot') || dashType === 2 || dashType === 3
      ? 'dotted'
      : dashType === 1
        ? 'solid'
        : 'dashed';
    this.setStroke({ dashType });
    if (this.getData()?.type === 'shape' || this.getData()?.type === 'connector') {
      this._patchElement({ strokeDash: dashVal } as Partial<ISlideShapeElement>);
    }
    return this;
  }

  setStrokeLineCapType(capType: ShapeLineCapEnum): this {
    return this.setStroke({ capType });
  }

  setStrokeLineJoinType(joinType: ShapeLineJoinEnum): this {
    return this.setStroke({ lineJoinType: joinType });
  }

  getText(): FShapeText {
    return new FShapeText(this);
  }

  // SmartArt Methods
  isSmartArt(): boolean {
    const el = this.getData();
    if (!el) return false;
    return (
      el.type === 'smartArt' ||
      (el.shapeData?.shapeType === ShapeTypeEnum.SmartArt && 'smartArt' in el.shapeData)
    );
  }

  getSmartArtData(): ISmartArtData | undefined {
    const el = this.getData();
    if (!el) return undefined;
    if (el.type === 'smartArt') {
      if (el.smartArtData) return Tools.deepClone(el.smartArtData);
      return smartArtItemsToData(el);
    }
    if (el.shapeData && 'smartArt' in el.shapeData && el.shapeData.smartArt) {
      return Tools.deepClone(el.shapeData.smartArt);
    }
    return undefined;
  }

  setSmartArtData(data: ISmartArtData): this {
    const el = this.getData();
    if (!el) return this;
    const synced = rebuildSmartArtPresentationShapes(data, el.width, el.height);
    const { internalLayout } = resolveSmartArtCategoryAndLayout(synced.layout.id);
    const sd: ISmartArtShapeData = {
      ...(this.getShapeData() as IBasicShapeData),
      shapeType: ShapeTypeEnum.SmartArt,
      smartArt: synced,
    };
    if (el.type === 'smartArt') {
      this._patchElement({
        layout: internalLayout,
        smartArtType: internalLayout,
        layoutId: synced.layout.id,
        smartArtData: synced,
        presentationShapes: synced.presentationShapes,
        presentationShapeOrder: synced.presentationShapeOrder,
        items: smartArtDataToItems(synced),
        shapeData: sd,
      } as Partial<ISlideSmartArtElement>);
    } else {
      this._patchElement({ shapeData: sd });
    }
    return this;
  }

  updateSmartArtNode(nodeId: string, patch: Partial<ISmartArtNode>): this {
    const data = this.getSmartArtData();
    if (!data || !data.nodes[nodeId]) return this;
    data.nodes[nodeId] = {
      ...data.nodes[nodeId],
      ...Tools.deepClone(patch),
      id: nodeId,
    };
    return this.setSmartArtData(data);
  }

  insertSmartArtNode(
    options:
      | string
      | {
          id?: string;
          text?: string | IShapeTextData;
          targetNodeId?: string;
          position?: SmartArtInsertPositionEnum;
          node?: Partial<ISmartArtNode>;
        }
  ): string | null {
    const data =
      this.getSmartArtData() ??
      createInitialSmartArtData(
        'urn:microsoft.com/office/officeart/2005/8/layout/process1',
        this.width || 704,
        this.height || 200
      );
    const opts = typeof options === 'string' ? { text: options } : options;
    const newNodeId = opts.node?.id ?? opts.id ?? `sa-node-${generateRandomId(6)}`;
    const textObj: IShapeTextData = opts.node?.text
      ? Tools.deepClone(opts.node.text)
      : typeof opts.text === 'string' || opts.text === undefined
        ? { isRichText: false, isHorizontal: true, text: opts.text ?? 'New Step' }
        : Tools.deepClone(opts.text);

    const pos = opts.position ?? SmartArtInsertPositionEnum.After;
    const targetId = opts.targetNodeId && data.nodes[opts.targetNodeId] ? opts.targetNodeId : undefined;

    const newNode: ISmartArtNode = {
      id: newNodeId,
      childIds: [],
      role: opts.node?.role ?? SmartArtNodeRoleEnum.Content,
      text: textObj,
      fontSizeMode: opts.node?.fontSizeMode ?? SmartArtTextFontSizeModeEnum.Auto,
    };

    if (!targetId) {
      data.nodes[newNodeId] = newNode;
      data.rootNodeIds.push(newNodeId);
    } else if (
      pos === SmartArtInsertPositionEnum.Below ||
      pos === SmartArtInsertPositionEnum.Assistant
    ) {
      newNode.parentId = targetId;
      if (pos === SmartArtInsertPositionEnum.Assistant) {
        newNode.role = SmartArtNodeRoleEnum.Assistant;
      }
      data.nodes[newNodeId] = newNode;
      data.nodes[targetId].childIds.push(newNodeId);
    } else if (pos === SmartArtInsertPositionEnum.Above) {
      const oldParentId = data.nodes[targetId].parentId;
      newNode.parentId = oldParentId;
      newNode.childIds = [targetId];
      data.nodes[newNodeId] = newNode;
      data.nodes[targetId].parentId = newNodeId;
      const list =
        oldParentId && data.nodes[oldParentId]
          ? data.nodes[oldParentId].childIds
          : data.rootNodeIds;
      const idx = list.indexOf(targetId);
      if (idx >= 0) list[idx] = newNodeId;
      else list.push(newNodeId);
    } else {
      const parentId = data.nodes[targetId].parentId;
      newNode.parentId = parentId;
      data.nodes[newNodeId] = newNode;
      const siblings =
        parentId && data.nodes[parentId]
          ? data.nodes[parentId].childIds
          : data.rootNodeIds;
      const idx = siblings.indexOf(targetId);
      const insertIdx = pos === SmartArtInsertPositionEnum.Before ? Math.max(0, idx) : idx + 1;
      siblings.splice(insertIdx, 0, newNodeId);
    }

    this.setSmartArtData(data);
    return newNodeId;
  }

  deleteSmartArtNode(nodeId: string): this {
    const data = this.getSmartArtData();
    if (!data || !data.nodes[nodeId]) return this;
    const totalNodes = Object.keys(data.nodes).length;
    if (totalNodes <= 1) return this;

    const removeSubtree = (id: string) => {
      const n = data.nodes[id];
      if (!n) return;
      for (const cid of [...(n.childIds ?? [])]) {
        removeSubtree(cid);
      }
      delete data.nodes[id];
    };

    const parentId = data.nodes[nodeId].parentId;
    if (parentId && data.nodes[parentId]) {
      data.nodes[parentId].childIds = data.nodes[parentId].childIds.filter((id) => id !== nodeId);
    } else {
      data.rootNodeIds = data.rootNodeIds.filter((id) => id !== nodeId);
    }
    removeSubtree(nodeId);
    return this.setSmartArtData(data);
  }

  moveSmartArtNode(
    nodeIdOrOpts:
      | string
      | { nodeId: string; targetNodeId: string; position: SmartArtInsertPositionEnum },
    maybeTargetId?: string,
    maybePosition: SmartArtInsertPositionEnum = SmartArtInsertPositionEnum.After
  ): this {
    const nodeId = typeof nodeIdOrOpts === 'string' ? nodeIdOrOpts : nodeIdOrOpts.nodeId;
    const targetNodeId =
      typeof nodeIdOrOpts === 'string' ? (maybeTargetId ?? '') : nodeIdOrOpts.targetNodeId;
    const position =
      typeof nodeIdOrOpts === 'string' ? maybePosition : nodeIdOrOpts.position;

    const data = this.getSmartArtData();
    if (!data || !data.nodes[nodeId] || !data.nodes[targetNodeId] || nodeId === targetNodeId) {
      return this;
    }
    let cur: string | undefined = targetNodeId;
    while (cur) {
      if (cur === nodeId) return this;
      cur = data.nodes[cur]?.parentId;
    }

    const node = data.nodes[nodeId];
    if (node.parentId && data.nodes[node.parentId]) {
      data.nodes[node.parentId].childIds = data.nodes[node.parentId].childIds.filter(
        (id) => id !== nodeId
      );
    } else {
      data.rootNodeIds = data.rootNodeIds.filter((id) => id !== nodeId);
    }

    if (
      position === SmartArtInsertPositionEnum.Below ||
      position === SmartArtInsertPositionEnum.Assistant
    ) {
      node.parentId = targetNodeId;
      data.nodes[targetNodeId].childIds.push(nodeId);
    } else {
      const targetParentId = data.nodes[targetNodeId].parentId;
      node.parentId = targetParentId;
      const list =
        targetParentId && data.nodes[targetParentId]
          ? data.nodes[targetParentId].childIds
          : data.rootNodeIds;
      const idx = list.indexOf(targetNodeId);
      const insertAt =
        position === SmartArtInsertPositionEnum.Before ? Math.max(0, idx) : idx + 1;
      list.splice(insertAt, 0, nodeId);
    }

    return this.setSmartArtData(data);
  }

  promoteSmartArtNode(nodeId: string): this {
    const data = this.getSmartArtData();
    if (!data || !data.nodes[nodeId]) return this;
    const node = data.nodes[nodeId];
    const parentId = node.parentId;
    if (!parentId || !data.nodes[parentId]) return this;

    const parent = data.nodes[parentId];
    parent.childIds = parent.childIds.filter((id) => id !== nodeId);

    const grandParentId = parent.parentId;
    node.parentId = grandParentId;
    const targetList =
      grandParentId && data.nodes[grandParentId]
        ? data.nodes[grandParentId].childIds
        : data.rootNodeIds;
    const pIdx = targetList.indexOf(parentId);
    targetList.splice(pIdx >= 0 ? pIdx + 1 : targetList.length, 0, nodeId);

    return this.setSmartArtData(data);
  }

  demoteSmartArtNode(nodeId: string): this {
    const data = this.getSmartArtData();
    if (!data || !data.nodes[nodeId]) return this;
    const node = data.nodes[nodeId];
    const parentId = node.parentId;
    const siblings =
      parentId && data.nodes[parentId]
        ? data.nodes[parentId].childIds
        : data.rootNodeIds;
    const idx = siblings.indexOf(nodeId);
    if (idx <= 0) return this;

    const prevSiblingId = siblings[idx - 1];
    if (!data.nodes[prevSiblingId]) return this;
    siblings.splice(idx, 1);
    node.parentId = prevSiblingId;
    data.nodes[prevSiblingId].childIds.push(nodeId);

    return this.setSmartArtData(data);
  }

  setSmartArtLayout(layoutId: string): this {
    const data = this.getSmartArtData();
    if (!data) return this;
    const { category, internalLayout } = resolveSmartArtCategoryAndLayout(layoutId);
    data.layout = {
      ...data.layout,
      id: layoutId,
      category,
    };
    if (this.getData()?.type === 'smartArt') {
      this._patchElement({ layout: internalLayout } as Partial<ISlideSmartArtElement>);
    }
    return this.setSmartArtData(data);
  }

  setSmartArtDirection(direction: SmartArtDirectionEnum): this {
    const data = this.getSmartArtData();
    if (!data) return this;
    data.direction = direction;
    return this.setSmartArtData(data);
  }

  updateSmartArtPresentationShape(
    shapeId: string,
    patch: Partial<ISmartArtPresentationShape>
  ): this {
    const data = this.getSmartArtData();
    if (!data || !data.presentationShapes[shapeId]) return this;
    data.presentationShapes[shapeId] = {
      ...data.presentationShapes[shapeId],
      ...Tools.deepClone(patch),
      id: shapeId,
    };
    const sd: ISmartArtShapeData = {
      ...(this.getShapeData() as IBasicShapeData),
      shapeType: ShapeTypeEnum.SmartArt,
      smartArt: data,
    };
    this._patchElement({
      ...(this.getData()?.type === 'smartArt' ? { smartArtData: data } : {}),
      shapeData: sd,
    } as Partial<ISlideSmartArtElement>);
    return this;
  }

  convertSmartArtToShapes(options?: { includeConnectors?: boolean }): FShape[] {
    const data = this.getSmartArtData();
    const el = this.getData();
    if (!data || !el) return [];
    const synced = rebuildSmartArtPresentationShapes(data, el.width, el.height);
    const createdShapes: FShape[] = [];
    const order = synced.presentationShapeOrder?.length
      ? synced.presentationShapeOrder
      : Object.keys(synced.presentationShapes);

    for (const psId of order) {
      const ps = synced.presentationShapes[psId];
      if (!ps) continue;
      if (!options?.includeConnectors && ps.role !== SmartArtPresentationShapeRoleEnum.Node) {
        continue;
      }
      const newId = `el-${generateRandomId(6)}`;
      const fillColor = ps.shapeData.fill?.color ?? '#2563eb';
      const strokeColor = ps.shapeData.stroke?.color ?? '#1d4ed8';
      const strokeWidth = ps.shapeData.stroke?.width ?? 1.5;
      const textVal = ps.shapeData.shapeText?.text ?? '';
      const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: this.getUnitId(),
        slideId: this._slideId,
        elementType: 'shape',
        element: {
          id: newId,
          type: 'shape',
          shapeType: mapPresetToInternalShape(ps.shapeData.shapeType),
          x: el.x + ps.transform.left,
          y: el.y + ps.transform.top,
          width: ps.transform.width,
          height: ps.transform.height,
          fillColor,
          strokeColor,
          strokeWidth,
          textColor: '#ffffff',
          text: textVal,
          shapeData: Tools.deepClone(ps.shapeData),
        } as Partial<ISlideShapeElement>,
      });
      if (ok) {
        createdShapes.push(
          new FShape(this._model, this._commandService, this._slideId, newId, undefined, this._injector)
        );
      }
    }

    this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
      unitId: this.getUnitId(),
      slideId: this._slideId,
      elementIds: [this._elementId],
    });

    return createdShapes;
  }

  // Formula Shape Methods
  isFormulaShape(): boolean {
    return Boolean(this.getData()?.shapeData?.formulaBinding?.formula);
  }

  getFormula(): string | undefined {
    return this.getData()?.shapeData?.formulaBinding?.formula;
  }

  private _formatFormulaDisplayValue(
    val: string | number | boolean | null | undefined,
    pattern?: string
  ): string {
    if (val === null || val === undefined) return '';
    if (typeof val !== 'number' || !Number.isFinite(val) || !pattern) {
      return String(val);
    }
    const prefixMatch = /^([^0#,.\-%]*)/.exec(pattern);
    const prefix = prefixMatch ? prefixMatch[1] : '';
    const isPercent = pattern.includes('%');
    const scaled = isPercent ? val * 100 : val;
    const decMatch = /\.([0#]+)/.exec(pattern);
    const decimals = decMatch ? decMatch[1].length : 0;
    const useGrouping = pattern.includes(',');
    const formattedNum = scaled.toLocaleString('en-US', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      useGrouping,
    });
    return `${prefix}${formattedNum}${isPercent ? '%' : ''}`;
  }

  setFormula(
    expressionOrConfig:
      | string
      | { formula: string; externalReferences?: Array<Record<string, unknown>> }
  ): this {
    const sd = this.getShapeData();
    const rawExpr =
      typeof expressionOrConfig === 'string'
        ? expressionOrConfig
        : expressionOrConfig?.formula;
    const trimmed = String(rawExpr ?? '').trim();
    let evaluated: string | number = trimmed;
    if (trimmed.startsWith('=')) {
      const expr = trimmed.slice(1).trim();
      if (/^[0-9+\-*/().\s]+$/.test(expr)) {
        try {
          const val = Function(`"use strict"; return (${expr});`)();
          if (typeof val === 'number' && Number.isFinite(val)) {
            evaluated = val;
          }
        } catch {
          evaluated = trimmed;
        }
      }
    }
    const pattern = sd.formulaBinding?.numberFormat?.pattern;
    const formatted = this._formatFormulaDisplayValue(evaluated, pattern);
    sd.formulaBinding = {
      ...(sd.formulaBinding ?? { formula: trimmed }),
      formula: trimmed,
      lastValue: { value: evaluated, formatted },
    };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'shape' || this.getData()?.type === 'text') {
      patch.text = formatted;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  clearFormula(): this {
    return this.removeFormula();
  }

  removeFormula(): this {
    const sd = this.getShapeData();
    delete sd.formulaBinding;
    this._patchElement({ shapeData: sd });
    return this;
  }

  getFormulaResult(): string | number | boolean | null | undefined {
    return this.getData()?.shapeData?.formulaBinding?.lastValue?.value;
  }

  getFormulaNumberFormat(): string | undefined {
    return this.getData()?.shapeData?.formulaBinding?.numberFormat?.pattern;
  }

  setFormulaNumberFormat(numberFormat: string): this {
    const sd = this.getShapeData();
    const prevVal = sd.formulaBinding?.lastValue?.value;
    const formatted =
      prevVal !== undefined
        ? this._formatFormulaDisplayValue(prevVal, numberFormat)
        : undefined;
    sd.formulaBinding = {
      formula: sd.formulaBinding?.formula ?? '',
      ...sd.formulaBinding,
      numberFormat: { pattern: numberFormat },
      ...(prevVal !== undefined
        ? { lastValue: { value: prevVal, formatted } }
        : {}),
    };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (
      formatted !== undefined &&
      (this.getData()?.type === 'shape' || this.getData()?.type === 'text')
    ) {
      patch.text = formatted;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  isFormulaAnimationEnabled(): boolean {
    return Boolean(this.getData()?.shapeData?.formulaBinding?.animationEnabled);
  }

  setFormulaAnimationEnabled(enabled: boolean): this {
    const sd = this.getShapeData();
    sd.formulaBinding = {
      formula: sd.formulaBinding?.formula ?? '',
      ...sd.formulaBinding,
      animationEnabled: enabled,
    };
    this._patchElement({ shapeData: sd });
    return this;
  }
}

function siteIndexToPort(idx: number): 'top' | 'left' | 'bottom' | 'right' {
  const mod = ((idx % 4) + 4) % 4;
  return mod === 0 ? 'top' : mod === 1 ? 'left' : mod === 2 ? 'bottom' : 'right';
}

export class FConnectorShape extends FShape {
  private _resolveTargetId(target: FShape | FPageElement | string): string {
    return typeof target === 'string' ? target : target.getId();
  }

  private _getCxnShapeData(): ICxnShapeData {
    return this.getShapeData() as ICxnShapeData;
  }

  bindStart(target: FShape | FPageElement | string, connectionSiteIndex = 0): this {
    const targetId = this._resolveTargetId(target);
    const sd = this._getCxnShapeData();
    sd.relation = {
      ...(sd.relation ?? {}),
      from: { shapeId: targetId, cxnIndex: connectionSiteIndex },
    };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'connector') {
      patch.fromElementId = targetId;
      patch.fromPort = siteIndexToPort(connectionSiteIndex);
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  bindEnd(target: FShape | FPageElement | string, connectionSiteIndex = 2): this {
    const targetId = this._resolveTargetId(target);
    const sd = this._getCxnShapeData();
    sd.relation = {
      ...(sd.relation ?? {}),
      to: { shapeId: targetId, cxnIndex: connectionSiteIndex },
    };
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'connector') {
      patch.toElementId = targetId;
      patch.toPort = siteIndexToPort(connectionSiteIndex);
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  unbindStart(): this {
    const sd = this._getCxnShapeData();
    if (sd.relation) delete sd.relation.from;
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'connector') {
      patch.fromElementId = undefined;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  unbindEnd(): this {
    const sd = this._getCxnShapeData();
    if (sd.relation) delete sd.relation.to;
    const patch: Record<string, unknown> = { shapeData: sd };
    if (this.getData()?.type === 'connector') {
      patch.toElementId = undefined;
    }
    this._patchElement(patch as Partial<ISlideElement>);
    return this;
  }

  getStartEndpoint(): IConnectorEndpointInput {
    const conn = this.getStartConnectInfo();
    if (conn) {
      return { shapeId: conn.targetShapeId, connectionSiteIndex: conn.connectionSiteIndex };
    }
    const el = this.getData();
    if (el?.type === 'connector') {
      return { x: el.startX ?? el.x, y: el.startY ?? el.y };
    }
    return { x: this.x, y: this.y };
  }

  getEndEndpoint(): IConnectorEndpointInput {
    const conn = this.getEndConnectInfo();
    if (conn) {
      return { shapeId: conn.targetShapeId, connectionSiteIndex: conn.connectionSiteIndex };
    }
    const el = this.getData();
    if (el?.type === 'connector') {
      return { x: el.endX ?? el.x + el.width, y: el.endY ?? el.y + el.height };
    }
    return { x: this.x + this.width, y: this.y + this.height };
  }

  setStartPoint(x: number, y: number): this {
    const end = this.getEndEndpoint();
    const endX = 'x' in end ? end.x : this.x + this.width;
    const endY = 'y' in end ? end.y : this.y + this.height;
    const minX = Math.min(x, endX);
    const minY = Math.min(y, endY);
    const w = Math.max(4, Math.abs(endX - x));
    const h = Math.max(4, Math.abs(endY - y));
    const sd = this._getCxnShapeData();
    if (sd.relation) delete sd.relation.from;
    this._patchElement({
      x: minX,
      y: minY,
      width: w,
      height: h,
      shapeData: sd,
      ...(this.getData()?.type === 'connector'
        ? { fromElementId: undefined, startX: x, startY: y, endX, endY }
        : {}),
    } as Partial<ISlideConnectorElement>);
    return this;
  }

  setEndPoint(x: number, y: number): this {
    const start = this.getStartEndpoint();
    const startX = 'x' in start ? start.x : this.x;
    const startY = 'y' in start ? start.y : this.y;
    const minX = Math.min(startX, x);
    const minY = Math.min(startY, y);
    const w = Math.max(4, Math.abs(x - startX));
    const h = Math.max(4, Math.abs(y - startY));
    const sd = this._getCxnShapeData();
    if (sd.relation) delete sd.relation.to;
    this._patchElement({
      x: minX,
      y: minY,
      width: w,
      height: h,
      shapeData: sd,
      ...(this.getData()?.type === 'connector'
        ? { toElementId: undefined, startX, startY, endX: x, endY: y }
        : {}),
    } as Partial<ISlideConnectorElement>);
    return this;
  }

  getStartArrow(): { type: ShapeArrowTypeEnum; size?: ShapeArrowSizeEnum } {
    const sd = this._getCxnShapeData();
    if (sd.ln?.startArrow) return Tools.deepClone(sd.ln.startArrow);
    const el = this.getData();
    return {
      type:
        el?.type === 'connector' && el.startArrow
          ? ShapeArrowTypeEnum.Arrow
          : ShapeArrowTypeEnum.None,
    };
  }

  getEndArrow(): { type: ShapeArrowTypeEnum; size?: ShapeArrowSizeEnum } {
    const sd = this._getCxnShapeData();
    if (sd.ln?.endArrow) return Tools.deepClone(sd.ln.endArrow);
    const el = this.getData();
    return {
      type:
        el?.type === 'connector' && el.endArrow !== false
          ? ShapeArrowTypeEnum.Arrow
          : ShapeArrowTypeEnum.None,
    };
  }

  setStartArrow(
    type: ShapeArrowTypeEnum,
    size: ShapeArrowSizeEnum = ShapeArrowSizeEnum.Medium
  ): this {
    const sd = this._getCxnShapeData();
    sd.ln = {
      ...(sd.ln ?? {}),
      startArrow: { type, size },
    };
    this._patchElement({
      shapeData: sd,
      ...(this.getData()?.type === 'connector'
        ? { startArrow: type !== ShapeArrowTypeEnum.None }
        : {}),
    } as Partial<ISlideConnectorElement>);
    return this;
  }

  setEndArrow(
    type: ShapeArrowTypeEnum,
    size: ShapeArrowSizeEnum = ShapeArrowSizeEnum.Medium
  ): this {
    const sd = this._getCxnShapeData();
    sd.ln = {
      ...(sd.ln ?? {}),
      endArrow: { type, size },
    };
    this._patchElement({
      shapeData: sd,
      ...(this.getData()?.type === 'connector'
        ? { endArrow: type !== ShapeArrowTypeEnum.None }
        : {}),
    } as Partial<ISlideConnectorElement>);
    return this;
  }

  getRoutePoints(): IConnectorPoint[] {
    const sd = this._getCxnShapeData();
    if (sd.points?.length) return Tools.deepClone(sd.points);
    const s = this.getStartEndpoint();
    const e = this.getEndEndpoint();
    return [
      { x: 'x' in s ? s.x : this.x, y: 'y' in s ? s.y : this.y },
      { x: 'x' in e ? e.x : this.x + this.width, y: 'y' in e ? e.y : this.y + this.height },
    ];
  }

  setRoutePoints(points: IConnectorPoint[]): this {
    const sd = this._getCxnShapeData();
    sd.points = Tools.deepClone(points);
    this._patchElement({ shapeData: sd });
    return this;
  }
}

export function isShapeOrSmartArtOrConnectorElement(el: ISlideElement): boolean {
  return (
    el.type === 'shape' ||
    el.type === 'text' ||
    el.type === 'connector' ||
    el.type === 'smartArt'
  );
}

export function wrapShapeFacade(
  model: SlideUnitModel,
  commandService: ICommandService,
  slideId: string,
  el: ISlideElement,
  injector?: Injector
): FShape {
  if (
    el.type === 'connector' ||
    String(el.shapeData?.shapeType ?? '').toLowerCase().includes('connector')
  ) {
    return new FConnectorShape(model, commandService, slideId, el.id, undefined, injector);
  }
  return new FShape(model, commandService, slideId, el.id, undefined, injector);
}

export function normalizeShapeTransformInput(
  tf?: Partial<ISlideDrawingTransform>
): { x: number; y: number; width: number; height: number; rotation: number } {
  return {
    x: tf?.left ?? 100,
    y: tf?.top ?? 120,
    width: Math.max(4, tf?.width ?? 220),
    height: Math.max(4, tf?.height ?? 100),
    rotation: tf?.rotation ?? 0,
  };
}
