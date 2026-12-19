import type {
  HorizontalAlign,
  ICommandService,
  IDocumentData,
  VerticalAlign,
} from '@univerjs/core';
import { Tools } from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  BoardConnectorSite,
  type BoardUnitModel,
  DeleteBoardElementsCommand,
  type IBoardConnectorElement,
  type IBoardConnectorMarkerSpec,
  type IBoardElementTransform,
  type IBoardShapeData,
  type IBoardShapeElement,
  type IBoardTextStyle,
  type IShapeTextRectPadding,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  type ShapeLineCapEnum,
  ShapeLineDashEnum,
  type ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  type ShapeTextAutoFitType,
  type ShapeTextDirection,
  type ShapeTextWrapType,
  ShapeTypeEnum,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
} from '@yudaocode/univer-boards';

export function buildMinimalDocumentData(id: string, text: string): IDocumentData {
  const clean = String(text ?? '');
  return {
    id,
    body: {
      dataStream: `${clean}\r\n`,
      textRuns: [],
      paragraphs: [{ paragraphId: `${id}-p0`, startIndex: clean.length }],
      sectionBreaks: [{ sectionId: `${id}-s0`, startIndex: clean.length + 1 }],
    },
    documentStyle: {
      pageSize: { width: 400, height: 200 },
      marginTop: 0,
      marginBottom: 0,
      marginLeft: 0,
      marginRight: 0,
    },
  };
}

export class FShapeRichTextValue {
  constructor(private _docData: IDocumentData) {}

  getPlainText(): string {
    return (this._docData.body?.dataStream ?? '').replace(/\r\n/g, '').trim();
  }

  getData(): IDocumentData {
    return Tools.deepClone(this._docData);
  }

  copy(): FShapeRichTextValue {
    return new FShapeRichTextValue(Tools.deepClone(this._docData));
  }

  setText(text: string): this {
    this._docData = buildMinimalDocumentData(this._docData.id || 'shape-doc', text);
    return this;
  }
}

export class FShapeText extends FBase {
  constructor(
    private readonly _model: BoardUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _elementId: string
  ) {
    super();
  }

  private _getShape(): IBoardShapeElement | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'shape' ? el : undefined;
  }

  private _mutateShapeData(mutator: (sd: IBoardShapeData) => void): this {
    const el = this._getShape();
    if (!el) return this;
    const nextShapeData: IBoardShapeData = Tools.deepClone(
      el.shapeData ?? {
        shapeType: el.shapeType,
        shapeText: {
          isRichText: false,
          isHorizontal: true,
          text: el.text,
          color: el.textColor,
          fontSize: el.fontSize ?? 13,
        },
      }
    );
    if (!nextShapeData.shapeText) {
      nextShapeData.shapeText = {
        isRichText: false,
        isHorizontal: true,
        text: el.text,
        color: el.textColor,
        fontSize: el.fontSize ?? 13,
      };
    }
    mutator(nextShapeData);
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextShapeData } }],
    });
    return this;
  }

  getPlainText(): string {
    const el = this._getShape();
    if (!el) return '';
    return el.shapeData?.shapeText?.text ?? el.text ?? '';
  }

  getText(): string {
    return this.getPlainText();
  }

  getRichText(): FShapeRichTextValue | null {
    const el = this._getShape();
    if (!el) return null;
    const doc =
      el.shapeData?.shapeText?.textData ??
      buildMinimalDocumentData(`${this._elementId}-doc`, this.getPlainText());
    return new FShapeRichTextValue(doc);
  }

  setText(text: string): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.isRichText = false;
      sd.shapeText!.text = text;
      delete sd.shapeText!.textData;
    });
  }

  setRichText(
    richText: IDocumentData | { getData(): IDocumentData } | { toData(): IDocumentData } | string
  ): this {
    if (typeof richText === 'string') {
      return this.setText(richText);
    }
    const docData =
      'getData' in richText && typeof richText.getData === 'function'
        ? richText.getData()
        : 'toData' in richText && typeof richText.toData === 'function'
          ? richText.toData()
          : (richText as IDocumentData);
    const plain = (docData.body?.dataStream ?? '').replace(/\r\n/g, '').trim();
    return this._mutateShapeData((sd) => {
      sd.shapeText!.isRichText = true;
      sd.shapeText!.text = plain;
      sd.shapeText!.textData = Tools.deepClone(docData);
    });
  }

  setFontSize(fontSize: number): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.fontSize = fontSize;
    });
  }

  setFontFamily(fontFamily: string): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.fontFamily = fontFamily;
    });
  }

  setColor(color: string): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.color = color;
    });
  }

  setBold(bold: boolean): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.bold = bold;
    });
  }

  setItalic(italic: boolean): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.italic = italic;
    });
  }

  setUnderline(underline: boolean): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.underline = underline;
    });
  }

  setHorizontalAlign(align: HorizontalAlign): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.horizontalAlign = align;
    });
  }

  setVerticalAlign(align: VerticalAlign): this {
    return this._mutateShapeData((sd) => {
      sd.shapeText!.verticalAlign = align;
    });
  }

  setTextStyle(style: Partial<IBoardTextStyle>): this {
    return this._mutateShapeData((sd) => {
      if (style.color !== undefined) sd.shapeText!.color = style.color;
      if (style.fontFamily !== undefined) sd.shapeText!.fontFamily = style.fontFamily;
      if (style.fontSize !== undefined) sd.shapeText!.fontSize = style.fontSize;
      if (style.bold !== undefined) sd.shapeText!.bold = style.bold;
      if (style.italic !== undefined) sd.shapeText!.italic = style.italic;
      if (style.underline !== undefined) sd.shapeText!.underline = style.underline;
      if (style.horizontalAlign !== undefined) {
        sd.shapeText!.horizontalAlign = style.horizontalAlign;
      }
      if (style.verticalAlign !== undefined) {
        sd.shapeText!.verticalAlign = style.verticalAlign;
      }
    });
  }

  setTextBoxOptions(options: {
    padding?: IShapeTextRectPadding;
    wrapType?: ShapeTextWrapType;
    autoFitType?: ShapeTextAutoFitType;
    textDirection?: ShapeTextDirection;
  }): this {
    return this._mutateShapeData((sd) => {
      if (options.padding) {
        sd.textRectPadding = { ...(sd.textRectPadding ?? {}), ...options.padding };
      }
      if (options.wrapType !== undefined) sd.shapeText!.wrapType = options.wrapType;
      if (options.autoFitType !== undefined) sd.shapeText!.autoFitType = options.autoFitType;
      if (options.textDirection !== undefined) sd.shapeText!.textDirection = options.textDirection;
    });
  }
}

export class FShape extends FBase {
  constructor(
    protected readonly _model: BoardUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _elementId: string
  ) {
    super();
  }

  get id(): string {
    return this._elementId;
  }

  getId(): string {
    return this._elementId;
  }

  getSnapshot(): IBoardShapeElement | IBoardConnectorElement | undefined {
    const el = this._model.getElement(this._elementId);
    if (!el || (el.type !== 'shape' && el.type !== 'connector')) return undefined;
    return Tools.deepClone(el);
  }

  getTransform(): IBoardElementTransform {
    const el = this._model.getElement(this._elementId);
    if (!el) return { left: 0, top: 0, width: 0, height: 0, rotation: 0 };
    return Tools.deepClone(
      el.transform ?? {
        left: el.x,
        top: el.y,
        width: el.width,
        height: el.height,
        rotation: el.rotation ?? 0,
      }
    );
  }

  setTransform(transform: Partial<IBoardElementTransform>): this {
    const el = this._model.getElement(this._elementId);
    if (!el) return this;
    const nextTransform: IBoardElementTransform = {
      ...this.getTransform(),
      ...transform,
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { transform: nextTransform } }],
    });
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { x: left, y: top } }],
    });
    return this;
  }

  setSize(width: number, height: number): this {
    return this.setTransform({ width, height });
  }

  setRotation(rotation: number): this {
    return this.setTransform({ rotation });
  }

  getShapeType(): string {
    const el = this._model.getElement(this._elementId);
    if (!el) return ShapeTypeEnum.None;
    if (el.type === 'shape') {
      return String(el.shapeData?.shapeType ?? el.shapeType);
    }
    return ShapeTypeEnum.StraightConnector1;
  }

  setShapeType(shapeType: ShapeTypeEnum | string): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.shapeType = shapeType;
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeType: shapeType as never, shapeData: nextSd } }],
    });
    return this;
  }

  setSolidFill(color: string, opacity = 1): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.fill = {
      fillType: ShapeFillEnum.SolidFill,
      color,
      opacity,
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { fill: color, opacity, shapeData: nextSd } }],
    });
    return this;
  }

  setNoFill(): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.fill = { fillType: ShapeFillEnum.NoFill };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { fill: 'transparent', shapeData: nextSd } }],
    });
    return this;
  }

  setStroke(color: string, width = 1.5, opacity = 1): this {
    const el = this._model.getElement(this._elementId);
    if (!el) return this;
    if (el.type === 'shape') {
      const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
      nextSd.stroke = {
        ...(nextSd.stroke ?? {}),
        lineStrokeType: ShapeLineTypeEnum.SolidLine,
        color,
        width,
        opacity,
      };
      this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: this._model.getUnitId(),
        updates: [{ id: this._elementId, patch: { stroke: color, strokeWidth: width, shapeData: nextSd } }],
      });
    } else if (el.type === 'connector') {
      const nextCd = Tools.deepClone(el.connectorData);
      if (nextCd) {
        nextCd.style = { ...(nextCd.style ?? {}), stroke: color, strokeWidth: width, opacity };
      }
      this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId: this._model.getUnitId(),
        updates: [
          {
            id: this._elementId,
            patch: {
              stroke: color,
              strokeWidth: width,
              ...(nextCd ? { connectorData: nextCd } : {}),
            },
          },
        ],
      });
    }
    return this;
  }

  setStrokeLineCapType(capType: ShapeLineCapEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.stroke = { ...(nextSd.stroke ?? {}), capType };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextSd } }],
    });
    return this;
  }

  setStrokeLineDashType(dashType: ShapeLineDashEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.stroke = { ...(nextSd.stroke ?? {}), dashType };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [
        {
          id: this._elementId,
          patch: { dashed: dashType !== ShapeLineDashEnum.Solid, shapeData: nextSd },
        },
      ],
    });
    return this;
  }

  setStrokeLineJoinType(lineJoinType: ShapeLineJoinEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.stroke = { ...(nextSd.stroke ?? {}), lineJoinType };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextSd } }],
    });
    return this;
  }

  setStrokeLineType(lineStrokeType: ShapeLineTypeEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.stroke = { ...(nextSd.stroke ?? {}), lineStrokeType };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextSd } }],
    });
    return this;
  }

  getText(): FShapeText {
    return new FShapeText(this._model, this._commandService, this._elementId);
  }

  getConnectionSites(): Array<{ siteId: BoardConnectorSite; x: number; y: number }> {
    const el = this._model.getElement(this._elementId);
    if (!el) return [];
    const cx = el.x + el.width / 2;
    const cy = el.y + el.height / 2;
    return [
      { siteId: BoardConnectorSite.Top, x: cx, y: el.y },
      { siteId: BoardConnectorSite.Right, x: el.x + el.width, y: cy },
      { siteId: BoardConnectorSite.Bottom, x: cx, y: el.y + el.height },
      { siteId: BoardConnectorSite.Left, x: el.x, y: cy },
    ];
  }

  isConnectorShape(): this is FConnectorShape {
    return false;
  }

  private _formatFormulaNumber(val: string | number | boolean | null | undefined, pattern?: string): string {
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

  isFormulaShape(): boolean {
    const el = this._model.getElement(this._elementId);
    return Boolean(el && el.type === 'shape' && el.shapeData?.formulaBinding?.formula);
  }

  getFormula(): string | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'shape' ? el.shapeData?.formulaBinding?.formula : undefined;
  }

  setFormula(
    expressionOrConfig:
      | string
      | { formula: string; externalReferences?: Array<Record<string, unknown>> }
  ): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const rawFormula =
      typeof expressionOrConfig === 'string'
        ? expressionOrConfig
        : expressionOrConfig?.formula;
    const trimmed = String(rawFormula ?? '').trim();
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
          evaluated = '#VALUE!';
        }
      }
    }
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    const pattern = nextSd.formulaBinding?.numberFormat?.pattern;
    const formatted = this._formatFormulaNumber(evaluated, pattern);
    nextSd.formulaBinding = {
      ...(nextSd.formulaBinding ?? { formula: trimmed }),
      formula: trimmed,
      ...(typeof expressionOrConfig === 'object' && expressionOrConfig?.externalReferences
        ? { externalReferences: Tools.deepClone(expressionOrConfig.externalReferences) }
        : {}),
      lastValue: {
        value: evaluated,
        formatted,
      },
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { text: formatted, shapeData: nextSd } }],
    });
    return this;
  }

  clearFormula(): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    delete nextSd.formulaBinding;
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextSd } }],
    });
    return this;
  }

  getFormulaResult(): string | number | boolean | null | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'shape'
      ? el.shapeData?.formulaBinding?.lastValue?.value
      : undefined;
  }

  getFormulaNumberFormat(): string | undefined {
    const el = this._model.getElement(this._elementId);
    return el && el.type === 'shape'
      ? el.shapeData?.formulaBinding?.numberFormat?.pattern
      : undefined;
  }

  setFormulaNumberFormat(numberFormat: string): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    const prevVal = nextSd.formulaBinding?.lastValue?.value;
    const formatted =
      prevVal !== undefined ? this._formatFormulaNumber(prevVal, numberFormat) : el.text;
    nextSd.formulaBinding = {
      formula: nextSd.formulaBinding?.formula ?? '',
      ...(nextSd.formulaBinding ?? {}),
      numberFormat: { pattern: numberFormat },
      ...(prevVal !== undefined
        ? { lastValue: { value: prevVal, formatted } }
        : {}),
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { text: formatted, shapeData: nextSd } }],
    });
    return this;
  }

  isFormulaAnimationEnabled(): boolean {
    const el = this._model.getElement(this._elementId);
    return Boolean(
      el && el.type === 'shape' && el.shapeData?.formulaBinding?.animationEnabled
    );
  }

  setFormulaAnimationEnabled(enabled: boolean): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'shape') return this;
    const nextSd: IBoardShapeData = Tools.deepClone(el.shapeData ?? {});
    nextSd.formulaBinding = {
      formula: nextSd.formulaBinding?.formula ?? '',
      ...(nextSd.formulaBinding ?? {}),
      animationEnabled: enabled,
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { shapeData: nextSd } }],
    });
    return this;
  }

  private _reorderSingle(mode: 'front' | 'back' | 'forward' | 'backward'): boolean {
    const order = this._model.getElementOrder();
    const idx = order.indexOf(this._elementId);
    if (idx === -1) return false;
    const next = [...order];
    next.splice(idx, 1);
    if (mode === 'front') next.push(this._elementId);
    else if (mode === 'back') next.unshift(this._elementId);
    else if (mode === 'forward') next.splice(Math.min(next.length, idx + 1), 0, this._elementId);
    else next.splice(Math.max(0, idx - 1), 0, this._elementId);
    return this._commandService.syncExecuteCommand(UpdateBoardPropsCommand.id, {
      unitId: this._model.getUnitId(),
      patch: { elementOrder: next },
    });
  }

  bringForward(): boolean {
    return this._reorderSingle('forward');
  }

  bringToFront(): boolean {
    return this._reorderSingle('front');
  }

  sendBackward(): boolean {
    return this._reorderSingle('backward');
  }

  sendToBack(): boolean {
    return this._reorderSingle('back');
  }

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      elementIds: [this._elementId],
    });
  }
}

function mapArrowEnumToMarkerSpec(
  type: ShapeArrowTypeEnum | string,
  size?: ShapeArrowSizeEnum
): IBoardConnectorMarkerSpec {
  const mappedSize =
    size === ShapeArrowSizeEnum.Small
      ? 'sm'
      : size === ShapeArrowSizeEnum.Large
        ? 'lg'
        : 'md';
  if (type === ShapeArrowTypeEnum.None || type === 'none') {
    return { type: 'none', size: mappedSize };
  }
  if (type === ShapeArrowTypeEnum.OpenArrow || type === 'openArrow') {
    return { type: 'openArrow', size: mappedSize };
  }
  if (type === ShapeArrowTypeEnum.DiamondArrow || type === 'filledDiamond') {
    return { type: 'filledDiamond', size: mappedSize };
  }
  if (type === ShapeArrowTypeEnum.OvalArrow || type === 'filledCircle') {
    return { type: 'filledCircle', size: mappedSize };
  }
  return { type: 'filledArrow', size: mappedSize };
}

export class FConnectorShape extends FShape {
  override isConnectorShape(): this is FConnectorShape {
    return true;
  }

  bindStart(shapeOrId: FShape | string, siteId: BoardConnectorSite = BoardConnectorSite.Right): this {
    const shapeId = typeof shapeOrId === 'string' ? shapeOrId : shapeOrId.getId();
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.start = { kind: 'shapeSite', shapeId, connectionSiteId: siteId };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }

  bindEnd(shapeOrId: FShape | string, siteId: BoardConnectorSite = BoardConnectorSite.Left): this {
    const shapeId = typeof shapeOrId === 'string' ? shapeOrId : shapeOrId.getId();
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.end = { kind: 'shapeSite', shapeId, connectionSiteId: siteId };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }

  setStartPoint(x: number, y: number): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.start = { kind: 'free', x, y };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }

  setEndPoint(x: number, y: number): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.end = { kind: 'free', x, y };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }

  setStartArrow(type: ShapeArrowTypeEnum | string, size?: ShapeArrowSizeEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.style = {
      ...(nextCd.style ?? {}),
      startMarker: mapArrowEnumToMarkerSpec(type, size),
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }

  setEndArrow(type: ShapeArrowTypeEnum | string, size?: ShapeArrowSizeEnum): this {
    const el = this._model.getElement(this._elementId);
    if (!el || el.type !== 'connector' || !el.connectorData) return this;
    const nextCd = Tools.deepClone(el.connectorData);
    nextCd.style = {
      ...(nextCd.style ?? {}),
      endMarker: mapArrowEnumToMarkerSpec(type, size),
    };
    this._commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
      unitId: this._model.getUnitId(),
      updates: [{ id: this._elementId, patch: { connectorData: nextCd } }],
    });
    return this;
  }
}
