import { generateRandomId, HorizontalAlign, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  DeleteSelectedPdfElementsCommand,
  formatPdfTableCell,
  type IPdfAnnotationElement,
  type IPdfAnnotationInkStroke,
  type IPdfAnnotationReply,
  type IPdfDynamicFontSizeConfig,
  type IPdfElementTransform,
  type IPdfImageCrop,
  type IPdfImageElement,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfParagraphBlock,
  type IPdfParagraphStyle,
  type IPdfRichTextSpan,
  type IPdfTableBorders,
  type IPdfTableBorderWidths,
  type IPdfTableCellStyle,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTableMerge,
  type IPdfTablePadding,
  type IPdfTableTheme,
  type IPdfTableThemeOptions,
  type IPdfTableThemePreset,
  type IPdfTextElement,
  type IPdfTextStyle,
  isPdfListPresetOrdered,
  normalizeImageCrop,
  PDF_TABLE_THEME_PRESETS,
  type PdfAnnotationStatus,
  type PdfAnnotationType,
  PdfElementType,
  PdfImageSourceType,
  type PdfLayerOrderMode,
  PdfListKind,
  PdfListPresetId,
  PdfObjectType,
  type PdfTableBorderStyle,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
  type PdfTextFormatMode,
  type PdfUnitModel,
  ReorderPdfLayerCommand,
  ReplacePdfNativeTextCommand,
  resolvePdfTableThemePreset,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';

export interface IPdfTextRange {
  start: number;
  end: number;
}

export interface IPdfParagraphBlockSnapshot {
  id: string;
  text: string;
  style?: Partial<IPdfTextStyle> & IPdfParagraphStyle;
  textRuns: IPdfRichTextSpan[];
}

export interface IPdfListItemInput {
  id?: string;
  text: string;
  level?: number;
  textStyle?: Partial<IPdfTextStyle>;
}

export interface IPdfListItemSnapshot {
  id: string;
  text: string;
  level: number;
  textRuns: IPdfRichTextSpan[];
}

export function normalizeFacadeTextStylePatch(
  patch?: Partial<IPdfTextStyle>
): Partial<IPdfTextStyle> {
  if (!patch) return {};
  const out: Partial<IPdfTextStyle> = { ...patch };

  if (patch.bold !== undefined) {
    out.fontWeight = patch.bold ? 'bold' : 'normal';
    out.bold = patch.bold;
  } else if (patch.fontWeight !== undefined) {
    out.bold = patch.fontWeight === 'bold';
  }

  if (patch.fill !== undefined) {
    out.color = patch.fill;
    out.fill = patch.fill;
  } else if (patch.color !== undefined) {
    out.fill = patch.color;
  }

  if (patch.strikeout !== undefined) {
    out.strikethrough = patch.strikeout;
    out.strikeout = patch.strikeout;
  } else if (patch.strikethrough !== undefined) {
    out.strikeout = patch.strikethrough;
  }

  if (patch.charSpacing !== undefined) {
    out.characterSpacing = patch.charSpacing;
    out.charSpacing = patch.charSpacing;
  } else if (patch.characterSpacing !== undefined) {
    out.charSpacing = patch.characterSpacing;
  }

  return out;
}

function buildNormalizedTextRun(
  sp: Partial<IPdfRichTextSpan> & { text: string },
  fallback?: Partial<IPdfTextStyle>
): IPdfRichTextSpan {
  const bold = sp.bold ?? (fallback?.bold ?? fallback?.fontWeight === 'bold');
  const italic = sp.italic ?? fallback?.italic;
  const underline = sp.underline ?? fallback?.underline;
  const strike = sp.strikeout ?? sp.strikethrough ?? fallback?.strikeout ?? fallback?.strikethrough;
  const color = sp.fill ?? sp.color ?? fallback?.fill ?? fallback?.color;
  const fontFamily = sp.fontFamily ?? fallback?.fontFamily;
  const fontSize = sp.fontSize ?? fallback?.fontSize;
  const charSp =
    sp.charSpacing ?? sp.characterSpacing ?? fallback?.charSpacing ?? fallback?.characterSpacing;
  const bg = sp.backgroundColor ?? fallback?.backgroundColor;

  return {
    ...Tools.deepClone(sp),
    text: sp.text,
    ...(fontFamily !== undefined ? { fontFamily } : {}),
    ...(fontSize !== undefined ? { fontSize } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(underline !== undefined ? { underline } : {}),
    ...(strike !== undefined ? { strikethrough: strike, strikeout: strike } : {}),
    ...(color !== undefined ? { color, fill: color } : {}),
    ...(charSp !== undefined ? { characterSpacing: charSp, charSpacing: charSp } : {}),
    ...(bg !== undefined ? { backgroundColor: bg } : {}),
  };
}

function applyHexColorOpacity(color: string, opacity?: number): string {
  if (opacity === undefined || !Number.isFinite(opacity) || opacity >= 1) {
    return color;
  }
  const clamped = Math.max(0, Math.min(1, opacity));
  const trimmed = color.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) {
    const alphaHex = Math.round(clamped * 255)
      .toString(16)
      .padStart(2, '0');
    return `${trimmed}${alphaHex}`;
  }
  if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
    const r = trimmed[1];
    const g = trimmed[2];
    const b = trimmed[3];
    const alphaHex = Math.round(clamped * 255)
      .toString(16)
      .padStart(2, '0');
    return `#${r}${r}${g}${g}${b}${b}${alphaHex}`;
  }
  return color;
}

function resolveHorizontalAlignmentToTextAlign(
  align: number | string | undefined
): 'left' | 'center' | 'right' | 'justify' | undefined {
  if (align === undefined) return undefined;
  if (typeof align === 'number') {
    if (align === HorizontalAlign.CENTER) return 'center';
    if (align === HorizontalAlign.RIGHT) return 'right';
    if (
      align === HorizontalAlign.JUSTIFIED ||
      align === HorizontalAlign.BOTH ||
      align === HorizontalAlign.DISTRIBUTED
    ) {
      return 'justify';
    }
    if (align === HorizontalAlign.LEFT) return 'left';
    return undefined;
  }
  const lower = String(align).toLowerCase();
  if (lower === 'center' || lower === 'middle') return 'center';
  if (lower === 'right' || lower === 'end') return 'right';
  if (lower === 'justify' || lower === 'justified') return 'justify';
  if (lower === 'left' || lower === 'start') return 'left';
  return undefined;
}

export function encodeUint8ToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

/**
 * Base object-oriented facade for any PDF page element.
 */
export class FPdfPageElement {
  constructor(
    protected readonly _pdfModel: PdfUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _pageId: string,
    protected readonly _elementId: string
  ) {}

  getId(): string {
    return this._elementId;
  }

  getPageId(): string {
    return this._pageId;
  }

  /** @internal */
  _getInternalPdfModel(): PdfUnitModel {
    return this._pdfModel;
  }

  /** @internal */
  _getInternalCommandService(): ICommandService {
    return this._commandService;
  }

  protected _readRaw(): IPdfPageElement {
    const el = this._pdfModel.getElementsByPage(this._pageId)[this._elementId];
    if (!el) {
      throw new Error(
        `[UniverPdfs] Element "${this._elementId}" no longer exists on page "${this._pageId}".`
      );
    }
    return el;
  }

  exists(): boolean {
    return Boolean(this._pdfModel.getElementsByPage(this._pageId)[this._elementId]);
  }

  getType(): PdfElementType {
    return this._readRaw().type;
  }

  getName(): string | undefined {
    return this._readRaw().name;
  }

  setName(name: string): this {
    return this.update({ name });
  }

  getData(): IPdfPageElement {
    return Tools.deepClone(this._readRaw());
  }

  getBounds(): { left: number; top: number; width: number; height: number; angle: number } {
    const tr = this._readRaw().transform;
    const rot = tr.rotation ?? tr.angle ?? 0;
    return {
      left: tr.left,
      top: tr.top,
      width: tr.width,
      height: tr.height,
      angle: rot,
    };
  }

  getTransform(): IPdfElementTransform & {
    rotation: number;
    angle: number;
    flipX: boolean;
    flipY: boolean;
  } {
    const raw = this._readRaw();
    const tr = raw.transform;
    const rot = tr.rotation ?? tr.angle ?? 0;
    return {
      left: tr.left,
      top: tr.top,
      width: tr.width,
      height: tr.height,
      angle: rot,
      rotation: rot,
      flipX: Boolean(tr.flipX ?? raw.flipX ?? false),
      flipY: Boolean(tr.flipY ?? raw.flipY ?? false),
    };
  }

  setTransform(patch: Partial<IPdfElementTransform>): this {
    if (patch.left !== undefined && !Number.isFinite(patch.left)) {
      throw new RangeError('[UniverPdfs] Transform "left" must be finite.');
    }
    if (patch.top !== undefined && !Number.isFinite(patch.top)) {
      throw new RangeError('[UniverPdfs] Transform "top" must be finite.');
    }
    if (patch.width !== undefined && (!Number.isFinite(patch.width) || patch.width <= 0)) {
      throw new RangeError('[UniverPdfs] Transform "width" must be a positive finite number.');
    }
    if (patch.height !== undefined && (!Number.isFinite(patch.height) || patch.height < 0)) {
      throw new RangeError('[UniverPdfs] Transform "height" must be a non-negative finite number.');
    }
    const raw = this._readRaw();
    const cur = raw.transform;
    const explicitRot = patch.rotation !== undefined ? patch.rotation : patch.angle;
    if (explicitRot !== undefined && !Number.isFinite(explicitRot)) {
      throw new RangeError('[UniverPdfs] Transform "rotation" must be finite.');
    }
    const nextRot = explicitRot !== undefined ? explicitRot : (cur.rotation ?? cur.angle ?? 0);
    const nextFlipX =
      patch.flipX !== undefined ? patch.flipX : Boolean(cur.flipX ?? raw.flipX ?? false);
    const nextFlipY =
      patch.flipY !== undefined ? patch.flipY : Boolean(cur.flipY ?? raw.flipY ?? false);

    return this.update({
      ...(patch.flipX !== undefined ? { flipX: nextFlipX } : {}),
      ...(patch.flipY !== undefined ? { flipY: nextFlipY } : {}),
      transform: {
        ...cur,
        ...patch,
        angle: nextRot,
        rotation: nextRot,
        flipX: nextFlipX,
        flipY: nextFlipY,
        width: patch.width !== undefined ? Math.max(1, patch.width) : cur.width,
        height: patch.height !== undefined ? Math.max(0, patch.height) : cur.height,
      },
    });
  }

  setPosition(left: number, top: number): this {
    if (!Number.isFinite(left) || !Number.isFinite(top)) {
      throw new RangeError('[UniverPdfs] Position coordinates must be finite numbers.');
    }
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, left, top },
    });
  }

  setSize(width: number, height: number): this {
    if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height < 0) {
      throw new RangeError('[UniverPdfs] Element dimensions must be positive finite numbers.');
    }
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, width: Math.max(1, width), height: Math.max(0, height) },
    });
  }

  setRotation(angle: number): this {
    if (!Number.isFinite(angle)) {
      throw new RangeError('[UniverPdfs] Rotation must be a finite number.');
    }
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, angle, rotation: angle },
    });
  }

  setFlip(flipX: boolean, flipY?: boolean): this {
    const raw = this._readRaw();
    const nextFlipY = flipY !== undefined ? flipY : Boolean(raw.transform.flipY ?? raw.flipY);
    return this.update({
      flipX,
      flipY: nextFlipY,
      transform: { ...raw.transform, flipX, flipY: nextFlipY },
    });
  }

  setOpacity(opacity: number): this {
    return this.update({ opacity: Math.max(0, Math.min(1, opacity)) });
  }

  setLocked(locked: boolean): this {
    return this.update({ locked });
  }

  setHidden(hidden: boolean): this {
    return this.update({ hidden });
  }

  isVisible(): boolean {
    return !Boolean(this._readRaw().hidden);
  }

  setVisible(visible: boolean): this {
    return this.setHidden(!visible);
  }

  private _reorderZIndex(mode: PdfLayerOrderMode): this {
    this._commandService.syncExecuteCommand(ReorderPdfLayerCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementId: this._elementId,
      mode,
    });
    return this;
  }

  bringForward(): this {
    return this._reorderZIndex('forward');
  }

  bringToFront(): this {
    return this._reorderZIndex('front');
  }

  sendBackward(): this {
    return this._reorderZIndex('backward');
  }

  sendToBack(): this {
    return this._reorderZIndex('back');
  }

  update(patch: Partial<IPdfPageElement>): this {
    this._commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      updates: [{ id: this._elementId, patch }],
    });
    return this;
  }

  remove(): boolean {
    return this._commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementIds: [this._elementId],
    });
  }
}

function paragraphBlocksToRichSpans(blocks: IPdfParagraphBlock[]): IPdfRichTextSpan[] {
  const spans: IPdfRichTextSpan[] = [];
  blocks.forEach((b, idx) => {
    const effectiveStyle = normalizeFacadeTextStylePatch({
      ...(b.style ?? {}),
      ...(b.textStyle ?? {}),
    });
    if (b.textRuns?.length) {
      for (const r of b.textRuns) {
        spans.push(buildNormalizedTextRun(r, effectiveStyle));
      }
    } else {
      spans.push(buildNormalizedTextRun({ text: b.text }, effectiveStyle));
    }
    if (idx < blocks.length - 1) {
      spans.push({ text: '\n' });
    }
  });
  return spans;
}

/**
 * Object-oriented facade for a PDF paragraph element (or a `\n`-delimited paragraph inside an `FPdfTextBox`).
 * Extends `FPdfPageElement` with structured inline block methods (`getBlocks`, `appendBlock`, `insertBlock`,
 * `removeBlock`, `setBlockText`, `setBlockStyle`).
 */
export class FPdfParagraph extends FPdfPageElement {
  private readonly _paragraphIndex?: number;
  private readonly _ownerTextBox?: FPdfTextBox;

  constructor(textBox: FPdfTextBox, paragraphIndex: number);
  constructor(
    pdfModel: PdfUnitModel,
    commandService: ICommandService,
    pageId: string,
    elementId: string
  );
  constructor(
    pdfModelOrTextBox: PdfUnitModel | FPdfTextBox,
    commandServiceOrIndex: ICommandService | number,
    pageId?: string,
    elementId?: string
  ) {
    if (pdfModelOrTextBox instanceof FPdfTextBox) {
      super(
        pdfModelOrTextBox._getInternalPdfModel(),
        pdfModelOrTextBox._getInternalCommandService(),
        pdfModelOrTextBox.getPageId(),
        pdfModelOrTextBox.getId()
      );
      this._ownerTextBox = pdfModelOrTextBox;
      this._paragraphIndex = typeof commandServiceOrIndex === 'number' ? commandServiceOrIndex : 0;
    } else {
      super(
        pdfModelOrTextBox,
        commandServiceOrIndex as ICommandService,
        pageId!,
        elementId!
      );
    }
  }

  private _readTextEl(): IPdfTextElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.TEXT) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not a TEXT/PARAGRAPH element.`);
    }
    return el;
  }

  override getType(): PdfElementType {
    return PdfObjectType.PARAGRAPH as unknown as PdfElementType;
  }

  override getData(): IPdfTextElement {
    return Tools.deepClone(this._readTextEl());
  }

  getStyle(): IPdfTextStyle {
    return Tools.deepClone(this._readTextEl().style ?? {});
  }

  getIndex(): number {
    return this._paragraphIndex ?? 0;
  }

  getTextBox(): FPdfTextBox {
    return (
      this._ownerTextBox ??
      new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, this._elementId)
    );
  }

  getText(): string {
    if (this._paragraphIndex !== undefined) {
      const lines = this.getTextBox().getText().split('\n');
      return lines[this._paragraphIndex] ?? '';
    }
    return this._readTextEl().content ?? '';
  }

  setText(text: string): this {
    if (this._paragraphIndex !== undefined) {
      const tb = this.getTextBox();
      const lines = tb.getText().split('\n');
      while (lines.length <= this._paragraphIndex) {
        lines.push('');
      }
      lines[this._paragraphIndex] = text;
      tb.setText(lines.join('\n'));
      return this;
    }
    const cur = this._readTextEl();
    const existingBlocks = this.getBlocks();
    const firstId = existingBlocks[0]?.id || `blk-${generateRandomId(6)}`;
    const nextBlocks: IPdfParagraphBlock[] = [
      { id: firstId, text, style: cur.style ? { ...cur.style } : undefined },
    ];
    this._writeBlocks(nextBlocks);
    return this;
  }

  appendText(text: string): this {
    return this.setText(`${this.getText()}${text}`);
  }

  getBlocks(): IPdfParagraphBlockSnapshot[] {
    const el = this._readTextEl();
    const stored = el.metadata?.paragraphBlocks as IPdfParagraphBlock[] | undefined;
    if (Array.isArray(stored) && stored.length > 0 && this._paragraphIndex === undefined) {
      return stored.map((b, idx) => {
        const effStyle = normalizeFacadeTextStylePatch({
          ...(el.style ?? {}),
          ...(b.style ?? {}),
          ...(b.textStyle ?? {}),
        });
        const runs = b.textRuns?.length
          ? b.textRuns.map((r) => buildNormalizedTextRun(r, effStyle))
          : [buildNormalizedTextRun({ text: b.text }, effStyle)];
        return {
          id: b.id || `${this._elementId}-blk-${idx}`,
          text: b.text,
          style: b.style ? Tools.deepClone(b.style) : undefined,
          textRuns: runs,
        };
      });
    }
    if (el.richSpans?.length && this._paragraphIndex === undefined) {
      return el.richSpans.map((sp, idx) => {
        const normalizedRun = buildNormalizedTextRun(sp, el.style);
        return {
          id: `${this._elementId}-blk-${idx}`,
          text: sp.text,
          style: {
            ...(normalizedRun.bold ? { fontWeight: 'bold' as const, bold: true } : {}),
            ...(normalizedRun.italic ? { italic: true } : {}),
            ...(normalizedRun.underline ? { underline: true } : {}),
            ...(normalizedRun.strikethrough
              ? { strikethrough: true, strikeout: true }
              : {}),
            ...(normalizedRun.color
              ? { color: normalizedRun.color, fill: normalizedRun.color }
              : {}),
            ...(normalizedRun.backgroundColor
              ? { backgroundColor: normalizedRun.backgroundColor }
              : {}),
            ...(normalizedRun.fontSize !== undefined ? { fontSize: normalizedRun.fontSize } : {}),
            ...(normalizedRun.fontFamily !== undefined
              ? { fontFamily: normalizedRun.fontFamily }
              : {}),
          },
          textRuns: [normalizedRun],
        };
      });
    }
    const text = this.getText();
    return text
      ? [
          {
            id: `${this._elementId}-blk-0`,
            text,
            style: el.style ? Tools.deepClone(el.style) : undefined,
            textRuns: [buildNormalizedTextRun({ text }, el.style)],
          },
        ]
      : [];
  }

  private _resolveBlockIndex(
    blocks: IPdfParagraphBlockSnapshot[],
    blockIdOrIndex: string | number
  ): number {
    if (typeof blockIdOrIndex === 'number') {
      return blockIdOrIndex >= 0 && blockIdOrIndex < blocks.length ? blockIdOrIndex : -1;
    }
    return blocks.findIndex((b) => b.id === blockIdOrIndex);
  }

  private _writeBlocks(blocks: IPdfParagraphBlock[]): this {
    const el = this._readTextEl();
    const persistedBlocks: IPdfParagraphBlock[] = blocks.map((b, idx) => {
      const mergedStyle =
        b.style || b.textStyle
          ? {
              ...(b.style ?? {}),
              ...(b.textStyle ? normalizeFacadeTextStylePatch(b.textStyle) : {}),
            }
          : undefined;
      return {
        id: b.id || `${this._elementId}-blk-${idx}`,
        text: b.text,
        ...(mergedStyle ? { style: Tools.deepClone(mergedStyle) } : {}),
        ...(b.textRuns?.length ? { textRuns: Tools.deepClone(b.textRuns) } : {}),
      };
    });
    const content = persistedBlocks.map((b) => b.text).join('\n');
    const hasCustomStyles = persistedBlocks.some(
      (b) => (b.style && Object.keys(b.style).length > 0) || Boolean(b.textRuns?.length)
    );
    const firstBlockAlign = persistedBlocks[0]?.style?.align ?? persistedBlocks[0]?.style?.textAlign;
    const nextElStyle: IPdfTextStyle | undefined =
      firstBlockAlign && el.style
        ? { ...el.style, textAlign: firstBlockAlign }
        : firstBlockAlign
          ? { textAlign: firstBlockAlign }
          : el.style;

    return this.update({
      content,
      ...(nextElStyle ? { style: nextElStyle } : {}),
      richSpans: hasCustomStyles ? paragraphBlocksToRichSpans(persistedBlocks) : undefined,
      metadata: {
        ...(el.metadata ?? {}),
        isParagraph: true,
        paragraphBlocks: Tools.deepClone(persistedBlocks),
      },
    } as Partial<IPdfTextElement>);
  }

  appendBlock(
    blockOrText: string | IPdfParagraphBlock,
    style?: Partial<IPdfTextStyle> & IPdfParagraphStyle
  ): this {
    const blocks: IPdfParagraphBlock[] = this.getBlocks().map((b) => ({
      id: b.id,
      text: b.text,
      style: b.style ? Tools.deepClone(b.style) : undefined,
      textRuns: b.textRuns ? Tools.deepClone(b.textRuns) : undefined,
    }));
    const block: IPdfParagraphBlock =
      typeof blockOrText === 'string'
        ? {
            id: `blk-${generateRandomId(6)}`,
            text: blockOrText,
            ...(style ? { style: { ...normalizeFacadeTextStylePatch(style), ...style } } : {}),
          }
        : {
            id: blockOrText.id || `blk-${generateRandomId(6)}`,
            text: blockOrText.text,
            style:
              blockOrText.style || blockOrText.textStyle
                ? {
                    ...(blockOrText.style ?? {}),
                    ...(blockOrText.textStyle
                      ? normalizeFacadeTextStylePatch(blockOrText.textStyle)
                      : {}),
                  }
                : undefined,
            ...(blockOrText.textStyle
              ? {
                  textRuns: [
                    buildNormalizedTextRun(
                      { text: blockOrText.text },
                      normalizeFacadeTextStylePatch(blockOrText.textStyle)
                    ),
                  ],
                }
              : blockOrText.textRuns
                ? { textRuns: Tools.deepClone(blockOrText.textRuns) }
                : {}),
          };
    blocks.push(block);
    return this._writeBlocks(blocks);
  }

  insertBlock(
    index: number,
    blockOrText: string | IPdfParagraphBlock,
    style?: Partial<IPdfTextStyle> & IPdfParagraphStyle
  ): this {
    const blocks: IPdfParagraphBlock[] = this.getBlocks().map((b) => ({
      id: b.id,
      text: b.text,
      style: b.style ? Tools.deepClone(b.style) : undefined,
      textRuns: b.textRuns ? Tools.deepClone(b.textRuns) : undefined,
    }));
    const clamped = Math.max(0, Math.min(blocks.length, Math.floor(index)));
    const block: IPdfParagraphBlock =
      typeof blockOrText === 'string'
        ? {
            id: `blk-${generateRandomId(6)}`,
            text: blockOrText,
            ...(style ? { style: { ...normalizeFacadeTextStylePatch(style), ...style } } : {}),
          }
        : {
            id: blockOrText.id || `blk-${generateRandomId(6)}`,
            text: blockOrText.text,
            style:
              blockOrText.style || blockOrText.textStyle
                ? {
                    ...(blockOrText.style ?? {}),
                    ...(blockOrText.textStyle
                      ? normalizeFacadeTextStylePatch(blockOrText.textStyle)
                      : {}),
                  }
                : undefined,
            ...(blockOrText.textStyle
              ? {
                  textRuns: [
                    buildNormalizedTextRun(
                      { text: blockOrText.text },
                      normalizeFacadeTextStylePatch(blockOrText.textStyle)
                    ),
                  ],
                }
              : blockOrText.textRuns
                ? { textRuns: Tools.deepClone(blockOrText.textRuns) }
                : {}),
          };
    blocks.splice(clamped, 0, block);
    return this._writeBlocks(blocks);
  }

  removeBlock(blockIdOrIndex: string | number): this {
    const snapshots = this.getBlocks();
    const idx = this._resolveBlockIndex(snapshots, blockIdOrIndex);
    if (idx >= 0 && idx < snapshots.length) {
      const next: IPdfParagraphBlock[] = snapshots.map((b) => ({
        id: b.id,
        text: b.text,
        style: b.style,
        textRuns: b.textRuns,
      }));
      next.splice(idx, 1);
      this._writeBlocks(next);
    }
    return this;
  }

  setBlockText(blockIdOrIndex: string | number, text: string): this {
    const snapshots = this.getBlocks();
    const idx = this._resolveBlockIndex(snapshots, blockIdOrIndex);
    if (idx >= 0 && idx < snapshots.length) {
      const next: IPdfParagraphBlock[] = snapshots.map((b) => ({
        id: b.id,
        text: b.text,
        style: b.style,
        textRuns: b.textRuns,
      }));
      const curStyle = next[idx].style;
      next[idx] = {
        ...next[idx],
        text,
        textRuns: [buildNormalizedTextRun({ text }, curStyle)],
      };
      this._writeBlocks(next);
    }
    return this;
  }

  setBlockStyle(
    blockIdOrIndex: string | number,
    style: Partial<IPdfTextStyle> & IPdfParagraphStyle
  ): this {
    const snapshots = this.getBlocks();
    const idx = this._resolveBlockIndex(snapshots, blockIdOrIndex);
    if (idx >= 0 && idx < snapshots.length) {
      const next: IPdfParagraphBlock[] = snapshots.map((b) => ({
        id: b.id,
        text: b.text,
        style: b.style,
        textRuns: b.textRuns,
      }));
      const normalized = normalizeFacadeTextStylePatch(style);
      const mergedBlockStyle: Partial<IPdfTextStyle> & IPdfParagraphStyle = {
        ...(next[idx].style ?? {}),
        ...normalized,
        ...style,
        ...(style.align !== undefined ? { textAlign: style.align, align: style.align } : {}),
      };
      next[idx] = {
        ...next[idx],
        style: mergedBlockStyle,
        textRuns: next[idx].textRuns?.map((r) => buildNormalizedTextRun(r, mergedBlockStyle)),
      };
      this._writeBlocks(next);
    }
    return this;
  }
}

export interface IFPdfTextSpanSource {
  kind: 'element' | 'native';
  elementId?: string;
  startOffset: number;
  endOffset: number;
  matchedText: string;
  bounds: { left: number; top: number; width: number; height: number };
  nativeSpan?: IPdfNativeTextSpan;
  siblingGroup?: { invalidated: boolean };
}

/**
 * Represents a matched text span on a PDF page or inside an `FPdfTextBox`.
 * Calling `replaceText()` mutates the underlying text box (or promotes a native PDF text span into an
 * editable `FPdfTextBox`), marks this span stale, and returns the resulting `FPdfTextBox`.
 */
export class FPdfTextSpan {
  private _stale = false;

  constructor(
    private readonly _pdfModel: PdfUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _pageId: string,
    private readonly _source: IFPdfTextSpanSource
  ) {}

  getId(): string {
    if (this._source.kind === 'native' && this._source.nativeSpan) {
      return `${this._source.nativeSpan.id}:${this._source.startOffset}-${this._source.endOffset}`;
    }
    return `${this._source.elementId ?? 'span'}:${this._source.startOffset}-${this._source.endOffset}`;
  }

  getPageId(): string {
    return this._pageId;
  }

  getText(): string {
    return this._source.matchedText;
  }

  getTextRuns(): IPdfRichTextSpan[] {
    if (this._source.kind === 'element' && this._source.elementId) {
      const el = this._pdfModel.getElementsByPage(this._pageId)[this._source.elementId] as
        | IPdfTextElement
        | undefined;
      if (el && el.type === PdfElementType.TEXT && el.richSpans?.length) {
        const sliced: IPdfRichTextSpan[] = [];
        let cursor = 0;
        for (const sp of el.richSpans) {
          const nextCursor = cursor + sp.text.length;
          const overlapStart = Math.max(this._source.startOffset, cursor);
          const overlapEnd = Math.min(this._source.endOffset, nextCursor);
          if (overlapEnd > overlapStart) {
            sliced.push({
              ...Tools.deepClone(sp),
              text: sp.text.slice(overlapStart - cursor, overlapEnd - cursor),
            });
          }
          cursor = nextCursor;
        }
        if (sliced.length > 0) return sliced;
      }
      if (el && el.type === PdfElementType.TEXT) {
        return [
          {
            text: this._source.matchedText,
            bold: el.style?.fontWeight === 'bold',
            italic: el.style?.italic,
            underline: el.style?.underline,
            strikethrough: el.style?.strikethrough,
            color: el.style?.color,
            fontSize: el.style?.fontSize,
          },
        ];
      }
    }
    return [
      {
        text: this._source.matchedText,
        ...(this._source.nativeSpan?.fontSize !== undefined
          ? { fontSize: this._source.nativeSpan.fontSize }
          : {}),
      },
    ];
  }

  getStartOffset(): number {
    return this._source.startOffset;
  }

  getEndOffset(): number {
    return this._source.endOffset;
  }

  getBounds(): { left: number; top: number; width: number; height: number } {
    return { ...this._source.bounds };
  }

  isStale(): boolean {
    return this._stale || Boolean(this._source.siblingGroup?.invalidated);
  }

  /**
   * Replaces this text span with `replacement`, marks the span stale so it cannot be reused with
   * outdated offsets, and returns the owning/promoted `FPdfTextBox`.
   */
  replaceText(replacement: string): FPdfTextBox {
    if (this.isStale()) {
      throw new Error(
        '[UniverPdfs] FPdfTextSpan is stale after a prior replaceText() mutation; re-query findText() before replacing again.'
      );
    }

    this._stale = true;
    if (this._source.siblingGroup) {
      this._source.siblingGroup.invalidated = true;
    }

    if (this._source.kind === 'element' && this._source.elementId) {
      const el = this._pdfModel.getElementsByPage(this._pageId)[this._source.elementId] as
        | IPdfTextElement
        | undefined;
      if (!el || el.type !== PdfElementType.TEXT) {
        throw new Error(`[UniverPdfs] Target TEXT element "${this._source.elementId}" not found.`);
      }
      const curContent = el.content ?? '';
      const nextContent =
        curContent.slice(0, this._source.startOffset) +
        replacement +
        curContent.slice(this._source.endOffset);
      this._commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        updates: [{ id: el.id, patch: { content: nextContent } }],
      });
      return new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, el.id);
    }

    if (this._source.kind === 'native' && this._source.nativeSpan) {
      const span = this._source.nativeSpan;
      const fullSpanText = span.text ?? '';
      const nextSpanText =
        fullSpanText.slice(0, this._source.startOffset) +
        replacement +
        fullSpanText.slice(this._source.endOffset);

      const beforeOrder = new Set(this._pdfModel.getElementOrderByPage(this._pageId));
      this._commandService.syncExecuteCommand(ReplacePdfNativeTextCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        spanId: span.id,
        newText: nextSpanText,
      });

      const afterOrder = this._pdfModel.getElementOrderByPage(this._pageId);
      const map = this._pdfModel.getElementsByPage(this._pageId);
      let targetElementId = afterOrder.find((id) => !beforeOrder.has(id));
      if (!targetElementId) {
        const promoted = Object.values(map).find(
          (e) => e.type === PdfElementType.TEXT && e.metadata?.promotedFromNativeSpanId === span.id
        );
        targetElementId = promoted?.id;
      }
      if (!targetElementId) {
        throw new Error(`[UniverPdfs] Failed to promote native text span "${span.id}" to FPdfTextBox.`);
      }
      return new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, targetElementId);
    }

    throw new Error('[UniverPdfs] Invalid FPdfTextSpan source.');
  }
}

/**
 * Object-oriented facade for `PdfElementType.TEXT` text boxes.
 */
export class FPdfTextBox extends FPdfPageElement {
  private _readTextEl(): IPdfTextElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.TEXT) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not a TEXT element.`);
    }
    return el;
  }

  getText(): string {
    return this._readTextEl().content ?? '';
  }

  setText(content: string): this {
    const el = this._readTextEl();
    if (el.richSpans?.length) {
      const firstRun = el.richSpans[0];
      return this.update({
        content,
        richSpans: [buildNormalizedTextRun({ ...firstRun, text: content }, el.style)],
      } as Partial<IPdfTextElement>);
    }
    return this.update({ content } as Partial<IPdfTextElement>);
  }

  getStyle(): IPdfTextStyle {
    return Tools.deepClone(this._readTextEl().style ?? {});
  }

  setStyle(stylePatch: Partial<IPdfTextStyle>): this {
    const normalized = normalizeFacadeTextStylePatch(stylePatch);
    const prev = this._readTextEl().style ?? {};
    return this.update({
      style: { ...prev, ...normalized },
    } as Partial<IPdfTextElement>);
  }

  getTextRuns(): IPdfRichTextSpan[] {
    const el = this._readTextEl();
    if (el.richSpans?.length) {
      return el.richSpans.map((sp) => buildNormalizedTextRun(sp, el.style));
    }
    return [buildNormalizedTextRun({ text: el.content ?? '' }, el.style)];
  }

  setTextStyle(style: Partial<IPdfTextStyle>, range?: IPdfTextRange): this;
  setTextStyle(startOffset: number, endOffset: number, stylePatch: Partial<IPdfTextStyle>): this;
  setTextStyle(
    styleOrStart: Partial<IPdfTextStyle> | number,
    rangeOrEndOffset?: IPdfTextRange | number,
    rangeStyle?: Partial<IPdfTextStyle>
  ): this {
    if (typeof styleOrStart !== 'number') {
      const normalizedPatch = normalizeFacadeTextStylePatch(styleOrStart);
      if (
        rangeOrEndOffset &&
        typeof rangeOrEndOffset === 'object' &&
        'start' in rangeOrEndOffset &&
        'end' in rangeOrEndOffset
      ) {
        return this._applyTextStyleToRange(
          rangeOrEndOffset.start,
          rangeOrEndOffset.end,
          normalizedPatch
        );
      }

      const el = this._readTextEl();
      const prevStyle = el.style ?? {};
      const nextStyle = { ...prevStyle, ...normalizedPatch };
      if (el.richSpans?.length) {
        const updatedRuns = el.richSpans.map((sp) =>
          this._patchRichSpan(sp, normalizedPatch)
        );
        return this.update({
          style: nextStyle,
          richSpans: updatedRuns,
        } as Partial<IPdfTextElement>);
      }
      return this.update({ style: nextStyle } as Partial<IPdfTextElement>);
    }

    if (!rangeStyle) return this;
    const endIdx = typeof rangeOrEndOffset === 'number' ? rangeOrEndOffset : undefined;
    return this._applyTextStyleToRange(
      styleOrStart,
      endIdx,
      normalizeFacadeTextStylePatch(rangeStyle)
    );
  }

  private _patchRichSpan(
    sp: IPdfRichTextSpan,
    patch: Partial<IPdfTextStyle>
  ): IPdfRichTextSpan {
    const boldVal =
      patch.bold !== undefined
        ? patch.bold
        : patch.fontWeight !== undefined
          ? patch.fontWeight === 'bold'
          : undefined;
    const strikeVal = patch.strikeout ?? patch.strikethrough;
    const colorVal = patch.fill ?? patch.color;
    const charSpVal = patch.charSpacing ?? patch.characterSpacing;

    return {
      ...sp,
      ...(patch.fontFamily !== undefined ? { fontFamily: patch.fontFamily } : {}),
      ...(patch.fontSize !== undefined ? { fontSize: patch.fontSize } : {}),
      ...(boldVal !== undefined ? { bold: boldVal } : {}),
      ...(patch.italic !== undefined ? { italic: patch.italic } : {}),
      ...(patch.underline !== undefined ? { underline: patch.underline } : {}),
      ...(strikeVal !== undefined ? { strikethrough: strikeVal, strikeout: strikeVal } : {}),
      ...(colorVal !== undefined ? { color: colorVal, fill: colorVal } : {}),
      ...(charSpVal !== undefined ? { characterSpacing: charSpVal, charSpacing: charSpVal } : {}),
      ...(patch.backgroundColor !== undefined
        ? { backgroundColor: patch.backgroundColor }
        : {}),
    };
  }

  private _applyTextStyleToRange(
    rawStart: number,
    rawEnd: number | undefined,
    normalizedStyle: Partial<IPdfTextStyle>
  ): this {
    const el = this._readTextEl();
    const content = el.content ?? '';
    if (!Number.isFinite(rawStart) || (rawEnd !== undefined && !Number.isFinite(rawEnd))) {
      throw new RangeError('[UniverPdfs] Text range offsets must be finite integers.');
    }
    const start = Math.max(0, Math.min(content.length, Math.floor(rawStart)));
    const end = Math.max(start, Math.min(content.length, Math.floor(rawEnd ?? content.length)));
    if (start >= end) return this;

    const baseRuns = this.getTextRuns();
    const nextRuns: IPdfRichTextSpan[] = [];
    let cursor = 0;

    for (const run of baseRuns) {
      const runLen = run.text.length;
      const runEnd = cursor + runLen;
      if (runEnd <= start || cursor >= end) {
        if (run.text) nextRuns.push(run);
      } else {
        if (cursor < start) {
          nextRuns.push({ ...run, text: run.text.slice(0, start - cursor) });
        }
        const midStart = Math.max(cursor, start) - cursor;
        const midEnd = Math.min(runEnd, end) - cursor;
        if (midEnd > midStart) {
          nextRuns.push(
            this._patchRichSpan({ ...run, text: run.text.slice(midStart, midEnd) }, normalizedStyle)
          );
        }
        if (runEnd > end) {
          nextRuns.push({ ...run, text: run.text.slice(end - cursor) });
        }
      }
      cursor = runEnd;
    }

    return this.update({ richSpans: nextRuns } as Partial<IPdfTextElement>);
  }

  setFontSize(fontSize: number): this {
    return this.setStyle({ fontSize: Math.max(4, fontSize) });
  }

  setFontFamily(fontFamily: string): this {
    return this.setStyle({ fontFamily });
  }

  setColor(color: string): this {
    return this.setStyle({ color });
  }

  setBold(bold: boolean): this {
    return this.setStyle({ fontWeight: bold ? 'bold' : 'normal' });
  }

  setItalic(italic: boolean): this {
    return this.setStyle({ italic });
  }

  setUnderline(underline: boolean): this {
    return this.setStyle({ underline });
  }

  setStrikethrough(strikethrough: boolean): this {
    return this.setStyle({ strikethrough });
  }

  setCharacterSpacing(characterSpacing: number): this {
    return this.setStyle({ characterSpacing });
  }

  setTextAlign(textAlign: 'left' | 'center' | 'right' | 'justify'): this {
    return this.setStyle({ textAlign });
  }

  getDynamicFontSize(): IPdfDynamicFontSizeConfig | undefined {
    const cfg = this._readTextEl().dynamicFontSize;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  setDynamicFontSize(config: IPdfDynamicFontSizeConfig | undefined): this {
    return this.update({
      dynamicFontSize: config ? Tools.deepClone(config) : undefined,
    } as Partial<IPdfTextElement>);
  }

  getAnchor(): PdfTextAnchor | undefined {
    return this._readTextEl().anchor;
  }

  setAnchor(anchor: PdfTextAnchor): this {
    const verticalMap: Record<string, 'top' | 'middle' | 'bottom'> = {
      start: 'top',
      middle: 'middle',
      end: 'bottom',
      top: 'top',
      center: 'middle',
      bottom: 'bottom',
      'top-left': 'top',
      'top-center': 'top',
      'top-right': 'top',
      'middle-left': 'middle',
      'middle-center': 'middle',
      'middle-right': 'middle',
      'bottom-left': 'bottom',
      'bottom-center': 'bottom',
      'bottom-right': 'bottom',
    };
    const horizontalMap: Record<string, 'left' | 'center' | 'right'> = {
      'top-left': 'left',
      'middle-left': 'left',
      'bottom-left': 'left',
      'top-center': 'center',
      'middle-center': 'center',
      'bottom-center': 'center',
      'top-right': 'right',
      'middle-right': 'right',
      'bottom-right': 'right',
    };
    const prevStyle = this._readTextEl().style ?? {};
    return this.update({
      anchor,
      style: {
        ...prevStyle,
        verticalAlign: verticalMap[anchor] ?? prevStyle.verticalAlign,
        ...(horizontalMap[anchor] ? { textAlign: horizontalMap[anchor] } : {}),
      },
    } as Partial<IPdfTextElement>);
  }

  getTextAnchor(): PdfTextAnchor {
    return this.getAnchor() ?? PdfTextAnchor.START;
  }

  setTextAnchor(anchor: PdfTextAnchor): this {
    return this.setAnchor(anchor);
  }

  getTextFormat(): PdfTextFormatMode {
    return this._readTextEl().textFormat ?? 'plain';
  }

  setTextFormat(textFormat: PdfTextFormatMode): this {
    return this.update({ textFormat } as Partial<IPdfTextElement>);
  }

  getParagraphs(): FPdfParagraph[] {
    const lines = this.getText().split('\n');
    return lines.map((_, idx) => new FPdfParagraph(this, idx));
  }

  insertParagraph(text: string, index?: number): FPdfParagraph {
    const cur = this.getText();
    const lines = cur === '' ? [] : cur.split('\n');
    const targetIdx =
      index === undefined ? lines.length : Math.max(0, Math.min(lines.length, Math.floor(index)));
    lines.splice(targetIdx, 0, text);
    this.setText(lines.join('\n'));
    return new FPdfParagraph(this, targetIdx);
  }

  findText(query: string): FPdfTextSpan[] {
    if (!query) return [];
    const textEl = this._readTextEl();
    const content = textEl.content ?? '';
    const spans: FPdfTextSpan[] = [];
    const siblingGroup = { invalidated: false };
    let searchFrom = 0;

    while (searchFrom <= content.length - query.length) {
      const idx = content.indexOf(query, searchFrom);
      if (idx < 0) break;
      spans.push(
        new FPdfTextSpan(this._pdfModel, this._commandService, this._pageId, {
          kind: 'element',
          elementId: textEl.id,
          startOffset: idx,
          endOffset: idx + query.length,
          matchedText: query,
          bounds: {
            left: textEl.transform.left,
            top: textEl.transform.top,
            width: textEl.transform.width,
            height: textEl.transform.height,
          },
          siblingGroup,
        })
      );
      searchFrom = idx + Math.max(1, query.length);
    }

    return spans;
  }
}

/**
 * Object-oriented facade for `PdfElementType.LIST` bullet/ordered/check lists.
 */
export class FPdfList extends FPdfPageElement {
  private _readListEl(): IPdfListElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.LIST) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not a LIST element.`);
    }
    return el;
  }

  private _getListItemIds(el: IPdfListElement): string[] {
    const items = el.items ?? [];
    const stored = el.metadata?.listItemIds as string[] | undefined;
    return items.map((_, idx) => stored?.[idx] || `${this._elementId}-li-${idx}`);
  }

  private _getListItemStyles(el: IPdfListElement): Array<Partial<IPdfTextStyle> | undefined> {
    const items = el.items ?? [];
    const stored = el.metadata?.listItemStyles as Array<Partial<IPdfTextStyle> | undefined> | undefined;
    return items.map((_, idx) => (stored?.[idx] ? Tools.deepClone(stored[idx]) : undefined));
  }

  private _resolveListItemIndex(el: IPdfListElement, itemIdOrIndex: string | number): number {
    const items = el.items ?? [];
    if (typeof itemIdOrIndex === 'number') {
      return itemIdOrIndex >= 0 && itemIdOrIndex < items.length ? itemIdOrIndex : -1;
    }
    const ids = this._getListItemIds(el);
    return ids.indexOf(itemIdOrIndex);
  }

  override getData(): IPdfListElement {
    return Tools.deepClone(this._readListEl());
  }

  getItems(): string[] {
    return [...(this._readListEl().items ?? [])];
  }

  getItemSnapshots(): readonly IPdfListItemSnapshot[] {
    const el = this._readListEl();
    const items = el.items ?? [];
    const ids = this._getListItemIds(el);
    const styles = this._getListItemStyles(el);
    return items.map((text, idx) => {
      const mergedStyle = styles[idx] ? { ...(el.style ?? {}), ...styles[idx] } : el.style;
      return {
        id: ids[idx],
        text,
        level: Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[idx] ?? 0))),
        textRuns: [buildNormalizedTextRun({ text }, mergedStyle)],
      };
    });
  }

  setItems(items: string[]): this {
    const el = this._readListEl();
    const prevIds = this._getListItemIds(el);
    const nextIds = items.map((_, idx) => prevIds[idx] || `li-${generateRandomId(6)}`);
    return this.update({
      items: [...items],
      metadata: {
        ...(el.metadata ?? {}),
        listItemIds: nextIds,
      },
    } as Partial<IPdfListElement>);
  }

  addItem(item: string | IPdfListItemInput, index?: number): this {
    if (typeof item === 'object' && item !== null) {
      return this.insertItem(index ?? this.getItems().length, item);
    }
    return this.insertItem(item, index, 0);
  }

  insertItem(index: number, item: IPdfListItemInput): this;
  insertItem(text: string, index?: number, level?: number): this;
  insertItem(index: number, text: string, level?: number): this;
  insertItem(
    textOrIndex: string | number,
    indexOrTextOrItem?: number | string | IPdfListItemInput,
    levelArg = 0
  ): this {
    const el = this._readListEl();
    const items = [...(el.items ?? [])];
    const levels = Array.from({ length: items.length }, (_, i) =>
      Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
    );
    const itemIds = this._getListItemIds(el);
    const itemStyles = this._getListItemStyles(el);

    let insertIdx: number;
    let itemText: string;
    let resolvedLevel = levelArg;
    let newItemId = `li-${generateRandomId(6)}`;
    let newItemStyle: Partial<IPdfTextStyle> | undefined;

    if (typeof textOrIndex === 'number') {
      insertIdx = Math.max(0, Math.min(items.length, Math.floor(textOrIndex)));
      if (
        indexOrTextOrItem &&
        typeof indexOrTextOrItem === 'object' &&
        'text' in indexOrTextOrItem
      ) {
        itemText = indexOrTextOrItem.text;
        if (indexOrTextOrItem.level !== undefined) {
          resolvedLevel = indexOrTextOrItem.level;
        }
        if (indexOrTextOrItem.id) {
          newItemId = indexOrTextOrItem.id;
        }
        if (indexOrTextOrItem.textStyle) {
          newItemStyle = normalizeFacadeTextStylePatch(indexOrTextOrItem.textStyle);
        }
      } else {
        itemText = String(indexOrTextOrItem ?? '');
      }
    } else {
      itemText = textOrIndex;
      insertIdx =
        typeof indexOrTextOrItem === 'number'
          ? Math.max(0, Math.min(items.length, Math.floor(indexOrTextOrItem)))
          : items.length;
    }

    const clampedLevel = Math.max(0, Math.min(8, Math.floor(resolvedLevel)));
    items.splice(insertIdx, 0, itemText);
    levels.splice(insertIdx, 0, clampedLevel);
    itemIds.splice(insertIdx, 0, newItemId);
    itemStyles.splice(insertIdx, 0, newItemStyle);

    return this.update({
      items,
      itemLevels: levels,
      metadata: {
        ...(el.metadata ?? {}),
        listItemIds: itemIds,
        ...(itemStyles.some(Boolean) ? { listItemStyles: itemStyles } : {}),
      },
    } as Partial<IPdfListElement>);
  }

  getItemLevel(indexOrId: number | string): number {
    const el = this._readListEl();
    const idx = this._resolveListItemIndex(el, indexOrId);
    if (idx < 0) return 0;
    return Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[idx] ?? 0)));
  }

  changeItemLevel(itemIdOrIndex: string | number, level: number): this {
    const el = this._readListEl();
    const items = el.items ?? [];
    const idx = this._resolveListItemIndex(el, itemIdOrIndex);
    if (idx < 0 || idx >= items.length) {
      if (typeof itemIdOrIndex === 'string') {
        throw new Error(`[UniverPdfs] List item "${itemIdOrIndex}" not found.`);
      }
      return this;
    }
    const levels = Array.from({ length: items.length }, (_, i) =>
      Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
    );

    if (typeof itemIdOrIndex === 'string') {
      if (!Number.isInteger(level) || level < 0 || level > 8) {
        throw new RangeError('[UniverPdfs] List item level must be an integer between 0 and 8.');
      }
      const maxAllowed = idx === 0 ? 0 : levels[idx - 1] + 1;
      if (level > maxAllowed) {
        throw new RangeError(
          `[UniverPdfs] Cannot indent list item "${itemIdOrIndex}" to level ${level} without a parent item (max allowed: ${maxAllowed}).`
        );
      }
      levels[idx] = level;
    } else {
      levels[idx] = Math.max(0, Math.min(8, Math.floor(level)));
    }
    return this.update({ itemLevels: levels } as Partial<IPdfListElement>);
  }

  setItemText(itemIdOrIndex: string | number, text: string): this {
    const el = this._readListEl();
    const items = [...(el.items ?? [])];
    const idx = this._resolveListItemIndex(el, itemIdOrIndex);
    if (idx >= 0 && idx < items.length) {
      items[idx] = text;
      return this.update({ items } as Partial<IPdfListElement>);
    }
    if (typeof itemIdOrIndex === 'string') {
      throw new Error(`[UniverPdfs] List item "${itemIdOrIndex}" not found.`);
    }
    return this;
  }

  removeItem(itemIdOrIndex: string | number): this {
    const el = this._readListEl();
    const next = [...(el.items ?? [])];
    const idx = this._resolveListItemIndex(el, itemIdOrIndex);
    if (idx >= 0 && idx < next.length) {
      const levels = Array.from({ length: next.length }, (_, i) =>
        Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
      );
      const itemIds = this._getListItemIds(el);
      const itemStyles = this._getListItemStyles(el);
      next.splice(idx, 1);
      levels.splice(idx, 1);
      itemIds.splice(idx, 1);
      itemStyles.splice(idx, 1);
      return this.update({
        items: next,
        itemLevels: levels,
        metadata: {
          ...(el.metadata ?? {}),
          listItemIds: itemIds,
          ...(itemStyles.some(Boolean) ? { listItemStyles: itemStyles } : {}),
        },
      } as Partial<IPdfListElement>);
    }
    if (typeof itemIdOrIndex === 'string') {
      throw new Error(`[UniverPdfs] List item "${itemIdOrIndex}" not found.`);
    }
    return this;
  }

  getStartNumber(): number {
    return Math.max(1, Math.floor(this._readListEl().startNumber ?? 1));
  }

  setStartNumber(startNumber: number): this {
    if (!Number.isFinite(startNumber) || startNumber < 1) {
      throw new RangeError('[UniverPdfs] List "startNumber" must be a positive integer.');
    }
    const el = this._readListEl();
    if (el.metadata?.listKind === 'unordered' && el.listType !== 'ordered') {
      throw new Error('[UniverPdfs] Unordered lists do not support setStartNumber().');
    }
    return this.update({
      startNumber: Math.max(1, Math.floor(startNumber)),
    } as Partial<IPdfListElement>);
  }

  getKind(): PdfListKind {
    const el = this._readListEl();
    if (el.listType === 'ordered') return PdfListKind.ORDERED;
    if (el.listType === 'check') return PdfListKind.CHECK;
    if (el.metadata?.listKind === 'unordered' || el.presetId?.startsWith('unordered-')) {
      return PdfListKind.UNORDERED;
    }
    return PdfListKind.BULLET;
  }

  setKind(kind: PdfListKind | 'bullet' | 'ordered' | 'check' | 'unordered'): this {
    const el = this._readListEl();
    const mappedType: 'bullet' | 'ordered' | 'check' =
      kind === 'ordered' ? 'ordered' : kind === 'check' ? 'check' : 'bullet';
    return this.update({
      listType: mappedType,
      metadata: {
        ...(el.metadata ?? {}),
        listKind: kind,
      },
    } as Partial<IPdfListElement>);
  }

  getPresetId(): PdfListPresetId | undefined {
    const el = this._readListEl();
    return el.listPreset ?? el.presetId;
  }

  getPreset(): PdfListPresetId {
    const el = this._readListEl();
    if (el.listPreset) return el.listPreset;
    if (el.presetId) return el.presetId;
    if (el.listType === 'ordered') return PdfListPresetId.ORDERED_DECIMAL_DOT;
    if (el.listType === 'check') return PdfListPresetId.UNORDERED_CHECK;
    return PdfListPresetId.UNORDERED_DISC;
  }

  setPreset(presetId: PdfListPresetId): this {
    const el = this._readListEl();
    const isOrdered = isPdfListPresetOrdered(presetId);
    const impliedType: 'bullet' | 'ordered' | 'check' = isOrdered
      ? 'ordered'
      : presetId === 'checklist'
        ? 'check'
        : 'bullet';
    const nextListKind = isOrdered
      ? 'ordered'
      : presetId.startsWith('unordered-')
        ? 'unordered'
        : impliedType;

    return this.update({
      presetId,
      listPreset: presetId,
      listType: impliedType,
      metadata: {
        ...(el.metadata ?? {}),
        listKind: nextListKind,
      },
    } as Partial<IPdfListElement>);
  }
}

/**
 * Object-oriented facade for an individual cell `(rowIndex, colIndex)` inside an `FPdfTable`.
 */
export class FPdfTableCell {
  constructor(
    private readonly _table: FPdfTable,
    private readonly _rowIndex: number,
    private readonly _colIndex: number
  ) {}

  getTable(): FPdfTable {
    return this._table;
  }

  getRowIndex(): number {
    return this._rowIndex;
  }

  getColIndex(): number {
    return this._colIndex;
  }

  getValue(): unknown {
    const rows = this._table.getRows();
    return rows[this._rowIndex]?.[this._colIndex];
  }

  getText(): string {
    const cols = this._table.getColumns();
    const col = cols[this._colIndex];
    const raw = this.getValue();
    return col ? formatPdfTableCell(raw, col) : String(raw ?? '');
  }

  setValue(value: unknown): this {
    const rows = this._table.getRows().map((r) => [...r]);
    const colCount = Math.max(1, this._table.getColumnCount());
    while (rows.length <= this._rowIndex) {
      rows.push(new Array(colCount).fill(''));
    }
    while (rows[this._rowIndex].length <= this._colIndex) {
      rows[this._rowIndex].push('');
    }
    rows[this._rowIndex][this._colIndex] = value;
    this._table.update({ rows } as Partial<IPdfTableElement>);
    return this;
  }

  setText(text: string): this {
    return this.setValue(text);
  }

  getStyle(): IPdfTableCellStyle {
    const key = `${this._rowIndex}:${this._colIndex}`;
    const raw = this._table.getData() as IPdfTableElement;
    return Tools.deepClone(raw.cellStyles?.[key] ?? {});
  }

  setStyle(style: Partial<IPdfTableCellStyle>): this {
    const key = `${this._rowIndex}:${this._colIndex}`;
    const raw = this._table.getData() as IPdfTableElement;
    const prevCellStyles = raw.cellStyles ?? {};
    const prev = prevCellStyles[key] ?? {};

    const normalizedStyle: IPdfTableCellStyle = {
      ...prev,
      ...style,
    };

    // Map `fill: { color, opacity? } | string | null` <-> `backgroundColor`
    if ('fill' in style) {
      if (style.fill === null) {
        delete normalizedStyle.backgroundColor;
        normalizedStyle.fill = null;
      } else if (typeof style.fill === 'string') {
        normalizedStyle.backgroundColor = style.fill;
        normalizedStyle.fill = { color: style.fill };
      } else if (style.fill && typeof style.fill === 'object') {
        normalizedStyle.backgroundColor = applyHexColorOpacity(style.fill.color, style.fill.opacity);
        normalizedStyle.fill = { ...style.fill };
      }
    } else if (style.backgroundColor !== undefined) {
      normalizedStyle.fill = { color: style.backgroundColor };
    }

    // Map `fontColor` <-> `color`
    if (style.fontColor !== undefined) {
      normalizedStyle.color = style.fontColor;
      normalizedStyle.fontColor = style.fontColor;
    } else if (style.color !== undefined) {
      normalizedStyle.fontColor = style.color;
    }

    // Map `bold` <-> `fontWeight`
    if (style.bold !== undefined) {
      normalizedStyle.fontWeight = style.bold ? 'bold' : 'normal';
    } else if (style.fontWeight !== undefined) {
      normalizedStyle.bold = style.fontWeight === 'bold';
    }

    // Map `horizontalAlignment` (HorizontalAlign enum or string) <-> `textAlign`
    if (style.horizontalAlignment !== undefined) {
      const mappedAlign = resolveHorizontalAlignmentToTextAlign(style.horizontalAlignment);
      if (mappedAlign) {
        normalizedStyle.textAlign = mappedAlign;
      }
      normalizedStyle.horizontalAlignment = style.horizontalAlignment;
    } else if (style.textAlign !== undefined) {
      normalizedStyle.horizontalAlignment = style.textAlign;
    }

    // Map `borders: { top?, right?, bottom?, left? }` <-> `borderWidths`, `borderColor`, `borderWidth`, `borderStyle`
    if (style.borders !== undefined) {
      const b: IPdfTableBorders = style.borders;
      normalizedStyle.borders = Tools.deepClone(b);
      const nextWidths: Partial<IPdfTableBorderWidths> = {
        ...(normalizedStyle.borderWidths ?? {}),
      };
      let pickedColor: string | undefined;
      let pickedWidth: number | undefined;
      let pickedStyle: PdfTableBorderStyle | undefined;
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const spec = b[side];
        if (spec === null) {
          nextWidths[side] = 0;
        } else if (spec && typeof spec === 'object') {
          if (spec.width !== undefined) {
            nextWidths[side] = spec.width;
            pickedWidth = pickedWidth ?? spec.width;
          }
          if (spec.color !== undefined) {
            pickedColor = pickedColor ?? spec.color;
          }
          if (spec.style !== undefined) {
            pickedStyle = pickedStyle ?? spec.style;
          }
        }
      }
      normalizedStyle.borderWidths = nextWidths;
      if (pickedColor !== undefined && style.borderColor === undefined) {
        normalizedStyle.borderColor = pickedColor;
      }
      if (pickedWidth !== undefined && style.borderWidth === undefined) {
        normalizedStyle.borderWidth = pickedWidth;
      }
      if (pickedStyle !== undefined && style.borderStyle === undefined) {
        normalizedStyle.borderStyle = pickedStyle;
      }
    }

    if (style.padding !== undefined) {
      normalizedStyle.padding =
        typeof style.padding === 'object' && style.padding !== null
          ? ({ ...style.padding } as IPdfTablePadding)
          : style.padding;
    }

    const nextMeta =
      style.verticalAlign !== undefined
        ? {
            ...(raw.metadata ?? {}),
            cellVerticalAligns: {
              ...((raw.metadata?.cellVerticalAligns ?? {}) as Record<string, string>),
              [key]: style.verticalAlign,
            },
          }
        : raw.metadata;

    this._table.update({
      cellStyles: {
        ...prevCellStyles,
        [key]: normalizedStyle,
      },
      ...(nextMeta ? { metadata: nextMeta } : {}),
    } as Partial<IPdfTableElement>);
    return this;
  }

  getVerticalAlign(): PdfTableCellVerticalAlign {
    const key = `${this._rowIndex}:${this._colIndex}`;
    const raw = this._table.getData() as IPdfTableElement;
    if (raw.cellStyles?.[key]?.verticalAlign) {
      return raw.cellStyles[key].verticalAlign as PdfTableCellVerticalAlign;
    }
    const cellAligns = (raw.metadata?.cellVerticalAligns ?? {}) as Record<
      string,
      PdfTableCellVerticalAlign
    >;
    if (cellAligns[key]) return cellAligns[key];
    const col = this._table.getColumns()[this._colIndex];
    return col?.verticalAlign ?? PdfTableCellVerticalAlign.MIDDLE;
  }

  setVerticalAlign(align: PdfTableCellVerticalAlign): this {
    const key = `${this._rowIndex}:${this._colIndex}`;
    const raw = this._table.getData() as IPdfTableElement;
    const prevAligns = (raw.metadata?.cellVerticalAligns ?? {}) as Record<string, string>;
    const prevCellStyles = raw.cellStyles ?? {};
    this._table.update({
      cellStyles: {
        ...prevCellStyles,
        [key]: {
          ...(prevCellStyles[key] ?? {}),
          verticalAlign: align,
        },
      },
      metadata: {
        ...(raw.metadata ?? {}),
        cellVerticalAligns: {
          ...prevAligns,
          [key]: align,
        },
      },
    } as Partial<IPdfTableElement>);
    return this;
  }
}

export interface IPdfTableFacadeStyle {
  showHead: boolean;
  borderColor?: string;
  borderWidth?: number;
  borderStyle?: PdfTableBorderStyle;
  borderWidths?: IPdfTableBorderWidths;
  zebraStripeColor?: string;
  headerStyle?: IPdfTextStyle;
  bodyStyle?: IPdfTextStyle;
}

/**
 * Object-oriented facade for `PdfElementType.TABLE` structured tables.
 */
export class FPdfTable extends FPdfPageElement {
  private _readTableEl(): IPdfTableElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.TABLE) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not a TABLE element.`);
    }
    return el;
  }

  getRowCount(): number {
    return (this._readTableEl().rows ?? []).length;
  }

  getColumnCount(): number {
    return (this._readTableEl().columns ?? []).length;
  }

  getColumns(): IPdfTableColumn[] {
    return Tools.deepClone(this._readTableEl().columns ?? []);
  }

  getRows(): unknown[][] {
    return Tools.deepClone(this._readTableEl().rows ?? []);
  }

  getCell(rowIndex: number, colIndex: number): FPdfTableCell {
    const rCount = this.getRowCount();
    const cCount = this.getColumnCount();
    if (
      !Number.isInteger(rowIndex) ||
      !Number.isInteger(colIndex) ||
      rowIndex < 0 ||
      rowIndex >= rCount ||
      colIndex < 0 ||
      colIndex >= cCount
    ) {
      throw new RangeError(
        `[UniverPdfs] Table cell (${String(rowIndex)}, ${String(colIndex)}) is out of bounds for ${rCount}x${cCount} table.`
      );
    }
    return new FPdfTableCell(this, rowIndex, colIndex);
  }

  addRow(cells?: unknown[], index?: number): this {
    const colCount = Math.max(1, this.getColumnCount());
    const normalized = Array.from({ length: colCount }, (_, idx) => cells?.[idx] ?? '');
    const nextRows = this.getRows();
    if (index === undefined) {
      nextRows.push(normalized);
    } else {
      nextRows.splice(Math.max(0, Math.min(nextRows.length, Math.floor(index))), 0, normalized);
    }
    const cur = this._readTableEl();
    const headH = cur.showHead === false ? 0 : (cur.headerHeight ?? 26);
    const nextH = headH + nextRows.length * (cur.rowHeight ?? 24);
    return this.update({
      rows: nextRows,
      transform: {
        ...cur.transform,
        height: Math.max(cur.transform.height, nextH),
      },
    } as Partial<IPdfTableElement>);
  }

  removeRow(rowIndex: number): this {
    const nextRows = this.getRows();
    if (rowIndex >= 0 && rowIndex < nextRows.length) {
      nextRows.splice(rowIndex, 1);
      this.update({ rows: nextRows } as Partial<IPdfTableElement>);
    }
    return this;
  }

  addColumn(column: Partial<IPdfTableColumn> & { header: string }, index?: number): this {
    const cols = this.getColumns();
    const built: IPdfTableColumn = {
      id: column.id || `col-${generateRandomId(5)}`,
      header: column.header,
      field: column.field || `col_${cols.length + 1}`,
      widthRatio: column.widthRatio ?? 1,
      align: column.align,
      verticalAlign: column.verticalAlign,
      format: column.format,
      currencySymbol: column.currencySymbol,
      decimals: column.decimals,
      summaryType: column.summaryType,
    };
    const insertIdx =
      index === undefined ? cols.length : Math.max(0, Math.min(cols.length, Math.floor(index)));
    cols.splice(insertIdx, 0, built);
    const rows = this.getRows().map((r) => {
      const copy = [...r];
      copy.splice(insertIdx, 0, '');
      return copy;
    });
    return this.update({ columns: cols, rows } as Partial<IPdfTableElement>);
  }

  removeColumn(colIndex: number): this {
    const cols = this.getColumns();
    if (colIndex < 0 || colIndex >= cols.length || cols.length <= 1) return this;
    cols.splice(colIndex, 1);
    const rows = this.getRows().map((r) => r.filter((_, i) => i !== colIndex));
    return this.update({ columns: cols, rows } as Partial<IPdfTableElement>);
  }

  resize(rowCount: number, colCount: number): this {
    if (
      !Number.isSafeInteger(rowCount) ||
      rowCount < 1 ||
      !Number.isSafeInteger(colCount) ||
      colCount < 1 ||
      rowCount * colCount > 10_000
    ) {
      throw new RangeError(
        `[UniverPdfs] Invalid table resize (${String(rowCount)} x ${String(colCount)}); counts must be positive safe integers with <= 10,000 cells.`
      );
    }
    const targetRows = Math.floor(rowCount);
    const targetCols = Math.floor(colCount);
    const cur = this._readTableEl();
    const isUnifiedGrid = cur.metadata?.isUnifiedGridTable === true;

    const cols = this.getColumns();
    while (cols.length < targetCols) {
      const idx = cols.length + 1;
      cols.push({
        id: `col-${generateRandomId(5)}`,
        header: isUnifiedGrid ? '' : `Column ${idx}`,
        field: `col_${idx}`,
        widthRatio: 1,
      });
    }
    if (cols.length > targetCols) {
      cols.length = targetCols;
    }

    const prevRows = this.getRows();
    const nextRows: string[][] = Array.from({ length: targetRows }, (_, rIdx) =>
      Array.from({ length: targetCols }, (__, cIdx) => String(prevRows[rIdx]?.[cIdx] ?? ''))
    );

    const headH = cur.showHead === false ? 0 : (cur.headerHeight ?? 26);
    const nextH = headH + targetRows * (cur.rowHeight ?? 24);
    return this.update({
      columns: cols,
      rows: nextRows,
      transform: {
        ...cur.transform,
        height: Math.max(24, nextH),
      },
    } as Partial<IPdfTableElement>);
  }

  getTheme(): Readonly<IPdfTableTheme> & string {
    const cur = this._readTableEl();
    const meta = cur.metadata ?? {};
    if (meta.themeMode === 'string' && typeof meta.themePresetId === 'string') {
      return meta.themePresetId as unknown as Readonly<IPdfTableTheme> & string;
    }
    const storedObj = meta.tableTheme as IPdfTableTheme | undefined;
    if (storedObj || cur.themeId !== undefined || cur.themeOptions !== undefined || meta.isUnifiedGridTable === true) {
      const defaultOpts: Required<IPdfTableThemeOptions> = {
        firstRow: false,
        lastRow: false,
        firstColumn: false,
        lastColumn: false,
        bandedRows: false,
        bandedColumns: false,
      };
      return Tools.deepClone({
        styleId:
          cur.themeId !== undefined
            ? cur.themeId
            : (storedObj?.styleId ?? ((meta.themePresetId as string | undefined) ?? null)),
        options: {
          ...defaultOpts,
          ...(storedObj?.options ?? {}),
          ...(cur.themeOptions ?? {}),
        },
      }) as unknown as Readonly<IPdfTableTheme> & string;
    }
    return ((cur.themeId ?? (meta.themePresetId as string | undefined)) as unknown) as Readonly<IPdfTableTheme> & string;
  }

  getThemeObject(): Readonly<IPdfTableTheme> {
    const cur = this._readTableEl();
    const meta = cur.metadata ?? {};
    const storedObj = meta.tableTheme as IPdfTableTheme | undefined;
    return Tools.deepClone({
      styleId:
        cur.themeId !== undefined
          ? cur.themeId
          : (storedObj?.styleId ?? ((meta.themePresetId as string | undefined) ?? null)),
      options: {
        firstRow: false,
        lastRow: false,
        firstColumn: false,
        lastColumn: false,
        bandedRows: false,
        bandedColumns: false,
        ...(storedObj?.options ?? {}),
        ...(cur.themeOptions ?? {}),
      },
    });
  }

  setTheme(themeOrPresetOrId: IPdfTableTheme | string | IPdfTableThemePreset): this {
    if (
      themeOrPresetOrId &&
      typeof themeOrPresetOrId === 'object' &&
      'styleId' in themeOrPresetOrId
    ) {
      const themeObj = themeOrPresetOrId as IPdfTableTheme;
      const cur = this._readTableEl();
      const styleId = themeObj.styleId;
      const preset = styleId ? resolvePdfTableThemePreset(styleId) : undefined;
      if (styleId && !preset) {
        throw new Error(`[UniverPdfs] Unknown PDF table theme preset "${styleId}".`);
      }

      const resolvedOptions: Required<IPdfTableThemeOptions> = {
        firstRow: themeObj.options?.firstRow ?? false,
        lastRow: themeObj.options?.lastRow ?? false,
        firstColumn: themeObj.options?.firstColumn ?? false,
        lastColumn: themeObj.options?.lastColumn ?? false,
        bandedRows: themeObj.options?.bandedRows ?? Boolean(preset?.zebraStripeColor),
        bandedColumns: themeObj.options?.bandedColumns ?? false,
      };
      const normalizedTheme: IPdfTableTheme = {
        styleId: styleId ?? null,
        options: resolvedOptions,
      };

      const stripeCol = resolvedOptions.bandedRows
        ? (preset?.zebraStripeColor ?? '#F8FAFC')
        : undefined;

      return this.update({
        themeId: styleId ?? null,
        themeOptions: resolvedOptions,
        ...(preset
          ? {
              borderColor: preset.borderColor,
              borderWidth: preset.borderWidth,
              borderWidths: preset.borderWidths,
              zebraStripeColor: stripeCol,
              stripedColor: stripeCol,
              headerStyle: {
                ...(cur.headerStyle ?? {}),
                backgroundColor: preset.headerBackgroundColor,
                color: preset.headerTextColor,
                fontWeight: 'bold',
              },
              bodyStyle: {
                ...(cur.bodyStyle ?? {}),
                backgroundColor: preset.bodyBackgroundColor ?? '#FFFFFF',
                color: preset.bodyTextColor,
              },
            }
          : {
              zebraStripeColor: undefined,
              stripedColor: undefined,
            }),
        metadata: {
          ...(cur.metadata ?? {}),
          themePresetId: styleId ?? undefined,
          themeMode: 'object',
          tableTheme: normalizedTheme,
          ...(preset ? { tableThemePreset: Tools.deepClone(preset) } : {}),
        },
      } as Partial<IPdfTableElement>);
    }

    return this.applyThemePreset(themeOrPresetOrId as string | IPdfTableThemePreset);
  }

  getStyle(): IPdfTableFacadeStyle {
    const cur = this._readTableEl();
    return Tools.deepClone({
      showHead: cur.showHead !== false,
      borderColor: cur.borderColor,
      borderWidth: cur.borderWidth,
      borderStyle: cur.borderStyle,
      borderWidths: cur.borderWidths,
      zebraStripeColor: cur.zebraStripeColor ?? cur.stripedColor,
      headerStyle: cur.headerStyle,
      bodyStyle: cur.bodyStyle,
    });
  }

  setStyle(style: Partial<IPdfTableFacadeStyle>): this {
    const cur = this._readTableEl();
    return this.update({
      ...(style.showHead !== undefined ? { showHead: style.showHead } : {}),
      ...(style.borderColor !== undefined ? { borderColor: style.borderColor } : {}),
      ...(style.borderWidth !== undefined ? { borderWidth: style.borderWidth } : {}),
      ...(style.borderStyle !== undefined ? { borderStyle: style.borderStyle } : {}),
      ...(style.borderWidths !== undefined ? { borderWidths: style.borderWidths } : {}),
      ...(style.zebraStripeColor !== undefined
        ? { zebraStripeColor: style.zebraStripeColor, stripedColor: style.zebraStripeColor }
        : {}),
      ...(style.headerStyle !== undefined
        ? { headerStyle: { ...(cur.headerStyle ?? {}), ...style.headerStyle } }
        : {}),
      ...(style.bodyStyle !== undefined
        ? { bodyStyle: { ...(cur.bodyStyle ?? {}), ...style.bodyStyle } }
        : {}),
    } as Partial<IPdfTableElement>);
  }

  getMerges(): IPdfTableMerge[] {
    return Tools.deepClone(this._readTableEl().merges ?? []);
  }

  mergeCells(row: number, col: number, rowSpan: number, colSpan: number): this {
    const cur = this._readTableEl();
    const r = Math.max(0, Math.floor(row));
    const c = Math.max(0, Math.floor(col));
    const rs = Math.max(1, Math.floor(rowSpan));
    const cs = Math.max(1, Math.floor(colSpan));
    if (rs <= 1 && cs <= 1) return this;
    const filtered = (cur.merges ?? []).filter((m) => !(m.row === r && m.col === c));
    filtered.push({ row: r, col: c, rowSpan: rs, colSpan: cs });
    return this.update({ merges: filtered } as Partial<IPdfTableElement>);
  }

  applyThemePreset(presetOrId: string | IPdfTableThemePreset): this {
    const preset: IPdfTableThemePreset | undefined =
      typeof presetOrId === 'string'
        ? (resolvePdfTableThemePreset(presetOrId) ??
          PDF_TABLE_THEME_PRESETS.find((p) => p.id === presetOrId))
        : presetOrId;
    if (!preset) {
      throw new Error(`[UniverPdfs] Unknown PDF table theme preset "${String(presetOrId)}".`);
    }
    const cur = this._readTableEl();
    return this.update({
      themeId: preset.id,
      borderColor: preset.borderColor,
      borderWidth: preset.borderWidth,
      borderWidths: preset.borderWidths,
      zebraStripeColor: preset.zebraStripeColor,
      stripedColor: preset.zebraStripeColor,
      headerStyle: {
        ...(cur.headerStyle ?? {}),
        backgroundColor: preset.headerBackgroundColor,
        color: preset.headerTextColor,
        fontWeight: 'bold',
      },
      bodyStyle: {
        ...(cur.bodyStyle ?? {}),
        backgroundColor: preset.bodyBackgroundColor,
        color: preset.bodyTextColor,
      },
      metadata: {
        ...(cur.metadata ?? {}),
        themePresetId: preset.id,
        themeMode: 'string',
        tableThemePreset: Tools.deepClone(preset),
      },
    } as Partial<IPdfTableElement>);
  }

  setAvoidOrphanHeader(avoidOrphanHeader: boolean): this {
    return this.update({ avoidOrphanHeader } as Partial<IPdfTableElement>);
  }
}

/**
 * Detached image descriptor produced by `FPdfImageBuilder.build()`.
 * Does not mutate the page until passed to `page.insertImage(info, index?)` or `info.insert(index?)`.
 */
export interface IPdfImageBuilderInfo {
  readonly __isPdfImageBuilderInfo: true;
  source: string;
  src: string;
  resourceId?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  angle: number;
  rotation: number;
  fit: 'contain' | 'cover' | 'fill';
  objectPosition: string;
  crop?: IPdfImageCrop;
  opacity: number;
  altText?: string;
  name?: string;
  getSource(): string;
  getSrc(): string;
  getFit(): 'contain' | 'cover' | 'fill';
  getObjectPosition(): string;
  getOpacity(): number;
  getCrop(): IPdfImageCrop | undefined;
  insert(index?: number): FPdfImage;
}

/**
 * Object-oriented facade for `PdfElementType.IMAGE` elements.
 */
export class FPdfImage extends FPdfPageElement {
  private _readImageEl(): IPdfImageElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.IMAGE) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not an IMAGE element.`);
    }
    return el;
  }

  getSrc(): string {
    return this._readImageEl().src ?? '';
  }

  setSrc(src: string): this {
    return this.update({ src } as Partial<IPdfImageElement>);
  }

  getSource(): string {
    const el = this._readImageEl();
    return el.src || el.resourceId || '';
  }

  setSource(srcOrBytes: string | Uint8Array, mimeType?: 'image/png' | 'image/jpeg'): this {
    if (typeof srcOrBytes === 'string') {
      return this.update({ src: srcOrBytes } as Partial<IPdfImageElement>);
    }
    const detectedMime =
      mimeType ??
      (srcOrBytes.length >= 4 && srcOrBytes[0] === 0x89 && srcOrBytes[1] === 0x50
        ? 'image/png'
        : 'image/jpeg');
    return this.update({
      src: `data:${detectedMime};base64,${encodeUint8ToBase64(srcOrBytes)}`,
    } as Partial<IPdfImageElement>);
  }

  getImageSourceType(): PdfImageSourceType {
    const el = this._readImageEl();
    if (el.src?.startsWith('data:')) return PdfImageSourceType.DATA_URI;
    if (el.src) return PdfImageSourceType.URL;
    if (el.resourceId) return PdfImageSourceType.RESOURCE;
    return PdfImageSourceType.EMPTY;
  }

  getOpacity(): number {
    return this._readImageEl().opacity ?? 1;
  }

  getCrop(): IPdfImageCrop | undefined {
    const crop = this._readImageEl().crop;
    return crop ? Tools.deepClone(crop) : undefined;
  }

  setCrop(crop: IPdfImageCrop | undefined): this {
    return this.update({
      crop: crop ? normalizeImageCrop(crop) : undefined,
    } as Partial<IPdfImageElement>);
  }

  getFit(): 'contain' | 'cover' | 'fill' {
    return this._readImageEl().fit ?? 'contain';
  }

  setFit(fit: 'contain' | 'cover' | 'fill'): this {
    return this.update({ fit } as Partial<IPdfImageElement>);
  }

  getObjectPosition(): string {
    return this._readImageEl().objectPosition ?? 'center';
  }

  setObjectPosition(objectPosition: string): this {
    return this.update({ objectPosition } as Partial<IPdfImageElement>);
  }

  getAltText(): string | undefined {
    return this._readImageEl().altText;
  }

  setAltText(altText: string): this {
    return this.update({ altText } as Partial<IPdfImageElement>);
  }

  toBuilder(): FPdfImageBuilder {
    return new FPdfImageBuilder(
      this._pdfModel,
      this._commandService,
      this._pageId,
      this._readImageEl()
    );
  }
}

/**
 * Fluent builder for configuring a detached `IPdfImageBuilderInfo` (via `build()`)
 * or inserting an `FPdfImage` directly onto an `FPdfPage` (via `insert()` or `page.insertImage(builder.build())`).
 */
export class FPdfImageBuilder {
  private _src = '';
  private _resourceId?: string;
  private _left = 48;
  private _top = 48;
  private _width = 180;
  private _height = 120;
  private _fit: 'contain' | 'cover' | 'fill' = 'contain';
  private _objectPosition = 'center';
  private _crop?: IPdfImageCrop;
  private _angle = 0;
  private _opacity = 1;
  private _altText?: string;
  private _name?: string;

  constructor(
    private readonly _pdfModel: PdfUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _pageId: string,
    existing?: string | FPdfImage | IPdfImageElement | Partial<IPdfImageBuilderInfo>
  ) {
    if (existing !== undefined) {
      if (typeof existing === 'string') {
        const found = this._pdfModel.getElementsByPage(this._pageId)[existing];
        if (!found || found.type !== PdfElementType.IMAGE) {
          throw new Error(
            `[UniverPdfs] Image element "${existing}" was not found on page "${this._pageId}".`
          );
        }
        const raw = found as IPdfImageElement;
        this._src = raw.src ?? '';
        this._resourceId = raw.resourceId;
        this._left = raw.transform.left;
        this._top = raw.transform.top;
        this._width = raw.transform.width;
        this._height = raw.transform.height;
        this._angle = raw.transform.rotation ?? raw.transform.angle ?? 0;
        this._fit = raw.fit ?? 'contain';
        this._objectPosition = raw.objectPosition ?? 'center';
        this._crop = raw.crop ? Tools.deepClone(raw.crop) : undefined;
        this._opacity = raw.opacity ?? 1;
        this._altText = raw.altText;
        this._name = raw.name;
      } else if (existing instanceof FPdfImage) {
        const raw = existing.getData() as IPdfImageElement;
        this._src = raw.src ?? '';
        this._resourceId = raw.resourceId;
        this._left = raw.transform.left;
        this._top = raw.transform.top;
        this._width = raw.transform.width;
        this._height = raw.transform.height;
        this._angle = raw.transform.angle ?? 0;
        this._fit = raw.fit ?? 'contain';
        this._objectPosition = raw.objectPosition ?? 'center';
        this._crop = raw.crop ? Tools.deepClone(raw.crop) : undefined;
        this._opacity = raw.opacity ?? 1;
        this._altText = raw.altText;
        this._name = raw.name;
      } else if ('transform' in existing && existing.transform) {
        const raw = existing as IPdfImageElement;
        this._src = raw.src ?? '';
        this._resourceId = raw.resourceId;
        this._left = raw.transform.left;
        this._top = raw.transform.top;
        this._width = raw.transform.width;
        this._height = raw.transform.height;
        this._angle = raw.transform.angle ?? 0;
        this._fit = raw.fit ?? 'contain';
        this._objectPosition = raw.objectPosition ?? 'center';
        this._crop = raw.crop ? Tools.deepClone(raw.crop) : undefined;
        this._opacity = raw.opacity ?? 1;
        this._altText = raw.altText;
        this._name = raw.name;
      } else {
        const info = existing as Partial<IPdfImageBuilderInfo>;
        this._src = info.source ?? info.src ?? '';
        this._resourceId = info.resourceId;
        if (info.left !== undefined) this._left = info.left;
        if (info.top !== undefined) this._top = info.top;
        if (info.width !== undefined) this._width = info.width;
        if (info.height !== undefined) this._height = info.height;
        if (info.rotation !== undefined || info.angle !== undefined) {
          this._angle = info.rotation ?? info.angle ?? 0;
        }
        if (info.fit) this._fit = info.fit;
        if (info.objectPosition) this._objectPosition = info.objectPosition;
        if (info.crop) this._crop = Tools.deepClone(info.crop);
        if (info.opacity !== undefined) this._opacity = info.opacity;
        if (info.altText !== undefined) this._altText = info.altText;
        if (info.name !== undefined) this._name = info.name;
      }
    }
  }

  setSource(srcOrBytes: string | Uint8Array, mimeType?: 'image/png' | 'image/jpeg'): this {
    if (typeof srcOrBytes === 'string') {
      this._src = srcOrBytes;
    } else {
      const detectedMime =
        mimeType ??
        (srcOrBytes.length >= 4 && srcOrBytes[0] === 0x89 && srcOrBytes[1] === 0x50
          ? 'image/png'
          : 'image/jpeg');
      this._src = `data:${detectedMime};base64,${encodeUint8ToBase64(srcOrBytes)}`;
    }
    return this;
  }

  setPosition(left: number, top: number): this {
    this._left = left;
    this._top = top;
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    return this.setPosition(left, top);
  }

  setSize(width: number, height: number): this {
    this._width = Math.max(1, width);
    this._height = Math.max(1, height);
    return this;
  }

  setFit(fit: 'contain' | 'cover' | 'fill'): this {
    this._fit = fit;
    return this;
  }

  setObjectPosition(objectPosition: string): this {
    this._objectPosition = objectPosition;
    return this;
  }

  setRotation(angle: number): this {
    this._angle = angle;
    return this;
  }

  setCrop(crop: IPdfImageCrop | undefined): this {
    this._crop = crop ? normalizeImageCrop(crop) : undefined;
    return this;
  }

  setOpacity(opacity: number): this {
    this._opacity = Math.max(0, Math.min(1, opacity));
    return this;
  }

  setAltText(altText: string): this {
    this._altText = altText;
    return this;
  }

  setName(name: string): this {
    this._name = name;
    return this;
  }

  /**
   * Builds a detached `IPdfImageBuilderInfo` descriptor without mutating the page.
   * Pass the returned object to `page.insertImage(info, index?)` (or call `info.insert(index?)`) to insert.
   */
  build(): IPdfImageBuilderInfo {
    const snapshotSrc = this._src;
    const snapshotResourceId = this._resourceId;
    const snapshotLeft = this._left;
    const snapshotTop = this._top;
    const snapshotWidth = this._width;
    const snapshotHeight = this._height;
    const snapshotAngle = this._angle;
    const snapshotFit = this._fit;
    const snapshotObjectPos = this._objectPosition;
    const snapshotCrop = this._crop ? Tools.deepClone(this._crop) : undefined;
    const snapshotOpacity = this._opacity;
    const snapshotAltText = this._altText;
    const snapshotName = this._name;

    return {
      __isPdfImageBuilderInfo: true,
      source: snapshotSrc,
      src: snapshotSrc,
      resourceId: snapshotResourceId,
      left: snapshotLeft,
      top: snapshotTop,
      width: snapshotWidth,
      height: snapshotHeight,
      angle: snapshotAngle,
      rotation: snapshotAngle,
      fit: snapshotFit,
      objectPosition: snapshotObjectPos,
      crop: snapshotCrop,
      opacity: snapshotOpacity,
      altText: snapshotAltText,
      name: snapshotName,
      getSource: () => snapshotSrc,
      getSrc: () => snapshotSrc,
      getFit: () => snapshotFit,
      getObjectPosition: () => snapshotObjectPos,
      getOpacity: () => snapshotOpacity,
      getCrop: () => (snapshotCrop ? Tools.deepClone(snapshotCrop) : undefined),
      insert: (index?: number) => this._insertFromInfo({
        source: snapshotSrc,
        src: snapshotSrc,
        resourceId: snapshotResourceId,
        left: snapshotLeft,
        top: snapshotTop,
        width: snapshotWidth,
        height: snapshotHeight,
        angle: snapshotAngle,
        rotation: snapshotAngle,
        fit: snapshotFit,
        objectPosition: snapshotObjectPos,
        crop: snapshotCrop,
        opacity: snapshotOpacity,
        altText: snapshotAltText,
        name: snapshotName,
      }, index),
    };
  }

  async buildAsync(): Promise<IPdfImageBuilderInfo> {
    return this.build();
  }

  private _insertFromInfo(
    info: Omit<
      IPdfImageBuilderInfo,
      | '__isPdfImageBuilderInfo'
      | 'getSource'
      | 'getSrc'
      | 'getFit'
      | 'getObjectPosition'
      | 'getOpacity'
      | 'getCrop'
      | 'insert'
    >,
    index?: number
  ): FPdfImage {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.IMAGE,
      index,
      element: {
        id,
        name: info.name,
        src: info.source || info.src,
        resourceId: info.resourceId,
        fit: info.fit,
        objectPosition: info.objectPosition,
        crop: info.crop ? Tools.deepClone(info.crop) : undefined,
        opacity: info.opacity,
        altText: info.altText,
        transform: {
          left: info.left,
          top: info.top,
          width: info.width,
          height: info.height,
          angle: info.rotation ?? info.angle ?? 0,
        },
      } as Partial<IPdfImageElement>,
    });
    return new FPdfImage(this._pdfModel, this._commandService, this._pageId, id);
  }

  /**
   * Materializes this builder directly onto the page as an `FPdfImage`.
   */
  insert(index?: number): FPdfImage {
    return this.build().insert(index);
  }
}

/**
 * Object-oriented facade for `PdfElementType.LINE` horizontal/vector dividers.
 */
export class FPdfDivider extends FPdfPageElement {
  private _readLineEl(): IPdfLineElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.LINE) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not a LINE divider element.`);
    }
    return el;
  }

  override getType(): PdfElementType {
    return PdfObjectType.DIVIDER as unknown as PdfElementType;
  }

  getStrokeColor(): string {
    return this._readLineEl().strokeColor ?? '#E3E5EA';
  }

  setStrokeColor(strokeColor: string): this {
    return this.update({ strokeColor } as Partial<IPdfLineElement>);
  }

  getStrokeWidth(): number {
    return this._readLineEl().strokeWidth ?? 1;
  }

  setStrokeWidth(strokeWidth: number): this {
    return this.update({ strokeWidth: Math.max(0.25, strokeWidth) } as Partial<IPdfLineElement>);
  }

  setDashArray(dashArray?: number[]): this {
    return this.update({ dashArray } as Partial<IPdfLineElement>);
  }

  setArrows(startArrow: boolean, endArrow: boolean): this {
    return this.update({ startArrow, endArrow } as Partial<IPdfLineElement>);
  }

  getStroke(): {
    color: string;
    width: number;
    dash?: number[];
    dashArray?: number[];
    opacity: number;
  } {
    const line = this._readLineEl();
    return {
      color: line.strokeColor ?? '#E3E5EA',
      width: line.strokeWidth ?? 1,
      ...(line.dashArray ? { dash: [...line.dashArray], dashArray: [...line.dashArray] } : {}),
      opacity: line.opacity ?? 1,
    };
  }

  setStroke(stroke: {
    color?: string;
    strokeColor?: string;
    width?: number;
    strokeWidth?: number;
    dash?: readonly number[];
    dashArray?: number[];
    opacity?: number;
  }): this {
    const nextColor = stroke.color ?? stroke.strokeColor;
    const nextWidth = stroke.width ?? stroke.strokeWidth;
    const nextDash =
      stroke.dashArray !== undefined
        ? stroke.dashArray
        : stroke.dash !== undefined
          ? [...stroke.dash]
          : undefined;
    return this.update({
      ...(nextColor !== undefined ? { strokeColor: nextColor } : {}),
      ...(nextWidth !== undefined ? { strokeWidth: Math.max(0.25, nextWidth) } : {}),
      ...(nextDash !== undefined ? { dashArray: nextDash } : {}),
      ...(stroke.opacity !== undefined
        ? { opacity: Math.max(0, Math.min(1, stroke.opacity)) }
        : {}),
    } as Partial<IPdfLineElement>);
  }
}

/**
 * Object-oriented facade for `PdfElementType.ANNOTATION` markup & review elements.
 */
export class FPdfAnnotation extends FPdfPageElement {
  private _readAnnotEl(): IPdfAnnotationElement {
    const el = this._readRaw();
    if (el.type !== PdfElementType.ANNOTATION) {
      throw new Error(`[UniverPdfs] Element "${this._elementId}" is not an ANNOTATION element.`);
    }
    return el;
  }

  getAnnotationType(): PdfAnnotationType {
    return this._readAnnotEl().annotationType;
  }

  setAnnotationType(annotationType: PdfAnnotationType): this {
    return this.update({ annotationType } as Partial<IPdfAnnotationElement>);
  }

  getComment(): string {
    return this._readAnnotEl().comment ?? '';
  }

  setComment(comment: string): this {
    return this.update({ comment } as Partial<IPdfAnnotationElement>);
  }

  getAuthor(): string {
    return this._readAnnotEl().author ?? '';
  }

  setAuthor(author: string): this {
    return this.update({ author } as Partial<IPdfAnnotationElement>);
  }

  getStatus(): PdfAnnotationStatus | undefined {
    return this._readAnnotEl().status;
  }

  setStatus(status: PdfAnnotationStatus): this {
    return this.update({ status } as Partial<IPdfAnnotationElement>);
  }

  setColor(color: string): this {
    return this.update({ color } as Partial<IPdfAnnotationElement>);
  }

  getStyle(): {
    color?: string;
    fill?: { color?: string };
    stroke?: { color?: string; width?: number };
    opacity?: number;
    annotationType: PdfAnnotationType;
  } {
    const annot = this._readAnnotEl();
    const metaFill = annot.metadata?.annotFill as { color?: string } | undefined;
    const metaStroke =
      (annot.metadata?.annotStroke as IPdfAnnotationInkStroke | undefined) ??
      annot.ink?.stroke ??
      (annot.metadata?.inkStroke as IPdfAnnotationInkStroke | undefined);
    const effColor = annot.color ?? metaFill?.color ?? metaStroke?.color;

    return {
      color: effColor,
      ...(effColor ? { fill: { color: metaFill?.color ?? effColor } } : metaFill ? { fill: { ...metaFill } } : {}),
      ...(metaStroke ? { stroke: { ...metaStroke } } : {}),
      opacity: annot.opacity,
      annotationType: annot.annotationType,
    };
  }

  setStyle(style: {
    color?: string;
    fill?: { color?: string };
    stroke?: { color?: string; width?: number };
    opacity?: number;
    annotationType?: PdfAnnotationType;
  }): this {
    if (
      style.opacity !== undefined &&
      (!Number.isFinite(style.opacity) || style.opacity < 0 || style.opacity > 1)
    ) {
      throw new RangeError('[UniverPdfs] Annotation "opacity" must be between 0 and 1.');
    }
    const annot = this._readAnnotEl();
    const resolvedColor = style.color ?? style.fill?.color ?? style.stroke?.color;
    const nextMeta =
      style.fill || style.stroke
        ? {
            ...(annot.metadata ?? {}),
            ...(style.fill ? { annotFill: { ...style.fill } } : {}),
            ...(style.stroke ? { annotStroke: { ...style.stroke }, inkStroke: { ...style.stroke } } : {}),
          }
        : undefined;

    return this.update({
      ...(resolvedColor !== undefined ? { color: resolvedColor } : {}),
      ...(style.opacity !== undefined ? { opacity: style.opacity } : {}),
      ...(style.annotationType !== undefined ? { annotationType: style.annotationType } : {}),
      ...(nextMeta ? { metadata: nextMeta } : {}),
    } as Partial<IPdfAnnotationElement>);
  }

  getMarkup(): {
    annotationType: PdfAnnotationType;
    bounds: { left: number; top: number; width: number; height: number; angle: number };
    color?: string;
    opacity?: number;
    quads?: readonly unknown[];
    comment: string;
    author: string;
  } {
    const annot = this._readAnnotEl();
    const quads = annot.markup?.quads ?? (annot.metadata?.markup as { quads?: readonly unknown[] } | undefined)?.quads;
    return {
      annotationType: annot.annotationType,
      bounds: this.getBounds(),
      color: annot.color ?? annot.markup?.color,
      opacity: annot.opacity ?? annot.markup?.opacity,
      ...(quads ? { quads: Tools.deepClone(quads) } : {}),
      comment: annot.comment ?? annot.contents ?? '',
      author: annot.author ?? '',
    };
  }

  getInk(): Array<Array<{ x: number; y: number }>> & {
    paths?: ReadonlyArray<ReadonlyArray<{ x: number; y: number }>>;
    stroke?: IPdfAnnotationInkStroke;
  } {
    const annot = this._readAnnotEl();
    const rawPaths = annot.ink?.paths ?? annot.metadata?.inkPaths;
    const clonedPaths: Array<Array<{ x: number; y: number }>> = Array.isArray(rawPaths)
      ? Tools.deepClone(rawPaths as Array<Array<{ x: number; y: number }>>)
      : [];
    const stroke =
      annot.ink?.stroke ?? (annot.metadata?.inkStroke as IPdfAnnotationInkStroke | undefined);
    Object.defineProperty(clonedPaths, 'paths', {
      value: clonedPaths,
      enumerable: false,
      configurable: true,
    });
    if (stroke) {
      Object.defineProperty(clonedPaths, 'stroke', {
        value: Tools.deepClone(stroke),
        enumerable: false,
        configurable: true,
      });
    }
    return clonedPaths;
  }

  getReplies(): IPdfAnnotationReply[] {
    return Tools.deepClone(this._readAnnotEl().replies ?? []);
  }

  addReply(author: string, content: string): IPdfAnnotationReply {
    const reply: IPdfAnnotationReply = {
      id: `rep-${generateRandomId(6)}`,
      author: author || 'Reviewer',
      content,
      createdAt: new Date().toISOString(),
    };
    const nextReplies = [...this.getReplies(), reply];
    this.update({ replies: nextReplies } as Partial<IPdfAnnotationElement>);
    return reply;
  }
}

/**
 * Instantiates the most specific typed `FPdfPageElement` subclass for an `IPdfPageElement`.
 */
export function wrapPdfElementFacade(
  pdfModel: PdfUnitModel,
  commandService: ICommandService,
  pageId: string,
  el: IPdfPageElement
): FPdfPageElement {
  switch (el.type) {
    case PdfElementType.TEXT:
      if (el.metadata?.isParagraph === true) {
        return new FPdfParagraph(pdfModel, commandService, pageId, el.id);
      }
      return new FPdfTextBox(pdfModel, commandService, pageId, el.id);
    case PdfElementType.LIST:
      return new FPdfList(pdfModel, commandService, pageId, el.id);
    case PdfElementType.TABLE:
      return new FPdfTable(pdfModel, commandService, pageId, el.id);
    case PdfElementType.IMAGE:
      return new FPdfImage(pdfModel, commandService, pageId, el.id);
    case PdfElementType.LINE:
      return new FPdfDivider(pdfModel, commandService, pageId, el.id);
    case PdfElementType.ANNOTATION:
      return new FPdfAnnotation(pdfModel, commandService, pageId, el.id);
    default:
      return new FPdfPageElement(pdfModel, commandService, pageId, el.id);
  }
}
