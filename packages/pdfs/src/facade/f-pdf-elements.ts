import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  DeleteSelectedPdfElementsCommand,
  formatPdfTableCell,
  type IPdfAnnotationElement,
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
  type IPdfRichTextSpan,
  type IPdfTableBorderWidths,
  type IPdfTableCellStyle,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTableMerge,
  type IPdfTableThemePreset,
  type IPdfTextElement,
  type IPdfTextStyle,
  normalizeImageCrop,
  PDF_TABLE_THEME_PRESETS,
  type PdfAnnotationStatus,
  type PdfAnnotationType,
  PdfElementType,
  PdfImageSourceType,
  type PdfLayerOrderMode,
  PdfListKind,
  type PdfListPresetId,
  type PdfTableBorderStyle,
  PdfTableCellVerticalAlign,
  type PdfTextAnchor,
  type PdfTextFormatMode,
  type PdfUnitModel,
  ReorderPdfLayerCommand,
  ReplacePdfNativeTextCommand,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';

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
    return {
      left: tr.left,
      top: tr.top,
      width: tr.width,
      height: tr.height,
      angle: tr.angle ?? 0,
    };
  }

  getTransform(): IPdfElementTransform {
    return Tools.deepClone(this._readRaw().transform);
  }

  setTransform(patch: Partial<IPdfElementTransform>): this {
    const cur = this._readRaw().transform;
    return this.update({
      transform: {
        ...cur,
        ...patch,
        width: patch.width !== undefined ? Math.max(1, patch.width) : cur.width,
        height: patch.height !== undefined ? Math.max(0, patch.height) : cur.height,
      },
    });
  }

  setPosition(left: number, top: number): this {
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, left, top },
    });
  }

  setSize(width: number, height: number): this {
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, width: Math.max(1, width), height: Math.max(0, height) },
    });
  }

  setRotation(angle: number): this {
    const cur = this._readRaw().transform;
    return this.update({
      transform: { ...cur, angle },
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
  return blocks.map((b) => ({
    text: b.text,
    ...(b.style?.fontWeight === 'bold' ? { bold: true } : {}),
    ...(b.style?.italic ? { italic: true } : {}),
    ...(b.style?.underline ? { underline: true } : {}),
    ...(b.style?.strikethrough ? { strikethrough: true } : {}),
    ...(b.style?.color ? { color: b.style.color } : {}),
    ...(b.style?.backgroundColor ? { backgroundColor: b.style.backgroundColor } : {}),
    ...(b.style?.fontSize !== undefined ? { fontSize: b.style.fontSize } : {}),
  }));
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
    const nextBlocks: IPdfParagraphBlock[] = [{ text, style: cur.style ? { ...cur.style } : undefined }];
    this._writeBlocks(nextBlocks);
    return this;
  }

  appendText(text: string): this {
    return this.setText(`${this.getText()}${text}`);
  }

  getBlocks(): IPdfParagraphBlock[] {
    const el = this._readTextEl();
    const stored = el.metadata?.paragraphBlocks as IPdfParagraphBlock[] | undefined;
    if (Array.isArray(stored) && stored.length > 0 && this._paragraphIndex === undefined) {
      return Tools.deepClone(stored);
    }
    if (el.richSpans?.length && this._paragraphIndex === undefined) {
      return el.richSpans.map((sp) => ({
        text: sp.text,
        style: {
          ...(sp.bold ? { fontWeight: 'bold' as const } : {}),
          ...(sp.italic ? { italic: true } : {}),
          ...(sp.underline ? { underline: true } : {}),
          ...(sp.strikethrough ? { strikethrough: true } : {}),
          ...(sp.color ? { color: sp.color } : {}),
          ...(sp.backgroundColor ? { backgroundColor: sp.backgroundColor } : {}),
          ...(sp.fontSize !== undefined ? { fontSize: sp.fontSize } : {}),
        },
      }));
    }
    const text = this.getText();
    return text ? [{ text, style: el.style ? Tools.deepClone(el.style) : undefined }] : [];
  }

  private _writeBlocks(blocks: IPdfParagraphBlock[]): this {
    const el = this._readTextEl();
    const content = blocks.map((b) => b.text).join('');
    const hasCustomStyles = blocks.some((b) => b.style && Object.keys(b.style).length > 0);
    return this.update({
      content,
      richSpans: hasCustomStyles ? paragraphBlocksToRichSpans(blocks) : undefined,
      metadata: {
        ...(el.metadata ?? {}),
        isParagraph: true,
        paragraphBlocks: Tools.deepClone(blocks),
      },
    } as Partial<IPdfTextElement>);
  }

  appendBlock(blockOrText: string | IPdfParagraphBlock, style?: Partial<IPdfTextStyle>): this {
    const blocks = this.getBlocks();
    const block: IPdfParagraphBlock =
      typeof blockOrText === 'string'
        ? { text: blockOrText, ...(style ? { style: { ...style } } : {}) }
        : { text: blockOrText.text, style: blockOrText.style ? { ...blockOrText.style } : undefined };
    blocks.push(block);
    return this._writeBlocks(blocks);
  }

  insertBlock(
    index: number,
    blockOrText: string | IPdfParagraphBlock,
    style?: Partial<IPdfTextStyle>
  ): this {
    const blocks = this.getBlocks();
    const clamped = Math.max(0, Math.min(blocks.length, Math.floor(index)));
    const block: IPdfParagraphBlock =
      typeof blockOrText === 'string'
        ? { text: blockOrText, ...(style ? { style: { ...style } } : {}) }
        : { text: blockOrText.text, style: blockOrText.style ? { ...blockOrText.style } : undefined };
    blocks.splice(clamped, 0, block);
    return this._writeBlocks(blocks);
  }

  removeBlock(index: number): this {
    const blocks = this.getBlocks();
    if (index >= 0 && index < blocks.length) {
      blocks.splice(index, 1);
      this._writeBlocks(blocks);
    }
    return this;
  }

  setBlockText(index: number, text: string): this {
    const blocks = this.getBlocks();
    if (index >= 0 && index < blocks.length) {
      blocks[index] = { ...blocks[index], text };
      this._writeBlocks(blocks);
    }
    return this;
  }

  setBlockStyle(index: number, style: Partial<IPdfTextStyle>): this {
    const blocks = this.getBlocks();
    if (index >= 0 && index < blocks.length) {
      blocks[index] = {
        ...blocks[index],
        style: { ...(blocks[index].style ?? {}), ...style },
      };
      this._writeBlocks(blocks);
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
    return this.update({ content } as Partial<IPdfTextElement>);
  }

  getStyle(): IPdfTextStyle {
    return Tools.deepClone(this._readTextEl().style ?? {});
  }

  setStyle(stylePatch: Partial<IPdfTextStyle>): this {
    const prev = this._readTextEl().style ?? {};
    return this.update({
      style: { ...prev, ...stylePatch },
    } as Partial<IPdfTextElement>);
  }

  getTextRuns(): IPdfRichTextSpan[] {
    const el = this._readTextEl();
    if (el.richSpans?.length) {
      return Tools.deepClone(el.richSpans);
    }
    return [
      {
        text: el.content ?? '',
        bold: el.style?.fontWeight === 'bold',
        italic: el.style?.italic,
        underline: el.style?.underline,
        strikethrough: el.style?.strikethrough,
        color: el.style?.color,
        backgroundColor: el.style?.backgroundColor,
        fontSize: el.style?.fontSize,
      },
    ];
  }

  setTextStyle(stylePatch: Partial<IPdfTextStyle>): this;
  setTextStyle(startOffset: number, endOffset: number, stylePatch: Partial<IPdfTextStyle>): this;
  setTextStyle(
    styleOrStart: Partial<IPdfTextStyle> | number,
    endOffset?: number,
    rangeStyle?: Partial<IPdfTextStyle>
  ): this {
    if (typeof styleOrStart !== 'number') {
      return this.setStyle(styleOrStart);
    }
    const el = this._readTextEl();
    const content = el.content ?? '';
    const start = Math.max(0, Math.min(content.length, Math.floor(styleOrStart)));
    const end = Math.max(start, Math.min(content.length, Math.floor(endOffset ?? content.length)));
    if (start >= end || !rangeStyle) return this;

    const baseRuns = this.getTextRuns();
    const nextRuns: IPdfRichTextSpan[] = [];
    let cursor = 0;

    const applyPatchToSpan = (sp: IPdfRichTextSpan): IPdfRichTextSpan => ({
      ...sp,
      ...(rangeStyle.fontWeight !== undefined ? { bold: rangeStyle.fontWeight === 'bold' } : {}),
      ...(rangeStyle.italic !== undefined ? { italic: rangeStyle.italic } : {}),
      ...(rangeStyle.underline !== undefined ? { underline: rangeStyle.underline } : {}),
      ...(rangeStyle.strikethrough !== undefined ? { strikethrough: rangeStyle.strikethrough } : {}),
      ...(rangeStyle.color !== undefined ? { color: rangeStyle.color } : {}),
      ...(rangeStyle.backgroundColor !== undefined
        ? { backgroundColor: rangeStyle.backgroundColor }
        : {}),
      ...(rangeStyle.fontSize !== undefined ? { fontSize: rangeStyle.fontSize } : {}),
    });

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
          nextRuns.push(applyPatchToSpan({ ...run, text: run.text.slice(midStart, midEnd) }));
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

  getTextAnchor(): PdfTextAnchor | undefined {
    return this.getAnchor();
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

  getItems(): string[] {
    return [...(this._readListEl().items ?? [])];
  }

  setItems(items: string[]): this {
    return this.update({ items: [...items] } as Partial<IPdfListElement>);
  }

  addItem(item: string, index?: number): this {
    return this.insertItem(item, index, 0);
  }

  insertItem(text: string, index?: number, level?: number): this;
  insertItem(index: number, text: string, level?: number): this;
  insertItem(
    textOrIndex: string | number,
    indexOrText?: number | string,
    levelArg = 0
  ): this {
    const el = this._readListEl();
    const items = [...(el.items ?? [])];
    const levels = Array.from({ length: items.length }, (_, i) =>
      Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
    );
    const clampedLevel = Math.max(0, Math.min(8, Math.floor(levelArg)));

    let insertIdx: number;
    let itemText: string;
    if (typeof textOrIndex === 'number') {
      insertIdx = Math.max(0, Math.min(items.length, Math.floor(textOrIndex)));
      itemText = String(indexOrText ?? '');
    } else {
      itemText = textOrIndex;
      insertIdx =
        typeof indexOrText === 'number'
          ? Math.max(0, Math.min(items.length, Math.floor(indexOrText)))
          : items.length;
    }

    items.splice(insertIdx, 0, itemText);
    levels.splice(insertIdx, 0, clampedLevel);
    return this.update({
      items,
      itemLevels: levels,
    } as Partial<IPdfListElement>);
  }

  getItemLevel(index: number): number {
    const el = this._readListEl();
    return Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[index] ?? 0)));
  }

  changeItemLevel(index: number, level: number): this {
    const el = this._readListEl();
    const items = el.items ?? [];
    if (index < 0 || index >= items.length) return this;
    const levels = Array.from({ length: items.length }, (_, i) =>
      Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
    );
    levels[index] = Math.max(0, Math.min(8, Math.floor(level)));
    return this.update({ itemLevels: levels } as Partial<IPdfListElement>);
  }

  setItemText(index: number, text: string): this {
    const items = this.getItems();
    if (index >= 0 && index < items.length) {
      items[index] = text;
      this.setItems(items);
    }
    return this;
  }

  removeItem(index: number): this {
    const el = this._readListEl();
    const next = [...(el.items ?? [])];
    if (index >= 0 && index < next.length) {
      const levels = Array.from({ length: next.length }, (_, i) =>
        Math.max(0, Math.min(8, Math.floor(el.itemLevels?.[i] ?? 0)))
      );
      next.splice(index, 1);
      levels.splice(index, 1);
      this.update({ items: next, itemLevels: levels } as Partial<IPdfListElement>);
    }
    return this;
  }

  getStartNumber(): number {
    return Math.max(1, Math.floor(this._readListEl().startNumber ?? 1));
  }

  setStartNumber(startNumber: number): this {
    return this.update({
      startNumber: Math.max(1, Math.floor(startNumber)),
    } as Partial<IPdfListElement>);
  }

  getKind(): PdfListKind {
    const lt = this._readListEl().listType;
    if (lt === 'ordered') return PdfListKind.ORDERED;
    if (lt === 'check') return PdfListKind.CHECK;
    return PdfListKind.BULLET;
  }

  setKind(kind: PdfListKind | 'bullet' | 'ordered' | 'check'): this {
    return this.update({ listType: kind as 'bullet' | 'ordered' | 'check' } as Partial<IPdfListElement>);
  }

  getPresetId(): PdfListPresetId | undefined {
    return this._readListEl().presetId;
  }

  setPreset(presetId: PdfListPresetId): this {
    const impliedType: 'bullet' | 'ordered' | 'check' =
      presetId === 'decimal' ||
      presetId === 'upper-alpha' ||
      presetId === 'lower-alpha' ||
      presetId === 'upper-roman' ||
      presetId === 'lower-roman'
        ? 'ordered'
        : presetId === 'checklist'
          ? 'check'
          : 'bullet';
    return this.update({
      presetId,
      listType: impliedType,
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
    const mergedCellStyle: IPdfTableCellStyle = {
      ...(prevCellStyles[key] ?? {}),
      ...style,
    };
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
        [key]: mergedCellStyle,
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
    const targetRows = Math.max(1, Math.floor(rowCount));
    const targetCols = Math.max(1, Math.floor(colCount));
    const cur = this._readTableEl();

    const cols = this.getColumns();
    while (cols.length < targetCols) {
      const idx = cols.length + 1;
      cols.push({
        id: `col-${generateRandomId(5)}`,
        header: `Column ${idx}`,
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

  getTheme(): string | undefined {
    return this._readTableEl().metadata?.themePresetId as string | undefined;
  }

  setTheme(presetOrId: string | IPdfTableThemePreset): this {
    return this.applyThemePreset(presetOrId);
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
        ? PDF_TABLE_THEME_PRESETS.find((p) => p.id === presetOrId)
        : presetOrId;
    if (!preset) {
      throw new Error(`[UniverPdfs] Unknown PDF table theme preset "${String(presetOrId)}".`);
    }
    const cur = this._readTableEl();
    return this.update({
      borderColor: preset.borderColor,
      borderWidth: preset.borderWidth,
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
    existing?: FPdfImage | IPdfImageElement | Partial<IPdfImageBuilderInfo>
  ) {
    if (existing) {
      if (existing instanceof FPdfImage) {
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

  getStroke(): { color: string; width: number; dashArray?: number[]; opacity: number } {
    const line = this._readLineEl();
    return {
      color: line.strokeColor ?? '#E3E5EA',
      width: line.strokeWidth ?? 1,
      ...(line.dashArray ? { dashArray: [...line.dashArray] } : {}),
      opacity: line.opacity ?? 1,
    };
  }

  setStroke(stroke: {
    color?: string;
    strokeColor?: string;
    width?: number;
    strokeWidth?: number;
    dashArray?: number[];
    opacity?: number;
  }): this {
    const nextColor = stroke.color ?? stroke.strokeColor;
    const nextWidth = stroke.width ?? stroke.strokeWidth;
    return this.update({
      ...(nextColor !== undefined ? { strokeColor: nextColor } : {}),
      ...(nextWidth !== undefined ? { strokeWidth: Math.max(0.25, nextWidth) } : {}),
      ...(stroke.dashArray !== undefined ? { dashArray: stroke.dashArray } : {}),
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

  getStyle(): { color?: string; opacity?: number; annotationType: PdfAnnotationType } {
    const annot = this._readAnnotEl();
    return {
      color: annot.color,
      opacity: annot.opacity,
      annotationType: annot.annotationType,
    };
  }

  setStyle(style: {
    color?: string;
    opacity?: number;
    annotationType?: PdfAnnotationType;
  }): this {
    return this.update({
      ...(style.color !== undefined ? { color: style.color } : {}),
      ...(style.opacity !== undefined
        ? { opacity: Math.max(0, Math.min(1, style.opacity)) }
        : {}),
      ...(style.annotationType !== undefined ? { annotationType: style.annotationType } : {}),
    } as Partial<IPdfAnnotationElement>);
  }

  getMarkup(): {
    annotationType: PdfAnnotationType;
    bounds: { left: number; top: number; width: number; height: number; angle: number };
    color?: string;
    opacity?: number;
    comment: string;
    author: string;
  } {
    const annot = this._readAnnotEl();
    return {
      annotationType: annot.annotationType,
      bounds: this.getBounds(),
      color: annot.color,
      opacity: annot.opacity,
      comment: annot.comment ?? '',
      author: annot.author ?? '',
    };
  }

  getInk(): Array<Array<{ x: number; y: number }>> {
    const inkPaths = this._readAnnotEl().metadata?.inkPaths;
    return Array.isArray(inkPaths)
      ? Tools.deepClone(inkPaths as Array<Array<{ x: number; y: number }>>)
      : [];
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
