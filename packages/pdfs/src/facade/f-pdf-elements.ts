import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  DeleteSelectedPdfElementsCommand,
  formatPdfTableCell,
  type IPdfAnnotationElement,
  type IPdfAnnotationReply,
  type IPdfImageElement,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTableThemePreset,
  type IPdfTextElement,
  type IPdfTextStyle,
  PDF_TABLE_THEME_PRESETS,
  type PdfAnnotationStatus,
  type PdfAnnotationType,
  PdfElementType,
  PdfListKind,
  type PdfListPresetId,
  PdfTableCellVerticalAlign,
  type PdfTextAnchor,
  type PdfTextFormatMode,
  type PdfUnitModel,
  ReplacePdfNativeTextCommand,
  UpdatePdfElementsCommand,
} from '@yudao/univer-pdfs';

function encodeUint8ToBase64(bytes: Uint8Array): string {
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

/**
 * Represents a logical `\n`-delimited paragraph inside an `FPdfTextBox`.
 */
export class FPdfParagraph {
  constructor(
    private readonly _textBox: FPdfTextBox,
    private readonly _paragraphIndex: number
  ) {}

  getIndex(): number {
    return this._paragraphIndex;
  }

  getTextBox(): FPdfTextBox {
    return this._textBox;
  }

  getText(): string {
    const lines = this._textBox.getText().split('\n');
    return lines[this._paragraphIndex] ?? '';
  }

  setText(text: string): this {
    const lines = this._textBox.getText().split('\n');
    while (lines.length <= this._paragraphIndex) {
      lines.push('');
    }
    lines[this._paragraphIndex] = text;
    this._textBox.setText(lines.join('\n'));
    return this;
  }

  appendText(text: string): this {
    return this.setText(`${this.getText()}${text}`);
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

  getPageId(): string {
    return this._pageId;
  }

  getText(): string {
    return this._source.matchedText;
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

  setTextAlign(textAlign: 'left' | 'center' | 'right'): this {
    return this.setStyle({ textAlign });
  }

  getAnchor(): PdfTextAnchor | undefined {
    return this._readTextEl().anchor;
  }

  setAnchor(anchor: PdfTextAnchor): this {
    const verticalMap: Record<string, 'top' | 'middle' | 'bottom'> = {
      top: 'top',
      center: 'middle',
      bottom: 'bottom',
    };
    const prevStyle = this._readTextEl().style ?? {};
    return this.update({
      anchor,
      style: {
        ...prevStyle,
        verticalAlign: verticalMap[anchor] ?? prevStyle.verticalAlign,
      },
    } as Partial<IPdfTextElement>);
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
    const next = this.getItems();
    if (index === undefined) {
      next.push(item);
    } else {
      next.splice(Math.max(0, Math.min(next.length, Math.floor(index))), 0, item);
    }
    return this.setItems(next);
  }

  removeItem(index: number): this {
    const next = this.getItems();
    if (index >= 0 && index < next.length) {
      next.splice(index, 1);
      this.setItems(next);
    }
    return this;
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

  getVerticalAlign(): PdfTableCellVerticalAlign {
    const key = `${this._rowIndex}:${this._colIndex}`;
    const cellAligns = (this._table.getData().metadata?.cellVerticalAligns ?? {}) as Record<
      string,
      PdfTableCellVerticalAlign
    >;
    if (cellAligns[key]) return cellAligns[key];
    const col = this._table.getColumns()[this._colIndex];
    return col?.verticalAlign ?? PdfTableCellVerticalAlign.MIDDLE;
  }

  setVerticalAlign(align: PdfTableCellVerticalAlign): this {
    const raw = this._table.getData() as IPdfTableElement;
    const prevAligns = (raw.metadata?.cellVerticalAligns ?? {}) as Record<string, string>;
    this._table.update({
      metadata: {
        ...(raw.metadata ?? {}),
        cellVerticalAligns: {
          ...prevAligns,
          [`${this._rowIndex}:${this._colIndex}`]: align,
        },
      },
    } as Partial<IPdfTableElement>);
    return this;
  }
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
    const nextH = (cur.headerHeight ?? 26) + nextRows.length * (cur.rowHeight ?? 24);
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
}

/**
 * Fluent builder for inserting an `FPdfImage` onto an `FPdfPage`.
 */
export class FPdfImageBuilder {
  private _src = '';
  private _left = 48;
  private _top = 48;
  private _width = 180;
  private _height = 120;
  private _fit: 'contain' | 'cover' | 'fill' = 'contain';
  private _objectPosition = 'center';
  private _angle = 0;
  private _opacity = 1;
  private _altText?: string;
  private _name?: string;

  constructor(
    private readonly _pdfModel: PdfUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _pageId: string
  ) {}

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

  build(): FPdfImage {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.IMAGE,
      element: {
        id,
        name: this._name,
        src: this._src,
        fit: this._fit,
        objectPosition: this._objectPosition,
        opacity: this._opacity,
        altText: this._altText,
        transform: {
          left: this._left,
          top: this._top,
          width: this._width,
          height: this._height,
          angle: this._angle,
        },
      } as Partial<IPdfImageElement>,
    });
    return new FPdfImage(this._pdfModel, this._commandService, this._pageId, id);
  }

  async buildAsync(): Promise<FPdfImage> {
    return this.build();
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
