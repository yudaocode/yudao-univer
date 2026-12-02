import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  type IPdfAnnotationElement,
  type IPdfDynamicFontSizeConfig,
  type IPdfImageCrop,
  type IPdfImageElement,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfPage,
  type IPdfPageSize,
  type IPdfParagraphBlock,
  type IPdfTableBorderWidths,
  type IPdfTableCellStyle,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTableMerge,
  type IPdfTextElement,
  type IPdfTextStyle,
  type PdfAnnotationType,
  PdfElementType,
  type PdfListKind,
  type PdfListPresetId,
  type PdfPageRotation,
  type PdfTableBorderStyle,
  type PdfUnitModel,
  RemovePdfPageCommand,
  RotatePdfPageCommand,
  UpdatePdfPagePropsCommand,
} from '@yudaocode/univer-pdfs';
import {
  encodeUint8ToBase64,
  FPdfAnnotation,
  FPdfDivider,
  FPdfImage,
  FPdfImageBuilder,
  FPdfList,
  type FPdfPageElement,
  FPdfParagraph,
  FPdfTable,
  FPdfTextBox,
  FPdfTextSpan,
  type IPdfImageBuilderInfo,
  wrapPdfElementFacade,
} from './f-pdf-elements';

export interface IInsertPdfTextBoxOptions {
  text?: string;
  content?: string;
  name?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  angle?: number;
  style?: Partial<IPdfTextStyle>;
  dynamicFontSize?: IPdfDynamicFontSizeConfig;
  linkUrl?: string;
  linkDest?: string;
  index?: number;
}

export interface IInsertPdfParagraphOptions {
  text?: string;
  blocks?: IPdfParagraphBlock[];
  name?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  style?: Partial<IPdfTextStyle>;
  index?: number;
}

export interface IInsertPdfListOptions {
  items?: string[];
  kind?: PdfListKind | 'bullet' | 'ordered' | 'check';
  listType?: 'bullet' | 'ordered' | 'check';
  presetId?: PdfListPresetId;
  startNumber?: number;
  itemLevels?: number[];
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  style?: Partial<IPdfTextStyle>;
  index?: number;
}

export interface IInsertPdfTableOptions {
  rows?: number | unknown[][];
  columns?: number | string[] | IPdfTableColumn[];
  headers?: string[];
  showHead?: boolean;
  borderColor?: string;
  borderWidth?: number;
  borderStyle?: PdfTableBorderStyle;
  borderWidths?: IPdfTableBorderWidths;
  merges?: IPdfTableMerge[];
  cellStyles?: Record<string, IPdfTableCellStyle>;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  index?: number;
}

export interface IInsertPdfImageOptions {
  source?: string | Uint8Array;
  src?: string | Uint8Array;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  angle?: number;
  rotation?: number;
  fit?: 'contain' | 'cover' | 'fill';
  objectPosition?: string;
  crop?: IPdfImageCrop;
  opacity?: number;
  altText?: string;
  name?: string;
  index?: number;
}

export interface IInsertPdfAnnotationOptions {
  type?: PdfAnnotationType;
  annotationType?: PdfAnnotationType;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  comment?: string;
  author?: string;
  color?: string;
  opacity?: number;
  index?: number;
}

function isDetachedImageBuilderInfo(val: unknown): val is IPdfImageBuilderInfo {
  return Boolean(
    val &&
      typeof val === 'object' &&
      (val as IPdfImageBuilderInfo).__isPdfImageBuilderInfo === true
  );
}

/**
 * Object-oriented facade for an individual PDF page (`IPdfPage`).
 */
export class FPdfPage {
  constructor(
    private readonly _pdfModel: PdfUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _pageId: string
  ) {}

  getId(): string {
    return this._pageId;
  }

  private _readPageMeta(): IPdfPage {
    const page = this._pdfModel.getPage(this._pageId);
    if (!page) {
      throw new Error(`[UniverPdfs] Page "${this._pageId}" no longer exists in unit "${this._pdfModel.getUnitId()}".`);
    }
    return page;
  }

  getData(): IPdfPage {
    return Tools.deepClone(this._readPageMeta());
  }

  getIndex(): number {
    return this._pdfModel.getPageOrder().indexOf(this._pageId);
  }

  getPageNumber(): number {
    const idx = this.getIndex();
    return idx >= 0 ? idx + 1 : 1;
  }

  getTitle(): string {
    return this._readPageMeta().title ?? `Page ${this.getPageNumber()}`;
  }

  setTitle(title: string): this {
    this._commandService.syncExecuteCommand(UpdatePdfPagePropsCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      patch: { title },
    });
    return this;
  }

  getSize(): IPdfPageSize {
    const meta = this._readPageMeta();
    return Tools.deepClone(meta.pageSize ?? this._pdfModel.getDocument().pageSize);
  }

  setSize(pageSize: IPdfPageSize): this {
    this._commandService.syncExecuteCommand(UpdatePdfPagePropsCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      patch: { pageSize: Tools.deepClone(pageSize) },
    });
    return this;
  }

  getRotation(): PdfPageRotation {
    return this._readPageMeta().rotation ?? 0;
  }

  setRotation(rotation: PdfPageRotation): this {
    this._commandService.syncExecuteCommand(RotatePdfPageCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      rotation,
    });
    return this;
  }

  setBackgroundColor(backgroundColor: string): this {
    this._commandService.syncExecuteCommand(UpdatePdfPagePropsCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      patch: { backgroundColor },
    });
    return this;
  }

  getElements(): FPdfPageElement[] {
    const map = this._pdfModel.getElementsByPage(this._pageId);
    const order = this._pdfModel.getElementOrderByPage(this._pageId);
    const out: FPdfPageElement[] = [];
    for (const id of order) {
      const el = map[id];
      if (el) {
        out.push(wrapPdfElementFacade(this._pdfModel, this._commandService, this._pageId, el));
      }
    }
    return out;
  }

  getElementById(elementId: string): FPdfPageElement | null {
    const el = this._pdfModel.getElementsByPage(this._pageId)[elementId];
    if (!el) return null;
    return wrapPdfElementFacade(this._pdfModel, this._commandService, this._pageId, el);
  }

  getTextBoxes(): FPdfTextBox[] {
    return this.getElements().filter((el): el is FPdfTextBox => el instanceof FPdfTextBox);
  }

  getParagraphs(): FPdfParagraph[] {
    return this.getElements().filter((el): el is FPdfParagraph => el instanceof FPdfParagraph);
  }

  getLists(): FPdfList[] {
    return this.getElements().filter((el): el is FPdfList => el instanceof FPdfList);
  }

  getTables(): FPdfTable[] {
    return this.getElements().filter((el): el is FPdfTable => el instanceof FPdfTable);
  }

  getImages(): FPdfImage[] {
    return this.getElements().filter((el): el is FPdfImage => el instanceof FPdfImage);
  }

  getDividers(): FPdfDivider[] {
    return this.getElements().filter((el): el is FPdfDivider => el instanceof FPdfDivider);
  }

  getAnnotations(): FPdfAnnotation[] {
    return this.getElements().filter((el): el is FPdfAnnotation => el instanceof FPdfAnnotation);
  }

  insertTextBox(options: IInsertPdfTextBoxOptions): FPdfTextBox;
  insertTextBox(
    content: string,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    style?: Partial<IPdfTextStyle>
  ): FPdfTextBox;
  insertTextBox(
    contentOrOptions: string | IInsertPdfTextBoxOptions,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    style?: Partial<IPdfTextStyle>
  ): FPdfTextBox {
    const id = `el-${generateRandomId(6)}`;
    if (typeof contentOrOptions === 'object' && contentOrOptions !== null) {
      const opts = contentOrOptions;
      this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        elementType: PdfElementType.TEXT,
        index: opts.index,
        element: {
          id,
          name: opts.name,
          content: opts.text ?? opts.content ?? '',
          dynamicFontSize: opts.dynamicFontSize,
          linkUrl: opts.linkUrl,
          linkDest: opts.linkDest,
          style: {
            fontSize: 12,
            color: '#1B1C1F',
            ...opts.style,
          },
          transform: {
            left: opts.left ?? 48,
            top: opts.top ?? 48,
            width: opts.width ?? 260,
            height: opts.height ?? 44,
            ...(opts.angle !== undefined ? { angle: opts.angle } : {}),
          },
        } as Partial<IPdfTextElement>,
      });
      return new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, id);
    }

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TEXT,
      element: {
        id,
        content: contentOrOptions,
        style: {
          fontSize: 12,
          color: '#1B1C1F',
          ...style,
        },
        transform: {
          left: bounds?.left ?? 48,
          top: bounds?.top ?? 48,
          width: bounds?.width ?? 260,
          height: bounds?.height ?? 44,
        },
      } as Partial<IPdfTextElement>,
    });
    return new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, id);
  }

  insertParagraph(options: IInsertPdfParagraphOptions): FPdfParagraph;
  insertParagraph(
    text: string,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    style?: Partial<IPdfTextStyle>
  ): FPdfParagraph;
  insertParagraph(
    textOrOptions: string | IInsertPdfParagraphOptions,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    style?: Partial<IPdfTextStyle>
  ): FPdfParagraph {
    const id = `el-${generateRandomId(6)}`;
    const opts: IInsertPdfParagraphOptions =
      typeof textOrOptions === 'object' && textOrOptions !== null
        ? textOrOptions
        : {
            text: textOrOptions,
            left: bounds?.left,
            top: bounds?.top,
            width: bounds?.width,
            height: bounds?.height,
            style,
          };

    const blocks: IPdfParagraphBlock[] = opts.blocks?.length
      ? Tools.deepClone(opts.blocks)
      : [{ text: opts.text ?? '', ...(opts.style ? { style: { ...opts.style } } : {}) }];
    const content = blocks.map((b) => b.text).join('');

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TEXT,
      index: opts.index,
      element: {
        id,
        name: opts.name,
        content,
        style: {
          fontSize: 12,
          color: '#1B1C1F',
          ...opts.style,
        },
        metadata: {
          isParagraph: true,
          paragraphBlocks: blocks,
        },
        transform: {
          left: opts.left ?? 48,
          top: opts.top ?? 48,
          width: opts.width ?? 320,
          height: opts.height ?? 52,
        },
      } as Partial<IPdfTextElement>,
    });
    const para = new FPdfParagraph(this._pdfModel, this._commandService, this._pageId, id);
    if (opts.blocks?.length) {
      const first = opts.blocks[0];
      if (first?.style) para.setBlockStyle(0, first.style);
    }
    return para;
  }

  insertList(options: IInsertPdfListOptions): FPdfList;
  insertList(
    items: string[],
    options?: {
      kind?: PdfListKind | 'bullet' | 'ordered' | 'check';
      presetId?: PdfListPresetId;
      startNumber?: number;
      itemLevels?: number[];
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      style?: Partial<IPdfTextStyle>;
      index?: number;
    }
  ): FPdfList;
  insertList(
    itemsOrOptions: string[] | IInsertPdfListOptions,
    options?: {
      kind?: PdfListKind | 'bullet' | 'ordered' | 'check';
      presetId?: PdfListPresetId;
      startNumber?: number;
      itemLevels?: number[];
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      style?: Partial<IPdfTextStyle>;
      index?: number;
    }
  ): FPdfList {
    const id = `el-${generateRandomId(6)}`;
    const normalized: IInsertPdfListOptions = Array.isArray(itemsOrOptions)
      ? { ...options, items: itemsOrOptions }
      : itemsOrOptions;

    const items = [...(normalized.items ?? ['Item 1'])];
    const listType = (normalized.listType ?? normalized.kind ?? 'bullet') as
      | 'bullet'
      | 'ordered'
      | 'check';
    const itemLevels = normalized.itemLevels?.map((lvl) =>
      Math.max(0, Math.min(8, Math.floor(lvl || 0)))
    );

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LIST,
      index: normalized.index,
      element: {
        id,
        listType,
        presetId: normalized.presetId,
        startNumber: normalized.startNumber,
        itemLevels,
        items,
        style: normalized.style,
        transform: {
          left: normalized.left ?? 48,
          top: normalized.top ?? 48,
          width: normalized.width ?? 260,
          height: normalized.height ?? Math.max(40, items.length * 20 + 10),
        },
      } as Partial<IPdfListElement>,
    });
    return new FPdfList(this._pdfModel, this._commandService, this._pageId, id);
  }

  insertTable(options: IInsertPdfTableOptions): FPdfTable;
  insertTable(
    rowsOrCount: number | unknown[][],
    colsOrHeaders?: number | string[] | IPdfTableColumn[],
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>
  ): FPdfTable;
  insertTable(
    rowsOrOptions: number | unknown[][] | IInsertPdfTableOptions,
    colsOrHeaders?: number | string[] | IPdfTableColumn[],
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>
  ): FPdfTable {
    const id = `el-${generateRandomId(6)}`;
    const isOptsObject =
      typeof rowsOrOptions === 'object' &&
      rowsOrOptions !== null &&
      !Array.isArray(rowsOrOptions);

    const rowsArg = isOptsObject ? rowsOrOptions.rows ?? 2 : rowsOrOptions;
    const colsArg = isOptsObject
      ? (rowsOrOptions.columns ?? rowsOrOptions.headers)
      : colsOrHeaders;
    const showHead = isOptsObject ? rowsOrOptions.showHead !== false : true;

    let columns: IPdfTableColumn[];
    if (Array.isArray(colsArg) && colsArg.length > 0) {
      columns = colsArg.map((item, idx) =>
        typeof item === 'string'
          ? { id: `col-${idx + 1}`, header: item, field: `col_${idx + 1}`, widthRatio: 1 }
          : { ...item, id: item.id || `col-${idx + 1}`, field: item.field || `col_${idx + 1}` }
      );
    } else {
      const colCount =
        typeof colsArg === 'number' && colsArg > 0
          ? Math.floor(colsArg)
          : Array.isArray(rowsArg) && rowsArg[0]
            ? Math.max(1, rowsArg[0].length)
            : 3;
      columns = Array.from({ length: colCount }, (_, idx) => ({
        id: `col-${idx + 1}`,
        header: `Column ${idx + 1}`,
        field: `col_${idx + 1}`,
        widthRatio: 1,
      }));
    }

    const rows: unknown[][] = Array.isArray(rowsArg)
      ? rowsArg.map((r) => [...r])
      : Array.from({ length: Math.max(1, Math.floor(rowsArg || 2)) }, () =>
          new Array(columns.length).fill('')
        );

    const headerHeight = 26;
    const rowHeight = 24;
    const defaultHeight = (showHead ? headerHeight : 0) + rows.length * rowHeight;

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TABLE,
      index: isOptsObject ? rowsOrOptions.index : undefined,
      element: {
        id,
        columns,
        rows,
        showHead,
        headerHeight,
        rowHeight,
        borderColor: isOptsObject ? rowsOrOptions.borderColor : undefined,
        borderWidth: isOptsObject ? rowsOrOptions.borderWidth : undefined,
        borderStyle: isOptsObject ? rowsOrOptions.borderStyle : undefined,
        borderWidths: isOptsObject ? rowsOrOptions.borderWidths : undefined,
        merges: isOptsObject ? rowsOrOptions.merges : undefined,
        cellStyles: isOptsObject ? rowsOrOptions.cellStyles : undefined,
        avoidOrphanHeader: true,
        transform: {
          left: (isOptsObject ? rowsOrOptions.left : bounds?.left) ?? 48,
          top: (isOptsObject ? rowsOrOptions.top : bounds?.top) ?? 48,
          width: (isOptsObject ? rowsOrOptions.width : bounds?.width) ?? 420,
          height: (isOptsObject ? rowsOrOptions.height : bounds?.height) ?? defaultHeight,
        },
      } as Partial<IPdfTableElement>,
    });
    return new FPdfTable(this._pdfModel, this._commandService, this._pageId, id);
  }

  newImage(
    existing?: FPdfImage | IPdfImageElement | Partial<IPdfImageBuilderInfo>
  ): FPdfImageBuilder {
    return new FPdfImageBuilder(this._pdfModel, this._commandService, this._pageId, existing);
  }

  insertImage(info: IPdfImageBuilderInfo, index?: number): FPdfImage;
  insertImage(options: IInsertPdfImageOptions): FPdfImage;
  insertImage(
    srcOrBytes: string | Uint8Array,
    bounds?: Partial<{
      left: number;
      top: number;
      width: number;
      height: number;
      fit: 'contain' | 'cover' | 'fill';
      objectPosition: string;
    }>,
    index?: number
  ): FPdfImage;
  insertImage(
    srcOrInfoOrOptions: string | Uint8Array | IPdfImageBuilderInfo | IInsertPdfImageOptions,
    boundsOrIndex?:
      | number
      | Partial<{
          left: number;
          top: number;
          width: number;
          height: number;
          fit: 'contain' | 'cover' | 'fill';
          objectPosition: string;
        }>,
    indexArg?: number
  ): FPdfImage {
    if (isDetachedImageBuilderInfo(srcOrInfoOrOptions)) {
      const idx = typeof boundsOrIndex === 'number' ? boundsOrIndex : indexArg;
      return this.newImage(srcOrInfoOrOptions).insert(idx);
    }

    if (
      typeof srcOrInfoOrOptions === 'object' &&
      srcOrInfoOrOptions !== null &&
      !(srcOrInfoOrOptions instanceof Uint8Array)
    ) {
      const opts = srcOrInfoOrOptions as IInsertPdfImageOptions;
      const builder = this.newImage();
      const srcVal = opts.source ?? opts.src;
      if (srcVal !== undefined) builder.setSource(srcVal);
      if (opts.left !== undefined || opts.top !== undefined) {
        builder.setPosition(opts.left ?? 48, opts.top ?? 48);
      }
      if (opts.width !== undefined || opts.height !== undefined) {
        builder.setSize(opts.width ?? 180, opts.height ?? 120);
      }
      if (opts.rotation !== undefined || opts.angle !== undefined) {
        builder.setRotation(opts.rotation ?? opts.angle ?? 0);
      }
      if (opts.fit) builder.setFit(opts.fit);
      if (opts.objectPosition) builder.setObjectPosition(opts.objectPosition);
      if (opts.crop) builder.setCrop(opts.crop);
      if (opts.opacity !== undefined) builder.setOpacity(opts.opacity);
      if (opts.altText !== undefined) builder.setAltText(opts.altText);
      if (opts.name !== undefined) builder.setName(opts.name);
      return builder.insert(opts.index);
    }

    const bounds =
      typeof boundsOrIndex === 'object' && boundsOrIndex !== null ? boundsOrIndex : undefined;
    const idx = typeof boundsOrIndex === 'number' ? boundsOrIndex : indexArg;
    const builder = this.newImage().setSource(srcOrInfoOrOptions);
    if (bounds?.left !== undefined || bounds?.top !== undefined) {
      builder.setPosition(bounds.left ?? 48, bounds.top ?? 48);
    }
    if (bounds?.width !== undefined || bounds?.height !== undefined) {
      builder.setSize(bounds.width ?? 180, bounds.height ?? 120);
    }
    if (bounds?.fit) builder.setFit(bounds.fit);
    if (bounds?.objectPosition) builder.setObjectPosition(bounds.objectPosition);
    return builder.insert(idx);
  }

  async insertImageAsync(
    sourceOrInfo: File | Blob | Uint8Array | ArrayBuffer | string | IPdfImageBuilderInfo,
    optionsOrIndex?: Omit<IInsertPdfImageOptions, 'source' | 'src'> | number
  ): Promise<FPdfImage> {
    if (isDetachedImageBuilderInfo(sourceOrInfo)) {
      const idx = typeof optionsOrIndex === 'number' ? optionsOrIndex : optionsOrIndex?.index;
      return this.insertImage(sourceOrInfo, idx);
    }

    let resolvedSource: string | Uint8Array;
    if (typeof sourceOrInfo === 'string' || sourceOrInfo instanceof Uint8Array) {
      resolvedSource = sourceOrInfo;
    } else if (sourceOrInfo instanceof ArrayBuffer) {
      resolvedSource = new Uint8Array(sourceOrInfo);
    } else if (typeof Blob !== 'undefined' && sourceOrInfo instanceof Blob) {
      const buf = await sourceOrInfo.arrayBuffer();
      const bytes = new Uint8Array(buf);
      const mime = sourceOrInfo.type || 'image/png';
      resolvedSource = `data:${mime};base64,${encodeUint8ToBase64(bytes)}`;
    } else {
      resolvedSource = String(sourceOrInfo ?? '');
    }

    if (typeof optionsOrIndex === 'number') {
      return this.insertImage(resolvedSource, undefined, optionsOrIndex);
    }
    return this.insertImage({
      ...(optionsOrIndex ?? {}),
      source: resolvedSource,
    });
  }

  insertDivider(
    bounds?: Partial<{
      left: number;
      top: number;
      width: number;
      height: number;
      strokeColor: string;
      strokeWidth: number;
      dashArray: number[];
      index: number;
    }>
  ): FPdfDivider {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LINE,
      index: bounds?.index,
      element: {
        id,
        strokeColor: bounds?.strokeColor ?? '#E3E5EA',
        strokeWidth: bounds?.strokeWidth ?? 1,
        dashArray: bounds?.dashArray,
        transform: {
          left: bounds?.left ?? 48,
          top: bounds?.top ?? 120,
          width: bounds?.width ?? 480,
          height: bounds?.height ?? 8,
        },
      } as Partial<IPdfLineElement>,
    });
    return new FPdfDivider(this._pdfModel, this._commandService, this._pageId, id);
  }

  insertAnnotation(options: IInsertPdfAnnotationOptions): FPdfAnnotation;
  insertAnnotation(
    annotationType: PdfAnnotationType,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    options?: { comment?: string; author?: string; color?: string; opacity?: number }
  ): FPdfAnnotation;
  insertAnnotation(
    typeOrOptions: PdfAnnotationType | IInsertPdfAnnotationOptions,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    options?: { comment?: string; author?: string; color?: string; opacity?: number }
  ): FPdfAnnotation {
    const id = `el-${generateRandomId(6)}`;
    if (typeof typeOrOptions === 'object' && typeOrOptions !== null) {
      const opts = typeOrOptions;
      this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        elementType: PdfElementType.ANNOTATION,
        index: opts.index,
        element: {
          id,
          annotationType: opts.annotationType ?? opts.type ?? 'highlight',
          comment: opts.comment,
          author: opts.author,
          color: opts.color,
          opacity: opts.opacity,
          transform: {
            left: opts.left ?? 60,
            top: opts.top ?? 60,
            width: opts.width ?? 140,
            height: opts.height ?? 24,
          },
        } as Partial<IPdfAnnotationElement>,
      });
      return new FPdfAnnotation(this._pdfModel, this._commandService, this._pageId, id);
    }

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        id,
        annotationType: typeOrOptions,
        comment: options?.comment,
        author: options?.author,
        color: options?.color,
        opacity: options?.opacity,
        transform: {
          left: bounds?.left ?? 60,
          top: bounds?.top ?? 60,
          width: bounds?.width ?? 140,
          height: bounds?.height ?? 24,
        },
      } as Partial<IPdfAnnotationElement>,
    });
    return new FPdfAnnotation(this._pdfModel, this._commandService, this._pageId, id);
  }

  /**
   * Returns all text spans on this page (both editable `TEXT` / `PARAGRAPH` elements and native base-PDF text spans).
   * When `query` is provided, filters to matched substring spans via `findText(query)`.
   */
  getTextSpans(query?: string): FPdfTextSpan[] {
    if (query) {
      return this.findText(query);
    }

    const results: FPdfTextSpan[] = [];
    const map = this._pdfModel.getElementsByPage(this._pageId);
    const order = this._pdfModel.getElementOrderByPage(this._pageId);
    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden || el.type !== PdfElementType.TEXT) continue;
      const text = el.content ?? '';
      if (!text) continue;
      results.push(
        new FPdfTextSpan(this._pdfModel, this._commandService, this._pageId, {
          kind: 'element',
          elementId: el.id,
          startOffset: 0,
          endOffset: text.length,
          matchedText: text,
          bounds: {
            left: el.transform.left,
            top: el.transform.top,
            width: el.transform.width,
            height: el.transform.height,
          },
        })
      );
    }

    const snap = this._pdfModel.save();
    const suppressedSet = new Set(snap.editState.suppressedSourceIds ?? []);
    const nativeSpans =
      snap.editState.nativeTextSpansByPage?.[this._pageId] ??
      snap.metadata?.nativeTextSpansByPage?.[this._pageId] ??
      [];

    for (const ns of nativeSpans) {
      if (ns.suppressed || suppressedSet.has(ns.id) || !ns.text) continue;
      results.push(
        new FPdfTextSpan(this._pdfModel, this._commandService, this._pageId, {
          kind: 'native',
          startOffset: 0,
          endOffset: ns.text.length,
          matchedText: ns.text,
          bounds: {
            left: ns.left,
            top: ns.top,
            width: ns.width,
            height: ns.height,
          },
          nativeSpan: ns,
        })
      );
    }

    return results;
  }

  /**
   * Searches both editable `TEXT`/`PARAGRAPH` elements and native imported base-PDF text spans on this page,
   * returning `FPdfTextSpan` instances that support safe `replaceText()`.
   */
  findText(query: string): FPdfTextSpan[] {
    if (!query) return [];
    const results: FPdfTextSpan[] = [];

    const map = this._pdfModel.getElementsByPage(this._pageId);
    const order = this._pdfModel.getElementOrderByPage(this._pageId);
    for (const id of order) {
      const el = map[id];
      if (el && !el.hidden && el.type === PdfElementType.TEXT) {
        const tb = new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, el.id);
        results.push(...tb.findText(query));
      }
    }

    const snap = this._pdfModel.save();
    const suppressedSet = new Set(snap.editState.suppressedSourceIds ?? []);
    const nativeSpans =
      snap.editState.nativeTextSpansByPage?.[this._pageId] ??
      snap.metadata?.nativeTextSpansByPage?.[this._pageId] ??
      [];

    for (const ns of nativeSpans) {
      if (ns.suppressed || suppressedSet.has(ns.id) || !ns.text) continue;
      const siblingGroup = { invalidated: false };
      let from = 0;
      while (from <= ns.text.length - query.length) {
        const idx = ns.text.indexOf(query, from);
        if (idx < 0) break;
        results.push(
          new FPdfTextSpan(this._pdfModel, this._commandService, this._pageId, {
            kind: 'native',
            startOffset: idx,
            endOffset: idx + query.length,
            matchedText: query,
            bounds: {
              left: ns.left,
              top: ns.top,
              width: ns.width,
              height: ns.height,
            },
            nativeSpan: ns,
            siblingGroup,
          })
        );
        from = idx + Math.max(1, query.length);
      }
    }

    return results;
  }

  remove(): boolean {
    return this._commandService.syncExecuteCommand(RemovePdfPageCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
    });
  }
}
