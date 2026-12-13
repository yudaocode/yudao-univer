import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  type IPdfAnnotationElement,
  type IPdfAnnotationInkInput,
  type IPdfAnnotationMarkupInput,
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
  type IPdfTableTheme,
  type IPdfTableThemePreset,
  type IPdfTextElement,
  type IPdfTextStyle,
  type PdfAnnotationType,
  PdfElementType,
  type PdfListKind,
  type PdfListPresetId,
  type PdfPageRotation,
  type PdfTableBorderStyle,
  type PdfTextAnchor,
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
  normalizeFacadeTextStylePatch,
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
  rotation?: number;
  fontSize?: number;
  fontFamily?: string;
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikeout?: boolean;
  strikethrough?: boolean;
  charSpacing?: number;
  characterSpacing?: number;
  textAnchor?: PdfTextAnchor;
  anchor?: PdfTextAnchor;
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
  fontSize?: number;
  fontFamily?: string;
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikeout?: boolean;
  charSpacing?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  indent?: number;
  spacingBefore?: number;
  spacingAfter?: number;
  style?: Partial<IPdfTextStyle>;
  index?: number;
}

export interface IInsertPdfListOptions {
  text?: string;
  items?: string[];
  kind?: PdfListKind | 'bullet' | 'ordered' | 'check' | 'unordered';
  listType?: 'bullet' | 'ordered' | 'check' | 'unordered';
  preset?: PdfListPresetId;
  presetId?: PdfListPresetId;
  startNumber?: number;
  itemLevels?: number[];
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  fontSize?: number;
  fontFamily?: string;
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  style?: Partial<IPdfTextStyle>;
  index?: number;
}

export interface IInsertPdfTableOptions {
  rowCount?: number;
  columnCount?: number;
  cellTexts?: readonly string[];
  theme?: IPdfTableTheme | IPdfTableThemePreset | string;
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
  contents?: string;
  author?: string;
  color?: string;
  opacity?: number;
  markup?: IPdfAnnotationMarkupInput;
  ink?: IPdfAnnotationInkInput;
  index?: number;
}

function assertValidInsertGeometry(opts: {
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
  angle?: number;
}): void {
  if (opts.left !== undefined && !Number.isFinite(opts.left)) {
    throw new RangeError('[UniverPdfs] Element "left" must be a finite number.');
  }
  if (opts.top !== undefined && !Number.isFinite(opts.top)) {
    throw new RangeError('[UniverPdfs] Element "top" must be a finite number.');
  }
  if (opts.width !== undefined && (!Number.isFinite(opts.width) || opts.width <= 0)) {
    throw new RangeError('[UniverPdfs] Element "width" must be a positive finite number.');
  }
  if (opts.height !== undefined && (!Number.isFinite(opts.height) || opts.height <= 0)) {
    throw new RangeError('[UniverPdfs] Element "height" must be a positive finite number.');
  }
  if (opts.rotation !== undefined && !Number.isFinite(opts.rotation)) {
    throw new RangeError('[UniverPdfs] Element "rotation" must be a finite number.');
  }
  if (opts.angle !== undefined && !Number.isFinite(opts.angle)) {
    throw new RangeError('[UniverPdfs] Element "angle" must be a finite number.');
  }
}

function isOrderedListPreset(presetId?: string): boolean {
  if (!presetId) return false;
  return (
    presetId.startsWith('ordered-') ||
    presetId.startsWith('numbered') ||
    presetId === 'decimal' ||
    presetId === 'upper-alpha' ||
    presetId === 'lower-alpha' ||
    presetId === 'upper-roman' ||
    presetId === 'lower-roman'
  );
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
      assertValidInsertGeometry(opts);
      const topStylePatch = normalizeFacadeTextStylePatch({
        ...(opts.fontSize !== undefined ? { fontSize: opts.fontSize } : {}),
        ...(opts.fontFamily !== undefined ? { fontFamily: opts.fontFamily } : {}),
        ...(opts.fill !== undefined ? { fill: opts.fill } : {}),
        ...(opts.color !== undefined ? { color: opts.color } : {}),
        ...(opts.bold !== undefined ? { bold: opts.bold } : {}),
        ...(opts.italic !== undefined ? { italic: opts.italic } : {}),
        ...(opts.underline !== undefined ? { underline: opts.underline } : {}),
        ...(opts.strikeout !== undefined ? { strikeout: opts.strikeout } : {}),
        ...(opts.strikethrough !== undefined ? { strikethrough: opts.strikethrough } : {}),
        ...(opts.charSpacing !== undefined ? { charSpacing: opts.charSpacing } : {}),
        ...(opts.characterSpacing !== undefined ? { characterSpacing: opts.characterSpacing } : {}),
      });
      const mergedStyle: IPdfTextStyle = {
        fontSize: 12,
        color: '#1B1C1F',
        ...(opts.style ? normalizeFacadeTextStylePatch(opts.style) : {}),
        ...topStylePatch,
      };
      const rot = opts.rotation ?? opts.angle;
      const initialAnchor = opts.textAnchor ?? opts.anchor;

      this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        elementType: PdfElementType.TEXT,
        index: opts.index,
        element: {
          id,
          name: opts.name,
          content: opts.text ?? opts.content ?? '',
          ...(initialAnchor !== undefined ? { anchor: initialAnchor } : {}),
          dynamicFontSize: opts.dynamicFontSize,
          linkUrl: opts.linkUrl,
          linkDest: opts.linkDest,
          style: mergedStyle,
          transform: {
            left: opts.left ?? 48,
            top: opts.top ?? 48,
            width: opts.width ?? 260,
            height: opts.height ?? 44,
            ...(rot !== undefined ? { angle: rot, rotation: rot } : {}),
          },
        } as Partial<IPdfTextElement>,
      });
      const tb = new FPdfTextBox(this._pdfModel, this._commandService, this._pageId, id);
      if (initialAnchor !== undefined) {
        tb.setTextAnchor(initialAnchor);
      }
      return tb;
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

    assertValidInsertGeometry(opts);
    const topStylePatch = normalizeFacadeTextStylePatch({
      ...(opts.fontSize !== undefined ? { fontSize: opts.fontSize } : {}),
      ...(opts.fontFamily !== undefined ? { fontFamily: opts.fontFamily } : {}),
      ...(opts.fill !== undefined ? { fill: opts.fill } : {}),
      ...(opts.color !== undefined ? { color: opts.color } : {}),
      ...(opts.bold !== undefined ? { bold: opts.bold } : {}),
      ...(opts.italic !== undefined ? { italic: opts.italic } : {}),
      ...(opts.underline !== undefined ? { underline: opts.underline } : {}),
      ...(opts.strikeout !== undefined ? { strikeout: opts.strikeout } : {}),
      ...(opts.charSpacing !== undefined ? { charSpacing: opts.charSpacing } : {}),
      ...(opts.align !== undefined ? { textAlign: opts.align } : {}),
      ...(opts.lineHeight !== undefined ? { lineHeight: opts.lineHeight } : {}),
      ...(opts.indent !== undefined ? { indent: opts.indent } : {}),
      ...(opts.spacingBefore !== undefined ? { spacingBefore: opts.spacingBefore } : {}),
      ...(opts.spacingAfter !== undefined ? { spacingAfter: opts.spacingAfter } : {}),
    });
    const mergedParaStyle: IPdfTextStyle = {
      fontSize: 12,
      color: '#1B1C1F',
      ...(opts.style ? normalizeFacadeTextStylePatch(opts.style) : {}),
      ...topStylePatch,
    };

    const blocks: IPdfParagraphBlock[] = opts.blocks?.length
      ? Tools.deepClone(opts.blocks).map((b) => ({
          ...b,
          id: b.id || `blk-${generateRandomId(6)}`,
          ...(b.textStyle ? { style: { ...(b.style ?? {}), ...normalizeFacadeTextStylePatch(b.textStyle) } } : {}),
        }))
      : [
          {
            id: `blk-${generateRandomId(6)}`,
            text: opts.text ?? '',
            style: {
              ...mergedParaStyle,
              ...(opts.align !== undefined ? { align: opts.align } : {}),
            },
          },
        ];
    const content = blocks.map((b) => b.text).join('\n');

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TEXT,
      index: opts.index,
      element: {
        id,
        name: opts.name,
        content,
        style: mergedParaStyle,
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
      const first = blocks[0];
      if (first?.style) para.setBlockStyle(0, first.style);
    }
    return para;
  }

  insertList(options: IInsertPdfListOptions): FPdfList;
  insertList(
    items: string[],
    options?: {
      kind?: PdfListKind | 'bullet' | 'ordered' | 'check' | 'unordered';
      preset?: PdfListPresetId;
      presetId?: PdfListPresetId;
      startNumber?: number;
      itemLevels?: number[];
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      fontSize?: number;
      fontFamily?: string;
      fill?: string;
      color?: string;
      style?: Partial<IPdfTextStyle>;
      index?: number;
    }
  ): FPdfList;
  insertList(
    itemsOrOptions: string[] | IInsertPdfListOptions,
    options?: {
      kind?: PdfListKind | 'bullet' | 'ordered' | 'check' | 'unordered';
      preset?: PdfListPresetId;
      presetId?: PdfListPresetId;
      startNumber?: number;
      itemLevels?: number[];
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      fontSize?: number;
      fontFamily?: string;
      fill?: string;
      color?: string;
      style?: Partial<IPdfTextStyle>;
      index?: number;
    }
  ): FPdfList {
    const id = `el-${generateRandomId(6)}`;
    const normalized: IInsertPdfListOptions = Array.isArray(itemsOrOptions)
      ? { ...options, items: itemsOrOptions }
      : itemsOrOptions;

    assertValidInsertGeometry(normalized);

    const items: string[] =
      normalized.items !== undefined
        ? [...normalized.items]
        : normalized.text !== undefined
          ? normalized.text.includes('\n')
            ? normalized.text.split(/\r?\n/)
            : [normalized.text]
          : ['Item 1'];

    const resolvedPresetId = normalized.preset ?? normalized.presetId;
    const rawKind = normalized.listType ?? normalized.kind;
    const isOrdered =
      rawKind === 'ordered' || (rawKind === undefined && isOrderedListPreset(resolvedPresetId));
    const isCheck =
      rawKind === 'check' || resolvedPresetId === 'checklist';
    const listType: 'bullet' | 'ordered' | 'check' = isOrdered
      ? 'ordered'
      : isCheck
        ? 'check'
        : 'bullet';

    const explicitListKind =
      rawKind === 'unordered' ||
      (rawKind === undefined && Boolean(resolvedPresetId?.startsWith('unordered-')))
        ? 'unordered'
        : rawKind;

    if (
      normalized.startNumber !== undefined &&
      (!Number.isFinite(normalized.startNumber) || normalized.startNumber < 1)
    ) {
      throw new RangeError('[UniverPdfs] List "startNumber" must be a positive integer.');
    }

    const itemLevels = normalized.itemLevels?.map((lvl) =>
      Math.max(0, Math.min(8, Math.floor(lvl || 0)))
    );
    const listItemIds = items.map(() => `li-${generateRandomId(6)}`);

    const topStylePatch = normalizeFacadeTextStylePatch({
      ...(normalized.fontSize !== undefined ? { fontSize: normalized.fontSize } : {}),
      ...(normalized.fontFamily !== undefined ? { fontFamily: normalized.fontFamily } : {}),
      ...(normalized.fill !== undefined ? { fill: normalized.fill } : {}),
      ...(normalized.color !== undefined ? { color: normalized.color } : {}),
      ...(normalized.bold !== undefined ? { bold: normalized.bold } : {}),
      ...(normalized.italic !== undefined ? { italic: normalized.italic } : {}),
    });
    const hasStyle =
      Boolean(normalized.style && Object.keys(normalized.style).length > 0) ||
      Object.keys(topStylePatch).length > 0;
    const mergedListStyle: IPdfTextStyle | undefined = hasStyle
      ? {
          ...(normalized.style ? normalizeFacadeTextStylePatch(normalized.style) : {}),
          ...topStylePatch,
        }
      : undefined;

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LIST,
      index: normalized.index,
      element: {
        id,
        listType,
        presetId: resolvedPresetId,
        listPreset: resolvedPresetId,
        startNumber: normalized.startNumber,
        itemLevels,
        items,
        style: mergedListStyle,
        metadata: {
          ...(explicitListKind ? { listKind: explicitListKind } : {}),
          listItemIds,
        },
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

    if (isOptsObject) {
      assertValidInsertGeometry(rowsOrOptions);
    }

    // Unified grid signature: `{ rowCount, columnCount, cellTexts?, left?, top?, width?, height?, theme? }`
    if (
      isOptsObject &&
      (rowsOrOptions.rowCount !== undefined || rowsOrOptions.columnCount !== undefined)
    ) {
      const rCount = rowsOrOptions.rowCount ?? 1;
      const cCount = rowsOrOptions.columnCount ?? 1;
      if (
        !Number.isSafeInteger(rCount) ||
        rCount < 1 ||
        !Number.isSafeInteger(cCount) ||
        cCount < 1 ||
        rCount * cCount > 10_000
      ) {
        throw new RangeError(
          `[UniverPdfs] Invalid table dimensions (${String(rCount)} x ${String(cCount)}); rowCount and columnCount must be positive safe integers with <= 10,000 cells.`
        );
      }

      const columns: IPdfTableColumn[] = Array.from({ length: cCount }, (_, idx) => ({
        id: `col-${idx + 1}`,
        header: '',
        field: `col_${idx + 1}`,
        widthRatio: 1,
      }));
      const cellTexts = rowsOrOptions.cellTexts ?? [];
      const rows: string[][] = Array.from({ length: rCount }, (_, rIdx) =>
        Array.from({ length: cCount }, (__, cIdx) => String(cellTexts[rIdx * cCount + cIdx] ?? ''))
      );

      const defaultRowHeight = 24;
      const explicitHeight = rowsOrOptions.height;
      const computedRowHeight =
        explicitHeight !== undefined ? explicitHeight / rCount : defaultRowHeight;
      const tableHeight = explicitHeight ?? rCount * defaultRowHeight;

      this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        elementType: PdfElementType.TABLE,
        index: rowsOrOptions.index,
        element: {
          id,
          columns,
          rows,
          showHead: false,
          headerHeight: 0,
          rowHeight: computedRowHeight,
          borderColor: rowsOrOptions.borderColor ?? '#CBD5E1',
          borderWidth: rowsOrOptions.borderWidth ?? 0.75,
          borderStyle: rowsOrOptions.borderStyle,
          borderWidths: rowsOrOptions.borderWidths,
          merges: rowsOrOptions.merges,
          cellStyles: rowsOrOptions.cellStyles,
          avoidOrphanHeader: false,
          metadata: {
            isUnifiedGridTable: true,
          },
          transform: {
            left: rowsOrOptions.left ?? 48,
            top: rowsOrOptions.top ?? 48,
            width: rowsOrOptions.width ?? 420,
            height: tableHeight,
          },
        } as Partial<IPdfTableElement>,
      });

      const table = new FPdfTable(this._pdfModel, this._commandService, this._pageId, id);
      if (rowsOrOptions.theme !== undefined) {
        table.setTheme(rowsOrOptions.theme);
      }
      return table;
    }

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
    existing?: string | FPdfImage | IPdfImageElement | Partial<IPdfImageBuilderInfo>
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
      rotation: number;
      angle: number;
      strokeColor: string;
      strokeWidth: number;
      dash: readonly number[];
      dashArray: number[];
      index: number;
    }>
  ): FPdfDivider {
    if (bounds) {
      assertValidInsertGeometry(bounds);
    }
    const id = `el-${generateRandomId(6)}`;
    const dashArr = bounds?.dashArray ?? (bounds?.dash ? [...bounds.dash] : undefined);
    const rot = bounds?.rotation ?? bounds?.angle;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LINE,
      index: bounds?.index,
      element: {
        id,
        strokeColor: bounds?.strokeColor ?? '#E3E5EA',
        strokeWidth: bounds?.strokeWidth ?? 1,
        dashArray: dashArr,
        transform: {
          left: bounds?.left ?? 48,
          top: bounds?.top ?? 120,
          width: bounds?.width ?? 480,
          height: bounds?.height ?? 8,
          ...(rot !== undefined ? { angle: rot, rotation: rot } : {}),
        },
      } as Partial<IPdfLineElement>,
    });
    return new FPdfDivider(this._pdfModel, this._commandService, this._pageId, id);
  }

  insertAnnotation(options: IInsertPdfAnnotationOptions): FPdfAnnotation;
  insertAnnotation(
    annotationType: PdfAnnotationType,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    options?: { comment?: string; contents?: string; author?: string; color?: string; opacity?: number }
  ): FPdfAnnotation;
  insertAnnotation(
    typeOrOptions: PdfAnnotationType | IInsertPdfAnnotationOptions,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    options?: { comment?: string; contents?: string; author?: string; color?: string; opacity?: number }
  ): FPdfAnnotation {
    const id = `el-${generateRandomId(6)}`;
    if (typeof typeOrOptions === 'object' && typeOrOptions !== null) {
      const opts = typeOrOptions;
      assertValidInsertGeometry(opts);
      const annotType = opts.annotationType ?? opts.type ?? 'highlight';
      if (annotType === 'ink' && opts.ink && (!Array.isArray(opts.ink.paths) || opts.ink.paths.length === 0)) {
        throw new RangeError('[UniverPdfs] INK annotation requires at least one non-empty path.');
      }
      const resolvedColor = opts.color ?? opts.markup?.color ?? opts.ink?.stroke?.color;
      const resolvedOpacity = opts.opacity ?? opts.markup?.opacity ?? opts.ink?.stroke?.opacity;
      if (
        resolvedOpacity !== undefined &&
        (!Number.isFinite(resolvedOpacity) || resolvedOpacity < 0 || resolvedOpacity > 1)
      ) {
        throw new RangeError('[UniverPdfs] Annotation "opacity" must be between 0 and 1.');
      }
      const resolvedComment = opts.comment ?? opts.contents;
      const clonedMarkup = opts.markup ? Tools.deepClone(opts.markup) : undefined;
      const clonedInk = opts.ink ? Tools.deepClone(opts.ink) : undefined;

      this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        unitId: this._pdfModel.getUnitId(),
        pageId: this._pageId,
        elementType: PdfElementType.ANNOTATION,
        index: opts.index,
        element: {
          id,
          annotationType: annotType,
          comment: resolvedComment,
          contents: opts.contents ?? opts.comment,
          author: opts.author,
          color: resolvedColor,
          opacity: resolvedOpacity,
          ...(clonedMarkup ? { markup: clonedMarkup } : {}),
          ...(clonedInk ? { ink: clonedInk } : {}),
          ...(clonedMarkup || clonedInk
            ? {
                metadata: {
                  ...(clonedMarkup ? { markup: clonedMarkup } : {}),
                  ...(clonedInk
                    ? {
                        inkPaths: Tools.deepClone(clonedInk.paths),
                        ...(clonedInk.stroke ? { inkStroke: Tools.deepClone(clonedInk.stroke) } : {}),
                      }
                    : {}),
                },
              }
            : {}),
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

    if (bounds) {
      assertValidInsertGeometry(bounds);
    }
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        id,
        annotationType: typeOrOptions,
        comment: options?.comment ?? options?.contents,
        contents: options?.contents ?? options?.comment,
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
