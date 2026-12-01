import { generateRandomId, type ICommandService, Tools } from '@univerjs/core';
import {
  AddPdfElementCommand,
  type IPdfAnnotationElement,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfPage,
  type IPdfPageSize,
  type IPdfTableColumn,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfTextStyle,
  type PdfAnnotationType,
  PdfElementType,
  type PdfListKind,
  type PdfListPresetId,
  type PdfPageRotation,
  type PdfUnitModel,
  RemovePdfPageCommand,
  RotatePdfPageCommand,
  UpdatePdfPagePropsCommand,
} from '@yudao/univer-pdfs';
import {
  FPdfAnnotation,
  FPdfDivider,
  FPdfImage,
  FPdfImageBuilder,
  FPdfList,
  type FPdfPageElement,
  FPdfTable,
  FPdfTextBox,
  FPdfTextSpan,
  wrapPdfElementFacade,
} from './f-pdf-elements';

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

  insertTextBox(
    content: string,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    style?: Partial<IPdfTextStyle>
  ): FPdfTextBox {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TEXT,
      element: {
        id,
        content,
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

  insertList(
    items: string[],
    options?: {
      kind?: PdfListKind | 'bullet' | 'ordered' | 'check';
      presetId?: PdfListPresetId;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
    }
  ): FPdfList {
    const id = `el-${generateRandomId(6)}`;
    const listType = (options?.kind ?? 'bullet') as 'bullet' | 'ordered' | 'check';
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LIST,
      element: {
        id,
        listType,
        presetId: options?.presetId,
        items: [...items],
        transform: {
          left: options?.left ?? 48,
          top: options?.top ?? 48,
          width: options?.width ?? 260,
          height: options?.height ?? Math.max(40, items.length * 20 + 10),
        },
      } as Partial<IPdfListElement>,
    });
    return new FPdfList(this._pdfModel, this._commandService, this._pageId, id);
  }

  insertTable(
    rowsOrCount: number | unknown[][],
    colsOrHeaders?: number | string[] | IPdfTableColumn[],
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>
  ): FPdfTable {
    const id = `el-${generateRandomId(6)}`;
    let columns: IPdfTableColumn[];
    if (Array.isArray(colsOrHeaders) && colsOrHeaders.length > 0) {
      columns = colsOrHeaders.map((item, idx) =>
        typeof item === 'string'
          ? { id: `col-${idx + 1}`, header: item, field: `col_${idx + 1}`, widthRatio: 1 }
          : { ...item, id: item.id || `col-${idx + 1}`, field: item.field || `col_${idx + 1}` }
      );
    } else {
      const colCount =
        typeof colsOrHeaders === 'number' && colsOrHeaders > 0
          ? Math.floor(colsOrHeaders)
          : Array.isArray(rowsOrCount) && rowsOrCount[0]
            ? Math.max(1, rowsOrCount[0].length)
            : 3;
      columns = Array.from({ length: colCount }, (_, idx) => ({
        id: `col-${idx + 1}`,
        header: `Column ${idx + 1}`,
        field: `col_${idx + 1}`,
        widthRatio: 1,
      }));
    }

    const rows: unknown[][] = Array.isArray(rowsOrCount)
      ? rowsOrCount.map((r) => [...r])
      : Array.from({ length: Math.max(1, Math.floor(rowsOrCount || 2)) }, () =>
          new Array(columns.length).fill('')
        );

    const headerHeight = 26;
    const rowHeight = 24;
    const defaultHeight = headerHeight + rows.length * rowHeight;

    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.TABLE,
      element: {
        id,
        columns,
        rows,
        headerHeight,
        rowHeight,
        avoidOrphanHeader: true,
        transform: {
          left: bounds?.left ?? 48,
          top: bounds?.top ?? 48,
          width: bounds?.width ?? 420,
          height: bounds?.height ?? defaultHeight,
        },
      } as Partial<IPdfTableElement>,
    });
    return new FPdfTable(this._pdfModel, this._commandService, this._pageId, id);
  }

  newImage(): FPdfImageBuilder {
    return new FPdfImageBuilder(this._pdfModel, this._commandService, this._pageId);
  }

  insertImage(
    srcOrBytes: string | Uint8Array,
    bounds?: Partial<{
      left: number;
      top: number;
      width: number;
      height: number;
      fit: 'contain' | 'cover' | 'fill';
      objectPosition: string;
    }>
  ): FPdfImage {
    const builder = this.newImage().setSource(srcOrBytes);
    if (bounds?.left !== undefined || bounds?.top !== undefined) {
      builder.setPosition(bounds.left ?? 48, bounds.top ?? 48);
    }
    if (bounds?.width !== undefined || bounds?.height !== undefined) {
      builder.setSize(bounds.width ?? 180, bounds.height ?? 120);
    }
    if (bounds?.fit) builder.setFit(bounds.fit);
    if (bounds?.objectPosition) builder.setObjectPosition(bounds.objectPosition);
    return builder.build();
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
    }>
  ): FPdfDivider {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.LINE,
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

  insertAnnotation(
    annotationType: PdfAnnotationType,
    bounds?: Partial<{ left: number; top: number; width: number; height: number }>,
    options?: { comment?: string; author?: string; color?: string; opacity?: number }
  ): FPdfAnnotation {
    const id = `el-${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this._pdfModel.getUnitId(),
      pageId: this._pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        id,
        annotationType,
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
   * Searches both editable `TEXT` elements and native imported base-PDF text spans on this page,
   * returning `FPdfTextSpan` instances that support safe `replaceText()`.
   */
  findText(query: string): FPdfTextSpan[] {
    if (!query) return [];
    const results: FPdfTextSpan[] = [];

    for (const tb of this.getTextBoxes()) {
      results.push(...tb.findText(query));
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
