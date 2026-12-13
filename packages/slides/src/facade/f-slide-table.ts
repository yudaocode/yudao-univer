import {
  BooleanNumber,
  generateRandomId,
  HorizontalAlign,
  type ICommandService,
  type IDocumentBody,
  type IDocumentData,
  type Injector,
  type ITextStyle,
  Tools,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  applyTextStyleToTableCell,
  buildFrozenSlideTableTheme,
  documentDataToPlainText,
  type IShapeData,
  type ISlidePlaceholderData,
  type ISlideTableBorder,
  type ISlideTableBuilderInfo,
  type ISlideTableCell,
  type ISlideTableCellBorder,
  type ISlideTableCellSnapshot,
  type ISlideTableCellStyle,
  type ISlideTableColumn,
  type ISlideTableDescription,
  type ISlideTableElement,
  type ISlideTableFill,
  type ISlideTableRange,
  type ISlideTableRow,
  type ISlideTableSnapshot,
  type ISlideTableStyleOptions,
  plainTextToDocumentData,
  type SlideCustomData,
  SlideTableBorderPresetEnum,
  SlideTableFillTypeEnum,
  type SlideTableTextDirectionEnum,
  type SlideTableVerticalAlignEnum,
  type SlideUnitModel,
} from '@yudaocode/univer-slides';
import { FPageElement } from './f-page-element';

function clampTableRange(
  range: ISlideTableRange,
  rowCount: number,
  colCount: number
): ISlideTableRange | null {
  if (rowCount <= 0 || colCount <= 0) return null;
  const startRow = Math.max(0, Math.min(rowCount - 1, Math.min(range.startRow, range.endRow)));
  const endRow = Math.max(0, Math.min(rowCount - 1, Math.max(range.startRow, range.endRow)));
  const startColumn = Math.max(0, Math.min(colCount - 1, Math.min(range.startColumn, range.endColumn)));
  const endColumn = Math.max(0, Math.min(colCount - 1, Math.max(range.startColumn, range.endColumn)));
  return { startRow, endRow, startColumn, endColumn };
}

function isBorderLine(val: unknown): val is ISlideTableBorder {
  return Boolean(val && typeof val === 'object' && ('color' in val || 'width' in val || 'dash' in val));
}

function wrapDocumentBody(body: IDocumentBody): IDocumentData {
  return {
    id: `doc-${generateRandomId(6)}`,
    body: Tools.deepClone(body),
    documentStyle: {
      pageSize: { width: 400, height: 200 },
    },
  };
}

function applyPresetBorderToStyle(
  existing: ISlideTableCellBorder | undefined,
  borderOrCellBorder: ISlideTableBorder | ISlideTableCellBorder,
  preset: SlideTableBorderPresetEnum,
  r: number,
  c: number,
  range: ISlideTableRange
): ISlideTableCellBorder {
  if (!isBorderLine(borderOrCellBorder)) {
    return { ...(existing ?? {}), ...Tools.deepClone(borderOrCellBorder) };
  }
  const line = Tools.deepClone(borderOrCellBorder);
  const next: ISlideTableCellBorder = { ...(existing ?? {}) };
  const isTop = r === range.startRow;
  const isBottom = r === range.endRow;
  const isLeft = c === range.startColumn;
  const isRight = c === range.endColumn;

  switch (preset) {
    case SlideTableBorderPresetEnum.None:
      return {};
    case SlideTableBorderPresetEnum.Top:
      if (isTop) next.top = line;
      break;
    case SlideTableBorderPresetEnum.Bottom:
      if (isBottom) next.bottom = line;
      break;
    case SlideTableBorderPresetEnum.Left:
      if (isLeft) next.left = line;
      break;
    case SlideTableBorderPresetEnum.Right:
      if (isRight) next.right = line;
      break;
    case SlideTableBorderPresetEnum.Outer:
      if (isTop) next.top = line;
      if (isBottom) next.bottom = line;
      if (isLeft) next.left = line;
      if (isRight) next.right = line;
      break;
    case SlideTableBorderPresetEnum.Inner:
      if (!isTop) next.top = line;
      if (!isBottom) next.bottom = line;
      if (!isLeft) next.left = line;
      if (!isRight) next.right = line;
      break;
    case SlideTableBorderPresetEnum.InnerHorizontal:
      if (!isTop) next.top = line;
      if (!isBottom) next.bottom = line;
      break;
    case SlideTableBorderPresetEnum.InnerVertical:
      if (!isLeft) next.left = line;
      if (!isRight) next.right = line;
      break;
    case SlideTableBorderPresetEnum.All:
    default:
      next.top = line;
      next.bottom = line;
      next.left = line;
      next.right = line;
      break;
  }
  return next;
}

export class FSlideTableBuilder extends FBase {
  readonly unitId: string;
  readonly subUnitId: string;
  elementId: string;
  tableId: string;
  element: ISlideTableBuilderInfo['element'];
  table: ISlideTableSnapshot;

  constructor(unitId: string, subUnitId: string, initial?: ISlideTableBuilderInfo) {
    super();
    this.unitId = unitId;
    this.subUnitId = subUnitId;
    if (initial) {
      const cloned = Tools.deepClone(initial);
      this.elementId = cloned.elementId || cloned.element.id || `el-${generateRandomId(6)}`;
      this.tableId = cloned.tableId || cloned.table.id || `tbl-${generateRandomId(6)}`;
      this.element = {
        ...cloned.element,
        id: this.elementId,
        tableId: this.tableId,
        transform: {
          left: cloned.element.transform?.left ?? cloned.element.x ?? 80,
          top: cloned.element.transform?.top ?? cloned.element.y ?? 140,
          width: cloned.element.transform?.width ?? cloned.element.width ?? 600,
          height: cloned.element.transform?.height ?? cloned.element.height ?? 180,
          rotation: cloned.element.transform?.rotation ?? cloned.element.rotation ?? 0,
        },
      };
      this.table = cloned.table;
    } else {
      this.elementId = `el-${generateRandomId(6)}`;
      this.tableId = `tbl-${generateRandomId(6)}`;
      const rows = 3;
      const cols = 3;
      this.element = {
        id: this.elementId,
        type: 'table',
        tableId: this.tableId,
        transform: {
          left: 80,
          top: 140,
          width: 600,
          height: 180,
          rotation: 0,
        },
      };
      this.table = {
        id: this.tableId,
        rows,
        columns: cols,
        rowHeights: Array.from({ length: rows }, () => 60),
        colWidths: Array.from({ length: cols }, () => 200),
        cells: Array.from({ length: rows }, () =>
          Array.from({ length: cols }, () => ({ text: '' }))
        ),
        styleId: 'univerPrimaryHeaderBandedRows',
        options: { firstRow: true, bandRow: true },
      };
    }
  }

  private _getTransform(): Required<Pick<NonNullable<ISlideTableBuilderInfo['element']['transform']>, 'left' | 'top' | 'width' | 'height' | 'rotation'>> {
    const tf = this.element.transform ?? {};
    const ensured = {
      left: tf.left ?? 80,
      top: tf.top ?? 140,
      width: tf.width ?? 600,
      height: tf.height ?? 180,
      rotation: tf.rotation ?? 0,
    };
    this.element.transform = ensured;
    return ensured;
  }

  private _ensureGridSize(rows: number, cols: number): void {
    const rCount = Math.max(1, rows);
    const cCount = Math.max(1, cols);
    const tf = this._getTransform();
    const defaultRowH = tf.height / rCount;
    const defaultColW = tf.width / cCount;

    while (this.table.rowHeights.length < rCount) {
      this.table.rowHeights.push(Math.max(20, Math.round(defaultRowH)));
    }
    if (this.table.rowHeights.length > rCount) {
      this.table.rowHeights = this.table.rowHeights.slice(0, rCount);
    }

    while (this.table.colWidths.length < cCount) {
      this.table.colWidths.push(Math.max(30, Math.round(defaultColW)));
    }
    if (this.table.colWidths.length > cCount) {
      this.table.colWidths = this.table.colWidths.slice(0, cCount);
    }

    this.table.rows = rCount;
    this.table.columns = cCount;

    const nextCells: ISlideTableCell[][] = [];
    for (let r = 0; r < rCount; r++) {
      const prevRow = this.table.cells[r] ?? [];
      const rowArr: ISlideTableCell[] = [];
      for (let c = 0; c < cCount; c++) {
        rowArr.push(prevRow[c] ? Tools.deepClone(prevRow[c]) : { text: '' });
      }
      nextCells.push(rowArr);
    }
    this.table.cells = nextCells;
  }

  setValues(values: Array<Array<string | number | boolean | null | undefined>>): this {
    const rCount = Math.max(1, values.length);
    const cCount = Math.max(1, ...values.map((r) => r.length));
    this._ensureGridSize(rCount, cCount);
    for (let r = 0; r < rCount; r++) {
      for (let c = 0; c < cCount; c++) {
        const raw = values[r]?.[c];
        this.table.cells[r][c].text = raw === null || raw === undefined ? '' : String(raw);
      }
    }
    const tf = this._getTransform();
    const evenH = Number((tf.height / rCount).toFixed(2));
    const evenW = Number((tf.width / cCount).toFixed(2));
    this.table.rowHeights = Array.from({ length: rCount }, () => evenH);
    this.table.colWidths = Array.from({ length: cCount }, () => evenW);
    return this;
  }

  setRichTextValues(values: Array<Array<IDocumentBody | null | undefined>>): this {
    const rCount = Math.max(1, values.length);
    const cCount = Math.max(1, ...values.map((r) => r.length));
    this._ensureGridSize(rCount, cCount);
    for (let r = 0; r < rCount; r++) {
      for (let c = 0; c < cCount; c++) {
        const body = values[r]?.[c];
        if (body) {
          const doc = wrapDocumentBody(body);
          this.table.cells[r][c].textData = doc;
          this.table.cells[r][c].text = documentDataToPlainText(doc);
        }
      }
    }
    return this;
  }

  setTextData(values: Array<Array<IDocumentData | null | undefined>>): this {
    const rCount = Math.max(1, values.length);
    const cCount = Math.max(1, ...values.map((r) => r.length));
    this._ensureGridSize(rCount, cCount);
    for (let r = 0; r < rCount; r++) {
      for (let c = 0; c < cCount; c++) {
        const doc = values[r]?.[c];
        if (doc) {
          this.table.cells[r][c].textData = Tools.deepClone(doc);
          this.table.cells[r][c].text = documentDataToPlainText(doc);
        }
      }
    }
    return this;
  }

  setRows(rows: number | ISlideTableRow[]): this {
    const cCount = Math.max(1, this.table.columns);
    if (typeof rows === 'number') {
      this._ensureGridSize(rows, cCount);
    } else {
      this._ensureGridSize(rows.length, cCount);
      this.table.rowHeights = rows.map((r) => Math.max(10, r.height));
    }
    return this;
  }

  setColumns(columns: number | ISlideTableColumn[]): this {
    const rCount = Math.max(1, this.table.rows);
    if (typeof columns === 'number') {
      this._ensureGridSize(rCount, columns);
    } else {
      this._ensureGridSize(rCount, columns.length);
      this.table.colWidths = columns.map((c) => Math.max(10, c.width));
    }
    return this;
  }

  setColumnWidth(columnIndex: number, width: number): this {
    if (columnIndex >= 0 && columnIndex < this.table.colWidths.length) {
      this.table.colWidths[columnIndex] = Math.max(10, width);
      const tf = this._getTransform();
      tf.width = this.table.colWidths.reduce((s, w) => s + w, 0);
    }
    return this;
  }

  setRowHeight(rowIndex: number, height: number): this {
    if (rowIndex >= 0 && rowIndex < this.table.rowHeights.length) {
      this.table.rowHeights[rowIndex] = Math.max(10, height);
      const tf = this._getTransform();
      tf.height = this.table.rowHeights.reduce((s, h) => s + h, 0);
    }
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    const tf = this._getTransform();
    tf.left = left;
    tf.top = top;
    return this;
  }

  setSize(width: number, height: number): this {
    const nextW = Math.max(20, width);
    const nextH = Math.max(20, height);
    const tf = this._getTransform();
    const oldW = this.table.colWidths.reduce((s, w) => s + w, 0) || tf.width || 1;
    const oldH = this.table.rowHeights.reduce((s, h) => s + h, 0) || tf.height || 1;
    const sx = nextW / oldW;
    const sy = nextH / oldH;
    tf.width = nextW;
    tf.height = nextH;
    this.table.colWidths = this.table.colWidths.map((w) => Number((w * sx).toFixed(2)));
    this.table.rowHeights = this.table.rowHeights.map((h) => Number((h * sy).toFixed(2)));
    return this;
  }

  setRotation(rotation: number): this {
    const tf = this._getTransform();
    tf.rotation = rotation;
    return this;
  }

  setCellStyles(styles: Array<Array<ISlideTableCellStyle | undefined>>): this {
    for (let r = 0; r < Math.min(styles.length, this.table.cells.length); r++) {
      for (let c = 0; c < Math.min(styles[r]?.length ?? 0, this.table.cells[r].length); c++) {
        const st = styles[r]?.[c];
        if (st) {
          this.table.cells[r][c].style = {
            ...(this.table.cells[r][c].style ?? {}),
            ...Tools.deepClone(st),
          };
        }
      }
    }
    return this;
  }

  setStyleId(styleId: string | null): this {
    this.table.styleId = styleId;
    return this;
  }

  setOptions(options: ISlideTableStyleOptions): this {
    this.table.options = { ...(this.table.options ?? {}), ...Tools.deepClone(options) };
    return this;
  }

  setPlaceholder(placeholder: ISlidePlaceholderData): this {
    this.element.placeholder = Tools.deepClone(placeholder);
    return this;
  }

  setName(name: string): this {
    this.element.name = name;
    this.table.name = name;
    return this;
  }

  setDescription(description: string): this {
    this.element.description = description;
    this.table.description = description;
    return this;
  }

  setCustom(custom: SlideCustomData): this {
    this.element.custom = Tools.deepClone(custom);
    this.table.custom = Tools.deepClone(custom);
    return this;
  }

  build(): ISlideTableBuilderInfo {
    const elementId = this.element.id || this.elementId;
    const tableId = this.table.id || this.tableId;
    return Tools.deepClone({
      unitId: this.unitId,
      subUnitId: this.subUnitId,
      elementId,
      tableId,
      element: {
        ...this.element,
        id: elementId,
        tableId,
      },
      table: {
        ...this.table,
        id: tableId,
      },
    });
  }
}

export class FSlideTableCell extends FBase {
  constructor(
    private readonly _table: FSlideTable,
    private readonly _row: number,
    private readonly _col: number
  ) {
    super();
  }

  getRow(): number {
    return this._row;
  }

  getColumn(): number {
    return this._col;
  }

  getRowIndex(): number {
    return this._row;
  }

  getColumnIndex(): number {
    return this._col;
  }

  getTable(): FSlideTable {
    return this._table;
  }

  getData(): ISlideTableCell | undefined {
    const cell = this._table.getTableData()?.cells?.[this._row]?.[this._col];
    return cell ? Tools.deepClone(cell) : undefined;
  }

  getText(): string {
    return this._table.getCellText(this._row, this._col);
  }

  setText(text: string): boolean {
    return this._table.setCellText(this._row, this._col, text);
  }

  mergeTo(rowSpan: number, colSpan: number): this {
    this._table.mergeCells({
      startRow: this._row,
      endRow: this._row + Math.max(1, rowSpan) - 1,
      startColumn: this._col,
      endColumn: this._col + Math.max(1, colSpan) - 1,
    });
    return this;
  }

  unmerge(): this {
    this._table.unmergeCell(this._row, this._col);
    return this;
  }

  setStyle(style: ISlideTableCellStyle): this {
    this._table.setCellStyle({ row: this._row, column: this._col }, style);
    return this;
  }

  getStyle(): ISlideTableCellStyle {
    return this._table.getCellStyle(this._row, this._col);
  }

  setBackgroundColor(color: string): this {
    this._table.setCellBackground(this._table.getCellRange(this._row, this._col), color);
    return this;
  }

  clearBackground(): this {
    this._table.clearCellBackground(this._table.getCellRange(this._row, this._col));
    return this;
  }

  setFill(fill: ISlideTableFill | null): this {
    this._table.setCellFill(this._table.getCellRange(this._row, this._col), fill);
    return this;
  }

  setBorder(
    border: ISlideTableBorder | ISlideTableCellBorder,
    preset = SlideTableBorderPresetEnum.All
  ): this {
    this._table.setBorder(this._table.getCellRange(this._row, this._col), border, preset);
    return this;
  }

  getRichText(): IDocumentBody | undefined {
    return this._table.getCellRichText(this._row, this._col);
  }

  setRichText(richText: IDocumentBody): this {
    this._table.setCellRichText(this._row, this._col, richText);
    return this;
  }

  getTextData(): IDocumentData | undefined {
    return this._table.getCellTextData(this._row, this._col);
  }

  setTextData(textData: IDocumentData): this {
    this._table.setCellTextData(this._row, this._col, textData);
    return this;
  }
}

export class FSlideTableRange extends FBase implements ISlideTableRange {
  readonly startRow: number;
  readonly endRow: number;
  readonly startColumn: number;
  readonly endColumn: number;
  readonly rowSpan: number;
  readonly colSpan: number;

  constructor(
    private readonly _table: FSlideTable,
    startRow: number,
    startColumn: number,
    rowSpan = 1,
    colSpan = 1
  ) {
    super();
    const rs = Math.max(1, rowSpan);
    const cs = Math.max(1, colSpan);
    this.startRow = startRow;
    this.startColumn = startColumn;
    this.rowSpan = rs;
    this.colSpan = cs;
    this.endRow = startRow + rs - 1;
    this.endColumn = startColumn + cs - 1;
  }

  getTable(): FSlideTable {
    return this._table;
  }

  getStartRow(): number {
    return this.startRow;
  }

  getEndRow(): number {
    return this.endRow;
  }

  getStartColumn(): number {
    return this.startColumn;
  }

  getEndColumn(): number {
    return this.endColumn;
  }

  getRowSpan(): number {
    return this.rowSpan;
  }

  getColumnSpan(): number {
    return this.colSpan;
  }

  getRange(): {
    startRow: number;
    endRow: number;
    startColumn: number;
    endColumn: number;
    rowSpan: number;
    colSpan: number;
  } {
    return {
      startRow: this.startRow,
      endRow: this.endRow,
      startColumn: this.startColumn,
      endColumn: this.endColumn,
      rowSpan: this.rowSpan,
      colSpan: this.colSpan,
    };
  }

  setText(text: string): this {
    this._table.setCellText(this.startRow, this.startColumn, text);
    return this;
  }

  setFillColor(color: string): this {
    this._table.setCellBackground(this, color);
    return this;
  }

  setBackgroundColor(color: string): this {
    this._table.setCellBackground(this, color);
    return this;
  }

  merge(): this {
    this._table.mergeCells(this);
    return this;
  }

  unmerge(): this {
    this._table.unmergeCell(this.startRow, this.startColumn);
    return this;
  }
}

export class FSlideTable extends FPageElement {
  constructor(
    model: SlideUnitModel,
    commandService: ICommandService,
    slideId: string,
    elementId: string,
    injector?: Injector
  ) {
    super(model, commandService, slideId, elementId, undefined, injector);
  }

  override get elementId(): string {
    return this._elementId;
  }

  override get unitId(): string {
    return this._model.getUnitId();
  }

  override get subUnitId(): string {
    return this._slideId;
  }

  override get slideModel(): SlideUnitModel {
    return this._model;
  }

  override get injector(): Injector {
    return super.injector;
  }

  override getName(): string {
    return this.getTableData()?.name ?? '';
  }

  override setName(name: string): this {
    return this.setTableName(name);
  }

  override getDescription(): string {
    const tbl = this.getTableData();
    return tbl?.description ?? tbl?.altText ?? '';
  }

  override setDescription(description: string): this {
    return this.setTableDescription(description);
  }

  override setPosition(left: number, top: number): this {
    return this.setTransform({ left, top });
  }

  override setSize(width: number, height: number): this {
    return this.resize(width, height);
  }

  override isSelectable(): boolean {
    return super.isSelectable();
  }

  override setSelectable(selectable: boolean): this {
    return super.setSelectable(selectable);
  }

  override isVisible(): boolean {
    return super.isVisible();
  }

  override setVisible(visible: boolean): this {
    return super.setVisible(visible);
  }

  override getRichText(): string {
    const tbl = this.getTableData();
    if (!tbl) return '';
    if (tbl.shapeData?.shapeText?.text !== undefined) {
      return tbl.shapeData.shapeText.text;
    }
    if (tbl.shapeData?.shapeText?.dataModel?.doc) {
      return documentDataToPlainText(tbl.shapeData.shapeText.dataModel.doc);
    }
    return (tbl.cells ?? [])
      .map((row) =>
        (row ?? [])
          .filter((cell) => !cell?.mergedInto)
          .map((cell) => cell?.text ?? '')
          .join('\t')
      )
      .join('\n');
  }

  override setRichText(text: string | Record<string, unknown>): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    let plain = '';
    let doc: IDocumentData | undefined;
    if (typeof text === 'string') {
      plain = text;
      doc = plainTextToDocumentData(plain);
    } else if (text && typeof text === 'object') {
      if ('body' in text && text.body && typeof text.body === 'object') {
        doc = Tools.deepClone(text as unknown as IDocumentData);
        plain = documentDataToPlainText(doc);
      } else if ('dataStream' in text && typeof text.dataStream === 'string') {
        plain = text.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n');
        doc = plainTextToDocumentData(plain);
      } else if ('text' in text && typeof text.text === 'string') {
        plain = text.text;
        doc = plainTextToDocumentData(plain);
      } else {
        plain = JSON.stringify(text);
        doc = plainTextToDocumentData(plain);
      }
    }
    const nextShapeData: IShapeData = {
      ...(tbl.shapeData ? Tools.deepClone(tbl.shapeData) : {}),
      shapeText: {
        ...(tbl.shapeData?.shapeText ? Tools.deepClone(tbl.shapeData.shapeText) : {}),
        isRichText: typeof text !== 'string',
        isHorizontal: true,
        text: plain,
        ...(doc ? { dataModel: { doc } } : {}),
      },
    };
    const patch: Partial<ISlideTableElement> = { shapeData: nextShapeData };
    if (plain.includes('\t') && Array.isArray(tbl.cells)) {
      const nextCells = Tools.deepClone(tbl.cells);
      const lines = plain.split('\n');
      for (let r = 0; r < Math.min(lines.length, nextCells.length); r++) {
        const parts = lines[r].split('\t');
        for (let c = 0; c < Math.min(parts.length, nextCells[r].length); c++) {
          if (!nextCells[r][c]?.mergedInto) {
            nextCells[r][c] = {
              ...(nextCells[r][c] ?? { text: '' }),
              text: parts[c],
            };
          }
        }
      }
      patch.cells = nextCells;
    }
    this._patchElement(patch);
    return this;
  }

  getTableData(): ISlideTableElement | undefined {
    const el = this.getData();
    return el && el.type === 'table' ? el : undefined;
  }

  getTableId(): string {
    const tbl = this.getTableData();
    return tbl?.tableId ?? `tbl-${this._elementId}`;
  }

  getRowCount(): number {
    const tbl = this.getTableData();
    return tbl ? (tbl.rows ?? tbl.cells.length) : 0;
  }

  getColumnCount(): number {
    const tbl = this.getTableData();
    return tbl ? (tbl.cols ?? (tbl.cells[0]?.length ?? 0)) : 0;
  }

  getTableRange(): FSlideTableRange {
    return new FSlideTableRange(
      this,
      0,
      0,
      Math.max(1, this.getRowCount()),
      Math.max(1, this.getColumnCount())
    );
  }

  getRowsRange(startRow: number, count = 1): FSlideTableRange {
    const maxR = Math.max(0, this.getRowCount() - 1);
    const sr = Math.max(0, Math.min(maxR, startRow));
    const er = Math.max(sr, Math.min(maxR, sr + Math.max(1, count) - 1));
    return new FSlideTableRange(
      this,
      sr,
      0,
      er - sr + 1,
      Math.max(1, this.getColumnCount())
    );
  }

  getColumnsRange(startColumn: number, count = 1): FSlideTableRange {
    const maxC = Math.max(0, this.getColumnCount() - 1);
    const sc = Math.max(0, Math.min(maxC, startColumn));
    const ec = Math.max(sc, Math.min(maxC, sc + Math.max(1, count) - 1));
    return new FSlideTableRange(
      this,
      0,
      sc,
      Math.max(1, this.getRowCount()),
      ec - sc + 1
    );
  }

  getCellRange(row: number, column: number): FSlideTableRange {
    const tbl = this.getTableData();
    const cells = tbl?.cells;
    if (!cells || row < 0 || column < 0) {
      return new FSlideTableRange(this, row, column, 1, 1);
    }

    let anchorRow = row;
    let anchorCol = column;
    const cell = cells[row]?.[column];
    if (cell?.mergedInto) {
      anchorRow = cell.mergedInto.r;
      anchorCol = cell.mergedInto.c;
    } else {
      // Fallback scan for master cells defining rowSpan/colSpan without explicit mergedInto on covered slave cells
      outer: for (let mr = 0; mr <= Math.min(row, cells.length - 1); mr++) {
        const mRow = cells[mr];
        if (!mRow) continue;
        for (let mc = 0; mc <= Math.min(column, mRow.length - 1); mc++) {
          if (mr === row && mc === column) continue;
          const mCell = mRow[mc];
          if (!mCell || mCell.mergedInto) continue;
          const rs = Math.max(1, mCell.rowSpan ?? 1);
          const cs = Math.max(1, mCell.colSpan ?? 1);
          if ((rs > 1 || cs > 1) && mr + rs > row && mc + cs > column) {
            anchorRow = mr;
            anchorCol = mc;
            break outer;
          }
        }
      }
    }

    const masterCell = cells[anchorRow]?.[anchorCol];
    const rowSpan = Math.max(1, masterCell?.rowSpan ?? 1);
    const colSpan = Math.max(1, masterCell?.colSpan ?? 1);
    return new FSlideTableRange(this, anchorRow, anchorCol, rowSpan, colSpan);
  }

  getCell(r: number, c: number): FSlideTableCell {
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    if (r < 0 || c < 0 || r >= rowCount || c >= colCount) {
      return null as unknown as FSlideTableCell;
    }
    return new FSlideTableCell(this, r, c);
  }

  getCellData(row: number, column: number): ISlideTableCellSnapshot | undefined {
    const c = this.getTableData()?.cells?.[row]?.[column];
    if (!c) return undefined;
    return {
      ...Tools.deepClone(c),
      text: c.text ?? '',
      rowSpan: c.rowSpan ?? 1,
      colSpan: c.colSpan ?? 1,
      merged: Boolean(c.mergedInto),
      style: this.getCellStyle(row, column),
    };
  }

  getCellText(row: number, column: number): string {
    return this.getTableData()?.cells?.[row]?.[column]?.text ?? '';
  }

  setCellText(r: number, c: number, text: string): boolean;
  setCellText(range: ISlideTableRange, text: string): this;
  setCellText(
    rOrRange: number | ISlideTableRange,
    cOrText: number | string,
    maybeText?: string
  ): boolean | this {
    const tbl = this.getTableData();
    if (typeof rOrRange === 'object' && rOrRange !== null) {
      if (!tbl) return this;
      const textVal = String(cOrText ?? '');
      this._mutateCells(rOrRange, (cell) => {
        cell.text = textVal;
        if (cell.textData) {
          cell.textData = plainTextToDocumentData(textVal);
        }
      });
      return this;
    }

    if (!tbl) return false;
    const r = rOrRange;
    const c = Number(cOrText);
    const text = String(maybeText ?? '');
    const rowCount = tbl.rows ?? tbl.cells.length;
    const colCount = tbl.cols ?? (tbl.cells[0]?.length ?? 0);
    if (r < 0 || c < 0 || r >= rowCount || c >= colCount) return false;

    const nextCells = Tools.deepClone(tbl.cells);
    if (!nextCells[r]) {
      nextCells[r] = Array.from({ length: colCount }, () => ({ text: '' }));
    }
    nextCells[r][c] = {
      ...(nextCells[r][c] ?? { text: '' }),
      text,
    };

    return this._patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
  }

  getCellRichText(row: number, column: number): IDocumentBody | undefined {
    const doc = this.getCellTextData(row, column);
    return doc?.body ? Tools.deepClone(doc.body) : undefined;
  }

  setCellRichText(row: number, column: number, richText: IDocumentBody): this;
  setCellRichText(range: ISlideTableRange, richText: IDocumentBody): this;
  setCellRichText(
    rowOrRange: number | ISlideTableRange,
    colOrBody: number | IDocumentBody,
    maybeBody?: IDocumentBody
  ): this {
    const range: ISlideTableRange =
      typeof rowOrRange === 'number'
        ? this.getCellRange(rowOrRange, Number(colOrBody))
        : rowOrRange;
    const body = (typeof rowOrRange === 'number' ? maybeBody : colOrBody) as IDocumentBody | undefined;
    if (!body) return this;
    this._mutateCells(range, (cell) => {
      const doc = wrapDocumentBody(body);
      cell.textData = doc;
      cell.text = documentDataToPlainText(doc);
    });
    return this;
  }

  getCellTextData(row: number, column: number): IDocumentData | undefined {
    const cell = this.getTableData()?.cells?.[row]?.[column];
    if (!cell) return undefined;
    if (cell.textData) return Tools.deepClone(cell.textData);
    return plainTextToDocumentData(cell.text ?? '');
  }

  setCellTextData(row: number, column: number, textData: IDocumentData): this;
  setCellTextData(range: ISlideTableRange, textData: IDocumentData): this;
  setCellTextData(
    rowOrRange: number | ISlideTableRange,
    colOrDoc: number | IDocumentData,
    maybeDoc?: IDocumentData
  ): this {
    const range: ISlideTableRange =
      typeof rowOrRange === 'number'
        ? this.getCellRange(rowOrRange, Number(colOrDoc))
        : rowOrRange;
    const doc = (typeof rowOrRange === 'number' ? maybeDoc : colOrDoc) as IDocumentData | undefined;
    if (!doc) return this;
    this._mutateCells(range, (cell) => {
      cell.textData = Tools.deepClone(doc);
      cell.text = documentDataToPlainText(doc);
    });
    return this;
  }

  getCellStyle(row: number, column: number): ISlideTableCellStyle {
    const cell = this.getTableData()?.cells?.[row]?.[column];
    if (!cell) return {};
    const style: ISlideTableCellStyle = cell.style ? Tools.deepClone(cell.style) : {};
    if (cell.bg && !style.fill) {
      style.fill = { type: SlideTableFillTypeEnum.Solid, color: cell.bg };
    }
    if ((cell.color || cell.fontSize || cell.bold || cell.italic) && !style.textStyle) {
      style.textStyle = {
        ...(cell.fontSize ? { fs: cell.fontSize } : {}),
        ...(cell.bold ? { bl: BooleanNumber.TRUE } : {}),
        ...(cell.italic ? { it: BooleanNumber.TRUE } : {}),
        ...(cell.color ? { cl: { rgb: cell.color } } : {}),
      };
    }
    return style;
  }

  setCellStyle(
    target: ISlideTableRange | { row: number; column: number },
    style: ISlideTableCellStyle
  ): this {
    const range: ISlideTableRange =
      'row' in target ? this.getCellRange(target.row, target.column) : target;
    this._mutateCells(range, (cell) => {
      cell.style = { ...(cell.style ?? {}), ...Tools.deepClone(style) };
      if (style.fill) {
        if (style.fill.type === SlideTableFillTypeEnum.Solid && style.fill.color) {
          cell.bg = style.fill.color;
        } else if (style.fill.type === SlideTableFillTypeEnum.None) {
          delete cell.bg;
        }
      }
      if (style.textStyle) {
        const synced = applyTextStyleToTableCell(cell, style.textStyle);
        Object.assign(cell, synced);
      }
      if (style.horizontalAlign !== undefined) {
        cell.align =
          style.horizontalAlign === HorizontalAlign.CENTER
            ? 'center'
            : style.horizontalAlign === HorizontalAlign.RIGHT
              ? 'right'
              : 'left';
      }
      if (style.verticalAlign !== undefined) {
        cell.verticalAlign =
          style.verticalAlign === 'middle'
            ? 'middle'
            : style.verticalAlign === 'bottom'
              ? 'bottom'
              : 'top';
      }
    });
    return this;
  }

  setCellTextStyle(target: ISlideTableRange, textStyle: ITextStyle): this {
    this._mutateCells(target, (cell) => {
      const mergedTs: ITextStyle = {
        ...(cell.style?.textStyle ?? {}),
        ...Tools.deepClone(textStyle),
      };
      cell.style = { ...(cell.style ?? {}), textStyle: mergedTs };
      const synced = applyTextStyleToTableCell(cell, mergedTs);
      Object.assign(cell, synced);
    });
    return this;
  }

  setCellBackground(target: ISlideTableRange, color: string): this {
    this._mutateCells(target, (cell) => {
      cell.bg = color;
      cell.style = {
        ...(cell.style ?? {}),
        fill: { type: SlideTableFillTypeEnum.Solid, color },
      };
    });
    return this;
  }

  clearCellBackground(target: ISlideTableRange): this {
    this._mutateCells(target, (cell) => {
      delete cell.bg;
      if (cell.style) {
        cell.style = { ...cell.style, fill: { type: SlideTableFillTypeEnum.None } };
      }
    });
    return this;
  }

  setCellFill(target: ISlideTableRange, fill: ISlideTableFill | null): this {
    this._mutateCells(target, (cell) => {
      if (!fill || fill.type === SlideTableFillTypeEnum.None) {
        delete cell.bg;
        cell.style = { ...(cell.style ?? {}), fill: { type: SlideTableFillTypeEnum.None } };
      } else {
        cell.style = { ...(cell.style ?? {}), fill: Tools.deepClone(fill) };
        if (fill.type === SlideTableFillTypeEnum.Solid && fill.color) {
          cell.bg = fill.color;
        }
      }
    });
    return this;
  }

  setCellTextColor(target: ISlideTableRange, color: string): this {
    this._mutateCells(target, (cell) => {
      cell.color = color;
      cell.style = {
        ...(cell.style ?? {}),
        textStyle: {
          ...(cell.style?.textStyle ?? {}),
          cl: { rgb: color },
        },
      };
    });
    return this;
  }

  setCellTextFill(target: ISlideTableRange, fill: ISlideTableFill | null): this {
    this._mutateCells(target, (cell) => {
      cell.style = {
        ...(cell.style ?? {}),
        textFill: fill ? Tools.deepClone(fill) : undefined,
      };
      if (fill?.type === SlideTableFillTypeEnum.Solid && fill.color) {
        cell.color = fill.color;
      }
    });
    return this;
  }

  setCellHorizontalAlign(
    target: ISlideTableRange,
    align: HorizontalAlign | 'left' | 'center' | 'right'
  ): this {
    const mapped: 'left' | 'center' | 'right' =
      align === HorizontalAlign.CENTER || align === 'center'
        ? 'center'
        : align === HorizontalAlign.RIGHT || align === 'right'
          ? 'right'
          : 'left';
    const enumVal =
      mapped === 'center'
        ? HorizontalAlign.CENTER
        : mapped === 'right'
          ? HorizontalAlign.RIGHT
          : HorizontalAlign.LEFT;
    this._mutateCells(target, (cell) => {
      cell.align = mapped;
      cell.style = { ...(cell.style ?? {}), horizontalAlign: enumVal };
    });
    return this;
  }

  setCellVerticalAlign(
    target: ISlideTableRange,
    align: SlideTableVerticalAlignEnum | 'top' | 'middle' | 'bottom'
  ): this {
    const mapped: 'top' | 'middle' | 'bottom' =
      align === 'middle' ? 'middle' : align === 'bottom' ? 'bottom' : 'top';
    this._mutateCells(target, (cell) => {
      cell.verticalAlign = mapped;
      cell.style = {
        ...(cell.style ?? {}),
        verticalAlign: align as SlideTableVerticalAlignEnum,
      };
    });
    return this;
  }

  setCellTextDirection(target: ISlideTableRange, direction: SlideTableTextDirectionEnum): this {
    this._mutateCells(target, (cell) => {
      cell.style = { ...(cell.style ?? {}), textDirection: direction };
    });
    return this;
  }

  mergeCells(range: ISlideTableRange): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const clamped = clampTableRange(range, this.getRowCount(), this.getColumnCount());
    if (!clamped) return this;
    const rowSpan = clamped.endRow - clamped.startRow + 1;
    const colSpan = clamped.endColumn - clamped.startColumn + 1;
    if (rowSpan <= 1 && colSpan <= 1) return this;

    const nextCells = Tools.deepClone(tbl.cells);
    for (let r = clamped.startRow; r <= clamped.endRow; r++) {
      for (let c = clamped.startColumn; c <= clamped.endColumn; c++) {
        if (!nextCells[r]?.[c]) continue;
        if (r === clamped.startRow && c === clamped.startColumn) {
          nextCells[r][c].rowSpan = rowSpan;
          nextCells[r][c].colSpan = colSpan;
          delete nextCells[r][c].mergedInto;
        } else {
          delete nextCells[r][c].rowSpan;
          delete nextCells[r][c].colSpan;
          nextCells[r][c].mergedInto = {
            r: clamped.startRow,
            c: clamped.startColumn,
          };
        }
      }
    }
    this._patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
    return this;
  }

  unmergeCell(row: number, column: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const nextCells = Tools.deepClone(tbl.cells);
    const targetCell = nextCells[row]?.[column];
    if (!targetCell) return this;

    const anchorRow = targetCell.mergedInto ? targetCell.mergedInto.r : row;
    const anchorCol = targetCell.mergedInto ? targetCell.mergedInto.c : column;
    const anchor = nextCells[anchorRow]?.[anchorCol];
    if (!anchor) return this;

    const rSpan = Math.max(1, anchor.rowSpan ?? 1);
    const cSpan = Math.max(1, anchor.colSpan ?? 1);
    delete anchor.rowSpan;
    delete anchor.colSpan;
    delete anchor.mergedInto;

    for (let r = anchorRow; r < Math.min(nextCells.length, anchorRow + rSpan); r++) {
      for (let c = anchorCol; c < Math.min(nextCells[r]?.length ?? 0, anchorCol + cSpan); c++) {
        if (nextCells[r]?.[c]) {
          delete nextCells[r][c].mergedInto;
          delete nextCells[r][c].rowSpan;
          delete nextCells[r][c].colSpan;
        }
      }
    }
    this._patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
    return this;
  }

  setColumnWidth(columnIndex: number, width: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const colCount = this.getColumnCount();
    if (columnIndex < 0 || columnIndex >= colCount) return this;
    const nextColWidths = [...tbl.colWidths];
    while (nextColWidths.length < colCount) {
      nextColWidths.push(tbl.width / Math.max(1, colCount));
    }
    nextColWidths[columnIndex] = Math.max(10, width);
    const totalW = Number(nextColWidths.reduce((s, w) => s + w, 0).toFixed(2));
    this._patchElement({
      colWidths: nextColWidths,
      width: totalW,
    } as Partial<ISlideTableElement>);
    return this;
  }

  setRowHeight(rowIndex: number, height: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const rowCount = this.getRowCount();
    if (rowIndex < 0 || rowIndex >= rowCount) return this;
    const nextRowHeights = [...tbl.rowHeights];
    while (nextRowHeights.length < rowCount) {
      nextRowHeights.push(tbl.height / Math.max(1, rowCount));
    }
    nextRowHeights[rowIndex] = Math.max(10, height);
    const totalH = Number(nextRowHeights.reduce((s, h) => s + h, 0).toFixed(2));
    this._patchElement({
      rowHeights: nextRowHeights,
      height: totalH,
    } as Partial<ISlideTableElement>);
    return this;
  }

  setBorder(
    target: ISlideTableRange,
    border: ISlideTableBorder | ISlideTableCellBorder,
    preset = SlideTableBorderPresetEnum.All
  ): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const clamped = clampTableRange(target, this.getRowCount(), this.getColumnCount());
    if (!clamped) return this;

    const nextCells = Tools.deepClone(tbl.cells);
    for (let r = clamped.startRow; r <= clamped.endRow; r++) {
      for (let c = clamped.startColumn; c <= clamped.endColumn; c++) {
        const cell = nextCells[r]?.[c];
        if (!cell) continue;
        cell.style = {
          ...(cell.style ?? {}),
          borders: applyPresetBorderToStyle(cell.style?.borders, border, preset, r, c, clamped),
        };
      }
    }
    const borderColor = isBorderLine(border) ? border.color : border.top?.color;
    this._patchElement({
      cells: nextCells,
      ...(borderColor ? { borderColor } : {}),
    } as Partial<ISlideTableElement>);
    return this;
  }

  setTableBorder(
    border: ISlideTableBorder | ISlideTableCellBorder,
    preset = SlideTableBorderPresetEnum.All
  ): this {
    return this.setBorder(this.getTableRange(), border, preset);
  }

  setTableBackground(colorOrFill: string | ISlideTableFill | null): this {
    if (typeof colorOrFill === 'string') {
      return this.setCellBackground(this.getTableRange(), colorOrFill);
    }
    return this.setCellFill(this.getTableRange(), colorOrFill);
  }

  setTableStyle(style: ISlideTableCellStyle): this {
    return this.setCellStyle(this.getTableRange(), style);
  }

  setStyleId(styleId: string | null): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const frozen = styleId
      ? buildFrozenSlideTableTheme(styleId, this._model.save().theme)
      : undefined;
    this._patchElement({
      styleId,
      ...(frozen
        ? {
            frozenTheme: frozen,
            headerBg: frozen.headerBg,
            headerColor: frozen.headerTextColor,
            zebraBg: frozen.bandRowBg,
            borderColor: frozen.borderColor,
          }
        : {}),
    } as Partial<ISlideTableElement>);
    return this;
  }

  setOptions(options: ISlideTableStyleOptions): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const mergedOptions: ISlideTableStyleOptions = {
      ...(tbl.options ?? tbl.tableOptions ?? {}),
      ...Tools.deepClone(options),
    };
    this._patchElement({
      options: mergedOptions,
      tableOptions: mergedOptions,
      ...(options.firstRow !== undefined ? { headerRow: options.firstRow } : {}),
    } as Partial<ISlideTableElement>);
    return this;
  }

  setTableName(name: string): this {
    this._patchElement({ name });
    return this;
  }

  setTableDescription(description: string): this {
    this._patchElement({ description, altText: description });
    return this;
  }

  setCustom(custom: SlideCustomData): this {
    this._patchElement({ custom: Tools.deepClone(custom) });
    return this;
  }

  appendRows(count = 1, rowHeight?: number): this {
    return this.insertRowsAfter(Math.max(0, this.getRowCount() - 1), count, rowHeight);
  }

  appendColumns(count = 1, columnWidth?: number): this {
    return this.insertColumnsAfter(Math.max(0, this.getColumnCount() - 1), count, columnWidth);
  }

  insertRowsBefore(rowIndex: number, count = 1, rowHeight?: number): this {
    return this._spliceRows(Math.max(0, Math.min(this.getRowCount(), rowIndex)), count, rowHeight);
  }

  insertRowsAfter(rowIndex: number, count = 1, rowHeight?: number): this {
    const insertAt = Math.max(0, Math.min(this.getRowCount(), rowIndex + 1));
    return this._spliceRows(insertAt, count, rowHeight);
  }

  insertColumnsBefore(columnIndex: number, count = 1, columnWidth?: number): this {
    return this._spliceCols(Math.max(0, Math.min(this.getColumnCount(), columnIndex)), count, columnWidth);
  }

  insertColumnsAfter(columnIndex: number, count = 1, columnWidth?: number): this {
    const insertAt = Math.max(0, Math.min(this.getColumnCount(), columnIndex + 1));
    return this._spliceCols(insertAt, count, columnWidth);
  }

  deleteRows(startRow: number, count = 1): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const curRows = this.getRowCount();
    if (curRows <= 1 || startRow < 0 || startRow >= curRows) return this;
    const removeCount = Math.min(Math.max(1, count), curRows - 1, curRows - startRow);
    const nextCells = Tools.deepClone(tbl.cells);
    const nextHeights = [...tbl.rowHeights];
    nextCells.splice(startRow, removeCount);
    nextHeights.splice(startRow, removeCount);
    const nextRowCount = nextCells.length;
    const totalH = Number(nextHeights.reduce((s, h) => s + h, 0).toFixed(2));
    this._patchElement({
      rows: nextRowCount,
      cells: nextCells,
      rowHeights: nextHeights,
      height: Math.max(20, totalH),
    } as Partial<ISlideTableElement>);
    return this;
  }

  deleteColumns(startColumn: number, count = 1): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const curCols = this.getColumnCount();
    if (curCols <= 1 || startColumn < 0 || startColumn >= curCols) return this;
    const removeCount = Math.min(Math.max(1, count), curCols - 1, curCols - startColumn);
    const nextCells = Tools.deepClone(tbl.cells).map((row) => {
      const copy = [...row];
      copy.splice(startColumn, removeCount);
      return copy;
    });
    const nextWidths = [...tbl.colWidths];
    nextWidths.splice(startColumn, removeCount);
    const nextColCount = nextWidths.length;
    const totalW = Number(nextWidths.reduce((s, w) => s + w, 0).toFixed(2));
    this._patchElement({
      cols: nextColCount,
      cells: nextCells,
      colWidths: nextWidths,
      width: Math.max(30, totalW),
    } as Partial<ISlideTableElement>);
    return this;
  }

  distributeRows(range?: ISlideTableRange): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const rowCount = this.getRowCount();
    const clamped = clampTableRange(range ?? this.getTableRange(), rowCount, this.getColumnCount());
    if (!clamped) return this;
    const nextHeights = [...tbl.rowHeights];
    let sum = 0;
    const spanCount = clamped.endRow - clamped.startRow + 1;
    for (let r = clamped.startRow; r <= clamped.endRow; r++) {
      sum += nextHeights[r] ?? tbl.height / Math.max(1, rowCount);
    }
    const avg = Number((sum / Math.max(1, spanCount)).toFixed(2));
    for (let r = clamped.startRow; r <= clamped.endRow; r++) {
      nextHeights[r] = avg;
    }
    this._patchElement({ rowHeights: nextHeights } as Partial<ISlideTableElement>);
    return this;
  }

  distributeColumns(range?: ISlideTableRange): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const colCount = this.getColumnCount();
    const clamped = clampTableRange(range ?? this.getTableRange(), this.getRowCount(), colCount);
    if (!clamped) return this;
    const nextWidths = [...tbl.colWidths];
    let sum = 0;
    const spanCount = clamped.endColumn - clamped.startColumn + 1;
    for (let c = clamped.startColumn; c <= clamped.endColumn; c++) {
      sum += nextWidths[c] ?? tbl.width / Math.max(1, colCount);
    }
    const avg = Number((sum / Math.max(1, spanCount)).toFixed(2));
    for (let c = clamped.startColumn; c <= clamped.endColumn; c++) {
      nextWidths[c] = avg;
    }
    this._patchElement({ colWidths: nextWidths } as Partial<ISlideTableElement>);
    return this;
  }

  resize(width: number, height: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const nextW = Math.max(20, width);
    const nextH = Math.max(20, height);
    const oldW = tbl.colWidths.reduce((s, w) => s + w, 0) || tbl.width || 1;
    const oldH = tbl.rowHeights.reduce((s, h) => s + h, 0) || tbl.height || 1;
    const sx = nextW / oldW;
    const sy = nextH / oldH;
    this._patchElement({
      width: nextW,
      height: nextH,
      colWidths: tbl.colWidths.map((w) => Number((w * sx).toFixed(2))),
      rowHeights: tbl.rowHeights.map((h) => Number((h * sy).toFixed(2))),
    } as Partial<ISlideTableElement>);
    return this;
  }

  describe(maxSampleRows = 3): ISlideTableDescription {
    const tbl = this.getTableData();
    const rows = this.getRowCount();
    const columns = this.getColumnCount();
    const headers = (tbl?.cells?.[0] ?? []).map((c) => c?.text ?? '');
    const sampleRows = (tbl?.cells ?? [])
      .slice(1, 1 + Math.max(0, maxSampleRows))
      .map((r) => r.map((c) => c?.text ?? ''));
    return {
      id: this._elementId,
      tableId: this.getTableId(),
      name: tbl?.name,
      rows,
      columns,
      headers,
      sampleRows,
    };
  }

  toBuilder(): FSlideTableBuilder {
    const tbl = this.getTableData();
    const tableId = this.getTableId();
    const info: ISlideTableBuilderInfo | undefined = tbl
      ? {
          unitId: this.getUnitId(),
          subUnitId: this._slideId,
          elementId: tbl.id,
          tableId,
          element: {
            id: tbl.id,
            type: 'table',
            tableId,
            transform: this.getTransform(),
            placeholder: tbl.placeholder,
            name: tbl.name,
            description: tbl.description,
            custom: tbl.custom,
          },
          table: {
            id: tableId,
            name: tbl.name,
            description: tbl.description,
            rows: tbl.rows,
            columns: tbl.cols,
            colWidths: [...tbl.colWidths],
            rowHeights: [...tbl.rowHeights],
            cells: Tools.deepClone(tbl.cells),
            styleId: tbl.styleId ?? 'univerPrimaryHeaderBandedRows',
            options: tbl.options ?? tbl.tableOptions ?? { firstRow: tbl.headerRow !== false, bandRow: true },
            frozenTheme: tbl.frozenTheme,
            custom: tbl.custom,
          },
        }
      : undefined;
    return new FSlideTableBuilder(this.getUnitId(), this._slideId, info);
  }

  private _mutateCells(
    range: ISlideTableRange,
    mutator: (cell: ISlideTableCell, row: number, col: number) => void
  ): void {
    const tbl = this.getTableData();
    if (!tbl) return;
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    const clamped = clampTableRange(range, rowCount, colCount);
    if (!clamped) return;
    const nextCells = Tools.deepClone(tbl.cells);
    for (let r = clamped.startRow; r <= clamped.endRow; r++) {
      if (!nextCells[r]) {
        nextCells[r] = Array.from({ length: colCount }, () => ({ text: '' }));
      }
      for (let c = clamped.startColumn; c <= clamped.endColumn; c++) {
        if (!nextCells[r][c]) {
          nextCells[r][c] = { text: '' };
        }
        mutator(nextCells[r][c], r, c);
      }
    }
    this._patchElement({ cells: nextCells } as Partial<ISlideTableElement>);
  }

  private _spliceRows(insertAt: number, count: number, rowHeight?: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const addCount = Math.max(1, count);
    const colCount = this.getColumnCount();
    const defaultH = rowHeight ?? tbl.rowHeights[tbl.rowHeights.length - 1] ?? 36;
    const newRows: ISlideTableCell[][] = Array.from({ length: addCount }, () =>
      Array.from({ length: colCount }, () => ({ text: '' }))
    );
    const newHeights = Array.from({ length: addCount }, () => defaultH);
    const nextCells = Tools.deepClone(tbl.cells);
    const nextHeights = [...tbl.rowHeights];
    nextCells.splice(insertAt, 0, ...newRows);
    nextHeights.splice(insertAt, 0, ...newHeights);
    const totalH = Number(nextHeights.reduce((s, h) => s + h, 0).toFixed(2));
    this._patchElement({
      rows: nextCells.length,
      cells: nextCells,
      rowHeights: nextHeights,
      height: totalH,
    } as Partial<ISlideTableElement>);
    return this;
  }

  private _spliceCols(insertAt: number, count: number, columnWidth?: number): this {
    const tbl = this.getTableData();
    if (!tbl) return this;
    const addCount = Math.max(1, count);
    const defaultW = columnWidth ?? tbl.colWidths[tbl.colWidths.length - 1] ?? 140;
    const nextCells = Tools.deepClone(tbl.cells).map((row) => {
      const copy = [...row];
      const added: ISlideTableCell[] = Array.from({ length: addCount }, () => ({ text: '' }));
      copy.splice(insertAt, 0, ...added);
      return copy;
    });
    const nextWidths = [...tbl.colWidths];
    nextWidths.splice(insertAt, 0, ...Array.from({ length: addCount }, () => defaultW));
    const totalW = Number(nextWidths.reduce((s, w) => s + w, 0).toFixed(2));
    this._patchElement({
      cols: nextWidths.length,
      cells: nextCells,
      colWidths: nextWidths,
      width: totalW,
    } as Partial<ISlideTableElement>);
    return this;
  }
}
