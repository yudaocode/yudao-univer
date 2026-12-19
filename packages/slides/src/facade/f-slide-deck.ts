import {
  BooleanNumber,
  generateRandomId,
  ICommandService,
  Inject,
  Injector,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
} from '@univerjs/core';
import { FBase, type IFBlobSource } from '@univerjs/core/facade';
import {
  AddSlideCommentCommand,
  AddSlideElementCommand,
  AddSlidePageCommand,
  AddSlideSectionCommand,
  AlignSlideElementsCommand,
  buildFrozenSlideTableTheme,
  ChartTypeString,
  checkSlideDeckSpellingAndTerms,
  compileSlidesWithDataset,
  countSlideTextMatches,
  createInitialSmartArtData,
  DeleteSlideCommentCommand,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DuplicateSlidePageCommand,
  exportAllSlidesToImages,
  exportSlidePageToDataUrl,
  extractSlideDatasetCodes,
  FindAndReplaceSlideTextCommand,
  findSlideDeckText,
  getSlideEffectiveReadingOrder,
  getSlidePagePermissionObjectId,
  GroupSlideElementsCommand,
  type ICompileSlideTemplateOptions,
  type ICreateSlideTableOptions,
  inspectSlideDeckAccessibility,
  type IPptxExportOptions,
  type ISetPresentationBackgroundGraphicsOptions,
  type IShapeData,
  type ISlideAccessibilityInspectionResult,
  type ISlideAnimation,
  type ISlideBackground,
  type ISlideBackgroundData,
  type ISlideChartElement,
  type ISlideChartInfo,
  type ISlideCommentThread,
  type ISlideData,
  type ISlideDatasetExtractionResult,
  type ISlideDrawingTransform,
  type ISlideElement,
  type ISlideExportedImageItem,
  type ISlideFacadePageLayout,
  type ISlideFindMatch,
  type ISlideFindOptions,
  type ISlideGroupElement,
  type ISlideImageBuilderInfo,
  type ISlideImageElement,
  type ISlideImageExportOptions,
  type ISlideImageInsertOptions,
  ISlideIoService,
  type ISlidePage,
  type ISlidePageSize,
  type ISlidePdfExportOptions,
  type ISlidePresentationBackgroundGraphic,
  type ISlideShapeElement,
  type ISlideShowSettings,
  type ISlideSmartArtElement,
  type ISlideSpellCheckOptions,
  type ISlideSpellCheckResult,
  type ISlideTableBuilderInfo,
  type ISlideTableCell,
  type ISlideTableElement,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  type IUpdateSlideLayoutCommandParams,
  type IUpdateSlideMasterCommandParams,
  mapInternalSizeToPageSize,
  mapPresetToInternalShape,
  mapSlidePageSizeToInternal,
  MergeSlideShapesCommand,
  normalizeBackgroundInput,
  normalizeProSlideElement,
  type PageTypeEnum,
  parseSlidePluginResources,
  ReorderSlidePagesCommand,
  ReorderSlideReadingOrderCommand,
  ReplaceSlideSnapshotCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  resolveSmartArtCategoryAndLayout,
  SetActiveSlidePageCommand,
  SetSlideAnimationsCommand,
  SetSlideSizeCommand,
  ShapeFillEnum,
  ShapeLineTypeEnum,
  ShapeTypeEnum,
  SLIDE_MASTER_VIEW_PERMISSION_OBJECT_ID,
  type SlideChartType,
  type SlideElementAlignMode,
  type SlideElementType,
  type SlideLayoutType,
  type SlidePageSizePresetEnum,
  type SlideShapeBooleanMode,
  type SlideSizePreset,
  SlidePresentationBackgroundGraphicsTargetEnum,
  SlideTableFillTypeEnum,
  type SlideUnitModel,
  smartArtDataToItems,
  snapshotToProSlideData,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideShowSettingsCommand,
  UpdateSlideThemeCommand,
} from '@yudaocode/univer-slides';
import {
  extractChartSeriesFromDataSource,
  FImage,
  FImageBuilder,
  FSlideChart,
  FSlideChartBuilder,
  FSlideImageBuilder,
  mapChartTypeStringToSlideChartType,
} from './f-image-and-chart';
import {
  FGroup,
  FPageElement,
  FPresentationPermission,
  FSlideMedia,
  FSlideObjectPermission,
} from './f-page-element';
import {
  FConnectorShape,
  FShape,
  FShapeText,
  isShapeOrSmartArtOrConnectorElement,
  normalizeShapeTransformInput,
  wrapShapeFacade,
} from './f-shape';
import {
  FSlideTable,
  FSlideTableBuilder,
  FSlideTableCell,
  FSlideTableRange,
} from './f-slide-table';

function bytesToBase64DataUrl(bytes: Uint8Array, mimeType = 'image/png'): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  const encoded =
    typeof btoa === 'function'
      ? btoa(binary)
      : Buffer.from(bytes).toString('base64');
  return `data:${mimeType};base64,${encoded}`;
}

export class FSlidePage extends FBase {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _slideId: string,
    private readonly _injector?: Injector
  ) {
    super();
  }

  override ensureNotDisposed(): void {
    super.ensureNotDisposed();
  }

  get id(): string {
    return this._slideId;
  }

  get unitId(): string {
    return this._model.getUnitId();
  }

  getId(): string {
    return this._slideId;
  }

  getData(): ISlidePage | undefined {
    return this._model.getSlide(this._slideId);
  }

  getSlide(): ISlidePage | undefined {
    const page = this._model.getSlide(this._slideId);
    if (!page) return undefined;
    const copy = Tools.deepClone(page);
    copy.name = copy.name ?? copy.title;
    return copy;
  }

  getTitle(): string {
    return this._model.getSlide(this._slideId)?.title ?? '';
  }

  setTitle(title: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { title },
      })
    );
  }

  getName(): string {
    const s = this._model.getSlide(this._slideId);
    return s?.name ?? s?.title ?? '';
  }

  setName(name: string): this {
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch: { name, title: name },
    });
    return this;
  }

  getSpeakerNotes(): string {
    return this._model.getSlide(this._slideId)?.speakerNotes ?? '';
  }

  setSpeakerNotes(speakerNotes?: string): this {
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch:
        speakerNotes === undefined
          ? { clearSpeakerNotes: true }
          : { speakerNotes },
    });
    return this;
  }

  isHidden(): boolean {
    return Boolean(this._model.getSlide(this._slideId)?.hidden);
  }

  setHidden(hidden: boolean): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { hidden },
      })
    );
  }

  getTransition(): ISlideTransition | undefined {
    const tr = this._model.getSlide(this._slideId)?.transition;
    return tr ? Tools.deepClone(tr) : undefined;
  }

  setTransition(
    transition?: (ISlideTransition & { duration?: number; advanceAfterTime?: number }) | null
  ): this {
    if (!transition) {
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { clearTransition: true },
      });
      return this;
    }
    const normalized: ISlideTransition = {
      ...Tools.deepClone(transition),
      durationMs: transition.durationMs ?? transition.duration ?? 400,
      ...(transition.advanceAfterMs !== undefined || transition.advanceAfterTime !== undefined
        ? { advanceAfterMs: transition.advanceAfterMs ?? transition.advanceAfterTime }
        : {}),
    };
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch: { transition: normalized },
    });
    return this;
  }

  getBackground(): ISlideBackground | undefined {
    const bg = this._model.getSlide(this._slideId)?.background;
    return bg ? Tools.deepClone(bg) : undefined;
  }

  setBackground(background?: ISlideBackgroundData | ISlideBackground | null): this {
    if (!background) {
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { clearBackground: true },
      });
      return this;
    }
    const normalized = normalizeBackgroundInput(background as ISlideBackgroundData);
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch: { background: normalized },
    });
    return this;
  }

  setShowMasterBackground(show: boolean): this {
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch: { showMasterSp: Boolean(show) },
    });
    return this;
  }

  getPageSize(): ISlidePageSize {
    const s = this._model.getSlide(this._slideId);
    if (s?.pageSize) return Tools.deepClone(s.pageSize);
    const snap = this._model.save();
    return snap.defaultPageSize
      ? Tools.deepClone(snap.defaultPageSize)
      : mapInternalSizeToPageSize(snap.slideSize);
  }

  setPageSize(pageSize?: ISlidePageSize | null): this {
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      patch: { pageSize: pageSize === undefined ? null : pageSize },
    });
    return this;
  }

  getPageLayout(): ISlideFacadePageLayout {
    const snap = this._model.save();
    const slide = snap.slides[this._slideId];
    const matchedLayout = snap.layouts.find((l) => l.id === slide?.layoutId);
    const bounds: ISlideFacadePageLayout['elementBounds'] = {};
    for (const elId of slide?.elementOrder ?? []) {
      const el = slide?.elements[elId];
      if (!el) continue;
      bounds[elId] = {
        left: el.x,
        top: el.y,
        width: el.width,
        height: el.height,
        rotation: el.rotation ?? 0,
      };
    }
    return {
      pageId: this._slideId,
      layoutPageId: slide?.layoutId,
      masterPageId: matchedLayout?.masterId ?? snap.masters[0]?.id,
      pageSize: this.getPageSize(),
      elementOrder: [...(slide?.elementOrder ?? [])],
      elementBounds: bounds,
    };
  }

  private _wrapLegacyPageElement(el: ISlideElement): FPageElement {
    if (el.type === 'chart') {
      return new FSlideChart(this._model, this._commandService, this._slideId, el.id, true, this._injector);
    }
    if (el.type === 'table') {
      return new FSlideTable(this._model, this._commandService, this._slideId, el.id, this._injector);
    }
    if (el.type === 'video' || el.type === 'audio') {
      return new FSlideMedia(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
    }
    if (el.type === 'image') {
      return new FImage(this._model, this._commandService, this._slideId, el.id, this._injector);
    }
    if (el.type === 'group') {
      return new FGroup(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
    }
    return new FPageElement(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
  }

  private _wrapProElement(el: ISlideElement): FPageElement {
    if (el.type === 'table') {
      return new FSlideTable(this._model, this._commandService, this._slideId, el.id, this._injector);
    }
    if (el.type === 'chart') {
      return new FSlideChart(this._model, this._commandService, this._slideId, el.id, false, this._injector);
    }
    if (el.type === 'image') {
      return new FImage(this._model, this._commandService, this._slideId, el.id, this._injector);
    }
    if (el.type === 'group') {
      return new FGroup(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
    }
    if (el.type === 'video' || el.type === 'audio') {
      return new FSlideMedia(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
    }
    if (isShapeOrSmartArtOrConnectorElement(el)) {
      return wrapShapeFacade(this._model, this._commandService, this._slideId, el, this._injector);
    }
    return new FPageElement(this._model, this._commandService, this._slideId, el.id, undefined, this._injector);
  }

  getElements(): FPageElement[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .map((el) => this._wrapProElement(el));
  }

  getElementById(id: string): FPageElement | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el) return null;
    return this._wrapProElement(el);
  }

  insertElement(
    rawElement: Partial<ISlideElement> | Record<string, unknown>,
    index?: number
  ): FPageElement | null {
    const parsedResources = parseSlidePluginResources(this._model.save().resources);
    const normalized = normalizeProSlideElement(
      rawElement as Record<string, unknown>,
      parsedResources
    );
    const elementId = normalized.id || `el-${generateRandomId(6)}`;
    normalized.id = elementId;

    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementType: normalized.type,
      element: normalized,
      index,
    });
    if (!ok) return null;
    return this.getElementById(elementId);
  }

  deleteElement(elementOrId: string | FPageElement): boolean {
    const targetId = typeof elementOrId === 'string' ? elementOrId : elementOrId.getId();
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementIds: [targetId],
      })
    );
  }

  getPageElements(): FPageElement[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .map((el) => this._wrapLegacyPageElement(el));
  }

  getPageElementById(id: string): FPageElement | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el) return null;
    return this._wrapLegacyPageElement(el);
  }

  getChartById(id: string): FSlideChart | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || el.type !== 'chart') return null;
    return new FSlideChart(this._model, this._commandService, this._slideId, id, true, this._injector);
  }

  getMediaById(id: string): FSlideMedia | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || (el.type !== 'video' && el.type !== 'audio')) return null;
    return new FSlideMedia(this._model, this._commandService, this._slideId, id, undefined, this._injector);
  }

  // =========================================================================
  // Tables (`newTable`, `insertTable`, `insertTableFromData`, `getTables`, ...)
  // =========================================================================

  newTable(
    rowsOrExisting?: number | ISlideTableBuilderInfo | FSlideTable,
    columns?: number
  ): FSlideTableBuilder {
    if (rowsOrExisting instanceof FSlideTable) {
      return rowsOrExisting.toBuilder();
    }
    if (typeof rowsOrExisting === 'number') {
      const rCount = Math.max(1, Math.floor(rowsOrExisting));
      const cCount = Math.max(1, Math.floor(columns ?? 2));
      const emptyMatrix = Array.from({ length: rCount }, () =>
        Array.from({ length: cCount }, () => '')
      );
      return new FSlideTableBuilder(this.unitId, this._slideId).setValues(emptyMatrix);
    }
    return new FSlideTableBuilder(this.unitId, this._slideId, rowsOrExisting);
  }

  private _builderInfoToTableElement(info: ISlideTableBuilderInfo): Partial<ISlideTableElement> {
    const tf = info.element.transform ?? {};
    const tfLeft = tf.left ?? info.element.x ?? 80;
    const tfTop = tf.top ?? info.element.y ?? 140;
    const tfWidth = tf.width ?? info.element.width ?? 600;
    const tfHeight = tf.height ?? info.element.height ?? 180;
    const tfRotation = tf.rotation ?? info.element.rotation ?? 0;

    const rows = Math.max(1, info.table.rows || info.table.cells.length || 1);
    const cols = Math.max(
      1,
      info.table.columns || info.table.cells[0]?.length || 1
    );
    const colWidths = Array.from(
      { length: cols },
      (_, c) => info.table.colWidths?.[c] ?? tfWidth / cols
    );
    const rowHeights = Array.from(
      { length: rows },
      (_, r) => info.table.rowHeights?.[r] ?? tfHeight / rows
    );
    const cells: ISlideTableCell[][] = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: cols }, (_, c) => {
        const src = info.table.cells[r]?.[c];
        const st = src?.style;
        return {
          ...(src ? Tools.deepClone(src) : {}),
          text: src?.text ?? '',
          textData: src?.textData ? Tools.deepClone(src.textData) : undefined,
          rowSpan: src?.rowSpan && src.rowSpan > 1 ? src.rowSpan : undefined,
          colSpan: src?.colSpan && src.colSpan > 1 ? src.colSpan : undefined,
          style: st ? Tools.deepClone(st) : undefined,
          ...(st?.fill?.type === SlideTableFillTypeEnum.Solid && st.fill.color
            ? { bg: st.fill.color }
            : {}),
          ...(st?.textStyle?.cl?.rgb ? { color: st.textStyle.cl.rgb } : {}),
          ...(st?.textStyle?.fs ? { fontSize: st.textStyle.fs } : {}),
          ...(st?.textStyle?.bl === BooleanNumber.TRUE ? { bold: true } : {}),
          ...(st?.textStyle?.it === BooleanNumber.TRUE ? { italic: true } : {}),
        };
      })
    );
    const styleId = info.table.styleId ?? 'univerPrimaryHeaderBandedRows';
    const frozen = styleId
      ? buildFrozenSlideTableTheme(styleId, this._model.save().theme)
      : undefined;
    const resolvedName = info.element.name ?? info.table.name ?? undefined;
    const resolvedDesc = info.element.description ?? info.table.description ?? undefined;

    return {
      id: info.element.id || info.elementId || `el-${generateRandomId(6)}`,
      type: 'table',
      tableId: info.table.id || info.tableId || info.element.tableId || `tbl-${generateRandomId(6)}`,
      name: resolvedName,
      description: resolvedDesc,
      altText: resolvedDesc,
      placeholder: info.element.placeholder,
      custom: info.element.custom ?? info.table.custom,
      x: tfLeft,
      y: tfTop,
      width: colWidths.reduce((s, w) => s + w, 0) || tfWidth,
      height: rowHeights.reduce((s, h) => s + h, 0) || tfHeight,
      rotation: tfRotation,
      rows,
      cols,
      colWidths,
      rowHeights,
      cells,
      headerRow: info.table.options?.firstRow !== false,
      styleId,
      options: info.table.options ?? { firstRow: true, bandRow: true },
      tableOptions: info.table.options ?? { firstRow: true, bandRow: true },
      ...(frozen
        ? {
            frozenTheme: frozen,
            headerBg: frozen.headerBg,
            headerColor: frozen.headerTextColor,
            zebraBg: frozen.bandRowBg,
            borderColor: frozen.borderColor,
          }
        : {}),
    };
  }

  insertTable(
    tableInfoOrBuilder: ISlideTableBuilderInfo | FSlideTableBuilder,
    index?: number
  ): FSlideTable | null;
  insertTable(
    rows: number,
    columns: number,
    options?: ICreateSlideTableOptions,
    index?: number
  ): FSlideTable | null;
  insertTable(
    tableInfoOrBuilderOrRows: ISlideTableBuilderInfo | FSlideTableBuilder | number,
    indexOrColumns?: number,
    maybeOptions?: ICreateSlideTableOptions,
    maybeIndex?: number
  ): FSlideTable | null {
    if (typeof tableInfoOrBuilderOrRows === 'number') {
      const rCount = Math.max(1, Math.floor(tableInfoOrBuilderOrRows));
      const cCount = Math.max(1, Math.floor(Number(indexOrColumns) || 1));
      const emptyGrid = Array.from({ length: rCount }, () =>
        Array.from({ length: cCount }, () => '')
      );
      return this.insertTableFromData(emptyGrid, maybeOptions, maybeIndex);
    }
    const info =
      tableInfoOrBuilderOrRows instanceof FSlideTableBuilder
        ? tableInfoOrBuilderOrRows.build()
        : tableInfoOrBuilderOrRows;
    const tableEl = this._builderInfoToTableElement(info);
    const elementId = tableEl.id!;
    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementType: 'table',
      element: tableEl,
      index: indexOrColumns,
    });
    if (!ok) return null;
    return new FSlideTable(this._model, this._commandService, this._slideId, elementId, this._injector);
  }

  insertTableFromData(
    values: Array<Array<string | number | boolean | null | undefined>>,
    options?: ICreateSlideTableOptions,
    index?: number
  ): FSlideTable | null {
    const rCount = Math.max(1, values.length);
    const cCount = Math.max(1, ...values.map((r) => r.length));
    const totalW = options?.width ?? (options?.columnWidth ? options.columnWidth * cCount : 600);
    const totalH = options?.height ?? (options?.rowHeight ? options.rowHeight * rCount : Math.max(96, rCount * 36));

    const builder = this.newTable()
      .setValues(values)
      .setAbsolutePosition(options?.left ?? 80, options?.top ?? 140)
      .setSize(totalW, totalH);
    if (options?.id) builder.element.id = options.id;
    if (options?.name) builder.setName(options.name);
    if (options?.description) builder.setDescription(options.description);
    if (options?.styleId !== undefined) builder.setStyleId(options.styleId);
    if (options?.options) builder.setOptions(options.options);
    return this.insertTable(builder.build(), index);
  }

  getTables(): FSlideTable[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideTableElement => el.type === 'table')
      .map((el) => new FSlideTable(this._model, this._commandService, this._slideId, el.id, this._injector));
  }

  getTableById(id: string): FSlideTable | null {
    const direct = this._model.getElement(this._slideId, id);
    if (direct && direct.type === 'table') {
      return new FSlideTable(this._model, this._commandService, this._slideId, direct.id, this._injector);
    }
    const byTableId = this._model
      .getSlideElementsOrdered(this._slideId)
      .find((el): el is ISlideTableElement => el.type === 'table' && el.tableId === id);
    if (!byTableId) return null;
    return new FSlideTable(this._model, this._commandService, this._slideId, byTableId.id, this._injector);
  }

  getTableAt(index: number): FSlideTable | null {
    const tables = this.getTables();
    return index >= 0 && index < tables.length ? tables[index] : null;
  }

  removeTable(tableOrId: string | FSlideTable): boolean {
    const target =
      typeof tableOrId === 'string' ? this.getTableById(tableOrId) : tableOrId;
    if (!target) return false;
    return target.remove();
  }

  updateTable(tableInfoOrBuilder: ISlideTableBuilderInfo | FSlideTableBuilder): FSlideTable | null {
    const info =
      tableInfoOrBuilder instanceof FSlideTableBuilder
        ? tableInfoOrBuilder.build()
        : tableInfoOrBuilder;
    const target =
      (info.element.id ? this.getTableById(info.element.id) : null) ??
      (info.elementId ? this.getTableById(info.elementId) : null) ??
      this.getTableById(info.table.id);
    if (!target) return null;
    const patch = this._builderInfoToTableElement(info);
    delete patch.id;
    const ok = this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      updates: [{ id: target.getId(), patch }],
    });
    return ok ? target : null;
  }

  // =========================================================================
  // Shapes, Connectors & SmartArt (`insertShape`, `getShape`, `insertSmartArt`)
  // =========================================================================

  insertShape(
    input:
      | ShapeTypeEnum
      | string
      | {
          id?: string;
          name?: string;
          shapeType?: ShapeTypeEnum | string;
          transform?: Partial<ISlideDrawingTransform>;
          shapeData?: Partial<IShapeData>;
          x?: number;
          y?: number;
          width?: number;
          height?: number;
          rotation?: number;
          text?: string;
          fillColor?: string;
          strokeColor?: string;
          strokeWidth?: number;
        },
    transformArg?: Partial<ISlideDrawingTransform>
  ): FShape | null {
    const isStringInput = typeof input === 'string';
    const rawPreset = isStringInput
      ? (input as ShapeTypeEnum)
      : ((input.shapeType ?? input.shapeData?.shapeType ?? ShapeTypeEnum.Rect) as ShapeTypeEnum);
    const tf = normalizeShapeTransformInput(
      isStringInput
        ? transformArg
        : (input.transform ?? {
            left: input.x,
            top: input.y,
            width: input.width,
            height: input.height,
            rotation: input.rotation,
          })
    );
    const id = (!isStringInput && input.id) || `el-${generateRandomId(6)}`;
    const isConn =
      String(rawPreset).toLowerCase().includes('connector') || rawPreset === ShapeTypeEnum.Line;

    if (isConn) {
      const routing = String(rawPreset).toLowerCase().includes('bent')
        ? 'elbow'
        : String(rawPreset).toLowerCase().includes('curved')
          ? 'curved'
          : 'straight';
      const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: this.unitId,
        slideId: this._slideId,
        elementType: 'connector',
        element: {
          id,
          type: 'connector',
          name: !isStringInput ? input.name : undefined,
          x: tf.x,
          y: tf.y,
          width: tf.width,
          height: tf.height,
          rotation: tf.rotation,
          routing,
          startX: tf.x,
          startY: tf.y,
          endX: tf.x + tf.width,
          endY: tf.y + tf.height,
          strokeColor: (!isStringInput && input.strokeColor) || '#1d4ed8',
          strokeWidth: (!isStringInput && input.strokeWidth) ?? 2,
          endArrow: true,
          shapeData: {
            shapeType: rawPreset,
            ...(!isStringInput && input.shapeData ? Tools.deepClone(input.shapeData) : {}),
          },
        } as Partial<ISlideElement>,
      });
      if (!ok) return null;
      return new FConnectorShape(this._model, this._commandService, this._slideId, id, undefined, this._injector);
    }

    if (rawPreset === ShapeTypeEnum.TextBox) {
      const textVal = (!isStringInput && (input.text ?? input.shapeData?.shapeText?.text)) ?? '';
      const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
        unitId: this.unitId,
        slideId: this._slideId,
        elementType: 'text',
        element: {
          id,
          type: 'text',
          name: !isStringInput ? input.name : undefined,
          x: tf.x,
          y: tf.y,
          width: tf.width,
          height: tf.height,
          rotation: tf.rotation,
          text: textVal,
          shapeData: {
            shapeType: ShapeTypeEnum.TextBox,
            isTextBox: true,
            shapeText: { isRichText: false, isHorizontal: true, text: textVal },
            ...(!isStringInput && input.shapeData ? Tools.deepClone(input.shapeData) : {}),
          },
        } as Partial<ISlideElement>,
      });
      if (!ok) return null;
      return new FShape(this._model, this._commandService, this._slideId, id, undefined, this._injector);
    }

    const fillColor =
      (!isStringInput &&
        (input.fillColor ??
          (input.shapeData?.fill?.fillType === ShapeFillEnum.SolidFill
            ? input.shapeData.fill.color
            : undefined))) ||
      '#2563eb';
    const strokeColor =
      (!isStringInput && (input.strokeColor ?? input.shapeData?.stroke?.color)) || '#1d4ed8';
    const strokeWidth =
      (!isStringInput && (input.strokeWidth ?? input.shapeData?.stroke?.width)) ?? 1.5;
    const textVal = (!isStringInput && (input.text ?? input.shapeData?.shapeText?.text)) ?? '';

    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this.unitId,
      slideId: this._slideId,
      elementType: 'shape',
      element: {
        id,
        type: 'shape',
        name: !isStringInput ? input.name : undefined,
        shapeType: mapPresetToInternalShape(rawPreset),
        x: tf.x,
        y: tf.y,
        width: tf.width,
        height: tf.height,
        rotation: tf.rotation,
        fillColor,
        strokeColor,
        strokeWidth,
        textColor: '#ffffff',
        text: textVal,
        shapeData: {
          shapeType: rawPreset,
          fill: { fillType: ShapeFillEnum.SolidFill, color: fillColor },
          stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: strokeColor, width: strokeWidth },
          ...(textVal ? { shapeText: { isRichText: false, isHorizontal: true, text: textVal } } : {}),
          ...(!isStringInput && input.shapeData ? Tools.deepClone(input.shapeData) : {}),
        },
      } as Partial<ISlideShapeElement>,
    });
    if (!ok) return null;
    return new FShape(this._model, this._commandService, this._slideId, id, undefined, this._injector);
  }

  getShape(id: string): FShape | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || !isShapeOrSmartArtOrConnectorElement(el)) return null;
    return wrapShapeFacade(this._model, this._commandService, this._slideId, el, this._injector);
  }

  getShapes(): FShape[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el) => isShapeOrSmartArtOrConnectorElement(el))
      .map((el) => wrapShapeFacade(this._model, this._commandService, this._slideId, el, this._injector));
  }

  insertSmartArt(
    layoutId = 'urn:microsoft.com/office/officeart/2005/8/layout/process1',
    transform?: Partial<ISlideDrawingTransform>,
    labels?: string[]
  ): FShape | null {
    const left = transform?.left ?? 80;
    const top = transform?.top ?? 150;
    const width = Math.max(60, transform?.width ?? 680);
    const height = Math.max(40, transform?.height ?? 160);
    const rotation = transform?.rotation ?? 0;

    const smartArtData = createInitialSmartArtData(layoutId, width, height, labels);
    const items = smartArtDataToItems(smartArtData);
    const { internalLayout: layout } = resolveSmartArtCategoryAndLayout(layoutId);

    const id = `el-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this.unitId,
      slideId: this._slideId,
      elementType: 'smartArt',
      element: {
        id,
        type: 'smartArt',
        x: left,
        y: top,
        width,
        height,
        rotation,
        layout,
        smartArtType: layout,
        layoutId: smartArtData.layout.id,
        items,
        smartArtData,
        presentationShapes: smartArtData.presentationShapes,
        presentationShapeOrder: smartArtData.presentationShapeOrder,
        shapeData: {
          shapeType: ShapeTypeEnum.SmartArt,
          smartArt: smartArtData,
        },
      } as Partial<ISlideSmartArtElement>,
    });
    if (!ok) return null;
    return new FShape(this._model, this._commandService, this._slideId, id, undefined, this._injector);
  }

  // =========================================================================
  // Images (`newImage`, `insertImage`, `insertImageAsync`, `getImages`, ...)
  // =========================================================================

  newImage(existing?: ISlideImageBuilderInfo | FImage): FImageBuilder {
    if (existing instanceof FImage) {
      return existing.toBuilder();
    }
    return new FImageBuilder(this.unitId, this._slideId, existing);
  }

  insertImage(
    imageInfo: ISlideImageBuilderInfo | FImageBuilder | string,
    index?: number
  ): FImage | null {
    const info: ISlideImageBuilderInfo =
      typeof imageInfo === 'string'
        ? this.newImage().setSource(imageInfo).build()
        : imageInfo instanceof FImageBuilder
          ? imageInfo.build()
          : imageInfo;
    const elementId = info.elementId || `el-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this.unitId,
      slideId: this._slideId,
      elementType: 'image',
      index,
      element: {
        id: elementId,
        type: 'image',
        src: info.source,
        imageSourceType: info.imageSourceType,
        x: info.transform.left ?? 100,
        y: info.transform.top ?? 100,
        width: info.transform.width ?? 320,
        height: info.transform.height ?? 200,
        rotation: info.transform.rotation ?? 0,
        crop: info.crop ? Tools.deepClone(info.crop) : undefined,
        prstGeom: info.prstGeom,
        adjustValues: info.adjustValues ? Tools.deepClone(info.adjustValues) : undefined,
        shapeData: info.shapeData ? Tools.deepClone(info.shapeData) : undefined,
      } as Partial<ISlideImageElement>,
    });
    if (!ok) return null;
    return new FImage(this._model, this._commandService, this._slideId, elementId, this._injector);
  }

  async insertImageAsync(
    source: string | Blob | IFBlobSource | Uint8Array | ArrayBuffer,
    options?: ISlideImageInsertOptions
  ): Promise<FImage | null> {
    let resolvedSrc = '';
    if (typeof source === 'string') {
      resolvedSrc = source;
    } else if (source instanceof Uint8Array) {
      resolvedSrc = bytesToBase64DataUrl(source);
    } else if (source instanceof ArrayBuffer) {
      resolvedSrc = bytesToBase64DataUrl(new Uint8Array(source));
    } else if (typeof Blob !== 'undefined' && source instanceof Blob) {
      const buf = await source.arrayBuffer();
      resolvedSrc = bytesToBase64DataUrl(new Uint8Array(buf), source.type || 'image/png');
    } else if (source && typeof source === 'object' && 'getBytes' in source && typeof source.getBytes === 'function') {
      const bytes = await source.getBytes();
      const mime = 'getContentType' in source && typeof source.getContentType === 'function'
        ? (source.getContentType() || 'image/png')
        : 'image/png';
      resolvedSrc = bytesToBase64DataUrl(bytes, mime);
    }

    const builder = this.newImage()
      .setSource(resolvedSrc)
      .setAbsolutePosition(options?.left ?? 100, options?.top ?? 100)
      .setSize(options?.width ?? 320, options?.height ?? 200);
    if (options?.rotation !== undefined) {
      builder.setRotation(options.rotation);
    }
    return this.insertImage(builder.build());
  }

  getImages(): FImage[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideImageElement => el.type === 'image')
      .map((el) => new FImage(this._model, this._commandService, this._slideId, el.id, this._injector));
  }

  getImageById(id: string): FImage | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || el.type !== 'image') return null;
    return new FImage(this._model, this._commandService, this._slideId, id, this._injector);
  }

  updateImage(imageInfo: ISlideImageBuilderInfo | FImageBuilder): FImage | null {
    const info = imageInfo instanceof FImageBuilder ? imageInfo.build() : imageInfo;
    const existing = this.getImageById(info.elementId);
    if (!existing) return null;
    const ok = this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId: this.unitId,
      slideId: this._slideId,
      updates: [
        {
          id: info.elementId,
          patch: {
            src: info.source,
            imageSourceType: info.imageSourceType,
            x: info.transform.left ?? existing.x,
            y: info.transform.top ?? existing.y,
            width: info.transform.width ?? existing.width,
            height: info.transform.height ?? existing.height,
            rotation: info.transform.rotation ?? 0,
            crop: info.crop ? Tools.deepClone(info.crop) : undefined,
            prstGeom: info.prstGeom,
            adjustValues: info.adjustValues ? Tools.deepClone(info.adjustValues) : undefined,
            shapeData: info.shapeData ? Tools.deepClone(info.shapeData) : undefined,
          } as Partial<ISlideImageElement>,
        },
      ],
    });
    return ok ? existing : null;
  }

  removeImage(imageOrId: string | FImage): boolean {
    const targetId = typeof imageOrId === 'string' ? imageOrId : imageOrId.getId();
    const img = this.getImageById(targetId);
    return img ? img.remove() : false;
  }

  // =========================================================================
  // Charts (`newChart`, `insertChart`, `getChart`, `getCharts`)
  // =========================================================================

  newChart(type?: ChartTypeString | SlideChartType | string): FSlideChartBuilder {
    return new FSlideChartBuilder(this.unitId, this._slideId, type || ChartTypeString.Column);
  }

  insertChart(
    chartInfoOrBuilder: ISlideChartInfo | FSlideChartBuilder,
    index?: number
  ): FSlideChart | null {
    const info =
      chartInfoOrBuilder instanceof FSlideChartBuilder
        ? chartInfoOrBuilder.build()
        : chartInfoOrBuilder;
    const elementId = info.elementId || `el-${generateRandomId(6)}`;
    const chartId = info.chartId || `chart-${generateRandomId(6)}`;
    const parsed = extractChartSeriesFromDataSource(
      info.source,
      info.categoryFields,
      info.valueFields
    );
    const titleStr =
      typeof info.title === 'string'
        ? info.title
        : (info.title?.text ?? '');
    const subtitleStr =
      typeof info.subtitle === 'string'
        ? info.subtitle
        : info.subtitle?.text;
    const tf = info.transform ?? { left: 80, top: 120, width: 560, height: 320, rotation: 0 };

    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this.unitId,
      slideId: this._slideId,
      elementType: 'chart',
      index: info.zOrder ?? index,
      element: {
        id: elementId,
        type: 'chart',
        chartId,
        chartType: mapChartTypeStringToSlideChartType(String(info.type)),
        title: titleStr,
        subtitle: subtitleStr,
        x: tf.left ?? 80,
        y: tf.top ?? 120,
        width: tf.width ?? 560,
        height: tf.height ?? 320,
        rotation: tf.rotation ?? 0,
        categories: parsed?.categories ?? ['Q1', 'Q2', 'Q3', 'Q4'],
        series: parsed?.series ?? [{ name: 'Series 1', values: [120, 180, 150, 220] }],
        showLegend: info.legend?.visible !== false,
        legendPosition: info.legend?.position ?? 'bottom',
        colors: info.palette ? [...info.palette] : undefined,
        placeholder: info.placeholder ? Tools.deepClone(info.placeholder) : undefined,
        chartInfo: { ...Tools.deepClone(info), elementId, chartId },
      } as Partial<ISlideChartElement>,
    });
    if (!ok) return null;
    return new FSlideChart(this._model, this._commandService, this._slideId, elementId, false, this._injector);
  }

  getChart(id: string): FSlideChart | null {
    const direct = this._model.getElement(this._slideId, id);
    if (direct && direct.type === 'chart') {
      return new FSlideChart(this._model, this._commandService, this._slideId, direct.id, false, this._injector);
    }
    const byChartId = this._model
      .getSlideElementsOrdered(this._slideId)
      .find((el): el is ISlideChartElement => el.type === 'chart' && el.chartId === id);
    if (!byChartId) return null;
    return new FSlideChart(this._model, this._commandService, this._slideId, byChartId.id, false, this._injector);
  }

  getCharts(): FSlideChart[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideChartElement => el.type === 'chart')
      .map((el) => new FSlideChart(this._model, this._commandService, this._slideId, el.id, false, this._injector));
  }

  // =========================================================================
  // Legacy Element / Animation / Group / Shape Merge / Comment / Permission Methods
  // =========================================================================

  addElement(elementType: SlideElementType, element?: Partial<ISlideElement>): ISlideElement | null {
    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementType,
      element,
    });
    if (!ok) return null;
    const ordered = this._model.getSlideElementsOrdered(this._slideId);
    return ordered[ordered.length - 1] ?? null;
  }

  updateElement(elementId: string, patch: Partial<ISlideElement>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: elementId, patch }],
      })
    );
  }

  deleteElements(elementIds: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementIds,
      })
    );
  }

  getAnimations(): ISlideAnimation[] {
    return Tools.deepClone(this._model.getSlide(this._slideId)?.animations ?? []);
  }

  setAnimations(animations: ISlideAnimation[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        animations,
      })
    );
  }

  groupElements(elementIds: string[], name?: string): FGroup | null {
    const beforeSet = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementIds,
      name,
    });
    if (!ok) return null;
    const created = this._model
      .getSlideElementsOrdered(this._slideId)
      .find((el): el is ISlideGroupElement => el.type === 'group' && !beforeSet.has(el.id));
    if (!created) return null;
    return new FGroup(this._model, this._commandService, this._slideId, created.id, undefined, this._injector);
  }

  group(elementsOrIds: Array<string | FPageElement>, name?: string): FGroup | null {
    const ids = elementsOrIds.map((item) => (typeof item === 'string' ? item : item.getId()));
    return this.groupElements(ids, name);
  }

  ungroupElement(groupId: string): FPageElement[] {
    const grp = new FGroup(this._model, this._commandService, this._slideId, groupId, undefined, this._injector);
    return grp.ungroup();
  }

  ungroup(groupOrId: string | FGroup): FPageElement[] {
    const gid = typeof groupOrId === 'string' ? groupOrId : groupOrId.getId();
    return this.ungroupElement(gid);
  }

  getGroup(groupId: string): FGroup | null {
    const el = this._model.getElement(this._slideId, groupId);
    if (!el || el.type !== 'group') return null;
    return new FGroup(this._model, this._commandService, this._slideId, groupId, undefined, this._injector);
  }

  getGroups(): FGroup[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideGroupElement => el.type === 'group')
      .map((el) => new FGroup(this._model, this._commandService, this._slideId, el.id, undefined, this._injector));
  }

  mergeShapes(elementIds: string[], mode: SlideShapeBooleanMode): ISlideShapeElement[] {
    const beforeIds = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementIds,
      mode,
    });
    if (!ok) return [];
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideShapeElement => el.type === 'shape' && !beforeIds.has(el.id));
  }

  getComments(): ISlideCommentThread[] {
    return [...(this._model.getSlide(this._slideId)?.comments ?? [])];
  }

  addComment(options: {
    text: string;
    author?: string;
    x?: number;
    y?: number;
    elementId?: string;
    id?: string;
  }): ISlideCommentThread | null {
    const ok = this._commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      ...options,
    });
    if (!ok) return null;
    const comments = this.getComments();
    return comments[comments.length - 1] ?? null;
  }

  async createElementCommentAsync(
    elementId: string,
    text: string,
    author?: string
  ): Promise<ISlideCommentThread | null> {
    return this.addComment({ elementId, text, author });
  }

  async createPositionCommentAsync(
    x: number,
    y: number,
    text: string,
    author?: string
  ): Promise<ISlideCommentThread | null> {
    return this.addComment({ x, y, text, author });
  }

  getElementComments(elementId: string): ISlideCommentThread[] {
    return this.getComments().filter((c) => c.elementId === elementId);
  }

  async listCommentsAsync(): Promise<ISlideCommentThread[]> {
    return this.getComments();
  }

  async listElementCommentsAsync(elementId: string): Promise<ISlideCommentThread[]> {
    return this.getElementComments(elementId);
  }

  replyComment(commentId: string, text: string, author?: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReplySlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
        text,
        author,
      })
    );
  }

  resolveComment(commentId: string, resolved = true): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ResolveSlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
        resolved,
      })
    );
  }

  deleteComment(commentId: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
      })
    );
  }

  getReadingOrder(): string[] {
    const slide = this._model.getSlide(this._slideId);
    return slide ? getSlideEffectiveReadingOrder(slide) : [];
  }

  setReadingOrder(readingOrder: string[], syncElementOrder = true): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlideReadingOrderCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        readingOrder,
        syncElementOrder,
      })
    );
  }

  isProtected(): boolean {
    return Boolean(this._model.save().permissions?.protectedSlideIds?.includes(this._slideId));
  }

  setProtected(protectedState: boolean): boolean {
    const perm = new FPresentationPermission(this._model, this._commandService);
    return protectedState ? perm.protectSlide(this._slideId) : perm.unprotectSlide(this._slideId);
  }

  getPermission(): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._model,
      this._commandService,
      this._slideId,
      '',
      getSlidePagePermissionObjectId(this._slideId)
    );
  }

  getObjectPermission(elementId: string): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._model,
      this._commandService,
      this._slideId,
      elementId
    );
  }

  getElementPermission(elementId: string): FSlideObjectPermission {
    return this.getObjectPermission(elementId);
  }
}

export class FSlideDeck extends FBase {
  constructor(
    protected readonly _slideModel: SlideUnitModel,
    @Inject(Injector) protected readonly _injector: Injector,
    @ICommandService protected readonly _commandService: ICommandService
  ) {
    super();
  }

  override ensureNotDisposed(): void {
    super.ensureNotDisposed();
  }

  get id(): string {
    return this.getId();
  }

  getId(): string {
    return this._slideModel.getUnitId();
  }

  getModel(): SlideUnitModel {
    return this._slideModel;
  }

  getName(): string {
    return this._slideModel.getName();
  }

  setName(name: string): this {
    this._slideModel.setName(name);
    return this;
  }

  getSnapshot(): ISlideUnitData {
    return this._slideModel.save();
  }

  getPresentation(): ISlideData {
    return snapshotToProSlideData(this._slideModel.save());
  }

  save(): ISlideUnitData {
    return this._slideModel.save();
  }

  getSlideCount(): number {
    return this._slideModel.getSlideOrder().length;
  }

  getSlides(): FSlidePage[] {
    return this._slideModel
      .getSlideOrder()
      .map((slideId) => new FSlidePage(this._slideModel, this._commandService, slideId, this._injector));
  }

  getSlideById(slideId: string): FSlidePage | null {
    if (!this._slideModel.getSlide(slideId)) return null;
    return new FSlidePage(this._slideModel, this._commandService, slideId, this._injector);
  }

  getSlideByIndex(index: number): FSlidePage | null {
    const order = this._slideModel.getSlideOrder();
    if (index < 0 || index >= order.length) return null;
    return this.getSlideById(order[index]);
  }

  getActiveSlide(): FSlidePage | null {
    const active = this._slideModel.getActiveSlide();
    if (!active) return null;
    return new FSlidePage(this._slideModel, this._commandService, active.id, this._injector);
  }

  setActiveSlide(slideOrId: string | FSlidePage): this {
    const slideId = typeof slideOrId === 'string' ? slideOrId : slideOrId.getId();
    this._commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId: this.getId(),
      slideId,
    });
    return this;
  }

  addSlide(options?: {
    layoutId?: string | SlideLayoutType;
    title?: string;
    name?: string;
    index?: number;
    sectionId?: string;
    slide?: Partial<ISlidePage>;
  }): FSlidePage | null {
    const resolvedTitle = options?.title ?? options?.name;
    const ok = this._commandService.syncExecuteCommand(AddSlidePageCommand.id, {
      unitId: this.getId(),
      layoutId: options?.layoutId,
      title: resolvedTitle,
      index: options?.index,
      sectionId: options?.sectionId,
      slide: options?.slide,
    });
    if (!ok) return null;
    return this.getActiveSlide();
  }

  appendSlide(
    layoutOrOptions?:
      | string
      | SlideLayoutType
      | {
          id?: string;
          name?: string;
          title?: string;
          layoutId?: string | SlideLayoutType;
          layoutType?: string;
          sectionId?: string;
          hidden?: boolean;
        },
    title?: string
  ): FSlidePage | null {
    const endIndex = this.getSlideCount();
    if (typeof layoutOrOptions === 'object' && layoutOrOptions !== null) {
      return this.addSlide({
        layoutId:
          layoutOrOptions.layoutId ??
          (layoutOrOptions.layoutType as SlideLayoutType | undefined),
        title: layoutOrOptions.title ?? layoutOrOptions.name ?? title,
        sectionId: layoutOrOptions.sectionId,
        index: endIndex,
        slide: {
          ...(layoutOrOptions.id ? { id: layoutOrOptions.id } : {}),
          ...(layoutOrOptions.hidden !== undefined ? { hidden: layoutOrOptions.hidden } : {}),
        },
      });
    }
    return this.addSlide({ layoutId: layoutOrOptions, title, index: endIndex });
  }

  insertSlide(
    index: number,
    options?:
      | string
      | SlideLayoutType
      | {
          id?: string;
          name?: string;
          title?: string;
          layoutId?: string | SlideLayoutType;
          layoutType?: string;
          sectionId?: string;
          hidden?: boolean;
        }
  ): FSlidePage | null {
    if (typeof options === 'object' && options !== null) {
      return this.addSlide({
        layoutId: options.layoutId ?? (options.layoutType as SlideLayoutType | undefined),
        title: options.title ?? options.name,
        sectionId: options.sectionId,
        index,
        slide: {
          ...(options.id ? { id: options.id } : {}),
          ...(options.hidden !== undefined ? { hidden: options.hidden } : {}),
        },
      });
    }
    return this.addSlide({ layoutId: options, index });
  }

  moveSlide(slideOrId: string | FSlidePage, toIndex: number): this {
    const slideId = typeof slideOrId === 'string' ? slideOrId : slideOrId.getId();
    this._commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
      unitId: this.getId(),
      slideId,
      toIndex,
    });
    return this;
  }

  duplicateSlide(slideOrId?: string | FSlidePage): FSlidePage | null {
    const slideId =
      typeof slideOrId === 'string'
        ? slideOrId
        : slideOrId
          ? slideOrId.getId()
          : undefined;
    const ok = this._commandService.syncExecuteCommand(DuplicateSlidePageCommand.id, {
      unitId: this.getId(),
      slideId,
    });
    if (!ok) return null;
    return this.getActiveSlide();
  }

  deleteSlide(slideOrId?: string | FSlidePage): boolean {
    const slideId =
      typeof slideOrId === 'string'
        ? slideOrId
        : slideOrId
          ? slideOrId.getId()
          : undefined;
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlidePageCommand.id, {
        unitId: this.getId(),
        slideId,
      })
    );
  }

  reorderSlides(slideOrder: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
        unitId: this.getId(),
        slideOrder,
      })
    );
  }

  applyTransitionToAll(
    transition?: (ISlideTransition & { duration?: number; advanceAfterTime?: number }) | null
  ): this {
    if (!transition) {
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this.getId(),
        applyToAllSlides: true,
        patch: { clearTransition: true },
      });
      return this;
    }
    const normalized: ISlideTransition = {
      ...Tools.deepClone(transition),
      durationMs: transition.durationMs ?? transition.duration ?? 400,
      ...(transition.advanceAfterMs !== undefined || transition.advanceAfterTime !== undefined
        ? { advanceAfterMs: transition.advanceAfterMs ?? transition.advanceAfterTime }
        : {}),
    };
    this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
      unitId: this.getId(),
      applyToAllSlides: true,
      patch: { transition: normalized },
    });
    return this;
  }

  getPageSize(): ISlidePageSize {
    const snap = this._slideModel.save();
    return snap.defaultPageSize
      ? Tools.deepClone(snap.defaultPageSize)
      : mapInternalSizeToPageSize(snap.slideSize);
  }

  setPageSize(
    pageSizeOrPreset: ISlidePageSize | SlidePageSizePresetEnum,
    scaleElements = true
  ): this {
    const internal =
      typeof pageSizeOrPreset === 'string'
        ? mapSlidePageSizeToInternal({
            preset: pageSizeOrPreset,
            width: this.getPageSize().width,
            height: this.getPageSize().height,
          })
        : mapSlidePageSizeToInternal(pageSizeOrPreset);
    this._commandService.syncExecuteCommand(SetSlideSizeCommand.id, {
      unitId: this.getId(),
      preset: internal.preset,
      widthPt: internal.widthPt,
      heightPt: internal.heightPt,
      scaleElements,
    });
    return this;
  }

  getPresentationBackgroundGraphics(masterPageId?: string): ISlidePresentationBackgroundGraphic[] {
    const snap = this._slideModel.save();
    const master = masterPageId
      ? snap.masters.find((m) => m.id === masterPageId)
      : snap.masters[0];
    return (master?.backgroundGraphics ?? []).map((g) => ({
      id: g.id,
      source: g.source,
      imageSourceType: g.imageSourceType,
      fit: g.fit,
      opacity: g.opacity,
    }));
  }

  setPresentationBackgroundGraphics(
    graphics: ISlidePresentationBackgroundGraphic | ISlidePresentationBackgroundGraphic[],
    options?: ISetPresentationBackgroundGraphicsOptions
  ): this {
    const list = (Array.isArray(graphics) ? graphics : [graphics]).map((g) => ({
      id: g.id || `bg-gfx-${generateRandomId(6)}`,
      source: g.source,
      imageSourceType: g.imageSourceType,
      fit: g.fit,
      opacity: g.opacity ?? 1,
    }));

    const snap = Tools.deepClone(this._slideModel.save());
    const target = options?.target ?? SlidePresentationBackgroundGraphicsTargetEnum.AllMasterPages;
    for (const master of snap.masters) {
      if (
        target === SlidePresentationBackgroundGraphicsTargetEnum.MasterPage &&
        options?.masterPageId &&
        master.id !== options.masterPageId
      ) {
        continue;
      }
      master.backgroundGraphics = Tools.deepClone(list);
    }
    this._commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot: snap,
    });
    return this;
  }

  clearPresentationBackgroundGraphics(
    options?: ISetPresentationBackgroundGraphicsOptions
  ): this {
    const snap = Tools.deepClone(this._slideModel.save());
    const target = options?.target ?? SlidePresentationBackgroundGraphicsTargetEnum.AllMasterPages;
    for (const master of snap.masters) {
      if (
        target === SlidePresentationBackgroundGraphicsTargetEnum.MasterPage &&
        options?.masterPageId &&
        master.id !== options.masterPageId
      ) {
        continue;
      }
      master.backgroundGraphics = [];
    }
    this._commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot: snap,
    });
    return this;
  }

  getMasterViewPermission(): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._slideModel,
      this._commandService,
      '',
      '',
      SLIDE_MASTER_VIEW_PERMISSION_OBJECT_ID
    );
  }

  getMasterElementPermission(
    sourcePageType: PageTypeEnum | string,
    pageId: string,
    elementId: string
  ): FSlideObjectPermission {
    const objectId = `slide:master-element:${String(sourcePageType)}:${pageId}:${elementId}`;
    return new FSlideObjectPermission(
      this._slideModel,
      this._commandService,
      pageId,
      elementId,
      objectId
    );
  }

  addSection(title: string, slideIds?: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(AddSlideSectionCommand.id, {
        unitId: this.getId(),
        title,
        slideIds,
      })
    );
  }

  alignElements(mode: SlideElementAlignMode, elementIds: string[], slideId?: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(AlignSlideElementsCommand.id, {
        unitId: this.getId(),
        slideId,
        elementIds,
        mode,
      })
    );
  }

  groupElements(elementIds: string[], slideId?: string, name?: string): FGroup | null {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.groupElements(elementIds, name) : null;
  }

  ungroupElement(groupId: string, slideId?: string): FPageElement[] {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.ungroupElement(groupId) : [];
  }

  mergeShapes(
    elementIds: string[],
    mode: SlideShapeBooleanMode,
    slideId?: string
  ): ISlideShapeElement[] {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.mergeShapes(elementIds, mode) : [];
  }

  setTheme(theme: ISlideTheme): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideThemeCommand.id, {
        unitId: this.getId(),
        theme,
      })
    );
  }

  setSlideSize(
    preset: SlideSizePreset,
    customDimensions?: { widthPt: number; heightPt: number; scaleElements?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlideSizeCommand.id, {
        unitId: this.getId(),
        preset,
        widthPt: customDimensions?.widthPt,
        heightPt: customDimensions?.heightPt,
        scaleElements: customDimensions?.scaleElements,
      })
    );
  }

  findText(query: string, options?: ISlideFindOptions): ISlideFindMatch[] {
    return findSlideDeckText(this._slideModel.save(), query, options);
  }

  findAndReplace(
    findText: string,
    replaceText: string,
    options?: ISlideFindOptions
  ): number {
    const matches = countSlideTextMatches(this._slideModel.save(), findText, options);
    const titleMatches = options?.slideId
      ? 0
      : this._slideModel
          .getSlidesOrdered()
          .filter((s) => (s.title || '').toLowerCase().includes(findText.toLowerCase())).length;
    if (matches === 0 && titleMatches === 0) return 0;
    const ok = this._commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
      unitId: this.getId(),
      findText,
      replaceText,
      ...options,
    });
    return ok ? Math.max(1, matches) : 0;
  }

  replaceText(
    findText: string,
    replaceText: string,
    options?: ISlideFindOptions
  ): number {
    return this.findAndReplace(findText, replaceText, options);
  }

  inspectAccessibility(): ISlideAccessibilityInspectionResult {
    return inspectSlideDeckAccessibility(this._slideModel);
  }

  checkSpellingAndTerms(options?: ISlideSpellCheckOptions): ISlideSpellCheckResult {
    return checkSlideDeckSpellingAndTerms(this._slideModel.save(), options);
  }

  getPermission(): FPresentationPermission {
    return new FPresentationPermission(this._slideModel, this._commandService);
  }

  getObjectPermission(elementId: string, slideId?: string): FSlideObjectPermission {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    return new FSlideObjectPermission(
      this._slideModel,
      this._commandService,
      targetSlideId,
      elementId
    );
  }

  undo(): boolean {
    if (!this._injector.has(IUndoRedoService)) return false;
    this._injector.get(IUniverInstanceService).focusUnit(this.getId());
    const ur = this._injector.get(IUndoRedoService);
    const item = ur.pitchTopUndoElement();
    if (!item) return false;
    ur.popUndoToRedo();
    for (const m of item.undoMutations) {
      this._commandService.syncExecuteCommand(m.id, m.params);
    }
    return true;
  }

  redo(): boolean {
    if (!this._injector.has(IUndoRedoService)) return false;
    this._injector.get(IUniverInstanceService).focusUnit(this.getId());
    const ur = this._injector.get(IUndoRedoService);
    const item = ur.pitchTopRedoElement();
    if (!item) return false;
    ur.popRedoToUndo();
    for (const m of item.redoMutations) {
      this._commandService.syncExecuteCommand(m.id, m.params);
    }
    return true;
  }

  extractDatasetCodes(): ISlideDatasetExtractionResult {
    return extractSlideDatasetCodes(this._slideModel.save());
  }

  compileWithDataset(
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions & { applyInPlace?: boolean }
  ): ISlideUnitData {
    const compiled = compileSlidesWithDataset(this._slideModel.save(), datasets, options);
    if (options?.applyInPlace !== false) {
      this._commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: compiled,
      });
    }
    return compiled;
  }

  async exportPptx(options?: IPptxExportOptions): Promise<Uint8Array> {
    const io = this._injector.get(ISlideIoService);
    return await io.exportPptx(this._slideModel.save(), options);
  }

  async exportPdf(options?: ISlidePdfExportOptions): Promise<Uint8Array> {
    const io = this._injector.get(ISlideIoService);
    return await io.exportPdf(this._slideModel.save(), options);
  }

  updateMaster(
    patch: IUpdateSlideMasterCommandParams['patch'],
    options?: { masterId?: string; propagateBackgroundToSlides?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId: this.getId(),
        masterId: options?.masterId,
        propagateBackgroundToSlides: options?.propagateBackgroundToSlides,
        patch,
      })
    );
  }

  updateLayout(
    layoutId: string | SlideLayoutType,
    patch: IUpdateSlideLayoutCommandParams['patch'],
    options?: { syncExistingSlides?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
        unitId: this.getId(),
        layoutId,
        syncExistingSlides: options?.syncExistingSlides,
        patch,
      })
    );
  }

  updateSlideShowSettings(patch: Partial<ISlideShowSettings>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
        unitId: this.getId(),
        patch,
      })
    );
  }

  async exportSlideImage(slideId: string, options?: ISlideImageExportOptions): Promise<string> {
    return await exportSlidePageToDataUrl(this._slideModel.save(), slideId, options);
  }

  async exportAllSlideImages(
    options?: ISlideImageExportOptions
  ): Promise<ISlideExportedImageItem[]> {
    return await exportAllSlidesToImages(this._slideModel.save(), options);
  }
}

export {
  FConnectorShape,
  FGroup,
  FImage,
  FImageBuilder,
  FPageElement,
  FShape,
  FShapeText,
  FSlideChart,
  FSlideChartBuilder,
  FSlideDeck as FPresentation,
  FSlideImageBuilder,
  FSlideMedia,
  FSlideObjectPermission,
  FSlidePage as FSlide,
  FSlideTable,
  FSlideTableBuilder,
  FSlideTableCell,
  FSlideTableRange,
  FPresentationPermission,
};
