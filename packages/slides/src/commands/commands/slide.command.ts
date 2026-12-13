import {
  CommandType,
  generateRandomId,
  type IAccessor,
  type ICommand,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import {
  createDefaultSlideUnitData,
  createElementsFromLayout,
  findLayoutByTypeOrId,
  type SlideUnitModel,
  syncTextAndParagraphs,
} from '../../models/slide-unit-model';
import {
  resolveGroupChildrenInWorld,
  scaleSlideElementRecursive,
} from '../../renderers/slide-vector-renderers';
import { mergeSlideShapes } from '../../renderers/slide-shape-boolean';
import { ISlideSelectionService } from '../../services/slide-selection.service';
import {
  getDefaultSmartArtUrnForLayout,
  getSlideElementPermissionObjectId,
  type ISlideAccessibilityInspectionResult,
  type ISlideAccessibilityIssue,
  type ISlideAnimation,
  type ISlideBackground,
  type ISlideChartElement,
  type ISlideCodeBlockElement,
  type ISlideCommentReply,
  type ISlideCommentThread,
  type ISlideConnectorElement,
  type ISlideDeckPermissionConfig,
  type ISlideElement,
  type ISlideElementBase,
  type ISlideFindMatch,
  type ISlideFindOptions,
  type ISlideGroupElement,
  type ISlideImageElement,
  type ISlideLayout,
  type ISlideMaster,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlidePageSize,
  type ISlidePlaceholderSlot,
  type ISlideSection,
  type ISlideShapeElement,
  type ISlideSheetEmbedElement,
  type ISlideShowSettings,
  type ISlideSize,
  type ISlideSmartArtElement,
  type ISlideSmartArtItem,
  type ISlideSpellCheckIssue,
  type ISlideSpellCheckOptions,
  type ISlideSpellCheckResult,
  type ISlideTableCell,
  type ISlideTableElement,
  type ISlideTextElement,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  mapInternalSizeToPageSize,
  resolveSmartArtCategoryAndLayout,
  SLIDE_SIZE_PRESETS,
  smartArtItemsToData,
  type SlideElementType,
  type SlideLayoutType,
  type SlideShapeBooleanMode,
  type SlideSizePreset,
  type SlideSpellCheckIssueCode,
  type SlideSpellCheckTarget,
} from '../../types/slide-data';
import {
  ApplySlideSnapshotMutation,
  canEditSlideObject,
  canEditSlidePage,
  canEditSlidePresentation,
  SetActiveSlideMutation,
} from '../mutations/slide.mutation';

function resolveSlideUnit(
  accessor: IAccessor,
  explicitUnitId?: string
): { unit: SlideUnitModel; unitId: string } | null {
  const instanceService = accessor.get(IUniverInstanceService);
  const unit = explicitUnitId
    ? instanceService.getUnit<SlideUnitModel>(explicitUnitId, UniverInstanceType.UNIVER_SLIDE)
    : instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE);
  if (!unit) return null;
  return { unit, unitId: unit.getUnitId() };
}

function resolveActiveSlideId(
  accessor: IAccessor,
  unit: SlideUnitModel,
  explicitSlideId?: string
): string | null {
  if (explicitSlideId && unit.getSlide(explicitSlideId)) return explicitSlideId;
  if (accessor.has(ISlideSelectionService)) {
    const selId = accessor.get(ISlideSelectionService).getActiveSlideId();
    if (selId && unit.getSlide(selId)) return selId;
  }
  const modelActive = unit.getActiveSlideId();
  if (modelActive && unit.getSlide(modelActive)) return modelActive;
  return unit.getSlideOrder()[0] ?? null;
}

function executeSnapshotMutationWithUndo(
  accessor: IAccessor,
  unitId: string,
  prevSnapshot: ISlideUnitData,
  nextSnapshot: ISlideUnitData
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const redoParams = { unitId, snapshot: nextSnapshot, preserveUnitId: true };
  const undoParams = { unitId, snapshot: prevSnapshot, preserveUnitId: true };
  const ok = commandService.syncExecuteCommand(ApplySlideSnapshotMutation.id, redoParams);
  if (ok) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: ApplySlideSnapshotMutation.id, params: undoParams }],
      redoMutations: [{ id: ApplySlideSnapshotMutation.id, params: redoParams }],
    });
  }
  return Boolean(ok);
}

export function createDefaultSlideElement(
  elementType: SlideElementType,
  partial?: Partial<ISlideElement>,
  theme?: ISlideTheme
): ISlideElement {
  const id = partial?.id || `el-${generateRandomId(6)}`;
  const primary = theme?.colors.primary ?? '#1d4ed8';
  const accent1 = theme?.colors.accent1 ?? '#2563eb';
  const accent2 = theme?.colors.accent2 ?? '#0ea5e9';
  const textColor = theme?.colors.text ?? '#0f172a';
  const baseExtras: Partial<ISlideElementBase> = {
    ...(partial?.description !== undefined ? { description: partial.description } : {}),
    ...(partial?.morphName ? { morphName: partial.morphName } : {}),
    ...(partial?.action ? { action: Tools.deepClone(partial.action) } : {}),
    ...(partial?.altText !== undefined ? { altText: partial.altText } : {}),
    ...(partial?.isDecorative !== undefined ? { isDecorative: partial.isDecorative } : {}),
    ...(partial?.locked !== undefined ? { locked: partial.locked } : {}),
    ...(partial?.hidden !== undefined ? { hidden: partial.hidden } : {}),
    ...(partial?.visible !== undefined ? { visible: partial.visible } : {}),
    ...(partial?.selectable !== undefined ? { selectable: partial.selectable } : {}),
    ...(partial?.transform ? { transform: Tools.deepClone(partial.transform) } : {}),
    ...(partial?.shapeData ? { shapeData: Tools.deepClone(partial.shapeData) } : {}),
    ...(partial?.placeholder ? { placeholder: Tools.deepClone(partial.placeholder) } : {}),
    ...(partial?.custom !== undefined ? { custom: Tools.deepClone(partial.custom) } : {}),
  };

  switch (elementType) {
    case 'text': {
      const p = (partial ?? {}) as Partial<ISlideTextElement>;
      return syncTextAndParagraphs({
        ...baseExtras,
        id,
        type: 'text',
        name: p.name ?? '文本框',
        x: p.x ?? 120,
        y: p.y ?? 120,
        width: p.width ?? 360,
        height: p.height ?? 72,
        rotation: p.rotation ?? 0,
        opacity: p.opacity ?? 1,
        text: p.text ?? '双击输入演示文本内容',
        ...(p.paragraphs ? { paragraphs: Tools.deepClone(p.paragraphs) } : {}),
        fontFamily: p.fontFamily ?? theme?.minorFont,
        fontSize: p.fontSize ?? 20,
        fontWeight: p.fontWeight ?? 'normal',
        italic: p.italic ?? false,
        underline: p.underline ?? false,
        color: p.color ?? textColor,
        align: p.align ?? 'left',
        verticalAlign: p.verticalAlign ?? 'top',
        bullet: p.bullet ?? false,
        lineHeight: p.lineHeight ?? 1.4,
        ...(p.fillColor !== undefined ? { fillColor: p.fillColor } : {}),
        ...(p.strokeColor !== undefined ? { strokeColor: p.strokeColor } : {}),
        ...(p.strokeWidth !== undefined ? { strokeWidth: p.strokeWidth } : {}),
        ...(p.borderRadius !== undefined ? { borderRadius: p.borderRadius } : {}),
        ...(p.paddingPt !== undefined ? { paddingPt: p.paddingPt } : {}),
        ...(p.wordArt ? { wordArt: Tools.deepClone(p.wordArt) } : {}),
        ...(p.textWarp ? { textWarp: p.textWarp } : {}),
        ...(p.placeholderRole ? { placeholderRole: p.placeholderRole } : {}),
        ...(p.datasetBinding ? { datasetBinding: p.datasetBinding } : {}),
      });
    }
    case 'shape': {
      const p = (partial ?? {}) as Partial<ISlideShapeElement>;
      return {
        ...baseExtras,
        id,
        type: 'shape',
        name: p.name ?? '几何形状',
        shapeType: p.shapeType ?? 'roundRect',
        x: p.x ?? 180,
        y: p.y ?? 160,
        width: p.width ?? 200,
        height: p.height ?? 100,
        rotation: p.rotation ?? 0,
        opacity: p.opacity ?? 1,
        fillColor: p.fillColor ?? accent1,
        ...(p.fillOpacity !== undefined ? { fillOpacity: p.fillOpacity } : {}),
        ...(p.gradientFrom ? { gradientFrom: p.gradientFrom } : {}),
        ...(p.gradientTo ? { gradientTo: p.gradientTo } : {}),
        strokeColor: p.strokeColor ?? primary,
        strokeWidth: p.strokeWidth ?? 1.5,
        strokeDash: p.strokeDash ?? 'solid',
        cornerRadius: p.cornerRadius ?? 10,
        ...(p.customPath ? { customPath: p.customPath } : {}),
        ...(p.customPolygons ? { customPolygons: Tools.deepClone(p.customPolygons) } : {}),
        text: p.text ?? '核心模块',
        textColor: p.textColor ?? '#ffffff',
        fontSize: p.fontSize ?? 16,
        fontWeight: p.fontWeight ?? 'bold',
        textAlign: p.textAlign ?? 'center',
        ...(p.textWarp ? { textWarp: p.textWarp } : {}),
      };
    }
    case 'connector': {
      const p = (partial ?? {}) as Partial<ISlideConnectorElement>;
      const x = p.x ?? 200;
      const y = p.y ?? 220;
      const width = p.width ?? 220;
      const height = p.height ?? 60;
      return {
        ...baseExtras,
        id,
        type: 'connector',
        name: p.name ?? '连接线',
        connectorType: p.connectorType ?? p.routing ?? 'elbow',
        ...(p.routing ? { routing: p.routing } : {}),
        x,
        y,
        width,
        height,
        startX: p.startX ?? x,
        startY: p.startY ?? y,
        endX: p.endX ?? x + width,
        endY: p.endY ?? y + height,
        ...(p.fromElementId ? { fromElementId: p.fromElementId } : {}),
        ...(p.toElementId ? { toElementId: p.toElementId } : {}),
        ...(p.fromPort ? { fromPort: p.fromPort } : {}),
        ...(p.toPort ? { toPort: p.toPort } : {}),
        startArrow: p.startArrow ?? false,
        endArrow: p.endArrow ?? true,
        strokeColor: p.strokeColor ?? accent1,
        strokeWidth: p.strokeWidth ?? 2,
        strokeDash: p.strokeDash ?? 'solid',
        ...(p.label !== undefined ? { label: p.label } : {}),
        ...(p.labelColor !== undefined ? { labelColor: p.labelColor } : {}),
      };
    }
    case 'image':
    case 'svg': {
      const p = (partial ?? {}) as Partial<ISlideImageElement>;
      const defaultSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 200"><rect width="320" height="200" rx="12" fill="#eff6ff" stroke="#93c5fd" stroke-width="2"/><circle cx="96" cy="72" r="22" fill="#60a5fa"/><path d="M36 168 L118 96 L182 148 L228 112 L288 168 Z" fill="#3b82f6" opacity="0.85"/></svg>`;
      const fallbackSrc = `data:image/svg+xml;utf8,${encodeURIComponent(defaultSvg)}`;
      return {
        ...baseExtras,
        id,
        type: elementType,
        name: p.name ?? (elementType === 'svg' ? '矢量图标' : '图片'),
        x: p.x ?? 220,
        y: p.y ?? 140,
        width: p.width ?? 320,
        height: p.height ?? 200,
        rotation: p.rotation ?? 0,
        opacity: p.opacity ?? 1,
        src: p.src ?? fallbackSrc,
        ...(p.imageSourceType !== undefined ? { imageSourceType: p.imageSourceType } : {}),
        ...(p.svgContent ? { svgContent: p.svgContent } : {}),
        fit: p.fit ?? 'contain',
        ...(p.crop ? { crop: { ...p.crop } } : {}),
        ...(p.prstGeom ? { prstGeom: p.prstGeom } : {}),
        ...(p.adjustValues ? { adjustValues: { ...p.adjustValues } } : {}),
        borderRadius: p.borderRadius ?? 6,
        ...(p.altText ? { altText: p.altText } : {}),
      };
    }
    case 'table': {
      const p = (partial ?? {}) as Partial<ISlideTableElement>;
      const rows = p.rows ?? 4;
      const cols = p.cols ?? 4;
      const width = p.width ?? 640;
      const height = p.height ?? 200;
      const colWidths = p.colWidths ?? Array.from({ length: cols }, () => Math.round(width / cols));
      const rowHeights = p.rowHeights ?? Array.from({ length: rows }, () => Math.round(height / rows));
      const cells: ISlideTableCell[][] = p.cells
        ? Tools.deepClone(p.cells)
        : Array.from({ length: rows }, (_, r) =>
            Array.from({ length: cols }, (__, c) => ({
              text: r === 0 ? `列标题 ${c + 1}` : `数据 R${r}C${c + 1}`,
              bold: r === 0,
              align: c === 0 ? 'left' : 'center',
            }))
          );
      return {
        ...baseExtras,
        id,
        type: 'table',
        name: p.name ?? '数据表格',
        x: p.x ?? 120,
        y: p.y ?? 140,
        width,
        height,
        rows,
        cols,
        colWidths,
        rowHeights,
        cells,
        headerRow: p.headerRow ?? true,
        headerBg: p.headerBg ?? primary,
        headerColor: p.headerColor ?? '#ffffff',
        borderColor: p.borderColor ?? '#cbd5e1',
        zebraBg: p.zebraBg ?? '#f8fafc',
        ...(p.tableId ? { tableId: p.tableId } : {}),
        ...(p.rotation !== undefined ? { rotation: p.rotation } : {}),
        ...(p.styleId !== undefined ? { styleId: p.styleId } : {}),
        ...(p.options ? { options: Tools.deepClone(p.options) } : {}),
        ...(p.tableOptions ? { tableOptions: Tools.deepClone(p.tableOptions) } : {}),
        ...(p.frozenTheme ? { frozenTheme: Tools.deepClone(p.frozenTheme) } : {}),
        ...(p.datasetLoopCode ? { datasetLoopCode: p.datasetLoopCode } : {}),
      };
    }
    case 'chart': {
      const p = (partial ?? {}) as Partial<ISlideChartElement>;
      return {
        ...baseExtras,
        id,
        type: 'chart',
        name: p.name ?? '统计图表',
        x: p.x ?? 140,
        y: p.y ?? 120,
        width: p.width ?? 520,
        height: p.height ?? 320,
        chartType: p.chartType ?? 'column',
        title: p.title ?? '季度核心指标对比',
        ...(p.chartId ? { chartId: p.chartId } : {}),
        ...(p.subtitle !== undefined ? { subtitle: p.subtitle } : {}),
        ...(p.rotation !== undefined ? { rotation: p.rotation } : {}),
        categories: p.categories ? [...p.categories] : ['Q1', 'Q2', 'Q3', 'Q4'],
        series: p.series
          ? Tools.deepClone(p.series)
          : [
              { name: '本期实际', values: [120, 158, 186, 224], color: accent1 },
              { name: '同期基准', values: [98, 126, 145, 178], color: accent2 },
            ],
        ...(p.colors ? { colors: [...p.colors] } : {}),
        showLegend: p.showLegend ?? true,
        ...(p.legendPosition ? { legendPosition: p.legendPosition } : {}),
        showGrid: p.showGrid ?? true,
        showValues: p.showValues ?? true,
        ...(p.chartInfo ? { chartInfo: Tools.deepClone(p.chartInfo) } : {}),
        ...(p.datasetCode ? { datasetCode: p.datasetCode } : {}),
        ...(p.categoryField ? { categoryField: p.categoryField } : {}),
        ...(p.valueFields ? { valueFields: Tools.deepClone(p.valueFields) } : {}),
      };
    }
    case 'smartArt': {
      const p = (partial ?? {}) as Partial<ISlideSmartArtElement>;
      const w = p.width ?? 760;
      const h = p.height ?? 240;
      const rawUrn =
        p.layoutId ||
        p.smartArtData?.layout?.id ||
        getDefaultSmartArtUrnForLayout(p.layout ?? p.smartArtType ?? 'process');
      const resolvedLayout = resolveSmartArtCategoryAndLayout(rawUrn).internalLayout;
      const items = p.items
        ? Tools.deepClone(p.items)
        : [
            { id: `sa-${generateRandomId(4)}`, title: '需求洞察', subtitle: '业务痛点梳理' },
            { id: `sa-${generateRandomId(4)}`, title: '架构设计', subtitle: '模型与指标定义' },
            { id: `sa-${generateRandomId(4)}`, title: '敏捷交付', subtitle: '自动化验证上线' },
          ];
      const smartArtData = p.smartArtData
        ? Tools.deepClone(p.smartArtData)
        : smartArtItemsToData({
            layout: resolvedLayout,
            layoutId: rawUrn,
            items,
            width: w,
            height: h,
            rebuildFromItems: true,
          });
      return {
        ...baseExtras,
        id,
        type: 'smartArt',
        name: p.name ?? '智能图示',
        x: p.x ?? 100,
        y: p.y ?? 130,
        width: w,
        height: h,
        layout: resolvedLayout,
        smartArtType: resolvedLayout,
        layoutId: smartArtData.layout.id,
        title: p.title ?? '核心实施流程',
        items,
        smartArtData,
        presentationShapes: p.presentationShapes
          ? Tools.deepClone(p.presentationShapes)
          : smartArtData.presentationShapes,
        presentationShapeOrder: p.presentationShapeOrder
          ? [...p.presentationShapeOrder]
          : smartArtData.presentationShapeOrder,
        ...(p.rotation !== undefined ? { rotation: p.rotation } : {}),
        ...(p.accentColor ? { accentColor: p.accentColor } : {}),
      };
    }
    case 'codeBlock': {
      const p = (partial ?? {}) as Partial<ISlideCodeBlockElement>;
      return {
        ...baseExtras,
        id,
        type: 'codeBlock',
        name: p.name ?? '代码块',
        x: p.x ?? 140,
        y: p.y ?? 130,
        width: p.width ?? 560,
        height: p.height ?? 240,
        language: p.language ?? 'typescript',
        code:
          p.code ??
          `const deck = univerAPI.getActiveSlideDeck();\nconst pptxBytes = await deck.exportPptx();\nconsole.log('Exported bytes:', pptxBytes.byteLength);`,
        codeTheme: p.codeTheme ?? 'dark',
        fontSize: p.fontSize ?? 12,
        ...(p.title ? { title: p.title } : {}),
      };
    }
    case 'sheetEmbed': {
      const p = (partial ?? {}) as Partial<ISlideSheetEmbedElement>;
      return {
        ...baseExtras,
        id,
        type: 'sheetEmbed',
        name: p.name ?? '工作表引用',
        x: p.x ?? 140,
        y: p.y ?? 140,
        width: p.width ?? 560,
        height: p.height ?? 220,
        title: p.title ?? '财务预算测算模型快照',
        headers: p.headers ? [...p.headers] : ['科目', 'Q1', 'Q2', 'Q3', 'Q4'],
        rows: p.rows
          ? Tools.deepClone(p.rows)
          : [
              ['主营业务收入', 3200, 3680, 4150, 4890],
              ['研发投入', 640, 710, 780, 860],
              ['经营利润', 890, 1080, 1320, 1690],
            ],
        ...(p.sourceUnitId ? { sourceUnitId: p.sourceUnitId } : {}),
        accentColor: p.accentColor ?? '#059669',
      };
    }
    case 'video':
    case 'audio': {
      const p = (partial ?? {}) as Partial<ISlideMediaElement>;
      const isVideo = elementType === 'video';
      return {
        ...baseExtras,
        id,
        type: elementType,
        name: p.name ?? (isVideo ? '视频媒体' : '音频媒体'),
        x: p.x ?? (isVideo ? 270 : 320),
        y: p.y ?? (isVideo ? 150 : 230),
        width: p.width ?? (isVideo ? 420 : 320),
        height: p.height ?? (isVideo ? 240 : 64),
        rotation: p.rotation ?? 0,
        opacity: p.opacity ?? 1,
        src: p.src ?? '',
        ...(p.poster ? { poster: p.poster } : {}),
        autoPlay: p.autoPlay ?? false,
        loop: p.loop ?? false,
        muted: p.muted ?? false,
        ...(p.startTimeSec !== undefined ? { startTimeSec: p.startTimeSec } : {}),
        ...(p.endTimeSec !== undefined ? { endTimeSec: p.endTimeSec } : {}),
        ...(p.trimStartSec !== undefined ? { trimStartSec: p.trimStartSec } : {}),
        ...(p.trimEndSec !== undefined ? { trimEndSec: p.trimEndSec } : {}),
        ...(p.fadeInMs !== undefined ? { fadeInMs: p.fadeInMs } : {}),
        ...(p.fadeOutMs !== undefined ? { fadeOutMs: p.fadeOutMs } : {}),
        ...(p.volume !== undefined ? { volume: p.volume } : {}),
        ...(p.bookmarks ? { bookmarks: Tools.deepClone(p.bookmarks) } : {}),
      };
    }
    case 'group': {
      const p = (partial ?? {}) as Partial<ISlideGroupElement>;
      const width = p.width ?? 320;
      const height = p.height ?? 200;
      return {
        ...baseExtras,
        id,
        type: 'group',
        name: p.name ?? '组合对象',
        x: p.x ?? 120,
        y: p.y ?? 120,
        width,
        height,
        rotation: p.rotation ?? 0,
        opacity: p.opacity ?? 1,
        children: p.children ? Tools.deepClone(p.children) : [],
        childExtentWidth: p.childExtentWidth ?? width,
        childExtentHeight: p.childExtentHeight ?? height,
      };
    }
  }
}

// ============================================================================
// 1. Slide Page Commands
// ============================================================================

export interface IAddSlidePageCommandParams {
  unitId?: string;
  layoutId?: string | SlideLayoutType;
  title?: string;
  index?: number;
  sectionId?: string;
  slide?: Partial<ISlidePage>;
}

export const AddSlidePageCommand: ICommand<IAddSlidePageCommandParams> = {
  id: 'slides.command.add-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);

    const layout = findLayoutByTypeOrId(next.layouts, params?.layoutId ?? params?.slide?.layoutId ?? 'titleAndContent');
    const built = params?.slide?.elements
      ? {
          elements: Tools.deepClone(params.slide.elements),
          elementOrder: params.slide.elementOrder ? [...params.slide.elementOrder] : Object.keys(params.slide.elements),
        }
      : createElementsFromLayout(layout, next.theme, next.slideSize);

    const slideId = params?.slide?.id || `slide-${generateRandomId(6)}`;
    const resolvedSlideTitle =
      params?.title ?? params?.slide?.title ?? params?.slide?.name ?? `幻灯片 ${next.slideOrder.length + 1}`;
    const newSlide: ISlidePage = {
      id: slideId,
      title: resolvedSlideTitle,
      name: params?.slide?.name ?? resolvedSlideTitle,
      layoutId: layout.id,
      hidden: params?.slide?.hidden ?? false,
      showSlideNumber: params?.slide?.showSlideNumber ?? layout.type !== 'title',
      showMasterSp: params?.slide?.showMasterSp ?? true,
      speakerNotes: params?.slide?.speakerNotes ?? '',
      background: params?.slide?.background
        ? Tools.deepClone(params.slide.background)
        : { type: 'solid', color: next.theme.colors.background },
      transition: params?.slide?.transition
        ? Tools.deepClone(params.slide.transition)
        : { type: 'fade', durationMs: 400 },
      animations: params?.slide?.animations ? Tools.deepClone(params.slide.animations) : [],
      elementOrder: built.elementOrder,
      elements: built.elements,
      ...(params?.slide?.pageSize ? { pageSize: Tools.deepClone(params.slide.pageSize) } : {}),
      ...(params?.slide?.headerFooter ? { headerFooter: Tools.deepClone(params.slide.headerFooter) } : {}),
      ...(params?.slide?.custom ? { custom: Tools.deepClone(params.slide.custom) } : {}),
    };

    next.slides[slideId] = newSlide;
    const activeIdx = next.slideOrder.indexOf(next.activeSlideId);
    const insertIdx =
      typeof params?.index === 'number'
        ? Math.max(0, Math.min(next.slideOrder.length, params.index))
        : activeIdx >= 0
          ? activeIdx + 1
          : next.slideOrder.length;
    next.slideOrder.splice(insertIdx, 0, slideId);
    next.activeSlideId = slideId;

    // Assign to target section or section of active slide
    if (next.sections.length > 0) {
      let targetSec = params?.sectionId
        ? next.sections.find((s) => s.id === params.sectionId)
        : next.sections.find((s) => s.slideIds.includes(prev.activeSlideId));
      if (!targetSec) targetSec = next.sections[next.sections.length - 1];
      if (targetSec && !targetSec.slideIds.includes(slideId)) {
        const refIdx = targetSec.slideIds.indexOf(prev.activeSlideId);
        if (refIdx >= 0) {
          targetSec.slideIds.splice(refIdx + 1, 0, slideId);
        } else {
          targetSec.slideIds.push(slideId);
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IDuplicateSlidePageCommandParams {
  unitId?: string;
  slideId?: string;
}

export const DuplicateSlidePageCommand: ICommand<IDuplicateSlidePageCommandParams> = {
  id: 'slides.command.duplicate-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const sourceId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!sourceId) return false;
    const prev = ctx.unit.save();
    const sourceSlide = prev.slides[sourceId];
    if (!sourceSlide) return false;

    const next = Tools.deepClone(prev);
    const dupSlideId = `slide-${generateRandomId(6)}`;
    const idMap = new Map<string, string>();
    const newElements: Record<string, ISlideElement> = {};
    const newOrder: string[] = [];

    for (const oldElId of sourceSlide.elementOrder) {
      const el = sourceSlide.elements[oldElId];
      if (!el) continue;
      const newElId = `el-${generateRandomId(6)}`;
      idMap.set(oldElId, newElId);
      newElements[newElId] = { ...Tools.deepClone(el), id: newElId };
      newOrder.push(newElId);
    }

    // Remap connector endpoint references
    for (const el of Object.values(newElements)) {
      if (el.type === 'connector') {
        if (el.fromElementId && idMap.has(el.fromElementId)) {
          el.fromElementId = idMap.get(el.fromElementId);
        }
        if (el.toElementId && idMap.has(el.toElementId)) {
          el.toElementId = idMap.get(el.toElementId);
        }
      }
    }

    const newAnimations: ISlideAnimation[] = (sourceSlide.animations ?? []).map((anim) => ({
      ...Tools.deepClone(anim),
      id: `anim-${generateRandomId(6)}`,
      elementId: idMap.get(anim.elementId) ?? anim.elementId,
      ...(anim.triggerElementId
        ? { triggerElementId: idMap.get(anim.triggerElementId) ?? anim.triggerElementId }
        : {}),
    }));

    next.slides[dupSlideId] = {
      ...Tools.deepClone(sourceSlide),
      id: dupSlideId,
      title: `${sourceSlide.title} (副本)`,
      elementOrder: newOrder,
      elements: newElements,
      animations: newAnimations,
    };

    const srcIdx = next.slideOrder.indexOf(sourceId);
    next.slideOrder.splice(srcIdx >= 0 ? srcIdx + 1 : next.slideOrder.length, 0, dupSlideId);
    next.activeSlideId = dupSlideId;

    for (const sec of next.sections) {
      const secIdx = sec.slideIds.indexOf(sourceId);
      if (secIdx >= 0) {
        sec.slideIds.splice(secIdx + 1, 0, dupSlideId);
        break;
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IDeleteSlidePageCommandParams {
  unitId?: string;
  slideId?: string;
}

export const DeleteSlidePageCommand: ICommand<IDeleteSlidePageCommandParams> = {
  id: 'slides.command.delete-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    if (prev.slideOrder.length <= 1) return false;

    const targetId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!targetId || !prev.slides[targetId]) return false;
    if (!canEditSlidePage(prev, targetId)) return false;

    const next = Tools.deepClone(prev);
    const oldIdx = next.slideOrder.indexOf(targetId);
    delete next.slides[targetId];
    next.slideOrder = next.slideOrder.filter((id) => id !== targetId);
    for (const sec of next.sections) {
      sec.slideIds = sec.slideIds.filter((id) => id !== targetId);
    }
    if (next.activeSlideId === targetId) {
      const nextIdx = Math.min(Math.max(0, oldIdx), next.slideOrder.length - 1);
      next.activeSlideId = next.slideOrder[nextIdx];
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IReorderSlidePagesCommandParams {
  unitId?: string;
  slideOrder?: string[];
  slideId?: string;
  direction?: 'up' | 'down';
  toIndex?: number;
}

export const ReorderSlidePagesCommand: ICommand<IReorderSlidePagesCommandParams> = {
  id: 'slides.command.reorder-pages',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    let nextOrder = [...prev.slideOrder];

    if (params?.slideOrder && params.slideOrder.length === prev.slideOrder.length) {
      nextOrder = [...params.slideOrder];
    } else if (params?.slideId) {
      const curIdx = nextOrder.indexOf(params.slideId);
      if (curIdx < 0) return false;
      const targetIdx =
        typeof params.toIndex === 'number'
          ? Math.max(0, Math.min(nextOrder.length - 1, params.toIndex))
          : params.direction === 'up'
            ? Math.max(0, curIdx - 1)
            : Math.min(nextOrder.length - 1, curIdx + 1);
      if (targetIdx === curIdx) return false;
      nextOrder.splice(curIdx, 1);
      nextOrder.splice(targetIdx, 0, params.slideId);
    } else {
      return false;
    }

    const next = Tools.deepClone(prev);
    next.slideOrder = nextOrder;
    // Keep each section's slideIds ordered consistently with slideOrder
    for (const sec of next.sections) {
      const set = new Set(sec.slideIds);
      sec.slideIds = nextOrder.filter((id) => set.has(id));
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IUpdateSlidePagePropsCommandParams {
  unitId?: string;
  slideId?: string;
  applyToAllSlides?: boolean;
  applyLayoutPlaceholders?: boolean;
  patch: {
    title?: string;
    name?: string;
    layoutId?: string | SlideLayoutType;
    hidden?: boolean;
    showSlideNumber?: boolean;
    showMasterSp?: boolean;
    pageSize?: ISlidePageSize | null;
    speakerNotes?: string;
    clearSpeakerNotes?: boolean;
    background?: ISlideBackground;
    clearBackground?: boolean;
    transition?: ISlideTransition;
    clearTransition?: boolean;
  };
}

export const UpdateSlidePagePropsCommand: ICommand<IUpdateSlidePagePropsCommandParams> = {
  id: 'slides.command.update-page-props',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const targetSlideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!targetSlideId) return false;

    const prev = ctx.unit.save();
    if (!params.applyToAllSlides && !canEditSlidePage(prev, targetSlideId)) return false;
    const next = Tools.deepClone(prev);
    const targetIds = params.applyToAllSlides
      ? next.slideOrder.filter((sid) => canEditSlidePage(prev, sid))
      : [targetSlideId];
    if (targetIds.length === 0) return false;

    for (const sid of targetIds) {
      const slide = next.slides[sid];
      if (!slide) continue;
      if (params.patch.title !== undefined && !params.applyToAllSlides) {
        slide.title = params.patch.title;
        slide.name = params.patch.title;
      }
      if (params.patch.name !== undefined && !params.applyToAllSlides) {
        slide.name = params.patch.name;
        slide.title = params.patch.name;
      }
      if (params.patch.hidden !== undefined) {
        slide.hidden = params.patch.hidden;
      }
      if (params.patch.showSlideNumber !== undefined) {
        slide.showSlideNumber = params.patch.showSlideNumber;
      }
      if (params.patch.showMasterSp !== undefined) {
        slide.showMasterSp = params.patch.showMasterSp;
      }
      if (params.patch.pageSize !== undefined) {
        if (params.patch.pageSize === null) {
          delete slide.pageSize;
        } else {
          slide.pageSize = Tools.deepClone(params.patch.pageSize);
        }
      }
      if (params.patch.clearSpeakerNotes && !params.applyToAllSlides) {
        slide.speakerNotes = '';
      } else if (params.patch.speakerNotes !== undefined && !params.applyToAllSlides) {
        slide.speakerNotes = params.patch.speakerNotes;
      }
      if (params.patch.clearBackground) {
        delete slide.background;
      } else if (params.patch.background !== undefined) {
        slide.background = Tools.deepClone(params.patch.background);
      }
      if (params.patch.clearTransition) {
        delete slide.transition;
      } else if (params.patch.transition !== undefined) {
        slide.transition = Tools.deepClone(params.patch.transition);
      }
      if (params.patch.layoutId !== undefined) {
        const layout = findLayoutByTypeOrId(next.layouts, params.patch.layoutId);
        slide.layoutId = layout.id;
        if (params.applyLayoutPlaceholders) {
          const existingRoles = new Set(
            Object.values(slide.elements)
              .map((e) => e.placeholderRole)
              .filter(Boolean)
          );
          const fresh = createElementsFromLayout(layout, next.theme, next.slideSize);
          for (const fId of fresh.elementOrder) {
            const fEl = fresh.elements[fId];
            if (fEl.placeholderRole && !existingRoles.has(fEl.placeholderRole)) {
              slide.elements[fId] = fEl;
              slide.elementOrder.push(fId);
            }
          }
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface ISetActiveSlidePageCommandParams {
  unitId?: string;
  slideId: string;
}

export const SetActiveSlidePageCommand: ICommand<ISetActiveSlidePageCommandParams> = {
  id: 'slides.command.set-active-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.slideId) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const commandService = accessor.get(ICommandService);
    return Boolean(
      commandService.syncExecuteCommand(SetActiveSlideMutation.id, {
        unitId: ctx.unitId,
        slideId: params.slideId,
      })
    );
  },
};

// ============================================================================
// 2. Slide Section Commands
// ============================================================================

export interface IAddSlideSectionCommandParams {
  unitId?: string;
  title?: string;
  slideIds?: string[];
}

export const AddSlideSectionCommand: ICommand<IAddSlideSectionCommandParams> = {
  id: 'slides.command.add-section',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);

    const assignedSlideIds = params?.slideIds ? [...params.slideIds] : [next.activeSlideId];
    const assignedSet = new Set(assignedSlideIds);
    for (const sec of next.sections) {
      sec.slideIds = sec.slideIds.filter((id) => !assignedSet.has(id));
    }

    const newSec: ISlideSection = {
      id: `sec-${generateRandomId(6)}`,
      title: params?.title ?? `章节 ${next.sections.length + 1}`,
      slideIds: assignedSlideIds,
      collapsed: false,
    };
    next.sections.push(newSec);
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IUpdateSlideSectionCommandParams {
  unitId?: string;
  sectionId: string;
  patch: Partial<Pick<ISlideSection, 'title' | 'collapsed' | 'slideIds'>>;
}

export const UpdateSlideSectionCommand: ICommand<IUpdateSlideSectionCommandParams> = {
  id: 'slides.command.update-section',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.sectionId || !params.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    const sec = next.sections.find((s) => s.id === params.sectionId);
    if (!sec) return false;
    if (params.patch.title !== undefined) sec.title = params.patch.title;
    if (params.patch.collapsed !== undefined) sec.collapsed = params.patch.collapsed;
    if (params.patch.slideIds !== undefined) sec.slideIds = [...params.patch.slideIds];
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IDeleteSlideSectionCommandParams {
  unitId?: string;
  sectionId: string;
}

export const DeleteSlideSectionCommand: ICommand<IDeleteSlideSectionCommandParams> = {
  id: 'slides.command.delete-section',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.sectionId) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    if (prev.sections.length <= 1) return false;
    const next = Tools.deepClone(prev);
    const idx = next.sections.findIndex((s) => s.id === params.sectionId);
    if (idx < 0) return false;
    const removed = next.sections[idx];
    next.sections.splice(idx, 1);
    const fallbackSec = next.sections[Math.max(0, idx - 1)] ?? next.sections[0];
    if (fallbackSec) {
      for (const sid of removed.slideIds) {
        if (!fallbackSec.slideIds.includes(sid)) fallbackSec.slideIds.push(sid);
      }
    }
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

// ============================================================================
// 3. Slide Element Commands
// ============================================================================

export interface IAddSlideElementCommandParams {
  unitId?: string;
  slideId?: string;
  elementType?: SlideElementType;
  element?: Partial<ISlideElement>;
  index?: number;
}

export const AddSlideElementCommand: ICommand<IAddSlideElementCommandParams> = {
  id: 'slides.command.add-element',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const type: SlideElementType =
      params?.elementType ?? (params?.element?.type as SlideElementType) ?? 'text';
    const created = createDefaultSlideElement(type, params?.element, next.theme);
    slide.elements[created.id] = created;
    slide.elementOrder = slide.elementOrder.filter((id) => id !== created.id);
    if (typeof params?.index === 'number' && params.index >= 0 && params.index <= slide.elementOrder.length) {
      slide.elementOrder.splice(params.index, 0, created.id);
    } else {
      slide.elementOrder.push(created.id);
    }

    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).selectElements([created.id]);
    }
    return ok;
  },
};

export interface IUpdateSlideElementsCommandParams {
  unitId?: string;
  slideId?: string;
  updates: Array<{
    id: string;
    patch?: Partial<ISlideElement>;
    element?: ISlideElement;
  }>;
}

export const UpdateSlideElementsCommand: ICommand<IUpdateSlideElementsCommandParams> = {
  id: 'slides.command.update-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.updates?.length) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    let changed = false;
    for (const upd of params.updates) {
      const existing = slide.elements[upd.id];
      const elemPermPolicy =
        prev.permissions?.objectPolicies?.[getSlideElementPermissionObjectId(slideId, upd.id)];
      const isCanvasUnlockPatch =
        Boolean(upd.patch) &&
        (upd.patch?.locked === false || upd.patch?.selectable === true) &&
        !prev.permissions?.lockedElementIds?.includes(upd.id) &&
        (!elemPermPolicy || elemPermPolicy.edit === 'all');
      if (!existing || (!isCanvasUnlockPatch && !canEditSlideObject(prev, slideId, upd.id))) {
        continue;
      }
      let merged: ISlideElement = upd.element
        ? Tools.deepClone(upd.element)
        : ({ ...existing, ...Tools.deepClone(upd.patch ?? {}), id: existing.id } as ISlideElement);

      if (merged.type === 'text') {
        if (upd.patch && 'text' in upd.patch && !('paragraphs' in upd.patch)) {
          delete merged.paragraphs;
        }
        merged = syncTextAndParagraphs(merged);
      } else if (
        merged.type === 'group' &&
        existing.type === 'group' &&
        !(upd.patch && 'children' in upd.patch)
      ) {
        const baseW = existing.childExtentWidth && existing.childExtentWidth > 0 ? existing.childExtentWidth : existing.width || 1;
        const baseH = existing.childExtentHeight && existing.childExtentHeight > 0 ? existing.childExtentHeight : existing.height || 1;
        const sx = Math.max(1, merged.width) / Math.max(1, baseW);
        const sy = Math.max(1, merged.height) / Math.max(1, baseH);
        if (Math.abs(sx - 1) > 1e-4 || Math.abs(sy - 1) > 1e-4) {
          merged.children = (existing.children ?? []).map((ch) =>
            scaleSlideElementRecursive(ch, sx, sy, 0, 0)
          );
        }
        merged.childExtentWidth = merged.width;
        merged.childExtentHeight = merged.height;
      }
      slide.elements[upd.id] = merged;
      changed = true;
    }

    if (!changed) return false;
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IDeleteSlideElementsCommandParams {
  unitId?: string;
  slideId?: string;
  elementIds?: string[];
}

export const DeleteSlideElementsCommand: ICommand<IDeleteSlideElementsCommandParams> = {
  id: 'slides.command.delete-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const ids =
      params?.elementIds ??
      (accessor.has(ISlideSelectionService)
        ? accessor.get(ISlideSelectionService).getSelectedElementIds()
        : []);
    if (!ids.length) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const idSet = new Set(ids);
    let removedAny = false;
    for (const id of ids) {
      if (slide.elements[id] && canEditSlideObject(prev, slideId, id)) {
        delete slide.elements[id];
        removedAny = true;
      } else {
        idSet.delete(id);
      }
    }
    if (!removedAny) return false;

    slide.elementOrder = slide.elementOrder.filter((id) => !idSet.has(id));
    if (slide.readingOrder) {
      slide.readingOrder = slide.readingOrder.filter((id) => !idSet.has(id));
    }
    slide.animations = (slide.animations ?? [])
      .filter((a) => !idSet.has(a.elementId))
      .map((a) => {
        if (a.triggerElementId && idSet.has(a.triggerElementId)) {
          const { triggerElementId: _dropped, ...rest } = a;
          return rest;
        }
        return a;
      });

    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).selectElements([]);
    }
    return ok;
  },
};

export type SlideElementAlignMode =
  | 'left'
  | 'center'
  | 'right'
  | 'top'
  | 'middle'
  | 'bottom'
  | 'distributeH'
  | 'distributeV';

export interface IAlignSlideElementsCommandParams {
  unitId?: string;
  slideId?: string;
  elementIds?: string[];
  mode: SlideElementAlignMode;
}

export const AlignSlideElementsCommand: ICommand<IAlignSlideElementsCommandParams> = {
  id: 'slides.command.align-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.mode) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const ids =
      params.elementIds ??
      (accessor.has(ISlideSelectionService)
        ? accessor.get(ISlideSelectionService).getSelectedElementIds()
        : []);
    if (!ids.length) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const targets = ids
      .map((id) => slide.elements[id])
      .filter((el): el is ISlideElement => Boolean(el && canEditSlideObject(prev, slideId, el.id)));
    if (!targets.length) return false;

    const slideW = next.slideSize.widthPt;
    const slideH = next.slideSize.heightPt;

    const minX = targets.length === 1 ? 0 : Math.min(...targets.map((e) => e.x));
    const maxX = targets.length === 1 ? slideW : Math.max(...targets.map((e) => e.x + e.width));
    const minY = targets.length === 1 ? 0 : Math.min(...targets.map((e) => e.y));
    const maxY = targets.length === 1 ? slideH : Math.max(...targets.map((e) => e.y + e.height));

    switch (params.mode) {
      case 'left':
        targets.forEach((e) => {
          e.x = minX;
        });
        break;
      case 'center':
        targets.forEach((e) => {
          e.x = Math.round((minX + maxX) / 2 - e.width / 2);
        });
        break;
      case 'right':
        targets.forEach((e) => {
          e.x = Math.round(maxX - e.width);
        });
        break;
      case 'top':
        targets.forEach((e) => {
          e.y = minY;
        });
        break;
      case 'middle':
        targets.forEach((e) => {
          e.y = Math.round((minY + maxY) / 2 - e.height / 2);
        });
        break;
      case 'bottom':
        targets.forEach((e) => {
          e.y = Math.round(maxY - e.height);
        });
        break;
      case 'distributeH': {
        if (targets.length < 3) return false;
        const sorted = [...targets].sort((a, b) => a.x - b.x);
        const totalWidths = sorted.reduce((acc, e) => acc + e.width, 0);
        const gap = (maxX - minX - totalWidths) / (sorted.length - 1);
        let cursor = minX;
        sorted.forEach((e) => {
          e.x = Math.round(cursor);
          cursor += e.width + gap;
        });
        break;
      }
      case 'distributeV': {
        if (targets.length < 3) return false;
        const sorted = [...targets].sort((a, b) => a.y - b.y);
        const totalHeights = sorted.reduce((acc, e) => acc + e.height, 0);
        const gap = (maxY - minY - totalHeights) / (sorted.length - 1);
        let cursor = minY;
        sorted.forEach((e) => {
          e.y = Math.round(cursor);
          cursor += e.height + gap;
        });
        break;
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IReorderSlideElementLayerCommandParams {
  unitId?: string;
  slideId?: string;
  elementId?: string;
  action?: 'front' | 'back' | 'forward' | 'backward';
  elementOrder?: string[];
}

export const ReorderSlideElementLayerCommand: ICommand<IReorderSlideElementLayerCommandParams> = {
  id: 'slides.command.reorder-element-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    if (params?.elementOrder && params.elementOrder.length === slide.elementOrder.length) {
      slide.elementOrder = [...params.elementOrder];
      return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    }

    const targetId =
      params?.elementId ??
      (accessor.has(ISlideSelectionService)
        ? accessor.get(ISlideSelectionService).getSelectedElementIds()[0]
        : undefined);
    if (!targetId) return false;

    const idx = slide.elementOrder.indexOf(targetId);
    if (idx < 0) return false;
    const order = [...slide.elementOrder];
    order.splice(idx, 1);

    switch (params?.action ?? 'front') {
      case 'front':
        order.push(targetId);
        break;
      case 'back':
        order.unshift(targetId);
        break;
      case 'forward':
        order.splice(Math.min(order.length, idx + 1), 0, targetId);
        break;
      case 'backward':
        order.splice(Math.max(0, idx - 1), 0, targetId);
        break;
    }

    slide.elementOrder = order;
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

// ============================================================================
// 4. Animations, Theme, Slide Size, Find & Replace, Replace Snapshot
// ============================================================================

export interface ISetSlideAnimationsCommandParams {
  unitId?: string;
  slideId?: string;
  animations: ISlideAnimation[];
}

export const SetSlideAnimationsCommand: ICommand<ISetSlideAnimationsCommandParams> = {
  id: 'slides.command.set-animations',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || !Array.isArray(params.animations)) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;
    slide.animations = Tools.deepClone(params.animations);
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IUpdateSlideThemeCommandParams {
  unitId?: string;
  theme: ISlideTheme;
  applyBackgroundToSlides?: boolean;
}

export const UpdateSlideThemeCommand: ICommand<IUpdateSlideThemeCommandParams> = {
  id: 'slides.command.update-theme',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.theme) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    const oldBg = prev.theme.colors.background;
    next.theme = Tools.deepClone(params.theme);

    if (next.masters[0]) {
      next.masters[0].background = { type: 'solid', color: next.theme.colors.background };
    }

    if (params.applyBackgroundToSlides !== false) {
      for (const slide of Object.values(next.slides)) {
        if (!slide.background || (slide.background.type === 'solid' && slide.background.color === oldBg)) {
          slide.background = { type: 'solid', color: next.theme.colors.background };
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface ISetSlideSizeCommandParams {
  unitId?: string;
  preset?: SlideSizePreset;
  widthPt?: number;
  heightPt?: number;
  scaleElements?: boolean;
}

export const SetSlideSizeCommand: ICommand<ISetSlideSizeCommandParams> = {
  id: 'slides.command.set-slide-size',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);

    let nextSize: ISlideSize;
    if (params.preset && params.preset !== 'custom' && SLIDE_SIZE_PRESETS[params.preset]) {
      nextSize = { ...SLIDE_SIZE_PRESETS[params.preset] };
    } else {
      nextSize = {
        preset: params.preset ?? 'custom',
        widthPt: Math.max(200, params.widthPt ?? prev.slideSize.widthPt),
        heightPt: Math.max(150, params.heightPt ?? prev.slideSize.heightPt),
      };
    }

    const sx = nextSize.widthPt / prev.slideSize.widthPt;
    const sy = nextSize.heightPt / prev.slideSize.heightPt;
    next.slideSize = nextSize;
    next.defaultPageSize = mapInternalSizeToPageSize(nextSize);

    if (params.scaleElements !== false && (Math.abs(sx - 1) > 0.001 || Math.abs(sy - 1) > 0.001)) {
      for (const slide of Object.values(next.slides)) {
        for (const el of Object.values(slide.elements)) {
          el.x = Math.round(el.x * sx);
          el.y = Math.round(el.y * sy);
          el.width = Math.round(el.width * sx);
          el.height = Math.round(el.height * sy);
          if (el.type === 'connector') {
            if (el.startX !== undefined) el.startX = Math.round(el.startX * sx);
            if (el.startY !== undefined) el.startY = Math.round(el.startY * sy);
            if (el.endX !== undefined) el.endX = Math.round(el.endX * sx);
            if (el.endY !== undefined) el.endY = Math.round(el.endY * sy);
          } else if (el.type === 'table') {
            el.colWidths = el.colWidths.map((w) => Math.round(w * sx));
            el.rowHeights = el.rowHeights.map((h) => Math.round(h * sy));
          } else if (el.type === 'group') {
            el.children = (el.children ?? []).map((ch) => scaleSlideElementRecursive(ch, sx, sy, 0, 0));
            el.childExtentWidth = el.width;
            el.childExtentHeight = el.height;
          }
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function buildSlideFindRegExp(query: string, options?: ISlideFindOptions): RegExp | null {
  if (!query) return null;
  const escaped = escapeRegExp(query);
  const pattern = options?.wholeWord
    ? `(?<![A-Za-z0-9_\\u4E00-\\u9FFF])${escaped}(?![A-Za-z0-9_\\u4E00-\\u9FFF])`
    : escaped;
  return new RegExp(pattern, options?.matchCase ? 'g' : 'gi');
}

function buildMatchSnippet(source: string, regex: RegExp): string {
  const cloneRe = new RegExp(regex.source, regex.flags);
  const m = cloneRe.exec(source);
  if (!m) return source.slice(0, 60);
  const start = Math.max(0, m.index - 18);
  const end = Math.min(source.length, m.index + m[0].length + 24);
  const prefix = start > 0 ? '...' : '';
  const suffix = end < source.length ? '...' : '';
  return `${prefix}${source.slice(start, end).replace(/\s+/g, ' ').trim()}${suffix}`;
}

function countSmartArtItemMatches(items: ISlideSmartArtItem[], regex: RegExp): { count: number; firstText: string } {
  let count = 0;
  let firstText = '';
  const countStr = (s?: string) => {
    if (!s) return;
    const m = s.match(regex);
    if (m && m.length > 0) {
      count += m.length;
      if (!firstText) firstText = s;
    }
  };
  const walk = (list: ISlideSmartArtItem[]) => {
    for (const item of list) {
      countStr(item.title);
      countStr(item.subtitle);
      if (item.children?.length) walk(item.children);
    }
  };
  walk(items);
  return { count, firstText };
}

/**
 * Searches across a slide presentation snapshot (text elements, shape text, connector labels,
 * table cells, SmartArt items, code blocks, recursive group children, and speaker notes).
 */
export function findSlideDeckText(
  snapshot: ISlideUnitData,
  query: string,
  options?: ISlideFindOptions
): ISlideFindMatch[] {
  const regex = buildSlideFindRegExp(query, options);
  if (!regex) return [];

  const includeNotes =
    options?.includeNotes !== undefined
      ? options.includeNotes
      : options?.includeSpeakerNotes !== false;

  const matches: ISlideFindMatch[] = [];
  const slideIds = options?.slideId ? [options.slideId] : snapshot.slideOrder;

  const scanElement = (
    el: ISlideElement,
    slideId: string,
    slideIndex: number,
    groupId?: string
  ) => {
    if (!el || el.hidden) return;
    const countIn = (s?: string): number => (s ? (s.match(regex)?.length ?? 0) : 0);

    if (el.type === 'text') {
      const c = countIn(el.text);
      if (c > 0) {
        matches.push({
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          ...(groupId ? { groupId } : {}),
          snippet: buildMatchSnippet(el.text, regex),
          count: c,
        });
      }
    } else if (el.type === 'shape') {
      const c = countIn(el.text);
      if (c > 0 && el.text) {
        matches.push({
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          ...(groupId ? { groupId } : {}),
          snippet: buildMatchSnippet(el.text, regex),
          count: c,
        });
      }
    } else if (el.type === 'connector') {
      const c = countIn(el.label);
      if (c > 0 && el.label) {
        matches.push({
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          ...(groupId ? { groupId } : {}),
          snippet: buildMatchSnippet(el.label, regex),
          count: c,
        });
      }
    } else if (el.type === 'codeBlock') {
      const combined = [el.title, el.code].filter(Boolean).join('\n');
      const c = countIn(combined);
      if (c > 0) {
        matches.push({
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          ...(groupId ? { groupId } : {}),
          snippet: buildMatchSnippet(combined, regex),
          count: c,
        });
      }
    } else if (el.type === 'table') {
      for (let r = 0; r < el.cells.length; r++) {
        const row = el.cells[r] ?? [];
        for (let col = 0; col < row.length; col++) {
          const cell = row[col];
          if (!cell || cell.mergedInto) continue;
          const c = countIn(cell.text);
          if (c > 0) {
            matches.push({
              slideId,
              slideIndex,
              target: 'tableCell',
              elementId: el.id,
              ...(groupId ? { groupId } : {}),
              row: r,
              col,
              snippet: buildMatchSnippet(cell.text, regex),
              count: c,
            });
          }
        }
      }
    } else if (el.type === 'smartArt') {
      const titleCount = countIn(el.title);
      const itemsRes = countSmartArtItemMatches(el.items ?? [], regex);
      const totalC = titleCount + itemsRes.count;
      if (totalC > 0) {
        const refStr = itemsRes.firstText || el.title || '';
        matches.push({
          slideId,
          slideIndex,
          target: 'smartArt',
          elementId: el.id,
          ...(groupId ? { groupId } : {}),
          snippet: buildMatchSnippet(refStr, regex),
          count: totalC,
        });
      }
    } else if (el.type === 'group') {
      for (const child of el.children ?? []) {
        scanElement(child, slideId, slideIndex, groupId ?? el.id);
      }
    }
  };

  for (const sid of slideIds) {
    const slide = snapshot.slides[sid];
    if (!slide) continue;
    const slideIndex = Math.max(0, snapshot.slideOrder.indexOf(sid));

    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (el) scanElement(el, sid, slideIndex);
    }

    if (includeNotes && slide.speakerNotes) {
      const nc = slide.speakerNotes.match(regex)?.length ?? 0;
      if (nc > 0) {
        matches.push({
          slideId: sid,
          slideIndex,
          target: 'notes',
          snippet: buildMatchSnippet(slide.speakerNotes, regex),
          count: nc,
        });
      }
    }
  }

  return matches;
}

export interface IFindReplaceDeckResult {
  snapshot: ISlideUnitData;
  matches: ISlideFindMatch[];
  replacedCount: number;
}

/**
 * Pure deck-wide Find & Replace across text elements, shapes, connectors, table cells,
 * SmartArt items, code blocks, recursive group children, slide titles, and speaker notes.
 */
export function findAndReplaceSlideDeckText(
  rawSnapshot: ISlideUnitData,
  query: string,
  replaceText: string,
  options?: ISlideFindOptions & {
    targetElementId?: string;
    targetNotesOnly?: boolean;
    maxReplacements?: number;
  }
): IFindReplaceDeckResult {
  const matches = findSlideDeckText(rawSnapshot, query, options);
  const regex = buildSlideFindRegExp(query, options);
  if (!regex) {
    return { snapshot: Tools.deepClone(rawSnapshot), matches: [], replacedCount: 0 };
  }

  const next = Tools.deepClone(rawSnapshot);
  const includeNotes =
    options?.includeNotes !== undefined
      ? options.includeNotes
      : options?.includeSpeakerNotes !== false;
  const maxRep = options?.maxReplacements ?? Infinity;

  let replacedCount = 0;
  const replaceIn = (str: string): string => {
    if (!str || replacedCount >= maxRep) return str;
    return str.replace(regex, (matched) => {
      if (replacedCount >= maxRep) return matched;
      replacedCount += 1;
      return replaceText;
    });
  };

  const replaceInSmartArtItems = (items: ISlideSmartArtItem[]) => {
    for (const item of items) {
      if (item.title) item.title = replaceIn(item.title);
      if (item.subtitle) item.subtitle = replaceIn(item.subtitle);
      if (item.children?.length) replaceInSmartArtItems(item.children);
    }
  };

  const replaceInElement = (el: ISlideElement): ISlideElement => {
    if (options?.targetNotesOnly) return el;
    if (options?.targetElementId && el.id !== options.targetElementId && el.type !== 'group') {
      return el;
    }

    if (el.type === 'text') {
      const before = replacedCount;
      const nextText = replaceIn(el.text);
      if (replacedCount !== before) {
        el.text = nextText;
        delete el.paragraphs;
        return syncTextAndParagraphs(el);
      }
      return el;
    }
    if (el.type === 'shape' && el.text) {
      el.text = replaceIn(el.text);
      return el;
    }
    if (el.type === 'connector' && el.label) {
      el.label = replaceIn(el.label);
      return el;
    }
    if (el.type === 'codeBlock') {
      if (el.title) el.title = replaceIn(el.title);
      if (el.code) el.code = replaceIn(el.code);
      return el;
    }
    if (el.type === 'table') {
      for (const row of el.cells) {
        for (const cell of row) {
          if (cell.text) cell.text = replaceIn(cell.text);
        }
      }
      return el;
    }
    if (el.type === 'smartArt') {
      if (el.title) el.title = replaceIn(el.title);
      if (el.items) replaceInSmartArtItems(el.items);
      return el;
    }
    if (el.type === 'group') {
      el.children = (el.children ?? []).map((ch) => replaceInElement(ch));
      return el;
    }
    return el;
  };

  const slideIds = options?.slideId ? [options.slideId] : next.slideOrder;
  for (const sid of slideIds) {
    if (!canEditSlidePage(rawSnapshot, sid)) continue;
    const slide = next.slides[sid];
    if (!slide) continue;

    if (!options?.targetElementId && !options?.targetNotesOnly && slide.title) {
      slide.title = replaceIn(slide.title);
    }

    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (!el || !canEditSlideObject(rawSnapshot, sid, elId)) continue;
      slide.elements[elId] = replaceInElement(el);
    }

    if (
      includeNotes &&
      slide.speakerNotes &&
      (!options?.targetElementId || options.targetNotesOnly)
    ) {
      slide.speakerNotes = replaceIn(slide.speakerNotes);
    }
  }

  return { snapshot: next, matches, replacedCount };
}

export function countSlideTextMatches(
  snapshot: ISlideUnitData,
  query: string,
  options?: ISlideFindOptions
): number {
  const structured = findSlideDeckText(snapshot, query, options);
  return structured.reduce((sum, m) => sum + m.count, 0);
}

export interface IFindAndReplaceSlideTextCommandParams extends ISlideFindOptions {
  unitId?: string;
  findText: string;
  replaceText: string;
  targetElementId?: string;
  targetNotesOnly?: boolean;
  maxReplacements?: number;
}

export const FindAndReplaceSlideTextCommand: ICommand<IFindAndReplaceSlideTextCommandParams> = {
  id: 'slides.command.find-replace-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.findText) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePresentation(prev.permissions)) return false;

    const { snapshot: next, replacedCount } = findAndReplaceSlideDeckText(
      prev,
      params.findText,
      params.replaceText,
      params
    );

    if (accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).setLastFindReplaceCount(replacedCount);
    }
    if (replacedCount === 0) return false;
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IReplaceSlideSnapshotCommandParams {
  unitId?: string;
  snapshot: ISlideUnitData;
}

export const ReplaceSlideSnapshotCommand: ICommand<IReplaceSlideSnapshotCommandParams> = {
  id: 'slides.command.replace-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.snapshot) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const normalized = createDefaultSlideUnitData({
      ...Tools.deepClone(params.snapshot),
      id: ctx.unitId,
    });
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, normalized);
  },
};

// ============================================================================
// 5. Slide Master, Layout & Slideshow Settings Commands
// ============================================================================

export interface IUpdateSlideMasterCommandParams {
  unitId?: string;
  masterId?: string;
  patch: {
    name?: string;
    background?: ISlideBackground;
    accentBar?: boolean;
    footerText?: string;
    masterElements?: ISlideElement[];
    theme?: Partial<ISlideTheme>;
  };
  propagateBackgroundToSlides?: boolean;
}

export const UpdateSlideMasterCommand: ICommand<IUpdateSlideMasterCommandParams> = {
  id: 'slides.command.update-master',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);

    let master: ISlideMaster | undefined = params.masterId
      ? next.masters.find((m) => m.id === params.masterId)
      : next.masters[0];

    if (!master) {
      master = {
        id: params.masterId || 'master-default',
        name: '标准商务母版',
        background: { type: 'solid', color: next.theme.colors.background },
        accentBar: true,
        footerText: '',
        masterElements: [],
      };
      next.masters.push(master);
    }

    const prevMasterBg = prev.masters.find((m) => m.id === master!.id)?.background;
    const prevThemeBg = prev.theme.colors.background;

    if (params.patch.name !== undefined) {
      master.name = params.patch.name;
    }
    if (params.patch.background !== undefined) {
      master.background = Tools.deepClone(params.patch.background);
    }
    if (params.patch.accentBar !== undefined) {
      master.accentBar = params.patch.accentBar;
    }
    if (params.patch.footerText !== undefined) {
      master.footerText = params.patch.footerText;
    }
    if (params.patch.masterElements !== undefined) {
      master.masterElements = params.patch.masterElements.map((el) => {
        const cloned = Tools.deepClone(el);
        return cloned.type === 'text' ? syncTextAndParagraphs(cloned) : cloned;
      });
    }
    if (params.patch.theme) {
      next.theme = {
        ...next.theme,
        ...(params.patch.theme.name !== undefined ? { name: params.patch.theme.name } : {}),
        ...(params.patch.theme.majorFont !== undefined
          ? { majorFont: params.patch.theme.majorFont }
          : {}),
        ...(params.patch.theme.minorFont !== undefined
          ? { minorFont: params.patch.theme.minorFont }
          : {}),
        colors: {
          ...next.theme.colors,
          ...(params.patch.theme.colors ?? {}),
        },
      };
    }

    if (params.patch.background !== undefined && params.propagateBackgroundToSlides !== false) {
      const oldMasterJson = prevMasterBg ? JSON.stringify(prevMasterBg) : '';
      for (const slide of Object.values(next.slides)) {
        const matchesOldMaster =
          !slide.background ||
          (oldMasterJson && JSON.stringify(slide.background) === oldMasterJson) ||
          (slide.background.type === 'solid' && slide.background.color === prevThemeBg);
        if (params.propagateBackgroundToSlides === true || matchesOldMaster) {
          slide.background = Tools.deepClone(params.patch.background);
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IUpdateSlideLayoutCommandParams {
  unitId?: string;
  layoutId: string | SlideLayoutType;
  patch: {
    name?: string;
    placeholders?: ISlidePlaceholderSlot[];
    background?: ISlideBackground;
    layoutElements?: ISlideElement[];
  };
  syncExistingSlides?: boolean;
}

export const UpdateSlideLayoutCommand: ICommand<IUpdateSlideLayoutCommandParams> = {
  id: 'slides.command.update-layout',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.layoutId || !params.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;

    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    const layout: ISlideLayout | undefined = next.layouts.find(
      (l) => l.id === params.layoutId || l.type === params.layoutId
    );
    if (!layout) return false;

    if (params.patch.name !== undefined) {
      layout.name = params.patch.name;
    }
    if (params.patch.background !== undefined) {
      layout.background = Tools.deepClone(params.patch.background);
    }
    if (params.patch.layoutElements !== undefined) {
      layout.layoutElements = Tools.deepClone(params.patch.layoutElements);
    }
    if (params.patch.placeholders !== undefined) {
      layout.placeholders = Tools.deepClone(params.patch.placeholders);

      if (params.syncExistingSlides !== false) {
        const scaleX = (next.slideSize.widthPt || 960) / 960;
        const scaleY = (next.slideSize.heightPt || 540) / 540;
        const slotByRole = new Map<string, ISlidePlaceholderSlot>();
        for (const slot of layout.placeholders) {
          slotByRole.set(slot.role, slot);
        }

        for (const slide of Object.values(next.slides)) {
          if (slide.layoutId !== layout.id) continue;
          for (const elId of slide.elementOrder) {
            const el = slide.elements[elId];
            if (!el || !el.placeholderRole) continue;
            const slot = slotByRole.get(el.placeholderRole);
            if (!slot) continue;
            el.x = Math.round(slot.x * scaleX);
            el.y = Math.round(slot.y * scaleY);
            el.width = Math.round(slot.width * scaleX);
            el.height = Math.round(slot.height * scaleY);
            if (el.type === 'text') {
              if (slot.fontSize !== undefined) el.fontSize = slot.fontSize;
              if (slot.align !== undefined) el.align = slot.align;
              slide.elements[elId] = syncTextAndParagraphs(el);
            }
          }
        }
      }
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IUpdateSlideShowSettingsCommandParams {
  unitId?: string;
  patch: Partial<ISlideShowSettings>;
}

export const UpdateSlideShowSettingsCommand: ICommand<IUpdateSlideShowSettingsCommandParams> = {
  id: 'slides.command.update-slideshow-settings',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    next.slideshowSettings = {
      ...(prev.slideshowSettings ?? {}),
      ...Tools.deepClone(params.patch),
    };
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

// ============================================================================
// 6. Element Group / Ungroup & Shape Merge Boolean Commands
// ============================================================================

export interface IGroupSlideElementsCommandParams {
  unitId?: string;
  slideId?: string;
  elementIds?: string[];
  groupId?: string;
  name?: string;
}

export const GroupSlideElementsCommand: ICommand<IGroupSlideElementsCommandParams> = {
  id: 'slides.command.group-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const rawIds =
      params?.elementIds ??
      (accessor.has(ISlideSelectionService)
        ? accessor.get(ISlideSelectionService).getSelectedElementIds()
        : []);
    if (rawIds.length < 2) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const requestedSet = new Set(rawIds);
    const orderedIds = slide.elementOrder.filter(
      (id) => requestedSet.has(id) && slide.elements[id] && canEditSlideObject(prev, slideId, id)
    );
    if (orderedIds.length < 2) return false;

    const childSources = orderedIds.map((id) => slide.elements[id]);
    const minX = Math.min(...childSources.map((e) => e.x));
    const minY = Math.min(...childSources.map((e) => e.y));
    const maxX = Math.max(...childSources.map((e) => e.x + e.width));
    const maxY = Math.max(...childSources.map((e) => e.y + e.height));
    const groupW = Math.max(1, Number((maxX - minX).toFixed(2)));
    const groupH = Math.max(1, Number((maxY - minY).toFixed(2)));

    const localChildren: ISlideElement[] = childSources.map((src) => {
      const clone = Tools.deepClone(src);
      clone.x = Number((clone.x - minX).toFixed(2));
      clone.y = Number((clone.y - minY).toFixed(2));
      if (clone.type === 'connector') {
        if (clone.startX !== undefined) clone.startX = Number((clone.startX - minX).toFixed(2));
        if (clone.startY !== undefined) clone.startY = Number((clone.startY - minY).toFixed(2));
        if (clone.endX !== undefined) clone.endX = Number((clone.endX - minX).toFixed(2));
        if (clone.endY !== undefined) clone.endY = Number((clone.endY - minY).toFixed(2));
      }
      return clone;
    });

    const groupId = params?.groupId || `grp-${generateRandomId(6)}`;
    const groupEl: ISlideGroupElement = {
      id: groupId,
      type: 'group',
      name: params?.name ?? '组合对象',
      x: Number(minX.toFixed(2)),
      y: Number(minY.toFixed(2)),
      width: groupW,
      height: groupH,
      rotation: 0,
      opacity: 1,
      children: localChildren,
      childExtentWidth: groupW,
      childExtentHeight: groupH,
    };

    const groupedSet = new Set(orderedIds);
    const lastIdx = slide.elementOrder.lastIndexOf(orderedIds[orderedIds.length - 1]);
    const nextOrder: string[] = [];
    slide.elementOrder.forEach((id, idx) => {
      if (!groupedSet.has(id)) {
        nextOrder.push(id);
      } else if (idx === lastIdx) {
        nextOrder.push(groupId);
      }
    });

    for (const cid of orderedIds) {
      delete slide.elements[cid];
    }
    slide.elements[groupId] = groupEl;
    slide.elementOrder = nextOrder;
    if (slide.readingOrder) {
      const nextReading: string[] = [];
      let inserted = false;
      for (const id of slide.readingOrder) {
        if (!groupedSet.has(id)) {
          nextReading.push(id);
        } else if (!inserted) {
          nextReading.push(groupId);
          inserted = true;
        }
      }
      slide.readingOrder = nextReading;
    }

    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).selectElements([groupId]);
    }
    return ok;
  },
};

export interface IUngroupSlideElementsCommandParams {
  unitId?: string;
  slideId?: string;
  groupId?: string;
  elementIds?: string[];
}

export const UngroupSlideElementsCommand: ICommand<IUngroupSlideElementsCommandParams> = {
  id: 'slides.command.ungroup-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const candidateIds = params?.groupId
      ? [params.groupId]
      : params?.elementIds ??
        (accessor.has(ISlideSelectionService)
          ? accessor.get(ISlideSelectionService).getSelectedElementIds()
          : []);
    if (!candidateIds.length) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const restoredAllIds: string[] = [];
    let ungroupedAny = false;

    for (const gid of candidateIds) {
      const el = slide.elements[gid];
      if (!el || el.type !== 'group' || !canEditSlideObject(prev, slideId, gid)) continue;

      const worldChildren = resolveGroupChildrenInWorld(el);
      delete slide.elements[gid];

      const restoredForGroup: string[] = [];
      for (const child of worldChildren) {
        const finalId = slide.elements[child.id] ? `el-${generateRandomId(6)}` : child.id;
        child.id = finalId;
        slide.elements[finalId] = child;
        restoredForGroup.push(finalId);
        restoredAllIds.push(finalId);
      }

      const orderIdx = slide.elementOrder.indexOf(gid);
      if (orderIdx >= 0) {
        slide.elementOrder.splice(orderIdx, 1, ...restoredForGroup);
      } else {
        slide.elementOrder.push(...restoredForGroup);
      }

      if (slide.readingOrder) {
        const rIdx = slide.readingOrder.indexOf(gid);
        if (rIdx >= 0) {
          slide.readingOrder.splice(rIdx, 1, ...restoredForGroup);
        }
      }

      ungroupedAny = true;
    }

    if (!ungroupedAny) return false;

    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).selectElements(restoredAllIds);
    }
    return ok;
  },
};

export interface IMergeSlideShapesCommandParams {
  unitId?: string;
  slideId?: string;
  elementIds?: string[];
  mode?: SlideShapeBooleanMode;
  operation?: SlideShapeBooleanMode;
}

export const MergeSlideShapesCommand: ICommand<IMergeSlideShapesCommandParams> = {
  id: 'slides.command.merge-shapes',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const effectiveMode = params?.mode ?? params?.operation;
    if (!effectiveMode || !params) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const rawIds =
      params.elementIds ??
      (accessor.has(ISlideSelectionService)
        ? accessor.get(ISlideSelectionService).getSelectedElementIds()
        : []);
    if (rawIds.length < 2) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const targets = rawIds
      .map((id) => slide.elements[id])
      .filter(
        (el): el is ISlideElement =>
          Boolean(
            el &&
              (el.type === 'shape' || el.type === 'svg' || el.type === 'text') &&
              canEditSlideObject(prev, slideId, el.id)
          )
      );
    if (targets.length < 2) return false;

    const mergedShapes = mergeSlideShapes(targets, effectiveMode, next.theme);
    if (mergedShapes.length === 0) return false;

    const removeSet = new Set(targets.map((t) => t.id));
    const insertAnchorId = targets[targets.length - 1].id;
    const anchorIdx = slide.elementOrder.indexOf(insertAnchorId);

    for (const id of removeSet) {
      delete slide.elements[id];
    }
    for (const mEl of mergedShapes) {
      slide.elements[mEl.id] = mEl;
    }

    const newIds = mergedShapes.map((m) => m.id);
    const filteredOrder: string[] = [];
    let inserted = false;
    slide.elementOrder.forEach((id, idx) => {
      if (idx === anchorIdx && !inserted) {
        filteredOrder.push(...newIds);
        inserted = true;
      }
      if (!removeSet.has(id)) {
        filteredOrder.push(id);
      }
    });
    if (!inserted) filteredOrder.push(...newIds);
    slide.elementOrder = filteredOrder;

    if (slide.readingOrder) {
      slide.readingOrder = slide.readingOrder.filter((id) => !removeSet.has(id)).concat(newIds);
    }

    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).selectElements(newIds);
    }
    return ok;
  },
};

// ============================================================================
// 7. Slide & Element-Anchored Thread Comments Commands
// ============================================================================

export interface IAddSlideCommentCommandParams {
  unitId?: string;
  slideId?: string;
  id?: string;
  x?: number;
  y?: number;
  elementId?: string;
  author?: string;
  text: string;
  createdAt?: string;
}

export const AddSlideCommentCommand: ICommand<IAddSlideCommentCommandParams> = {
  id: 'slides.command.add-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.text?.trim()) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const anchoredEl = params.elementId ? slide.elements[params.elementId] : undefined;
    const x = params.x ?? (anchoredEl ? Math.round(anchoredEl.x + anchoredEl.width - 8) : 120);
    const y = params.y ?? (anchoredEl ? Math.round(Math.max(8, anchoredEl.y - 8)) : 120);

    const thread: ISlideCommentThread = {
      id: params.id || `cmt-${generateRandomId(6)}`,
      x,
      y,
      ...(params.elementId ? { elementId: params.elementId } : {}),
      author: params.author?.trim() || '协作者',
      text: params.text.trim(),
      resolved: false,
      createdAt: params.createdAt || new Date().toISOString(),
      replies: [],
    };

    slide.comments = [...(slide.comments ?? []), thread];
    const ok = executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).setActiveCommentId(thread.id);
    }
    return ok;
  },
};

export interface IReplySlideCommentCommandParams {
  unitId?: string;
  slideId?: string;
  commentId: string;
  replyId?: string;
  author?: string;
  text: string;
  createdAt?: string;
}

export const ReplySlideCommentCommand: ICommand<IReplySlideCommentCommandParams> = {
  id: 'slides.command.reply-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId || !params.text?.trim()) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    const thread = slide?.comments?.find((c) => c.id === params.commentId);
    if (!thread) return false;

    const reply: ISlideCommentReply = {
      id: params.replyId || `rep-${generateRandomId(6)}`,
      author: params.author?.trim() || '协作者',
      text: params.text.trim(),
      createdAt: params.createdAt || new Date().toISOString(),
    };
    thread.replies = [...(thread.replies ?? []), reply];
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IResolveSlideCommentCommandParams {
  unitId?: string;
  slideId?: string;
  commentId: string;
  resolved?: boolean;
}

export const ResolveSlideCommentCommand: ICommand<IResolveSlideCommentCommandParams> = {
  id: 'slides.command.resolve-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    const thread = slide?.comments?.find((c) => c.id === params.commentId);
    if (!thread) return false;

    thread.resolved = params.resolved !== undefined ? params.resolved : true;
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface IDeleteSlideCommentCommandParams {
  unitId?: string;
  slideId?: string;
  commentId: string;
}

export const DeleteSlideCommentCommand: ICommand<IDeleteSlideCommentCommandParams> = {
  id: 'slides.command.delete-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide?.comments?.some((c) => c.id === params.commentId)) return false;

    slide.comments = slide.comments.filter((c) => c.id !== params.commentId);
    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

// ============================================================================
// 8. Accessibility Inspection, Reading Order & Presentation Permissions
// ============================================================================

export function getSlideEffectiveReadingOrder(slide: ISlidePage): string[] {
  const baseOrder =
    slide.readingOrder && slide.readingOrder.length > 0
      ? slide.readingOrder
      : slide.elementOrder;
  const seen = new Set<string>();
  const result: string[] = [];

  for (const id of baseOrder) {
    const el = slide.elements[id];
    if (el && !el.hidden && !el.isDecorative && !seen.has(id)) {
      seen.add(id);
      result.push(id);
    }
  }
  for (const id of slide.elementOrder) {
    const el = slide.elements[id];
    if (el && !el.hidden && !el.isDecorative && !seen.has(id)) {
      seen.add(id);
      result.push(id);
    }
  }
  return result;
}

export function inspectSlideDeckAccessibility(
  unitOrSnapshot: ISlideUnitData | SlideUnitModel
): ISlideAccessibilityInspectionResult {
  const snapshot: ISlideUnitData =
    typeof (unitOrSnapshot as SlideUnitModel).save === 'function'
      ? (unitOrSnapshot as SlideUnitModel).save()
      : (unitOrSnapshot as ISlideUnitData);

  const issues: ISlideAccessibilityIssue[] = [];
  const readingOrderBySlide: Record<string, string[]> = {};
  const seenTitles = new Map<string, number>();

  const requiresAltTextTypes = new Set<SlideElementType>([
    'image',
    'svg',
    'chart',
    'smartArt',
    'table',
    'video',
    'audio',
    'sheetEmbed',
  ]);

  const checkElement = (el: ISlideElement, slideId: string, slideIndex: number) => {
    if (!el || el.hidden || el.isDecorative) return;

    if (el.type === 'group') {
      for (const ch of el.children ?? []) {
        checkElement(ch, slideId, slideIndex);
      }
      return;
    }

    const needsAlt =
      requiresAltTextTypes.has(el.type) ||
      (el.type === 'shape' && !(el as ISlideShapeElement).text?.trim());

    if (needsAlt && !el.altText?.trim()) {
      issues.push({
        code: 'MISSING_ALT_TEXT',
        severity: 'error',
        slideId,
        slideIndex,
        elementId: el.id,
        message: `元素「${el.name || el.type}」缺少无障碍替代文本 (altText) 且未标记为装饰性元素`,
      });
    }

    if (el.type === 'text' && (el.fontSize ?? 18) < 10) {
      issues.push({
        code: 'SMALL_FONT_SIZE',
        severity: 'warning',
        slideId,
        slideIndex,
        elementId: el.id,
        message: `文本框「${el.name || el.id}」字号小于 10pt，影响投影可读性`,
      });
    }
  };

  snapshot.slideOrder.forEach((slideId, slideIndex) => {
    const slide = snapshot.slides[slideId];
    if (!slide) return;

    readingOrderBySlide[slideId] = getSlideEffectiveReadingOrder(slide);
    if (slide.hidden) return;

    const hasTitlePlaceholder = Object.values(slide.elements).some(
      (e) => e.type === 'text' && e.placeholderRole === 'title' && e.text.trim().length > 0
    );
    const cleanTitle = (slide.title ?? '').trim();
    if (!cleanTitle && !hasTitlePlaceholder) {
      issues.push({
        code: 'MISSING_SLIDE_TITLE',
        severity: 'warning',
        slideId,
        slideIndex,
        message: `第 ${slideIndex + 1} 页幻灯片缺少标题，屏幕阅读器难以建立目录导航`,
      });
    } else if (cleanTitle) {
      if (seenTitles.has(cleanTitle)) {
        issues.push({
          code: 'DUPLICATE_SLIDE_TITLE',
          severity: 'warning',
          slideId,
          slideIndex,
          message: `第 ${slideIndex + 1} 页与第 ${(seenTitles.get(cleanTitle) ?? 0) + 1} 页标题重复：「${cleanTitle}」`,
        });
      } else {
        seenTitles.set(cleanTitle, slideIndex);
      }
    }

    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (el) checkElement(el, slideId, slideIndex);
    }
  });

  const errorCount = issues.filter((i) => i.severity === 'error').length;
  const warningCount = issues.filter((i) => i.severity === 'warning').length;
  const score = Math.max(0, 100 - errorCount * 15 - warningCount * 5);

  return {
    passed: errorCount === 0,
    score,
    issues,
    readingOrderBySlide,
  };
}

const COMMON_ENGLISH_TYPOS: Readonly<Record<string, string>> = {
  accomodate: 'accommodate',
  accomodation: 'accommodation',
  acheive: 'achieve',
  acheived: 'achieved',
  acheivement: 'achievement',
  adress: 'address',
  anual: 'annual',
  annualy: 'annually',
  apparentley: 'apparently',
  architechture: 'architecture',
  arcitecture: 'architecture',
  arguement: 'argument',
  availibility: 'availability',
  beleive: 'believe',
  beleived: 'believed',
  buisness: 'business',
  busines: 'business',
  calender: 'calendar',
  catagory: 'category',
  collaberation: 'collaboration',
  collegue: 'colleague',
  collegues: 'colleagues',
  commited: 'committed',
  committment: 'commitment',
  compatable: 'compatible',
  concious: 'conscious',
  consistant: 'consistent',
  curiousity: 'curiosity',
  custmer: 'customer',
  cutomer: 'customer',
  decison: 'decision',
  definately: 'definitely',
  definitly: 'definitely',
  deployement: 'deployment',
  documenation: 'documentation',
  enviroment: 'environment',
  enviromental: 'environmental',
  existance: 'existence',
  experiance: 'experience',
  febuary: 'February',
  finacial: 'financial',
  finaly: 'finally',
  foriegn: 'foreign',
  fourty: 'forty',
  freind: 'friend',
  garantee: 'guarantee',
  goverment: 'government',
  grammer: 'grammar',
  guaruntee: 'guarantee',
  happend: 'happened',
  harrass: 'harass',
  imediatly: 'immediately',
  immediatly: 'immediately',
  implemenation: 'implementation',
  implmentation: 'implementation',
  independant: 'independent',
  infrastruture: 'infrastructure',
  intergrate: 'integrate',
  intergration: 'integration',
  knowlege: 'knowledge',
  liason: 'liaison',
  maintainance: 'maintenance',
  maintenence: 'maintenance',
  managment: 'management',
  mangement: 'management',
  millenium: 'millennium',
  miniscule: 'minuscule',
  mispell: 'misspell',
  mispelled: 'misspelled',
  neccessary: 'necessary',
  necesary: 'necessary',
  noticable: 'noticeable',
  occured: 'occurred',
  occurence: 'occurrence',
  occuring: 'occurring',
  oportunity: 'opportunity',
  oppurtunity: 'opportunity',
  paralell: 'parallel',
  parrallel: 'parallel',
  perfomance: 'performance',
  performence: 'performance',
  perseverence: 'perseverance',
  posession: 'possession',
  prefered: 'preferred',
  presenation: 'presentation',
  presentaion: 'presentation',
  priviledge: 'privilege',
  profesional: 'professional',
  proffesional: 'professional',
  publically: 'publicly',
  quater: 'quarter',
  quaterly: 'quarterly',
  questionaire: 'questionnaire',
  reccomend: 'recommend',
  recieve: 'receive',
  recieved: 'received',
  recieving: 'receiving',
  recomend: 'recommend',
  recomended: 'recommended',
  refered: 'referred',
  refering: 'referring',
  relavant: 'relevant',
  rember: 'remember',
  remeber: 'remember',
  resistence: 'resistance',
  responsibilty: 'responsibility',
  revelant: 'relevant',
  reveneu: 'revenue',
  revnue: 'revenue',
  scalibility: 'scalability',
  scedule: 'schedule',
  schedual: 'schedule',
  seperate: 'separate',
  seperated: 'separated',
  stratagy: 'strategy',
  succesful: 'successful',
  successfull: 'successful',
  sucess: 'success',
  sucessful: 'successful',
  sumary: 'summary',
  suprise: 'surprise',
  surprize: 'surprise',
  teh: 'the',
  temperture: 'temperature',
  tendancy: 'tendency',
  therefor: 'therefore',
  threshhold: 'threshold',
  tommorow: 'tomorrow',
  tomorow: 'tomorrow',
  truely: 'truly',
  unforseen: 'unforeseen',
  unfortunatly: 'unfortunately',
  untill: 'until',
  visability: 'visibility',
  wierd: 'weird',
  writting: 'writing',
};

const OPEN_BRACKET_TO_CLOSE: Readonly<Record<string, string>> = {
  '(': ')',
  '[': ']',
  '{': '}',
  '（': '）',
  '【': '】',
  '「': '」',
  '『': '』',
  '《': '》',
};

const CLOSE_BRACKET_TO_OPEN: Readonly<Record<string, string>> = {
  ')': '(',
  ']': '[',
  '}': '{',
  '）': '（',
  '】': '【',
  '」': '「',
  '』': '『',
  '》': '《',
};

function matchWordCasing(sourceWord: string, suggestion: string): string {
  if (!sourceWord || !suggestion) return suggestion;
  if (sourceWord.length > 1 && sourceWord === sourceWord.toUpperCase()) {
    return suggestion.toUpperCase();
  }
  const first = sourceWord[0];
  if (first >= 'A' && first <= 'Z') {
    return suggestion[0].toUpperCase() + suggestion.slice(1);
  }
  return suggestion;
}

function maskUrlsAndTemplateTokens(text: string): string {
  return text
    .replace(/https?:\/\/[^\s)"'\]]+/gi, (m) => ' '.repeat(m.length))
    .replace(/[$#]\{[^}]*\}/g, (m) => ' '.repeat(m.length));
}

function extractSpellSnippet(source: string, index: number, length: number): string {
  const start = Math.max(0, index - 18);
  const end = Math.min(source.length, index + Math.max(1, length) + 22);
  const prefix = start > 0 ? '...' : '';
  const suffix = end < source.length ? '...' : '';
  return `${prefix}${source.slice(start, end).replace(/\s+/g, ' ').trim()}${suffix}`;
}

/**
 * Inspects a presentation deck for English spelling typos, repeated consecutive words (`the the`),
 * unclosed brackets/quotes, inconsistent brand/glossary terms (`customGlossary`), and speaker-note
 * issues across all slides (including text boxes, shapes, connectors, tables, SmartArt, groups, and notes).
 */
export function checkSlideDeckSpellingAndTerms(
  deck: ISlideUnitData | SlideUnitModel | { getSnapshot(): ISlideUnitData },
  options?: ISlideSpellCheckOptions
): ISlideSpellCheckResult {
  const snapshot: ISlideUnitData =
    typeof (deck as SlideUnitModel).save === 'function'
      ? (deck as SlideUnitModel).save()
      : typeof (deck as { getSnapshot?: () => ISlideUnitData }).getSnapshot === 'function'
        ? (deck as { getSnapshot: () => ISlideUnitData }).getSnapshot()
        : (deck as ISlideUnitData);

  const includeNotes = options?.includeNotes !== false;
  const includeHidden = options?.includeHiddenSlides !== false;
  const ignoreSet = new Set(
    (options?.ignoreWords ?? []).map((w) => w.trim().toLowerCase()).filter(Boolean)
  );

  const compiledGlossary: Array<{
    keyLower: string;
    canonical: string;
    regex: RegExp;
  }> = [];

  if (options?.customGlossary) {
    for (const [rawKey, canonical] of Object.entries(options.customGlossary)) {
      const cleanKey = rawKey.trim();
      if (!cleanKey || !canonical) continue;
      const escaped = escapeRegExp(cleanKey);
      const startsWord = /^[A-Za-z0-9_]/.test(cleanKey);
      const endsWord = /[A-Za-z0-9_]$/.test(cleanKey);
      const pattern = `${startsWord ? '(?<![A-Za-z0-9_])' : ''}${escaped}${endsWord ? '(?![A-Za-z0-9_])' : ''}`;
      compiledGlossary.push({
        keyLower: cleanKey.toLowerCase(),
        canonical,
        regex: new RegExp(pattern, 'gi'),
      });
    }
  }

  // Pre-scan deck for mixedCase brand tokens (e.g. UniverSlides, PowerPoint, JavaScript, AcmeCloud)
  // so cross-slide inconsistent casing is detected automatically even outside customGlossary.
  const explicitGlossaryLowers = new Set<string>();
  for (const g of compiledGlossary) {
    explicitGlossaryLowers.add(g.keyLower);
    explicitGlossaryLowers.add(g.canonical.toLowerCase());
  }

  const mixedCaseCounts = new Map<string, Map<string, number>>();
  const recordBrandTokens = (str?: string) => {
    if (!str) return;
    const masked = maskUrlsAndTemplateTokens(str);
    for (const m of masked.matchAll(/\b[A-Za-z]*[a-z][A-Z][A-Za-z0-9]*\b/g)) {
      const word = m[0];
      const lower = word.toLowerCase();
      if (explicitGlossaryLowers.has(lower) || ignoreSet.has(lower)) continue;
      let bucket = mixedCaseCounts.get(lower);
      if (!bucket) {
        bucket = new Map<string, number>();
        mixedCaseCounts.set(lower, bucket);
      }
      bucket.set(word, (bucket.get(word) ?? 0) + 1);
    }
  };

  const slideIds = options?.slideId ? [options.slideId] : snapshot.slideOrder;

  const collectElementTextsForBrandScan = (el: ISlideElement) => {
    if (!el || el.hidden) return;
    if (el.type === 'text') recordBrandTokens(el.text);
    else if (el.type === 'shape') recordBrandTokens(el.text);
    else if (el.type === 'connector') recordBrandTokens(el.label);
    else if (el.type === 'table') {
      for (const row of el.cells ?? []) {
        for (const cell of row ?? []) {
          if (cell && !cell.mergedInto) recordBrandTokens(cell.text);
        }
      }
    } else if (el.type === 'smartArt') {
      recordBrandTokens(el.title);
      const walkItems = (items: ISlideSmartArtItem[]) => {
        for (const item of items) {
          recordBrandTokens(item.title);
          recordBrandTokens(item.subtitle);
          if (item.children?.length) walkItems(item.children);
        }
      };
      walkItems(el.items ?? []);
    } else if (el.type === 'group') {
      for (const ch of el.children ?? []) collectElementTextsForBrandScan(ch);
    }
  };

  for (const sid of slideIds) {
    const slide = snapshot.slides[sid];
    if (!slide || (!includeHidden && slide.hidden)) continue;
    recordBrandTokens(slide.title);
    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (el) collectElementTextsForBrandScan(el);
    }
    if (includeNotes && slide.speakerNotes) {
      recordBrandTokens(slide.speakerNotes);
    }
  }

  const autoBrandCanonical = new Map<string, string>();
  for (const [lower, variants] of mixedCaseCounts.entries()) {
    let bestForm = '';
    let bestCount = 0;
    for (const [form, cnt] of variants.entries()) {
      if (cnt > bestCount) {
        bestCount = cnt;
        bestForm = form;
      }
    }
    if (bestForm) autoBrandCanonical.set(lower, bestForm);
  }

  const issues: ISlideSpellCheckIssue[] = [];

  interface ITextCheckContext {
    slideId: string;
    slideIndex: number;
    target: SlideSpellCheckTarget;
    elementId?: string;
    groupId?: string;
    row?: number;
    col?: number;
  }

  const inspectTextSegment = (rawText: string | undefined, ctx: ITextCheckContext) => {
    if (!rawText || !rawText.trim()) return;
    const masked = maskUrlsAndTemplateTokens(rawText);

    const pushIssue = (
      code: SlideSpellCheckIssueCode,
      severity: 'error' | 'warning',
      found: string,
      index: number,
      message: string,
      suggestion?: string
    ) => {
      issues.push({
        code,
        severity,
        slideId: ctx.slideId,
        slideIndex: ctx.slideIndex,
        target: ctx.target,
        ...(ctx.elementId ? { elementId: ctx.elementId } : {}),
        ...(ctx.groupId ? { groupId: ctx.groupId } : {}),
        ...(ctx.row !== undefined ? { row: ctx.row } : {}),
        ...(ctx.col !== undefined ? { col: ctx.col } : {}),
        found,
        ...(suggestion !== undefined ? { suggestion } : {}),
        snippet: extractSpellSnippet(rawText, index, found.length),
        message,
      });
    };

    // 1. Custom glossary & cross-slide brand terminology consistency
    const coveredSpans: Array<{ start: number; end: number }> = [];
    for (const g of compiledGlossary) {
      const re = new RegExp(g.regex.source, g.regex.flags);
      for (const m of masked.matchAll(re)) {
        const start = m.index ?? 0;
        const end = start + m[0].length;
        const actual = rawText.slice(start, end);
        coveredSpans.push({ start, end });
        if (actual !== g.canonical) {
          pushIssue(
            'INCONSISTENT_TERM',
            'warning',
            actual,
            start,
            `术语不一致：「${actual}」建议统一为「${g.canonical}」`,
            g.canonical
          );
        }
      }
    }

    const isSpanCovered = (start: number, end: number): boolean =>
      coveredSpans.some((s) => start < s.end && end > s.start);

    // 2. Common English spelling typos & auto-detected mixedCase brand consistency
    for (const m of masked.matchAll(/\b([A-Za-z][A-Za-z0-9]*)\b/g)) {
      const word = m[1];
      const start = m.index ?? 0;
      const end = start + word.length;
      if (isSpanCovered(start, end)) continue;
      const lower = word.toLowerCase();
      if (ignoreSet.has(lower)) continue;

      const canonicalBrand = autoBrandCanonical.get(lower);
      if (canonicalBrand && word !== canonicalBrand) {
        pushIssue(
          'INCONSISTENT_TERM',
          'warning',
          word,
          start,
          `品牌/专有词汇大小写不一致：「${word}」建议统一为「${canonicalBrand}」`,
          canonicalBrand
        );
        continue;
      }

      if (/^[A-Za-z]{2,}$/.test(word)) {
        const typoFix = COMMON_ENGLISH_TYPOS[lower];
        if (typoFix) {
          const casedSuggestion = matchWordCasing(word, typoFix);
          pushIssue(
            'SPELLING_TYPO',
            'warning',
            word,
            start,
            `疑似英文拼写错误：「${word}」建议改为「${casedSuggestion}」`,
            casedSuggestion
          );
        }
      }
    }

    // 3. Repeated consecutive words (e.g. "the the", "is is")
    for (const m of masked.matchAll(/\b([A-Za-z]+)\s+(\1)\b/gi)) {
      const full = rawText.slice(m.index ?? 0, (m.index ?? 0) + m[0].length);
      const single = m[1];
      pushIssue(
        'REPEATED_WORD',
        'warning',
        full,
        m.index ?? 0,
        `连续重复单词：「${full}」建议精简为「${single}」`,
        single
      );
    }

    // 4. Unclosed brackets & quotes
    const bracketStack: Array<{ ch: string; index: number }> = [];
    for (let i = 0; i < masked.length; i++) {
      const ch = masked[i];
      if (OPEN_BRACKET_TO_CLOSE[ch]) {
        bracketStack.push({ ch, index: i });
      } else if (CLOSE_BRACKET_TO_OPEN[ch]) {
        const expectedOpen = CLOSE_BRACKET_TO_OPEN[ch];
        if (
          bracketStack.length > 0 &&
          bracketStack[bracketStack.length - 1].ch === expectedOpen
        ) {
          bracketStack.pop();
        } else {
          if (ch === ')' && /(?:^|\n)\s*[0-9A-Za-z]\)$/.test(masked.slice(0, i + 1))) {
            continue;
          }
          pushIssue(
            'UNCLOSED_BRACKET_OR_QUOTE',
            'error',
            ch,
            i,
            `括号未配对：缺少与「${ch}」对应的左括号「${expectedOpen}」`,
            `${expectedOpen}${ch}`
          );
        }
      }
    }
    for (const unclosed of bracketStack) {
      const closeCh = OPEN_BRACKET_TO_CLOSE[unclosed.ch];
      pushIssue(
        'UNCLOSED_BRACKET_OR_QUOTE',
        'error',
        unclosed.ch,
        unclosed.index,
        `括号未闭合：「${unclosed.ch}」缺少对应的右括号「${closeCh}」`,
        `${unclosed.ch}${closeCh}`
      );
    }

    // Straight double quotes `"`
    const straightDoubleIndices: number[] = [];
    for (let i = 0; i < masked.length; i++) {
      if (masked[i] === '"' && masked[i - 1] !== '\\') {
        straightDoubleIndices.push(i);
      }
    }
    if (straightDoubleIndices.length % 2 === 1) {
      const oddIdx = straightDoubleIndices[straightDoubleIndices.length - 1];
      pushIssue(
        'UNCLOSED_BRACKET_OR_QUOTE',
        'error',
        '"',
        oddIdx,
        '双引号 `"` 未闭合',
        '""'
      );
    }

    // Curly double quotes `“` / `”`
    const curlyDoubleStack: Array<{ ch: string; index: number }> = [];
    for (let i = 0; i < masked.length; i++) {
      const ch = masked[i];
      if (ch === '“') {
        curlyDoubleStack.push({ ch, index: i });
      } else if (ch === '”') {
        if (curlyDoubleStack.length > 0 && curlyDoubleStack[curlyDoubleStack.length - 1].ch === '“') {
          curlyDoubleStack.pop();
        } else {
          pushIssue('UNCLOSED_BRACKET_OR_QUOTE', 'error', '”', i, '中文/弯双引号 `”` 缺少左引号 `“`', '“”');
        }
      }
    }
    for (const unclosed of curlyDoubleStack) {
      pushIssue(
        'UNCLOSED_BRACKET_OR_QUOTE',
        'error',
        unclosed.ch,
        unclosed.index,
        '中文/弯双引号 `“` 未闭合',
        '“”'
      );
    }

    // Curly single quotes `‘` / `’` (ignoring apostrophes preceded by word chars when no open `‘`)
    const curlySingleStack: number[] = [];
    for (let i = 0; i < masked.length; i++) {
      const ch = masked[i];
      if (ch === '‘') {
        curlySingleStack.push(i);
      } else if (ch === '’') {
        if (curlySingleStack.length > 0) {
          curlySingleStack.pop();
        } else if (!/[A-Za-z0-9]/.test(masked[i - 1] ?? '')) {
          pushIssue('UNCLOSED_BRACKET_OR_QUOTE', 'error', '’', i, '弯单引号 `’` 缺少左引号 `‘`', '‘’');
        }
      }
    }
    for (const idx of curlySingleStack) {
      pushIssue('UNCLOSED_BRACKET_OR_QUOTE', 'error', '‘', idx, '弯单引号 `‘` 未闭合', '‘’');
    }

    // Straight single quotes `'` (ignoring contractions/possessives like don't / users')
    let openStraightSingleIdx: number | null = null;
    for (let i = 0; i < masked.length; i++) {
      if (masked[i] !== "'" || masked[i - 1] === '\\') continue;
      const prevIsWord = /[A-Za-z0-9]/.test(masked[i - 1] ?? '');
      const nextIsWord = /[A-Za-z0-9]/.test(masked[i + 1] ?? '');
      if (prevIsWord && nextIsWord) continue; // contraction like don't
      if (openStraightSingleIdx === null) {
        if (!prevIsWord && /\S/.test(masked[i + 1] ?? '')) {
          openStraightSingleIdx = i;
        }
      } else if (!nextIsWord) {
        openStraightSingleIdx = null;
      }
    }
    if (openStraightSingleIdx !== null) {
      pushIssue(
        'UNCLOSED_BRACKET_OR_QUOTE',
        'error',
        "'",
        openStraightSingleIdx,
        "单引号 `'` 未闭合",
        "''"
      );
    }
  };

  const inspectElementRecursive = (
    el: ISlideElement,
    slideId: string,
    slideIndex: number,
    groupId?: string
  ) => {
    if (!el || el.hidden) return;

    if (el.type === 'text') {
      inspectTextSegment(el.text, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
    } else if (el.type === 'shape') {
      inspectTextSegment(el.text, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
    } else if (el.type === 'connector') {
      inspectTextSegment(el.label, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
    } else if (el.type === 'codeBlock') {
      inspectTextSegment(el.title, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
    } else if (el.type === 'chart') {
      inspectTextSegment(el.title, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
      for (const cat of el.categories ?? []) {
        inspectTextSegment(cat, {
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          groupId,
        });
      }
      for (const ser of el.series ?? []) {
        inspectTextSegment(ser.name, {
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          groupId,
        });
      }
    } else if (el.type === 'sheetEmbed') {
      inspectTextSegment(el.title, {
        slideId,
        slideIndex,
        target: 'element',
        elementId: el.id,
        groupId,
      });
      for (const hdr of el.headers ?? []) {
        inspectTextSegment(hdr, {
          slideId,
          slideIndex,
          target: 'element',
          elementId: el.id,
          groupId,
        });
      }
    } else if (el.type === 'table') {
      for (let r = 0; r < el.cells.length; r++) {
        const row = el.cells[r] ?? [];
        for (let col = 0; col < row.length; col++) {
          const cell = row[col];
          if (!cell || cell.mergedInto) continue;
          inspectTextSegment(cell.text, {
            slideId,
            slideIndex,
            target: 'tableCell',
            elementId: el.id,
            groupId,
            row: r,
            col,
          });
        }
      }
    } else if (el.type === 'smartArt') {
      inspectTextSegment(el.title, {
        slideId,
        slideIndex,
        target: 'smartArt',
        elementId: el.id,
        groupId,
      });
      const walkSmartArt = (items: ISlideSmartArtItem[]) => {
        for (const item of items) {
          inspectTextSegment(item.title, {
            slideId,
            slideIndex,
            target: 'smartArt',
            elementId: el.id,
            groupId,
          });
          inspectTextSegment(item.subtitle, {
            slideId,
            slideIndex,
            target: 'smartArt',
            elementId: el.id,
            groupId,
          });
          if (item.children?.length) walkSmartArt(item.children);
        }
      };
      walkSmartArt(el.items ?? []);
    } else if (el.type === 'group') {
      for (const child of el.children ?? []) {
        inspectElementRecursive(child, slideId, slideIndex, groupId ?? el.id);
      }
    }
  };

  for (const sid of slideIds) {
    const slide = snapshot.slides[sid];
    if (!slide || (!includeHidden && slide.hidden)) continue;
    const slideIndex = Math.max(0, snapshot.slideOrder.indexOf(sid));

    inspectTextSegment(slide.title, {
      slideId: sid,
      slideIndex,
      target: 'slideTitle',
    });

    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (el) inspectElementRecursive(el, sid, slideIndex);
    }

    if (includeNotes) {
      const notes = slide.speakerNotes ?? '';
      if (!notes.trim()) {
        if (options?.requireSpeakerNotes && !slide.hidden) {
          issues.push({
            code: 'SPEAKER_NOTE_ISSUE',
            severity: 'warning',
            slideId: sid,
            slideIndex,
            target: 'notes',
            found: '',
            snippet: '',
            message: `第 ${slideIndex + 1} 页缺少演讲者备注`,
          });
        }
      } else {
        inspectTextSegment(notes, {
          slideId: sid,
          slideIndex,
          target: 'notes',
        });

        const draftMarkerRe = /\b(?:TBD|TBA)\b|\?\?\?+|\[\s*(?:draft|insert\b|fill\b)[^\]]*\]/gi;
        for (const dm of notes.matchAll(draftMarkerRe)) {
          const found = dm[0];
          issues.push({
            code: 'SPEAKER_NOTE_ISSUE',
            severity: 'warning',
            slideId: sid,
            slideIndex,
            target: 'notes',
            found,
            snippet: extractSpellSnippet(notes, dm.index ?? 0, found.length),
            message: `演讲者备注包含未定稿标记：「${found}」`,
          });
        }

        if (notes.length > 1200) {
          issues.push({
            code: 'SPEAKER_NOTE_ISSUE',
            severity: 'warning',
            slideId: sid,
            slideIndex,
            target: 'notes',
            found: `${notes.length} chars`,
            snippet: extractSpellSnippet(notes, 0, 40),
            message: `第 ${slideIndex + 1} 页演讲者备注过长（${notes.length} 字符），建议精简以匹配单页演示节奏`,
          });
        }
      }
    }
  }

  const byCode: Record<SlideSpellCheckIssueCode, number> = {
    SPELLING_TYPO: 0,
    REPEATED_WORD: 0,
    UNCLOSED_BRACKET_OR_QUOTE: 0,
    INCONSISTENT_TERM: 0,
    SPEAKER_NOTE_ISSUE: 0,
  };
  for (const issue of issues) {
    byCode[issue.code] += 1;
  }

  return {
    passed: issues.length === 0,
    issueCount: issues.length,
    issues,
    byCode,
  };
}

export interface IReorderSlideReadingOrderCommandParams {
  unitId?: string;
  slideId?: string;
  readingOrder?: string[];
  elementId?: string;
  direction?: 'up' | 'down';
  toIndex?: number;
  syncElementOrder?: boolean;
}

export const ReorderSlideReadingOrderCommand: ICommand<IReorderSlideReadingOrderCommandParams> = {
  id: 'slides.command.reorder-reading-order',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveSlideUnit(accessor, params?.unitId);
    if (!ctx) return false;
    const slideId = resolveActiveSlideId(accessor, ctx.unit, params?.slideId);
    if (!slideId) return false;

    const prev = ctx.unit.save();
    if (!canEditSlidePage(prev, slideId)) return false;

    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    let order = [...(slide.readingOrder && slide.readingOrder.length > 0 ? slide.readingOrder : slide.elementOrder)];

    if (params?.readingOrder && params.readingOrder.length > 0) {
      order = params.readingOrder.filter((id) => Boolean(slide.elements[id]));
      for (const id of slide.elementOrder) {
        if (!order.includes(id)) order.push(id);
      }
    } else if (params?.elementId) {
      const curIdx = order.indexOf(params.elementId);
      if (curIdx < 0) return false;
      const targetIdx =
        typeof params.toIndex === 'number'
          ? Math.max(0, Math.min(order.length - 1, params.toIndex))
          : params.direction === 'up'
            ? Math.max(0, curIdx - 1)
            : Math.min(order.length - 1, curIdx + 1);
      if (targetIdx === curIdx) return false;
      order.splice(curIdx, 1);
      order.splice(targetIdx, 0, params.elementId);
    } else {
      return false;
    }

    slide.readingOrder = order;
    if (params?.syncElementOrder !== false) {
      slide.elementOrder = [...order];
    }

    return executeSnapshotMutationWithUndo(accessor, ctx.unitId, prev, next);
  },
};

export interface ISetSlidePermissionsCommandParams {
  unitId?: string;
  patch: Partial<ISlideDeckPermissionConfig>;
}

export const SetSlidePermissionsCommand: ICommand<ISetSlidePermissionsCommandParams> = {
  id: 'slides.command.set-permissions',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;

    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    next.permissions = {
      ...(prev.permissions ?? {}),
      ...Tools.deepClone(params.patch),
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = {
      unitId: ctx.unitId,
      snapshot: next,
      preserveUnitId: true,
      bypassPermissionCheck: true,
    };
    const undoParams = {
      unitId: ctx.unitId,
      snapshot: prev,
      preserveUnitId: true,
      bypassPermissionCheck: true,
    };
    const ok = commandService.syncExecuteCommand(ApplySlideSnapshotMutation.id, redoParams);
    if (ok) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: ApplySlideSnapshotMutation.id, params: undoParams }],
        redoMutations: [{ id: ApplySlideSnapshotMutation.id, params: redoParams }],
      });
    }
    return Boolean(ok);
  },
};
