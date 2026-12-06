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
import { ISlideSelectionService } from '../../services/slide-selection.service';
import {
  type ISlideAnimation,
  type ISlideBackground,
  type ISlideChartElement,
  type ISlideCodeBlockElement,
  type ISlideConnectorElement,
  type ISlideElement,
  type ISlideElementBase,
  type ISlideImageElement,
  type ISlideLayout,
  type ISlideMaster,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlidePlaceholderSlot,
  type ISlideSection,
  type ISlideShapeElement,
  type ISlideSheetEmbedElement,
  type ISlideShowSettings,
  type ISlideSize,
  type ISlideSmartArtElement,
  type ISlideTableCell,
  type ISlideTableElement,
  type ISlideTextElement,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  SLIDE_SIZE_PRESETS,
  type SlideElementType,
  type SlideLayoutType,
  type SlideSizePreset,
} from '../../types/slide-data';
import {
  ApplySlideSnapshotMutation,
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
  const baseExtras: Pick<ISlideElementBase, 'morphName' | 'action' | 'locked' | 'hidden'> = {
    ...(partial?.morphName ? { morphName: partial.morphName } : {}),
    ...(partial?.action ? { action: Tools.deepClone(partial.action) } : {}),
    ...(partial?.locked !== undefined ? { locked: partial.locked } : {}),
    ...(partial?.hidden !== undefined ? { hidden: partial.hidden } : {}),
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
        ...(p.gradientFrom ? { gradientFrom: p.gradientFrom } : {}),
        ...(p.gradientTo ? { gradientTo: p.gradientTo } : {}),
        strokeColor: p.strokeColor ?? primary,
        strokeWidth: p.strokeWidth ?? 1.5,
        strokeDash: p.strokeDash ?? 'solid',
        cornerRadius: p.cornerRadius ?? 10,
        text: p.text ?? '核心模块',
        textColor: p.textColor ?? '#ffffff',
        fontSize: p.fontSize ?? 16,
        fontWeight: p.fontWeight ?? 'bold',
        textAlign: p.textAlign ?? 'center',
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
        connectorType: p.connectorType ?? 'elbow',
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
        ...(p.svgContent ? { svgContent: p.svgContent } : {}),
        fit: p.fit ?? 'contain',
        ...(p.crop ? { crop: { ...p.crop } } : {}),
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
        categories: p.categories ? [...p.categories] : ['Q1', 'Q2', 'Q3', 'Q4'],
        series: p.series
          ? Tools.deepClone(p.series)
          : [
              { name: '本期实际', values: [120, 158, 186, 224], color: accent1 },
              { name: '同期基准', values: [98, 126, 145, 178], color: accent2 },
            ],
        ...(p.colors ? { colors: [...p.colors] } : {}),
        showLegend: p.showLegend ?? true,
        showGrid: p.showGrid ?? true,
        showValues: p.showValues ?? true,
        ...(p.datasetCode ? { datasetCode: p.datasetCode } : {}),
        ...(p.categoryField ? { categoryField: p.categoryField } : {}),
        ...(p.valueFields ? { valueFields: Tools.deepClone(p.valueFields) } : {}),
      };
    }
    case 'smartArt': {
      const p = (partial ?? {}) as Partial<ISlideSmartArtElement>;
      return {
        ...baseExtras,
        id,
        type: 'smartArt',
        name: p.name ?? '智能图示',
        x: p.x ?? 100,
        y: p.y ?? 130,
        width: p.width ?? 760,
        height: p.height ?? 240,
        layout: p.layout ?? 'process',
        title: p.title ?? '核心实施流程',
        items: p.items
          ? Tools.deepClone(p.items)
          : [
              { id: `sa-${generateRandomId(4)}`, title: '需求洞察', subtitle: '业务痛点梳理' },
              { id: `sa-${generateRandomId(4)}`, title: '架构设计', subtitle: '模型与指标定义' },
              { id: `sa-${generateRandomId(4)}`, title: '敏捷交付', subtitle: '自动化验证上线' },
            ],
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
    const newSlide: ISlidePage = {
      id: slideId,
      title: params?.title ?? params?.slide?.title ?? `幻灯片 ${next.slideOrder.length + 1}`,
      layoutId: layout.id,
      hidden: params?.slide?.hidden ?? false,
      showSlideNumber: params?.slide?.showSlideNumber ?? layout.type !== 'title',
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
    layoutId?: string | SlideLayoutType;
    hidden?: boolean;
    showSlideNumber?: boolean;
    speakerNotes?: string;
    background?: ISlideBackground;
    transition?: ISlideTransition;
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
    const next = Tools.deepClone(prev);
    const targetIds = params.applyToAllSlides ? next.slideOrder : [targetSlideId];

    for (const sid of targetIds) {
      const slide = next.slides[sid];
      if (!slide) continue;
      if (params.patch.title !== undefined && !params.applyToAllSlides) {
        slide.title = params.patch.title;
      }
      if (params.patch.hidden !== undefined) {
        slide.hidden = params.patch.hidden;
      }
      if (params.patch.showSlideNumber !== undefined) {
        slide.showSlideNumber = params.patch.showSlideNumber;
      }
      if (params.patch.speakerNotes !== undefined && !params.applyToAllSlides) {
        slide.speakerNotes = params.patch.speakerNotes;
      }
      if (params.patch.background !== undefined) {
        slide.background = Tools.deepClone(params.patch.background);
      }
      if (params.patch.transition !== undefined) {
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
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    let changed = false;
    for (const upd of params.updates) {
      const existing = slide.elements[upd.id];
      if (!existing) continue;
      let merged: ISlideElement = upd.element
        ? Tools.deepClone(upd.element)
        : ({ ...existing, ...Tools.deepClone(upd.patch ?? {}), id: existing.id } as ISlideElement);

      if (merged.type === 'text') {
        if (upd.patch && 'text' in upd.patch && !('paragraphs' in upd.patch)) {
          delete merged.paragraphs;
        }
        merged = syncTextAndParagraphs(merged);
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
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const idSet = new Set(ids);
    let removedAny = false;
    for (const id of ids) {
      if (slide.elements[id] && !slide.elements[id].locked) {
        delete slide.elements[id];
        removedAny = true;
      } else {
        idSet.delete(id);
      }
    }
    if (!removedAny) return false;

    slide.elementOrder = slide.elementOrder.filter((id) => !idSet.has(id));
    slide.animations = (slide.animations ?? []).filter((a) => !idSet.has(a.elementId));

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
    const next = Tools.deepClone(prev);
    const slide = next.slides[slideId];
    if (!slide) return false;

    const targets = ids
      .map((id) => slide.elements[id])
      .filter((el): el is ISlideElement => Boolean(el && !el.locked));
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

export function countSlideTextMatches(
  snapshot: ISlideUnitData,
  query: string,
  options?: { matchCase?: boolean; slideId?: string }
): number {
  if (!query) return 0;
  const regex = new RegExp(escapeRegExp(query), options?.matchCase ? 'g' : 'gi');
  const countIn = (str?: string): number => (str ? (str.match(regex)?.length ?? 0) : 0);

  let total = 0;
  const slideIds = options?.slideId ? [options.slideId] : snapshot.slideOrder;
  for (const sid of slideIds) {
    const slide = snapshot.slides[sid];
    if (!slide) continue;
    total += countIn(slide.title);
    total += countIn(slide.speakerNotes);
    for (const elId of slide.elementOrder) {
      const el = slide.elements[elId];
      if (!el) continue;
      if (el.type === 'text') total += countIn(el.text);
      else if (el.type === 'shape') total += countIn(el.text);
      else if (el.type === 'connector') total += countIn(el.label);
      else if (el.type === 'table') {
        for (const row of el.cells) {
          for (const cell of row) total += countIn(cell.text);
        }
      }
    }
  }
  return total;
}

export interface IFindAndReplaceSlideTextCommandParams {
  unitId?: string;
  slideId?: string;
  findText: string;
  replaceText: string;
  matchCase?: boolean;
  includeSpeakerNotes?: boolean;
}

export const FindAndReplaceSlideTextCommand: ICommand<IFindAndReplaceSlideTextCommandParams> = {
  id: 'slides.command.find-replace-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.findText) return false;
    const ctx = resolveSlideUnit(accessor, params.unitId);
    if (!ctx) return false;

    const prev = ctx.unit.save();
    const next = Tools.deepClone(prev);
    const regex = new RegExp(escapeRegExp(params.findText), params.matchCase ? 'g' : 'gi');

    let replacedCount = 0;
    const replaceIn = (str: string): string =>
      str.replace(regex, () => {
        replacedCount += 1;
        return params.replaceText;
      });

    const slideIds = params.slideId ? [params.slideId] : next.slideOrder;
    for (const sid of slideIds) {
      const slide = next.slides[sid];
      if (!slide) continue;
      if (slide.title) slide.title = replaceIn(slide.title);
      if (params.includeSpeakerNotes !== false && slide.speakerNotes) {
        slide.speakerNotes = replaceIn(slide.speakerNotes);
      }

      for (const elId of slide.elementOrder) {
        const el = slide.elements[elId];
        if (!el) continue;
        if (el.type === 'text') {
          const before = replacedCount;
          const nextText = replaceIn(el.text);
          if (replacedCount !== before) {
            el.text = nextText;
            delete el.paragraphs;
            slide.elements[elId] = syncTextAndParagraphs(el);
          }
        } else if (el.type === 'shape' && el.text) {
          el.text = replaceIn(el.text);
        } else if (el.type === 'connector' && el.label) {
          el.label = replaceIn(el.label);
        } else if (el.type === 'table') {
          for (const row of el.cells) {
            for (const cell of row) {
              if (cell.text) cell.text = replaceIn(cell.text);
            }
          }
        }
      }
    }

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
