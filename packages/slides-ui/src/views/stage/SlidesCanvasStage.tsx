import { ICommandService, Tools } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  AddSlideCommentCommand,
  AddSlideElementCommand,
  createDefaultSlideElement,
  DeleteSlideElementsCommand,
  getPresetClipSvgPath,
  getShapeSvgPath,
  getTextWarpSvgPath,
  GroupSlideElementsCommand,
  type ISlideElement,
  type ISlideGroupElement,
  type ISlideImageElement,
  type ISlideMediaElement,
  type ISlidePlaceholderSlot,
  ISlideSelectionService,
  type ISlideShapeElement,
  type ISlideTableElement,
  type ISlideTextElement,
  MergeSlideShapesCommand,
  renderSlideChartToSvg,
  renderSlideSmartArtToSvg,
  resolveConnectorEndpoints,
  resolveGroupChildrenInWorld,
  type SlideChartType,
  type SlideConnectorKind,
  type SlideLayoutType,
  type SlideShapeBooleanMode,
  type SlideShapeKind,
  type SlideTransitionType,
  SMARTART_OFFICEART_LAYOUT_CATALOG,
  UngroupSlideElementsCommand,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
} from '@yudaocode/univer-slides';
import React, { useRef, useState } from 'react';
import {
  ExportSlidesImagesOperation,
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  ImportSlidesPptxOperation,
  StartSlideShowOperation,
  ToggleSlidesInspectorOperation,
} from '../../operations/slides-ui.operation';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';
import { SlidesFindReplaceBar } from './SlidesFindReplaceBar';

const SHAPE_CHOICES: Array<{ kind: SlideShapeKind; label: string }> = [
  { kind: 'rect', label: '矩形' },
  { kind: 'roundRect', label: '圆角矩形' },
  { kind: 'ellipse', label: '椭圆 / 圆形' },
  { kind: 'triangle', label: '三角形' },
  { kind: 'diamond', label: '菱形' },
  { kind: 'parallelogram', label: '平行四边形' },
  { kind: 'pentagon', label: '五边形' },
  { kind: 'hexagon', label: '六边形' },
  { kind: 'octagon', label: '八边形' },
  { kind: 'star5', label: '五角星' },
  { kind: 'rightArrow', label: '向右箭头' },
  { kind: 'leftArrow', label: '向左箭头' },
  { kind: 'chevron', label: '燕尾流程块' },
  { kind: 'callout', label: '气泡标注框' },
  { kind: 'cloud', label: '云朵框' },
  { kind: 'plus', label: '十字加号' },
];

const CHART_CHOICES: Array<{ kind: SlideChartType; label: string }> = [
  { kind: 'column', label: '簇状柱形图' },
  { kind: 'columnStacked', label: '堆积柱形图' },
  { kind: 'column3d', label: '三维柱形图' },
  { kind: 'bar', label: '水平条形图' },
  { kind: 'barStacked', label: '堆积条形图' },
  { kind: 'bar3d', label: '三维条形图' },
  { kind: 'line', label: '趋势折线图' },
  { kind: 'area', label: '面积趋势图' },
  { kind: 'combo', label: '柱线组合图' },
  { kind: 'pie', label: '占比饼图' },
  { kind: 'pie3d', label: '三维饼图' },
  { kind: 'doughnut', label: '环形指标图' },
  { kind: 'scatter', label: '散点分布图' },
  { kind: 'bubble', label: '气泡矩阵图' },
  { kind: 'radar', label: '多维雷达图' },
  { kind: 'funnel', label: '转化漏斗图' },
  { kind: 'waterfall', label: '财务瀑布图' },
  { kind: 'treemap', label: '矩形树图' },
  { kind: 'sunburst', label: '旭日层级图' },
  { kind: 'histogram', label: '频数直方图' },
  { kind: 'boxplot', label: '箱线分布图' },
  { kind: 'sankey', label: '桑基流向图' },
  { kind: 'heatmap', label: '矩阵热力图' },
  { kind: 'gauge', label: '环形仪表盘' },
  { kind: 'candlestick', label: 'K线蜡烛图' },
];

const BOOLEAN_MERGE_CHOICES: Array<{ mode: SlideShapeBooleanMode; label: string }> = [
  { mode: 'union', label: '联合 (Union)' },
  { mode: 'combine', label: '组合 (Combine XOR)' },
  { mode: 'intersect', label: '相交 (Intersect)' },
  { mode: 'subtract', label: '剪除 (Subtract)' },
  { mode: 'fragment', label: '拆分 (Fragment)' },
];

const SMARTART_CHOICES = SMARTART_OFFICEART_LAYOUT_CATALOG.map((entry) => ({
  urn: entry.urn,
  kind: entry.internalLayout,
  label: `${entry.groupZh.split(' ')[0]} · ${entry.labelZh}`,
}));

const LAYOUT_CHOICES: Array<{ kind: SlideLayoutType; label: string }> = [
  { kind: 'title', label: '标题幻灯片' },
  { kind: 'titleAndContent', label: '标题和内容' },
  { kind: 'sectionHeader', label: '节标题' },
  { kind: 'twoColumn', label: '两栏内容' },
  { kind: 'comparison', label: '对比版式' },
  { kind: 'blank', label: '空白版式' },
];

const TRANSITION_CHOICES: Array<{ kind: SlideTransitionType; label: string }> = [
  { kind: 'none', label: '无切换' },
  { kind: 'fade', label: '平滑淡入 (Fade)' },
  { kind: 'push', label: '推入切换 (Push)' },
  { kind: 'wipe', label: '擦除切换 (Wipe)' },
  { kind: 'split', label: '分割展开 (Split)' },
  { kind: 'zoom', label: '缩放聚焦 (Zoom)' },
  { kind: 'morph', label: '平滑变形 (Morph)' },
];

type ResizeHandleDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

interface ISnapGuide {
  axis: 'x' | 'y';
  posPt: number;
}

export const SlidesCanvasStage: React.FC = () => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const { unit, snapshot, selection, activeSlide, activeSlideIndex } = useActiveSlideUnit();

  const [openMenu, setOpenMenu] = useState<
    | null
    | 'shape'
    | 'mergeShape'
    | 'connector'
    | 'chart'
    | 'smartArt'
    | 'media'
    | 'layout'
    | 'transition'
    | 'pdf'
    | 'imageExport'
  >(null);
  const [snapGuides, setSnapGuides] = useState<ISnapGuide[]>([]);

  const canvasRef = useRef<HTMLDivElement | null>(null);

  if (!unit || !snapshot || !activeSlide) {
    return (
      <div className="univer-slides-stage-empty">
        <span>请新建或打开幻灯片文稿</span>
      </div>
    );
  }

  const unitId = unit.getUnitId();
  const slideW = snapshot.slideSize.widthPt || 960;
  const slideH = snapshot.slideSize.heightPt || 540;
  const zoom = selection.zoom || 0.85;
  const selectedSet = new Set(selection.selectedElementIds);

  const isMasterMode = Boolean(selection.masterViewOpen);
  const activeMaster =
    snapshot.masters.find((m) => m.id === selection.activeMasterId) ?? snapshot.masters[0];
  const activeLayout = selection.activeLayoutId
    ? snapshot.layouts.find((l) => l.id === selection.activeLayoutId) ?? null
    : null;
  const slideMatchedLayout = snapshot.layouts.find((l) => l.id === activeSlide.layoutId);
  const slideMaster =
    (slideMatchedLayout
      ? snapshot.masters.find((m) => m.id === slideMatchedLayout.masterId)
      : undefined) ?? snapshot.masters[0];

  const masterElementsList = (isMasterMode ? activeMaster?.masterElements : slideMaster?.masterElements) ?? [];
  const masterElementsMap: Record<string, ISlideElement> = {};
  for (const mEl of masterElementsList) {
    if (mEl) masterElementsMap[mEl.id] = mEl;
  }

  const buildMediaSrcWithRange = (media: ISlideMediaElement): string => {
    if (!media.src) return '';
    if (media.startTimeSec !== undefined || media.endTimeSec !== undefined) {
      const start = media.startTimeSec ?? 0;
      const endPart = media.endTimeSec !== undefined ? `,${media.endTimeSec}` : '';
      return `${media.src}#t=${start}${endPart}`;
    }
    return media.src;
  };

  const updateEditableElement = (targetId: string, patch: Partial<ISlideElement>) => {
    if (isMasterMode && activeMaster && !activeLayout) {
      const nextMasterEls = (activeMaster.masterElements ?? []).map((item) =>
        item.id === targetId ? ({ ...item, ...patch, id: item.id } as ISlideElement) : item
      );
      commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId,
        masterId: activeMaster.id,
        patch: { masterElements: nextMasterEls },
      });
      return;
    }
    commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId,
      slideId: activeSlide.id,
      updates: [{ id: targetId, patch }],
    });
  };

  const insertElement = (
    elementType: ISlideElement['type'],
    extra?: Partial<ISlideElement>
  ) => {
    if (isMasterMode && activeMaster && !activeLayout) {
      const created = createDefaultSlideElement(elementType, extra, snapshot.theme);
      const nextMasterEls = [...(activeMaster.masterElements ?? []), created];
      commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId,
        masterId: activeMaster.id,
        patch: { masterElements: nextMasterEls },
      });
      selectionService.selectElements([created.id]);
      setOpenMenu(null);
      return;
    }
    commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId,
      slideId: activeSlide.id,
      elementType,
      element: extra,
    });
    setOpenMenu(null);
  };

  const handleUploadImage = () => {
    if (typeof document === 'undefined') {
      insertElement('image');
      return;
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.onchange = () => {
      const file = input.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        if (typeof reader.result === 'string') {
          insertElement('image', {
            name: file.name,
            src: reader.result,
          } as Partial<ISlideElement>);
        }
      };
      reader.readAsDataURL(file);
    };
    input.click();
  };

  const isEditorEnabled = selection.editorEnabled !== false;

  const startDragMove = (e: React.MouseEvent, targetEl: ISlideElement) => {
    if (
      !isEditorEnabled ||
      targetEl.locked ||
      selection.editingElementId === targetEl.id ||
      selection.editingTableCell?.elementId === targetEl.id
    ) {
      return;
    }
    e.stopPropagation();

    let nextSelected = selection.selectedElementIds;
    if (e.shiftKey) {
      nextSelected = selectedSet.has(targetEl.id)
        ? nextSelected.filter((id) => id !== targetEl.id)
        : [...nextSelected, targetEl.id];
      selectionService.selectElements(nextSelected);
    } else if (!selectedSet.has(targetEl.id)) {
      nextSelected = [targetEl.id];
      selectionService.selectElements(nextSelected);
    }

    const startClientX = e.clientX;
    const startClientY = e.clientY;
    const activeMap =
      isMasterMode && !activeLayout ? masterElementsMap : activeSlide.elements;
    const movingIds = nextSelected.filter((id) => activeMap[id] && !activeMap[id].locked);
    const initialBoxes = new Map<string, { x: number; y: number; w: number; h: number }>();
    for (const id of movingIds) {
      const el = activeMap[id];
      initialBoxes.set(id, { x: el.x, y: el.y, w: el.width, h: el.height });
    }

    const otherElements = Object.values(activeMap).filter(
      (el) => !movingIds.includes(el.id) && !el.hidden
    );

    const onMove = (ev: MouseEvent) => {
      let dx = (ev.clientX - startClientX) / zoom;
      let dy = (ev.clientY - startClientY) / zoom;
      const guides: ISnapGuide[] = [];

      if (selection.snapEnabled && movingIds.length === 1) {
        const box = initialBoxes.get(movingIds[0])!;
        const candX = box.x + dx;
        const candY = box.y + dy;
        const candCx = candX + box.w / 2;
        const candCy = candY + box.h / 2;
        const threshold = 6;

        // Snap to slide center X / Y
        if (Math.abs(candCx - slideW / 2) <= threshold) {
          dx = slideW / 2 - box.w / 2 - box.x;
          guides.push({ axis: 'x', posPt: slideW / 2 });
        }
        if (Math.abs(candCy - slideH / 2) <= threshold) {
          dy = slideH / 2 - box.h / 2 - box.y;
          guides.push({ axis: 'y', posPt: slideH / 2 });
        }

        // Snap to sibling element edges & centers
        for (const other of otherElements) {
          if (Math.abs(candX - other.x) <= threshold) {
            dx = other.x - box.x;
            guides.push({ axis: 'x', posPt: other.x });
          } else if (Math.abs(candCx - (other.x + other.width / 2)) <= threshold) {
            dx = other.x + other.width / 2 - box.w / 2 - box.x;
            guides.push({ axis: 'x', posPt: other.x + other.width / 2 });
          }
          if (Math.abs(candY - other.y) <= threshold) {
            dy = other.y - box.y;
            guides.push({ axis: 'y', posPt: other.y });
          } else if (Math.abs(candCy - (other.y + other.height / 2)) <= threshold) {
            dy = other.y + other.height / 2 - box.h / 2 - box.y;
            guides.push({ axis: 'y', posPt: other.y + other.height / 2 });
          }
        }
      }

      setSnapGuides(guides);
      if (Math.abs(dx) < 0.5 && Math.abs(dy) < 0.5) return;

      if (isMasterMode && activeMaster && !activeLayout) {
        const nextMasterEls = (activeMaster.masterElements ?? []).map((item) => {
          const init = initialBoxes.get(item.id);
          if (!init) return item;
          return {
            ...item,
            x: Math.round(init.x + dx),
            y: Math.round(init.y + dy),
          };
        });
        commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
          unitId,
          masterId: activeMaster.id,
          patch: { masterElements: nextMasterEls },
        });
        return;
      }

      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId,
        slideId: activeSlide.id,
        updates: movingIds.map((id) => {
          const init = initialBoxes.get(id)!;
          return {
            id,
            patch: {
              x: Math.round(init.x + dx),
              y: Math.round(init.y + dy),
            },
          };
        }),
      });
    };

    const onUp = () => {
      setSnapGuides([]);
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startResize = (e: React.MouseEvent, el: ISlideElement, dir: ResizeHandleDir) => {
    if (!isEditorEnabled) return;
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startY = e.clientY;
    const orig = { x: el.x, y: el.y, w: el.width, h: el.height };

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / zoom;
      const dy = (ev.clientY - startY) / zoom;
      let nx = orig.x;
      let ny = orig.y;
      let nw = orig.w;
      let nh = orig.h;

      if (dir.includes('e')) nw = Math.max(24, orig.w + dx);
      if (dir.includes('s')) nh = Math.max(24, orig.h + dy);
      if (dir.includes('w')) {
        nw = Math.max(24, orig.w - dx);
        nx = orig.x + (orig.w - nw);
      }
      if (dir.includes('n')) {
        nh = Math.max(24, orig.h - dy);
        ny = orig.y + (orig.h - nh);
      }

      updateEditableElement(el.id, {
        x: Math.round(nx),
        y: Math.round(ny),
        width: Math.round(nw),
        height: Math.round(nh),
      });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startRotate = (e: React.MouseEvent, el: ISlideElement) => {
    e.stopPropagation();
    e.preventDefault();
    if (!canvasRef.current) return;
    const rect = canvasRef.current.getBoundingClientRect();
    const centerX = rect.left + (el.x + el.width / 2) * zoom;
    const centerY = rect.top + (el.y + el.height / 2) * zoom;

    const onMove = (ev: MouseEvent) => {
      const angleRad = Math.atan2(ev.clientY - centerY, ev.clientX - centerX);
      const deg = Math.round(((angleRad * 180) / Math.PI + 90 + 360) % 360);
      updateEditableElement(el.id, { rotation: deg });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startNotesResize = (e: React.MouseEvent) => {
    e.preventDefault();
    const startY = e.clientY;
    const origH = selection.speakerNotesHeight;
    const onMove = (ev: MouseEvent) => {
      selectionService.setSpeakerNotesHeight(origH - (ev.clientY - startY));
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startLayoutSlotDrag = (e: React.MouseEvent, slot: ISlidePlaceholderSlot) => {
    if (!activeLayout) return;
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startY = e.clientY;
    const orig = { x: slot.x, y: slot.y };

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / zoom;
      const dy = (ev.clientY - startY) / zoom;
      const nextPlaceholders = activeLayout.placeholders.map((p) =>
        p.id === slot.id
          ? { ...p, x: Math.round(orig.x + dx), y: Math.round(orig.y + dy) }
          : p
      );
      commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
        unitId,
        layoutId: activeLayout.id,
        patch: { placeholders: nextPlaceholders },
      });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Compute slide or master background CSS
  const bg = isMasterMode
    ? activeLayout?.background ??
      activeMaster?.background ?? {
        type: 'solid',
        color: snapshot.theme.colors.background,
      }
    : activeSlide.background ??
      slideMatchedLayout?.background ??
      slideMaster?.background ?? {
        type: 'solid',
        color: snapshot.theme.colors.background,
      };
  const slideBgStyle: React.CSSProperties =
    bg.type === 'gradient' && bg.gradientFrom && bg.gradientTo
      ? {
          backgroundImage: `linear-gradient(${bg.gradientAngleDeg ?? 135}deg, ${bg.gradientFrom}, ${bg.gradientTo})`,
        }
      : bg.type === 'image' && bg.imageSrc
        ? {
            backgroundColor: bg.color || '#ffffff',
            backgroundImage: `url(${bg.imageSrc})`,
            backgroundSize: 'cover',
            backgroundPosition: 'center',
          }
        : {
            backgroundColor: bg.color || snapshot.theme.colors.background || '#ffffff',
          };

  const renderElementNode = (
    el: ISlideElement,
    options?: { readOnlyLayer?: boolean; elementsLookup?: Record<string, ISlideElement> }
  ) => {
    if (el.hidden) return null;
    const readOnlyLayer = Boolean(options?.readOnlyLayer);
    const elementsLookup = options?.elementsLookup ?? activeSlide.elements;
    const isSelected = !readOnlyLayer && selectedSet.has(el.id);
    const isEditing = !readOnlyLayer && selection.editingElementId === el.id;

    // Connectors span slide coordinates directly
    if (el.type === 'connector') {
      const geom = resolveConnectorEndpoints(el, elementsLookup);
      const markerId = `stage-conn-arrow-${el.id}`;
      return (
        <svg
          key={el.id}
          className={`univer-slides-connector-layer${isSelected ? ' is-selected' : ''}`}
          viewBox={`0 0 ${slideW} ${slideH}`}
          style={{
            position: 'absolute',
            inset: 0,
            width: '100%',
            height: '100%',
            pointerEvents: 'none',
          }}
        >
          <defs>
            <marker id={markerId} markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto">
              <path d="M0,0 L8,4 L0,8 Z" fill={el.strokeColor} />
            </marker>
          </defs>
          <path
            d={geom.pathD}
            fill="none"
            stroke="transparent"
            strokeWidth={14}
            style={{ pointerEvents: 'stroke', cursor: 'pointer' }}
            onClick={(ev) => {
              ev.stopPropagation();
              selectionService.selectElements([el.id]);
            }}
          />
          <path
            d={geom.pathD}
            fill="none"
            stroke={el.strokeColor}
            strokeWidth={el.strokeWidth || 2}
            strokeDasharray={
              el.strokeDash === 'dashed' ? '7 4' : el.strokeDash === 'dotted' ? '2 3' : undefined
            }
            markerEnd={el.endArrow ? `url(#${markerId})` : undefined}
          />
          {el.label && (
            <text
              x={geom.midX}
              y={geom.midY - 6}
              textAnchor="middle"
              fontSize={12}
              fontWeight={600}
              fill={el.labelColor || el.strokeColor}
            >
              {el.label}
            </text>
          )}
          {isSelected && (
            <>
              <circle cx={geom.x1} cy={geom.y1} r={4.5} fill="#ffffff" stroke="#2563eb" strokeWidth={2} />
              <circle cx={geom.x2} cy={geom.y2} r={4.5} fill="#ffffff" stroke="#2563eb" strokeWidth={2} />
            </>
          )}
        </svg>
      );
    }

    const wrapperStyle: React.CSSProperties = {
      position: 'absolute',
      left: `${el.x}px`,
      top: `${el.y}px`,
      width: `${el.width}px`,
      height: `${el.height}px`,
      transform: el.rotation ? `rotate(${el.rotation}deg)` : undefined,
      opacity: el.opacity ?? 1,
      cursor: isEditing ? 'text' : el.locked ? 'default' : 'move',
      boxSizing: 'border-box',
    };

    let content: React.ReactNode = null;

    if (el.type === 'text') {
      const textEl = el as ISlideTextElement;
      const isWordArt = Boolean(textEl.wordArt?.enabled);
      const warpPathD = getTextWarpSvgPath(textEl.textWarp, textEl.width, textEl.height);
      const lines = (textEl.text || '').split('\n');
      const vJustify =
        textEl.verticalAlign === 'middle'
          ? 'center'
          : textEl.verticalAlign === 'bottom'
            ? 'flex-end'
            : 'flex-start';

      if (isEditing) {
        content = (
          <textarea
            className="univer-slides-inline-textarea"
            autoFocus
            value={textEl.text}
            style={{
              fontSize: `${textEl.fontSize ?? 18}px`,
              fontWeight: textEl.fontWeight ?? 'normal',
              fontStyle: textEl.italic ? 'italic' : 'normal',
              textAlign: textEl.align ?? 'left',
              color: textEl.color || snapshot.theme.colors.text,
            }}
            onChange={(ev) => updateEditableElement(textEl.id, { text: ev.target.value })}
            onBlur={() => selectionService.setEditingElement(null)}
            onKeyDown={(ev) => {
              if (ev.key === 'Escape') selectionService.setEditingElement(null);
            }}
          />
        );
      } else if (warpPathD) {
        const warpPathId = `stage-text-warp-${textEl.id}`;
        const warpGradId = `stage-wordart-grad-${textEl.id}`;
        content = (
          <div
            className="univer-slides-text-box is-warped"
            style={{
              width: '100%',
              height: '100%',
              backgroundColor: textEl.fillColor || 'transparent',
              border:
                textEl.strokeColor && (textEl.strokeWidth ?? 0) > 0
                  ? `${textEl.strokeWidth}px solid ${textEl.strokeColor}`
                  : 'none',
              borderRadius: `${textEl.borderRadius ?? 4}px`,
              boxSizing: 'border-box',
              overflow: 'visible',
            }}
          >
            <svg
              viewBox={`0 0 ${Math.max(16, textEl.width)} ${Math.max(16, textEl.height)}`}
              width="100%"
              height="100%"
              style={{ overflow: 'visible', display: 'block' }}
            >
              <defs>
                <path id={warpPathId} d={warpPathD} />
                {isWordArt && textEl.wordArt && (
                  <linearGradient id={warpGradId} x1="0%" y1="0%" x2="100%" y2="0%">
                    <stop offset="0%" stopColor={textEl.wordArt.gradientFrom} />
                    <stop offset="100%" stopColor={textEl.wordArt.gradientTo} />
                  </linearGradient>
                )}
              </defs>
              <text
                fontFamily={textEl.fontFamily || snapshot.theme.minorFont}
                fontSize={textEl.fontSize ?? 18}
                fontWeight={textEl.fontWeight ?? 'bold'}
                fontStyle={textEl.italic ? 'italic' : 'normal'}
                fill={
                  isWordArt && textEl.wordArt
                    ? `url(#${warpGradId})`
                    : textEl.color || snapshot.theme.colors.text
                }
              >
                <textPath href={`#${warpPathId}`} startOffset="50%" textAnchor="middle">
                  {(textEl.text || '').replace(/\s+/g, ' ')}
                </textPath>
              </text>
            </svg>
          </div>
        );
      } else {
        content = (
          <div
            className="univer-slides-text-box"
            style={{
              width: '100%',
              height: '100%',
              display: 'flex',
              flexDirection: 'column',
              justifyContent: vJustify,
              padding: `${textEl.paddingPt ?? 6}px`,
              backgroundColor: textEl.fillColor || 'transparent',
              border:
                textEl.strokeColor && (textEl.strokeWidth ?? 0) > 0
                  ? `${textEl.strokeWidth}px solid ${textEl.strokeColor}`
                  : 'none',
              borderRadius: `${textEl.borderRadius ?? 4}px`,
              fontFamily: textEl.fontFamily || snapshot.theme.minorFont,
              fontSize: `${textEl.fontSize ?? 18}px`,
              fontWeight: textEl.fontWeight ?? 'normal',
              fontStyle: textEl.italic ? 'italic' : 'normal',
              textDecoration: textEl.underline ? 'underline' : 'none',
              textAlign: textEl.align ?? 'left',
              lineHeight: textEl.lineHeight ?? 1.4,
              color: textEl.color || snapshot.theme.colors.text,
              boxSizing: 'border-box',
              overflow: 'hidden',
            }}
          >
            {lines.map((line, lIdx) => {
              const prefix = textEl.bullet
                ? textEl.bullet === 'number'
                  ? `${lIdx + 1}. `
                  : textEl.bullet === 'square'
                    ? '- '
                    : '• '
                : '';
              return (
                <div
                  key={lIdx}
                  style={
                    isWordArt && textEl.wordArt
                      ? {
                          backgroundImage: `linear-gradient(${textEl.wordArt.gradientAngleDeg ?? 0}deg, ${textEl.wordArt.gradientFrom}, ${textEl.wordArt.gradientTo})`,
                          WebkitBackgroundClip: 'text',
                          WebkitTextFillColor: 'transparent',
                          filter: textEl.wordArt.shadowColor
                            ? `drop-shadow(${textEl.wordArt.shadowOffsetX ?? 0}px ${textEl.wordArt.shadowOffsetY ?? 3}px ${textEl.wordArt.shadowBlur ?? 5}px ${textEl.wordArt.shadowColor})`
                            : undefined,
                        }
                      : undefined
                  }
                >
                  {prefix}
                  {line || '\u00A0'}
                </div>
              );
            })}
          </div>
        );
      }
    } else if (el.type === 'shape') {
      const shapeEl = el as ISlideShapeElement;
      const pathD = getShapeSvgPath(
        shapeEl.shapeType,
        shapeEl.width,
        shapeEl.height,
        shapeEl.cornerRadius ?? 8,
        shapeEl.customPath,
        shapeEl.customPolygons
      );
      const shapeWarpPathD = shapeEl.text
        ? getTextWarpSvgPath(shapeEl.textWarp, shapeEl.width, shapeEl.height)
        : null;
      const shapeWarpId = `stage-shape-warp-${shapeEl.id}`;
      const gradId = `shape-grad-${shapeEl.id}`;
      content = (
        <div className="univer-slides-shape-box" style={{ width: '100%', height: '100%', position: 'relative' }}>
          <svg
            viewBox={`0 0 ${shapeEl.width} ${shapeEl.height}`}
            width="100%"
            height="100%"
            style={{ position: 'absolute', inset: 0, overflow: 'visible' }}
          >
            {((shapeEl.gradientFrom && shapeEl.gradientTo) || shapeWarpPathD) && (
              <defs>
                {shapeEl.gradientFrom && shapeEl.gradientTo && (
                  <linearGradient id={gradId} x1="0%" y1="0%" x2="100%" y2="100%">
                    <stop offset="0%" stopColor={shapeEl.gradientFrom} />
                    <stop offset="100%" stopColor={shapeEl.gradientTo} />
                  </linearGradient>
                )}
                {shapeWarpPathD && <path id={shapeWarpId} d={shapeWarpPathD} />}
              </defs>
            )}
            <path
              d={pathD}
              fillRule="evenodd"
              fill={
                shapeEl.gradientFrom && shapeEl.gradientTo
                  ? `url(#${gradId})`
                  : shapeEl.fillColor || snapshot.theme.colors.accent1
              }
              stroke={shapeEl.strokeWidth > 0 ? shapeEl.strokeColor : 'none'}
              strokeWidth={shapeEl.strokeWidth}
              strokeDasharray={
                shapeEl.strokeDash === 'dashed'
                  ? '6 4'
                  : shapeEl.strokeDash === 'dotted'
                    ? '2 3'
                    : undefined
              }
            />
            {!isEditing && shapeEl.text && shapeWarpPathD && (
              <text
                fontFamily={snapshot.theme.minorFont}
                fontSize={shapeEl.fontSize ?? 15}
                fontWeight={shapeEl.fontWeight ?? 'bold'}
                fill={shapeEl.textColor || '#ffffff'}
              >
                <textPath href={`#${shapeWarpId}`} startOffset="50%" textAnchor="middle">
                  {shapeEl.text.replace(/\s+/g, ' ')}
                </textPath>
              </text>
            )}
          </svg>
          {isEditing ? (
            <textarea
              className="univer-slides-inline-textarea"
              autoFocus
              value={shapeEl.text ?? ''}
              style={{
                position: 'relative',
                zIndex: 2,
                color: shapeEl.textColor || '#ffffff',
                fontSize: `${shapeEl.fontSize ?? 15}px`,
                fontWeight: shapeEl.fontWeight ?? 'bold',
                textAlign: shapeEl.textAlign ?? 'center',
              }}
              onChange={(ev) => updateEditableElement(shapeEl.id, { text: ev.target.value })}
              onBlur={() => selectionService.setEditingElement(null)}
            />
          ) : (
            shapeEl.text &&
            !shapeWarpPathD && (
              <div
                style={{
                  position: 'relative',
                  zIndex: 1,
                  width: '100%',
                  height: '100%',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  padding: '8px',
                  boxSizing: 'border-box',
                  textAlign: shapeEl.textAlign ?? 'center',
                  color: shapeEl.textColor || '#ffffff',
                  fontSize: `${shapeEl.fontSize ?? 15}px`,
                  fontWeight: shapeEl.fontWeight ?? 'bold',
                  whiteSpace: 'pre-line',
                }}
              >
                {shapeEl.text}
              </div>
            )
          )}
        </div>
      );
    } else if (el.type === 'group') {
      const grpEl = el as ISlideGroupElement;
      const localChildren = resolveGroupChildrenInWorld(grpEl, { applyGroupTransform: false });
      const groupLookup: Record<string, ISlideElement> = {};
      for (const ch of localChildren) {
        groupLookup[ch.id] = ch;
      }
      content = (
        <div
          className="univer-slides-group-box"
          style={{ width: '100%', height: '100%', position: 'relative' }}
        >
          {localChildren.map((child) =>
            renderElementNode(child, { readOnlyLayer: true, elementsLookup: groupLookup })
          )}
        </div>
      );
    } else if (el.type === 'table') {
      const tbl = el as ISlideTableElement;
      content = (
        <table
          className="univer-slides-stage-table"
          style={{
            width: '100%',
            height: '100%',
            borderCollapse: 'collapse',
            tableLayout: 'fixed',
          }}
        >
          <colgroup>
            {Array.from({ length: tbl.cols }, (_, c) => (
              <col key={c} style={{ width: `${tbl.colWidths[c] ?? tbl.width / tbl.cols}px` }} />
            ))}
          </colgroup>
          <tbody>
            {Array.from({ length: tbl.rows }, (_, r) => {
              const isHeader = tbl.headerRow !== false && r === 0;
              return (
                <tr key={r} style={{ height: `${tbl.rowHeights[r] ?? tbl.height / tbl.rows}px` }}>
                  {Array.from({ length: tbl.cols }, (__, c) => {
                    const cell = tbl.cells[r]?.[c];
                    if (cell?.mergedInto) return null;
                    const isCellEditing =
                      selection.editingTableCell?.elementId === tbl.id &&
                      selection.editingTableCell.row === r &&
                      selection.editingTableCell.col === c;
                    const bg =
                      cell?.bg ||
                      (isHeader
                        ? tbl.headerBg || snapshot.theme.colors.primary
                        : r % 2 === 1
                          ? tbl.zebraBg || '#f8fafc'
                          : '#ffffff');
                    const fg =
                      cell?.color ||
                      (isHeader ? tbl.headerColor || '#ffffff' : snapshot.theme.colors.text);

                    return (
                      <td
                        key={c}
                        rowSpan={cell?.rowSpan}
                        colSpan={cell?.colSpan}
                        onDoubleClick={(ev) => {
                          ev.stopPropagation();
                          selectionService.selectElements([tbl.id]);
                          selectionService.setEditingTableCell({ elementId: tbl.id, row: r, col: c });
                        }}
                        style={{
                          backgroundColor: bg,
                          color: fg,
                          border: `1px solid ${tbl.borderColor || '#cbd5e1'}`,
                          padding: '4px 8px',
                          fontSize: `${cell?.fontSize ?? 12}px`,
                          fontWeight: cell?.bold || isHeader ? 700 : 400,
                          fontStyle: cell?.italic ? 'italic' : 'normal',
                          textAlign: cell?.align ?? 'left',
                          verticalAlign: 'middle',
                        }}
                      >
                        {isCellEditing ? (
                          <input
                            className="univer-slides-cell-input"
                            autoFocus
                            value={cell?.text ?? ''}
                            onChange={(ev) => {
                              const clonedCells = Tools.deepClone(tbl.cells);
                              if (!clonedCells[r]) clonedCells[r] = [];
                              clonedCells[r][c] = {
                                ...(clonedCells[r][c] ?? {}),
                                text: ev.target.value,
                              };
                              commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
                                unitId,
                                slideId: activeSlide.id,
                                updates: [{ id: tbl.id, patch: { cells: clonedCells } }],
                              });
                            }}
                            onBlur={() => selectionService.setEditingTableCell(null)}
                            onKeyDown={(ev) => {
                              if (ev.key === 'Enter' || ev.key === 'Escape') {
                                selectionService.setEditingTableCell(null);
                              }
                            }}
                          />
                        ) : (
                          cell?.text ?? ''
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      );
    } else if (el.type === 'chart') {
      const svgMarkup = renderSlideChartToSvg(el, snapshot.theme);
      content = (
        <div
          className="univer-slides-vector-host"
          style={{ width: '100%', height: '100%' }}
          dangerouslySetInnerHTML={{ __html: svgMarkup }}
        />
      );
    } else if (el.type === 'smartArt') {
      const svgMarkup = renderSlideSmartArtToSvg(el, snapshot.theme);
      content = (
        <div
          className="univer-slides-vector-host"
          style={{ width: '100%', height: '100%' }}
          dangerouslySetInnerHTML={{ __html: svgMarkup }}
        />
      );
    } else if (el.type === 'image' || el.type === 'svg') {
      const imgEl = el as ISlideImageElement;
      const clipGeom =
        (typeof imgEl.prstGeom === 'string' && imgEl.prstGeom) ||
        (typeof imgEl.shapeData?.shapeType === 'string' && imgEl.shapeData.shapeType) ||
        undefined;
      const clipPathD = getPresetClipSvgPath(
        clipGeom,
        Math.max(16, imgEl.width),
        Math.max(16, imgEl.height),
        imgEl.adjustValues ?? imgEl.shapeData?.adjustValues
      );
      if (clipPathD) {
        const clipDomId = `stage-img-clip-${imgEl.id}`;
        const strokeColor = imgEl.shapeData?.stroke?.color;
        const strokeWidth = imgEl.shapeData?.stroke?.width ?? 0;
        content = (
          <svg
            viewBox={`0 0 ${Math.max(16, imgEl.width)} ${Math.max(16, imgEl.height)}`}
            width="100%"
            height="100%"
            style={{ display: 'block', pointerEvents: 'none' }}
          >
            <defs>
              <clipPath id={clipDomId}>
                <path d={clipPathD} />
              </clipPath>
            </defs>
            <image
              href={imgEl.src}
              x={0}
              y={0}
              width={Math.max(16, imgEl.width)}
              height={Math.max(16, imgEl.height)}
              preserveAspectRatio={imgEl.fit === 'cover' ? 'xMidYMid slice' : 'none'}
              clipPath={`url(#${clipDomId})`}
            />
            {strokeColor && strokeWidth > 0 && (
              <path
                d={clipPathD}
                fill="none"
                stroke={strokeColor}
                strokeWidth={strokeWidth}
              />
            )}
          </svg>
        );
      } else {
        content = (
          <img
            src={el.src}
            alt={el.altText || el.name || 'slide-media'}
            draggable={false}
            style={{
              width: '100%',
              height: '100%',
              objectFit: el.fit ?? 'contain',
              borderRadius: `${el.borderRadius ?? 0}px`,
              pointerEvents: 'none',
            }}
          />
        );
      }
    } else if (el.type === 'codeBlock') {
      const dark = el.codeTheme !== 'light';
      content = (
        <div
          style={{
            width: '100%',
            height: '100%',
            backgroundColor: dark ? '#0f172a' : '#f8fafc',
            color: dark ? '#e2e8f0' : '#0f172a',
            borderRadius: '8px',
            border: '1px solid #334155',
            padding: '10px 12px',
            boxSizing: 'border-box',
            fontFamily: 'Menlo, Monaco, Consolas, monospace',
            fontSize: `${el.fontSize ?? 12}px`,
            overflow: 'hidden',
          }}
        >
          <div style={{ fontSize: '10px', fontWeight: 700, color: '#38bdf8', marginBottom: '6px' }}>
            {el.language.toUpperCase()}
          </div>
          <pre style={{ margin: 0, whiteSpace: 'pre-wrap' }}>{el.code}</pre>
        </div>
      );
    } else if (el.type === 'sheetEmbed') {
      content = (
        <div
          style={{
            width: '100%',
            height: '100%',
            backgroundColor: '#ffffff',
            border: `1.5px solid ${el.accentColor || '#059669'}`,
            borderRadius: '6px',
            overflow: 'hidden',
            display: 'flex',
            flexDirection: 'column',
          }}
        >
          <div
            style={{
              backgroundColor: el.accentColor || '#059669',
              color: '#ffffff',
              padding: '4px 10px',
              fontSize: '11px',
              fontWeight: 700,
            }}
          >
            {el.title || '电子表格引用快照'}
          </div>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '11px', flex: 1 }}>
            <thead>
              <tr style={{ backgroundColor: '#ecfdf5' }}>
                {el.headers.map((h, i) => (
                  <th key={i} style={{ border: '1px solid #d1fae5', padding: '3px 6px' }}>
                    {h}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {el.rows.map((r, ri) => (
                <tr key={ri}>
                  {r.map((cell, ci) => (
                    <td key={ci} style={{ border: '1px solid #e2e8f0', padding: '3px 6px', textAlign: ci === 0 ? 'left' : 'right' }}>
                      {cell}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    } else if (el.type === 'video' || el.type === 'audio') {
      const mediaEl = el as ISlideMediaElement;
      const resolvedSrc = buildMediaSrcWithRange(mediaEl);
      if (mediaEl.type === 'video') {
        content = (
          <div
            className="univer-slides-media-box is-video"
            style={{
              width: '100%',
              height: '100%',
              backgroundColor: '#0f172a',
              borderRadius: '8px',
              border: '1px solid #334155',
              overflow: 'hidden',
              display: 'flex',
              flexDirection: 'column',
            }}
          >
            <video
              controls
              src={resolvedSrc || undefined}
              poster={mediaEl.poster}
              loop={mediaEl.loop}
              muted={mediaEl.muted}
              preload="metadata"
              style={{
                width: '100%',
                height: '100%',
                objectFit: 'contain',
                backgroundColor: '#0f172a',
              }}
            />
          </div>
        );
      } else {
        content = (
          <div
            className="univer-slides-media-box is-audio"
            style={{
              width: '100%',
              height: '100%',
              backgroundColor: '#1e293b',
              color: '#f8fafc',
              borderRadius: '10px',
              border: '1px solid #475569',
              padding: '6px 10px',
              boxSizing: 'border-box',
              display: 'flex',
              flexDirection: 'column',
              justifyContent: 'center',
              gap: '4px',
            }}
          >
            <div style={{ fontSize: '11px', fontWeight: 600, color: '#cbd5e1' }}>
              {mediaEl.name || '音频媒体'}
            </div>
            <audio
              controls
              src={resolvedSrc || undefined}
              loop={mediaEl.loop}
              muted={mediaEl.muted}
              preload="metadata"
              style={{ width: '100%', height: '28px' }}
            />
          </div>
        );
      }
    }

    const hasAction = Boolean(el.action && el.action.type !== 'none');

    return (
      <div
        key={`${readOnlyLayer ? 'master-' : ''}${el.id}`}
        className={`univer-slides-element-box${isSelected ? ' is-selected' : ''}${readOnlyLayer ? ' is-master-readonly' : ''}`}
        style={{
          ...wrapperStyle,
          ...(readOnlyLayer ? { pointerEvents: 'none', cursor: 'default' } : {}),
        }}
        onMouseDown={readOnlyLayer ? undefined : (ev) => startDragMove(ev, el)}
        onDoubleClick={
          readOnlyLayer
            ? undefined
            : (ev) => {
                ev.stopPropagation();
                if (el.type === 'text' || el.type === 'shape') {
                  selectionService.selectElements([el.id]);
                  selectionService.setEditingElement(el.id);
                }
              }
        }
      >
        {content}

        {hasAction && !readOnlyLayer && (
          <div
            className="univer-slides-action-indicator"
            title={el.action?.tooltip || `交互动作: ${el.action?.type}`}
          >
            <svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor">
              <path d="M6.5 9.5L9.5 6.5M5.5 11.5L4.2 12.8C3.2 13.8 1.7 13.8 0.8 12.8M10.5 4.5L11.8 3.2C12.8 2.2 14.3 2.2 15.2 3.2" strokeWidth="1.5" strokeLinecap="round" />
              <path d="M9.5 3.5H12.5V6.5" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </div>
        )}

        {isSelected && !isEditing && !el.locked && !readOnlyLayer && (
          <>
            <div
              className="univer-slides-rotate-handle"
              title="拖拽旋转角度"
              onMouseDown={(ev) => startRotate(ev, el)}
            />
            {(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as ResizeHandleDir[]).map((dir) => (
              <div
                key={dir}
                className={`univer-slides-resize-handle is-${dir}`}
                onMouseDown={(ev) => startResize(ev, el, dir)}
              />
            ))}
          </>
        )}
      </div>
    );
  };

  return (
    <div
      className="univer-slides-workbench-center"
      tabIndex={0}
      onKeyDown={(e) => {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
          e.preventDefault();
          selectionService.setFindReplaceOpen(true);
          return;
        }
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'g' && !isMasterMode) {
          e.preventDefault();
          if (e.shiftKey) {
            commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
              unitId,
              slideId: activeSlide.id,
            });
          } else if (selection.selectedElementIds.length >= 2) {
            commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
              unitId,
              slideId: activeSlide.id,
            });
          }
          return;
        }
        if (
          isEditorEnabled &&
          (e.key === 'Delete' || e.key === 'Backspace') &&
          !selection.editingElementId &&
          !selection.editingTableCell &&
          selection.selectedElementIds.length > 0 &&
          (e.target as HTMLElement)?.tagName !== 'INPUT' &&
          (e.target as HTMLElement)?.tagName !== 'TEXTAREA'
        ) {
          if (isMasterMode && activeMaster && !activeLayout) {
            const delSet = new Set(selection.selectedElementIds);
            const nextMasterEls = (activeMaster.masterElements ?? []).filter(
              (mEl) => !delSet.has(mEl.id) || mEl.locked
            );
            commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
              unitId,
              masterId: activeMaster.id,
              patch: { masterElements: nextMasterEls },
            });
            selectionService.selectElements([]);
          } else if (!isMasterMode) {
            commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
              unitId,
              slideId: activeSlide.id,
            });
          }
        }
      }}
    >
      {/* Top Quick-Insert & Presentation Toolbar */}
      {isEditorEnabled ? (
      <div className="univer-slides-quick-toolbar">
        <div className="univer-slides-toolbar-group">
          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={() => insertElement('text')}
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.2" strokeDasharray="2 1.5" />
              <path d="M5 5.2H11M8 5.2V11.2" strokeWidth="1.4" strokeLinecap="round" />
            </svg>
            <span>文本框</span>
          </button>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'shape' ? null : 'shape')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <rect x="2.2" y="2.5" width="6.5" height="6.5" rx="1" strokeWidth="1.3" />
                <circle cx="10.8" cy="10.5" r="3.3" strokeWidth="1.3" />
              </svg>
              <span>形状</span>
            </button>
            {openMenu === 'shape' && (
              <div className="univer-slides-popover is-grid">
                {SHAPE_CHOICES.map((sc) => (
                  <button
                    key={sc.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() =>
                      insertElement('shape', { shapeType: sc.kind, name: sc.label } as Partial<ISlideElement>)
                    }
                  >
                    {sc.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'connector' ? null : 'connector')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <circle cx="3.2" cy="4" r="1.4" strokeWidth="1.3" />
                <circle cx="12.8" cy="12" r="1.4" strokeWidth="1.3" />
                <path d="M4.6 4H8.2V12H11.4" strokeWidth="1.3" strokeLinecap="round" />
              </svg>
              <span>连接线</span>
            </button>
            {openMenu === 'connector' && (
              <div className="univer-slides-popover">
                {(
                  [
                    { kind: 'straight', label: '直线箭头连接线' },
                    { kind: 'elbow', label: '直角折线连接线' },
                    { kind: 'curved', label: '平滑贝塞尔连接线' },
                  ] as Array<{ kind: SlideConnectorKind; label: string }>
                ).map((cc) => (
                  <button
                    key={cc.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() =>
                      insertElement('connector', { connectorType: cc.kind, name: cc.label } as Partial<ISlideElement>)
                    }
                  >
                    {cc.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={() => insertElement('table')}
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <rect x="2" y="2.5" width="12" height="11" rx="1.2" strokeWidth="1.3" />
              <path d="M2 6.2H14M2 9.8H14M6.2 2.5V13.5M10.2 2.5V13.5" strokeWidth="1.1" />
            </svg>
            <span>表格</span>
          </button>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'chart' ? null : 'chart')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <path d="M2.2 13.5H13.8" strokeWidth="1.3" strokeLinecap="round" />
                <rect x="3.5" y="8" width="2.2" height="5.5" strokeWidth="1.2" />
                <rect x="7" y="4.8" width="2.2" height="8.7" strokeWidth="1.2" />
                <rect x="10.5" y="2.8" width="2.2" height="10.7" strokeWidth="1.2" />
              </svg>
              <span>图表</span>
            </button>
            {openMenu === 'chart' && (
              <div className="univer-slides-popover is-scrollable-grid">
                {CHART_CHOICES.map((ch) => (
                  <button
                    key={ch.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() =>
                      insertElement('chart', { chartType: ch.kind, title: ch.label } as Partial<ISlideElement>)
                    }
                  >
                    {ch.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'smartArt' ? null : 'smartArt')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <rect x="5.2" y="2" width="5.6" height="3.2" rx="0.7" strokeWidth="1.25" />
                <rect x="1.8" y="10.4" width="5" height="3.2" rx="0.7" strokeWidth="1.25" />
                <rect x="9.2" y="10.4" width="5" height="3.2" rx="0.7" strokeWidth="1.25" />
                <path d="M8 5.2V8M4.3 8H11.7M4.3 8V10.4M11.7 8V10.4" strokeWidth="1.2" />
              </svg>
              <span>智能图示 SmartArt</span>
            </button>
            {openMenu === 'smartArt' && (
              <div className="univer-slides-popover is-scrollable-grid">
                {SMARTART_CHOICES.map((sa) => (
                  <button
                    key={sa.urn}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() =>
                      insertElement('smartArt', {
                        layout: sa.kind,
                        smartArtType: sa.kind,
                        layoutId: sa.urn,
                        title: sa.label,
                      } as Partial<ISlideElement>)
                    }
                  >
                    {sa.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={handleUploadImage}
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <rect x="2" y="2.5" width="12" height="11" rx="1.4" strokeWidth="1.3" />
              <circle cx="5.5" cy="6" r="1.1" strokeWidth="1.2" />
              <path d="M2.5 12L6.2 8.5L9.2 11.2L11.2 9.5L13.5 12" strokeWidth="1.2" strokeLinecap="round" />
            </svg>
            <span>图片</span>
          </button>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'media' ? null : 'media')}
            >
              <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
                <rect x="2" y="3" width="12" height="10" rx="1.4" strokeWidth="1.3" />
                <path d="M6.8 5.8L10.4 8L6.8 10.2V5.8Z" fill="currentColor" stroke="none" />
              </svg>
              <span>音视频</span>
            </button>
            {openMenu === 'media' && (
              <div className="univer-slides-popover">
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() =>
                    insertElement('video', {
                      name: '产品演示视频',
                      src: 'https://interactive-examples.mdn.mozilla.net/media/cc0-videos/flower.mp4',
                    } as Partial<ISlideElement>)
                  }
                >
                  插入视频媒体 (Video)
                </button>
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() =>
                    insertElement('audio', {
                      name: '背景解说音频',
                      src: 'https://interactive-examples.mdn.mozilla.net/media/cc0-audio/t-rex-roar.mp3',
                    } as Partial<ISlideElement>)
                  }
                >
                  插入音频媒体 (Audio)
                </button>
              </div>
            )}
          </div>
        </div>

        <span className="univer-slides-toolbar-sep" />

        <div className="univer-slides-toolbar-group">
          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'layout' ? null : 'layout')}
            >
              <span>母版版式</span>
            </button>
            {openMenu === 'layout' && (
              <div className="univer-slides-popover">
                {LAYOUT_CHOICES.map((lc) => (
                  <button
                    key={lc.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() => {
                      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        applyLayoutPlaceholders: true,
                        patch: { layoutId: lc.kind },
                      });
                      setOpenMenu(null);
                    }}
                  >
                    {lc.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'transition' ? null : 'transition')}
            >
              <span>切换动画</span>
            </button>
            {openMenu === 'transition' && (
              <div className="univer-slides-popover">
                {TRANSITION_CHOICES.map((tc) => (
                  <button
                    key={tc.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() => {
                      commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        patch: {
                          transition: {
                            type: tc.kind,
                            durationMs: activeSlide.transition?.durationMs ?? 500,
                          },
                        },
                      });
                      setOpenMenu(null);
                    }}
                  >
                    {tc.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            className="univer-slides-tool-btn"
            disabled={isMasterMode || selection.selectedElementIds.length < 2}
            title="组合选中元素 (Ctrl+G)"
            onClick={() =>
              commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
                unitId,
                slideId: activeSlide.id,
              })
            }
          >
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <rect x="2" y="2" width="5.5" height="5.5" rx="0.8" strokeWidth="1.2" />
              <rect x="8.5" y="8.5" width="5.5" height="5.5" rx="0.8" strokeWidth="1.2" />
              <rect x="1" y="1" width="14" height="14" rx="1.5" strokeWidth="1.1" strokeDasharray="2 1.5" />
            </svg>
            <span>组合</span>
          </button>

          <button
            type="button"
            className="univer-slides-tool-btn"
            disabled={
              isMasterMode ||
              !selection.selectedElementIds.some((id) => activeSlide.elements[id]?.type === 'group')
            }
            title="取消组合 (Ctrl+Shift+G)"
            onClick={() =>
              commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
                unitId,
                slideId: activeSlide.id,
              })
            }
          >
            <span>取消组合</span>
          </button>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              disabled={isMasterMode || selection.selectedElementIds.length < 2}
              onClick={() => setOpenMenu(openMenu === 'mergeShape' ? null : 'mergeShape')}
            >
              <span>合并形状</span>
            </button>
            {openMenu === 'mergeShape' && (
              <div className="univer-slides-popover">
                {BOOLEAN_MERGE_CHOICES.map((bm) => (
                  <button
                    key={bm.mode}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() => {
                      commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
                        unitId,
                        slideId: activeSlide.id,
                        mode: bm.mode,
                      });
                      setOpenMenu(null);
                    }}
                  >
                    {bm.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            className={`univer-slides-tool-btn${isMasterMode ? ' is-active' : ''}`}
            onClick={() =>
              selectionService.setMasterViewOpen(!isMasterMode, {
                masterId: activeMaster?.id ?? 'master-default',
                layoutId: null,
              })
            }
          >
            <span>{isMasterMode ? '退出母版视图' : '编辑母版视图'}</span>
          </button>

          <button
            type="button"
            className={`univer-slides-tool-btn${selection.findReplaceOpen ? ' is-active' : ''}`}
            title="查找与替换 (Ctrl+F)"
            onClick={() => selectionService.setFindReplaceOpen(!selection.findReplaceOpen)}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <circle cx="7" cy="7" r="4.5" strokeWidth="1.3" />
              <path d="M10.5 10.5L14 14" strokeWidth="1.3" strokeLinecap="round" />
            </svg>
            <span>查找替换</span>
          </button>

          <button
            type="button"
            className={`univer-slides-tool-btn${selection.inspectorTab === 'comments' ? ' is-active' : ''}`}
            onClick={() => {
              if (!isMasterMode) {
                const targetId = selection.selectedElementIds[0];
                commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
                  unitId,
                  slideId: activeSlide.id,
                  elementId: targetId,
                  text: targetId ? '请确认此元素内容与样式' : '本页审阅批注',
                });
              }
              selectionService.setInspectorTab('comments');
            }}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path
                d="M2.5 3.5C2.5 2.95 2.95 2.5 3.5 2.5H12.5C13.05 2.5 13.5 2.95 13.5 3.5V9.5C13.5 10.05 13.05 10.5 12.5 10.5H6.5L3.5 13.2V10.5H3.5C2.95 10.5 2.5 10.05 2.5 9.5V3.5Z"
                strokeWidth="1.3"
                strokeLinejoin="round"
              />
            </svg>
            <span>批注</span>
          </button>

          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={() => commandService.executeCommand(ToggleSlidesInspectorOperation.id)}
          >
            <span>属性面板</span>
          </button>
        </div>

        <span className="univer-slides-toolbar-sep" />

        <div className="univer-slides-toolbar-group">
          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={() => commandService.executeCommand(ImportSlidesPptxOperation.id, { unitId })}
          >
            <span>导入 PPTX</span>
          </button>
          <button
            type="button"
            className="univer-slides-tool-btn"
            onClick={() => commandService.executeCommand(ExportSlidesPptxOperation.id, { unitId })}
          >
            <span>导出 PPTX</span>
          </button>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'pdf' ? null : 'pdf')}
            >
              <span>导出 PDF</span>
            </button>
            {openMenu === 'pdf' && (
              <div className="univer-slides-popover">
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() => {
                    commandService.executeCommand(ExportSlidesPdfOperation.id, {
                      unitId,
                      handoutNotesMode: false,
                    });
                    setOpenMenu(null);
                  }}
                >
                  标准宽屏矢量 PDF
                </button>
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() => {
                    commandService.executeCommand(ExportSlidesPdfOperation.id, {
                      unitId,
                      handoutNotesMode: true,
                    });
                    setOpenMenu(null);
                  }}
                >
                  A4 演讲者备注讲义 PDF
                </button>
              </div>
            )}
          </div>

          <div className="univer-slides-dropdown-anchor">
            <button
              type="button"
              className="univer-slides-tool-btn"
              onClick={() => setOpenMenu(openMenu === 'imageExport' ? null : 'imageExport')}
            >
              <span>导出图片</span>
            </button>
            {openMenu === 'imageExport' && (
              <div className="univer-slides-popover">
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() => {
                    commandService.executeCommand(ExportSlidesImagesOperation.id, {
                      unitId,
                      slideId: activeSlide.id,
                      format: 'png',
                      scale: 2,
                    });
                    setOpenMenu(null);
                  }}
                >
                  导出当前页 PNG
                </button>
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() => {
                    commandService.executeCommand(ExportSlidesImagesOperation.id, {
                      unitId,
                      slideId: activeSlide.id,
                      format: 'jpeg',
                      scale: 2,
                    });
                    setOpenMenu(null);
                  }}
                >
                  导出当前页 JPEG
                </button>
                <button
                  type="button"
                  className="univer-slides-popover-item"
                  onClick={() => {
                    commandService.executeCommand(ExportSlidesImagesOperation.id, {
                      unitId,
                      allSlides: true,
                      format: 'png',
                      scale: 2,
                    });
                    setOpenMenu(null);
                  }}
                >
                  批量导出全部图片
                </button>
              </div>
            )}
          </div>

          <button
            type="button"
            className="univer-slides-tool-btn is-accent"
            onClick={() =>
              commandService.executeCommand(StartSlideShowOperation.id, {
                mode: 'fullscreen',
                fromStart: true,
              })
            }
          >
            <span>从头放映</span>
          </button>
          <button
            type="button"
            className="univer-slides-tool-btn is-primary"
            onClick={() =>
              commandService.executeCommand(StartSlideShowOperation.id, {
                mode: 'presenter',
                fromStart: false,
              })
            }
          >
            <span>当前页放映</span>
          </button>
        </div>
      </div>
      ) : (
        <div className="univer-slides-quick-toolbar univer-slides-viewer-toolbar" data-viewer-mode="true">
          <span className="univer-slides-viewer-badge">只读浏览模式 (Viewer Mode)</span>
          <div className="univer-slides-toolbar-group">
            <button
              type="button"
              className="univer-slides-tool-btn is-accent"
              onClick={() =>
                commandService.executeCommand(StartSlideShowOperation.id, {
                  mode: 'fullscreen',
                  fromStart: true,
                })
              }
            >
              <span>从头放映</span>
            </button>
          </div>
        </div>
      )}

      {/* Master View Mode Banner */}
      {isMasterMode && (
        <div className="univer-slides-master-banner">
          <div className="univer-slides-master-banner-info">
            <span className="univer-slides-badge is-accent">母版编辑模式</span>
            <span>
              当前正在编辑：
              {activeLayout
                ? `版式「${activeLayout.name}」占位符布局`
                : `主母版「${activeMaster?.name ?? '默认母版'}」全局徽标与背景（修改自动级联至所有幻灯片）`}
            </span>
          </div>
          <button
            type="button"
            className="univer-slides-primary-btn"
            onClick={() => selectionService.setMasterViewOpen(false)}
          >
            退出母版视图
          </button>
        </div>
      )}

      {/* Collapsible Deck Find & Replace Bar */}
      {selection.findReplaceOpen && (
        <SlidesFindReplaceBar
          unitId={unitId}
          snapshot={snapshot}
          onClose={() => selectionService.setFindReplaceOpen(false)}
        />
      )}

      {/* Center Scaled Slide Canvas Viewport */}
      <div
        className="univer-slides-canvas-viewport"
        onMouseDown={() => {
          selectionService.selectElements([]);
          setOpenMenu(null);
        }}
      >
        <div
          className="univer-slides-canvas-scaler"
          style={{
            width: `${Math.round(slideW * zoom)}px`,
            height: `${Math.round(slideH * zoom)}px`,
          }}
        >
          <div
            ref={canvasRef}
            className={`univer-slides-canvas-surface${selection.showGrid ? ' has-grid' : ''}`}
            style={{
              width: `${slideW}px`,
              height: `${slideH}px`,
              transform: `scale(${zoom})`,
              transformOrigin: 'top left',
              ...slideBgStyle,
            }}
          >
            {(isMasterMode ? activeMaster?.accentBar : slideMaster?.accentBar) && (
              <div
                className="univer-slides-master-bar"
                style={{ backgroundColor: snapshot.theme.colors.primary }}
              />
            )}

            {/* Master View: Editing Master Elements OR Layout Placeholders */}
            {isMasterMode ? (
              <>
                {activeLayout ? (
                  <>
                    {(activeMaster?.masterElements ?? []).map((mEl) =>
                      renderElementNode(mEl, {
                        readOnlyLayer: true,
                        elementsLookup: masterElementsMap,
                      })
                    )}
                    {activeLayout.placeholders.map((slot) => (
                      <div
                        key={slot.id}
                        className="univer-slides-layout-slot-box"
                        style={{
                          position: 'absolute',
                          left: `${Math.round((slot.x * slideW) / 960)}px`,
                          top: `${Math.round((slot.y * slideH) / 540)}px`,
                          width: `${Math.round((slot.width * slideW) / 960)}px`,
                          height: `${Math.round((slot.height * slideH) / 540)}px`,
                        }}
                        onMouseDown={(ev) => startLayoutSlotDrag(ev, slot)}
                      >
                        <span className="univer-slides-layout-slot-tag">{slot.role}</span>
                        <span>{slot.defaultText || slot.role}</span>
                      </div>
                    ))}
                  </>
                ) : (
                  (activeMaster?.masterElements ?? []).map((mEl) =>
                    renderElementNode(mEl, {
                      readOnlyLayer: false,
                      elementsLookup: masterElementsMap,
                    })
                  )
                )}
              </>
            ) : (
              <>
                {/* Normal Slide View: Render Master global elements behind slide elements */}
                {(slideMaster?.masterElements ?? []).map((mEl) =>
                  renderElementNode(mEl, {
                    readOnlyLayer: true,
                    elementsLookup: masterElementsMap,
                  })
                )}

                {activeSlide.elementOrder.map((elId) => {
                  const el = activeSlide.elements[elId];
                  return el ? renderElementNode(el) : null;
                })}

                {(activeSlide.comments ?? []).map((comment, cIdx) => {
                  const anchored = comment.elementId
                    ? activeSlide.elements[comment.elementId]
                    : undefined;
                  const pinX = anchored
                    ? Math.min(slideW - 28, Math.max(6, anchored.x + anchored.width - 10))
                    : comment.x;
                  const pinY = anchored
                    ? Math.max(6, anchored.y - 10)
                    : comment.y;
                  const isActiveComment = selection.activeCommentId === comment.id;
                  return (
                    <button
                      key={comment.id}
                      type="button"
                      className={`univer-slides-comment-pin${isActiveComment ? ' is-active' : ''}${comment.resolved ? ' is-resolved' : ''}`}
                      style={{
                        left: `${pinX}px`,
                        top: `${pinY}px`,
                      }}
                      title={`${comment.author}: ${comment.text}`}
                      onMouseDown={(ev) => ev.stopPropagation()}
                      onClick={(ev) => {
                        ev.stopPropagation();
                        selectionService.setInspectorTab('comments');
                        selectionService.setActiveCommentId(comment.id);
                        if (comment.elementId && activeSlide.elements[comment.elementId]) {
                          selectionService.selectElements([comment.elementId]);
                        }
                      }}
                    >
                      <svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor">
                        <path
                          d="M2.5 3.5H13.5V10.5H6L3 13V10.5H2.5V3.5Z"
                          strokeWidth="1.5"
                          strokeLinejoin="round"
                        />
                      </svg>
                      <span>{cIdx + 1}</span>
                    </button>
                  );
                })}
              </>
            )}

            {snapGuides.map((g, idx) =>
              g.axis === 'x' ? (
                <div
                  key={idx}
                  className="univer-slides-snap-guide is-vertical"
                  style={{ left: `${g.posPt}px` }}
                />
              ) : (
                <div
                  key={idx}
                  className="univer-slides-snap-guide is-horizontal"
                  style={{ top: `${g.posPt}px` }}
                />
              )
            )}

            {(isMasterMode ? activeMaster?.footerText : slideMaster?.footerText) && (
              <div className="univer-slides-master-footer">
                {isMasterMode ? activeMaster?.footerText : slideMaster?.footerText}
              </div>
            )}

            {!isMasterMode && activeSlide.showSlideNumber !== false && (
              <div className="univer-slides-page-number">{activeSlideIndex + 1}</div>
            )}
          </div>
        </div>
      </div>

      {/* Resizable / Collapsible Speaker Notes Pane */}
      <div className="univer-slides-notes-pane">
        {selection.showSpeakerNotes && (
          <div
            className="univer-slides-notes-resizer"
            onMouseDown={startNotesResize}
            title="上下拖拽调整备注栏高度"
          />
        )}
        <div className="univer-slides-notes-header">
          <span className="univer-slides-notes-label">
            演讲者备注 (Speaker Notes) — {activeSlide.title}
          </span>
          <button
            type="button"
            className="univer-slides-notes-toggle"
            onClick={() => selectionService.setShowSpeakerNotes(!selection.showSpeakerNotes)}
          >
            {selection.showSpeakerNotes ? '收起备注' : '展开备注'}
          </button>
        </div>
        {selection.showSpeakerNotes && (
          <textarea
            className="univer-slides-notes-textarea"
            style={{ height: `${selection.speakerNotesHeight}px` }}
            placeholder="在此输入本页演讲者备注与提词要点（双向同步至 .pptx notesSlide 与演讲者视图提词器）..."
            value={activeSlide.speakerNotes ?? ''}
            onChange={(e) =>
              commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
                unitId,
                slideId: activeSlide.id,
                patch: { speakerNotes: e.target.value },
              })
            }
          />
        )}
      </div>
    </div>
  );
};
