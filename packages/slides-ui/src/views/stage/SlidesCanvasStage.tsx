import { ICommandService, Tools } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  AddSlideElementCommand,
  countSlideTextMatches,
  DeleteSlideElementsCommand,
  FindAndReplaceSlideTextCommand,
  getShapeSvgPath,
  type ISlideElement,
  ISlideSelectionService,
  type ISlideShapeElement,
  type ISlideTableElement,
  type ISlideTextElement,
  renderSlideChartToSvg,
  renderSlideSmartArtToSvg,
  resolveConnectorEndpoints,
  type SlideChartType,
  type SlideConnectorKind,
  type SlideLayoutType,
  type SlideShapeKind,
  type SlideSmartArtLayout,
  type SlideTransitionType,
  UpdateSlideElementsCommand,
  UpdateSlidePagePropsCommand,
} from '@yudaocode/univer-slides';
import React, { useRef, useState } from 'react';
import {
  ExportSlidesPdfOperation,
  ExportSlidesPptxOperation,
  ImportSlidesPptxOperation,
  StartSlideShowOperation,
  ToggleSlidesInspectorOperation,
} from '../../operations/slides-ui.operation';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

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
  { kind: 'bar', label: '水平条形图' },
  { kind: 'line', label: '趋势折线图' },
  { kind: 'combo', label: '柱线组合图' },
  { kind: 'pie', label: '占比饼图' },
  { kind: 'doughnut', label: '环形指标图' },
  { kind: 'area', label: '面积趋势图' },
  { kind: 'radar', label: '多维雷达图' },
  { kind: 'scatter', label: '散点分布图' },
];

const SMARTART_CHOICES: Array<{ kind: SlideSmartArtLayout; label: string }> = [
  { kind: 'process', label: '递进流程图 (Process)' },
  { kind: 'cycle', label: '闭环循环图 (Cycle)' },
  { kind: 'hierarchy', label: '组织架构图 (Hierarchy)' },
  { kind: 'list', label: '分组列表图 (List)' },
  { kind: 'pyramid', label: '战略金字塔 (Pyramid)' },
];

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
    null | 'shape' | 'connector' | 'chart' | 'smartArt' | 'layout' | 'transition' | 'pdf'
  >(null);
  const [snapGuides, setSnapGuides] = useState<ISnapGuide[]>([]);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [matchCase, setMatchCase] = useState(false);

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

  const insertElement = (
    elementType: ISlideElement['type'],
    extra?: Partial<ISlideElement>
  ) => {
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

  const startDragMove = (e: React.MouseEvent, targetEl: ISlideElement) => {
    if (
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
    const movingIds = nextSelected.filter((id) => activeSlide.elements[id] && !activeSlide.elements[id].locked);
    const initialBoxes = new Map<string, { x: number; y: number; w: number; h: number }>();
    for (const id of movingIds) {
      const el = activeSlide.elements[id];
      initialBoxes.set(id, { x: el.x, y: el.y, w: el.width, h: el.height });
    }

    const otherElements = Object.values(activeSlide.elements).filter(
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

      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId,
        slideId: activeSlide.id,
        updates: [
          {
            id: el.id,
            patch: {
              x: Math.round(nx),
              y: Math.round(ny),
              width: Math.round(nw),
              height: Math.round(nh),
            },
          },
        ],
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
      commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId,
        slideId: activeSlide.id,
        updates: [{ id: el.id, patch: { rotation: deg } }],
      });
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

  // Compute slide background CSS
  const bg = activeSlide.background ?? snapshot.masters[0]?.background ?? {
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

  const matchCount = findQuery
    ? countSlideTextMatches(snapshot, findQuery, { matchCase })
    : 0;

  const renderElementNode = (el: ISlideElement) => {
    if (el.hidden) return null;
    const isSelected = selectedSet.has(el.id);
    const isEditing = selection.editingElementId === el.id;

    // Connectors span slide coordinates directly
    if (el.type === 'connector') {
      const geom = resolveConnectorEndpoints(el, activeSlide.elements);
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
            onChange={(ev) =>
              commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
                unitId,
                slideId: activeSlide.id,
                updates: [{ id: textEl.id, patch: { text: ev.target.value } }],
              })
            }
            onBlur={() => selectionService.setEditingElement(null)}
            onKeyDown={(ev) => {
              if (ev.key === 'Escape') selectionService.setEditingElement(null);
            }}
          />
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
                    ? '▪ '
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
        shapeEl.cornerRadius ?? 8
      );
      const gradId = `shape-grad-${shapeEl.id}`;
      content = (
        <div className="univer-slides-shape-box" style={{ width: '100%', height: '100%', position: 'relative' }}>
          <svg
            viewBox={`0 0 ${shapeEl.width} ${shapeEl.height}`}
            width="100%"
            height="100%"
            style={{ position: 'absolute', inset: 0, overflow: 'visible' }}
          >
            {shapeEl.gradientFrom && shapeEl.gradientTo && (
              <defs>
                <linearGradient id={gradId} x1="0%" y1="0%" x2="100%" y2="100%">
                  <stop offset="0%" stopColor={shapeEl.gradientFrom} />
                  <stop offset="100%" stopColor={shapeEl.gradientTo} />
                </linearGradient>
              </defs>
            )}
            <path
              d={pathD}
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
              onChange={(ev) =>
                commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
                  unitId,
                  slideId: activeSlide.id,
                  updates: [{ id: shapeEl.id, patch: { text: ev.target.value } }],
                })
              }
              onBlur={() => selectionService.setEditingElement(null)}
            />
          ) : (
            shapeEl.text && (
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
    }

    return (
      <div
        key={el.id}
        className={`univer-slides-element-box${isSelected ? ' is-selected' : ''}`}
        style={wrapperStyle}
        onMouseDown={(ev) => startDragMove(ev, el)}
        onDoubleClick={(ev) => {
          ev.stopPropagation();
          if (el.type === 'text' || el.type === 'shape') {
            selectionService.selectElements([el.id]);
            selectionService.setEditingElement(el.id);
          }
        }}
      >
        {content}

        {isSelected && !isEditing && !el.locked && (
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
        if (
          (e.key === 'Delete' || e.key === 'Backspace') &&
          !selection.editingElementId &&
          !selection.editingTableCell &&
          selection.selectedElementIds.length > 0 &&
          (e.target as HTMLElement)?.tagName !== 'INPUT' &&
          (e.target as HTMLElement)?.tagName !== 'TEXTAREA'
        ) {
          commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
            unitId,
            slideId: activeSlide.id,
          });
        }
      }}
    >
      {/* Top Quick-Insert & Presentation Toolbar */}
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
              <div className="univer-slides-popover">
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
              <div className="univer-slides-popover">
                {SMARTART_CHOICES.map((sa) => (
                  <button
                    key={sa.kind}
                    type="button"
                    className="univer-slides-popover-item"
                    onClick={() =>
                      insertElement('smartArt', { layout: sa.kind, title: sa.label } as Partial<ISlideElement>)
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
            className={`univer-slides-tool-btn${selection.findReplaceOpen ? ' is-active' : ''}`}
            onClick={() => selectionService.setFindReplaceOpen(!selection.findReplaceOpen)}
          >
            <span>查找替换</span>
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

      {/* Floating Find & Replace Bar */}
      {selection.findReplaceOpen && (
        <div className="univer-slides-find-bar">
          <input
            className="univer-slides-input"
            placeholder="查找幻灯片与备注中的文本..."
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
          />
          <input
            className="univer-slides-input"
            placeholder="替换为..."
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
          />
          <label className="univer-slides-checkbox-label">
            <input
              type="checkbox"
              checked={matchCase}
              onChange={(e) => setMatchCase(e.target.checked)}
            />
            <span>区分大小写</span>
          </label>
          <span className="univer-slides-find-count">匹配 {matchCount} 处</span>
          <button
            type="button"
            className="univer-slides-primary-btn"
            disabled={!findQuery || matchCount === 0}
            onClick={() =>
              commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
                unitId,
                findText: findQuery,
                replaceText: replaceQuery,
                matchCase,
              })
            }
          >
            全部替换
          </button>
          <button
            type="button"
            className="univer-slides-icon-btn"
            onClick={() => selectionService.setFindReplaceOpen(false)}
          >
            ×
          </button>
        </div>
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
            {snapshot.masters[0]?.accentBar && (
              <div
                className="univer-slides-master-bar"
                style={{ backgroundColor: snapshot.theme.colors.primary }}
              />
            )}

            {activeSlide.elementOrder.map((elId) => {
              const el = activeSlide.elements[elId];
              return el ? renderElementNode(el) : null;
            })}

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

            {activeSlide.showSlideNumber !== false && (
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
