import {
  containsInlineLatexMath,
  measureAndRenderBoardLatex,
  renderTextWithInlineLatexSvg,
} from '../engine/board-latex-renderer';
import { computeBoardConnectorPath } from '../engine/connector-router';
import { isMindmapNodeCollapsedHidden } from '../engine/mindmap-layout';
import { resolveBoardResourceDataUri } from '../presets/board-resources-and-templates';
import { extractConnectorLabelText } from '../presets/board-element-factories';
import {
  type BoardConnectorMarker,
  type BoardShapeType,
  type IBoardChartElement,
  type IBoardConnectorElement,
  type IBoardContainerElement,
  type IBoardElement,
  type IBoardEntityCardElement,
  type IBoardFrameElement,
  type IBoardInkElement,
  type IBoardLatexElement,
  type IBoardMindmapElement,
  type IBoardShapeElement,
  type IBoardStickyElement,
  type IBoardSwimlaneElement,
  type IBoardTableElement,
  type IBoardUnitData,
  isElementConcealedByFrame,
  resolveStickyPalette,
} from '../types/board-data';
import { buildPenSvgPath, getInkModelBounds } from '../utils/ink-bezier-engine';

export interface IExportBoardSvgOptions {
  frameId?: string;
  elementIds?: string[];
  padding?: number;
  includeBackground?: boolean;
  includeGrid?: boolean;
  includeComments?: boolean;
  backgroundColorOverride?: string;
  revealConcealedFrames?: boolean;
}

export interface IBoardBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export function escapeXml(raw: string): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function n(val: number): string {
  return Number(val.toFixed(2)).toString();
}

export function computeBoardBounds(
  snapshot: IBoardUnitData,
  frameId?: string,
  padding = 36
): IBoardBounds {
  if (frameId) {
    const frame = snapshot.elements[frameId];
    if (frame && frame.type === 'frame') {
      return {
        x: frame.x,
        y: frame.y,
        width: Math.max(100, frame.width),
        height: Math.max(100, frame.height),
      };
    }
  }

  const elements = Object.values(snapshot.elements).filter((el) => !el.hidden);
  if (elements.length === 0) {
    return { x: 0, y: 0, width: 1200, height: 800 };
  }

  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;

  for (const el of elements) {
    if (el.type === 'mindmap' && isMindmapNodeCollapsedHidden(el, snapshot.elements)) {
      continue;
    }
    if (el.type === 'connector') {
      const routed = computeBoardConnectorPath(el, snapshot.elements);
      minX = Math.min(minX, routed.bounds.x);
      minY = Math.min(minY, routed.bounds.y);
      maxX = Math.max(maxX, routed.bounds.x + routed.bounds.width);
      maxY = Math.max(maxY, routed.bounds.y + routed.bounds.height);
    } else if (el.type === 'ink' && (el.penModel || el.points.length > 0)) {
      if (el.penModel && el.penModel.anchors.length > 0) {
        const b = getInkModelBounds(el.penModel);
        minX = Math.min(minX, b.left - el.strokeWidth);
        minY = Math.min(minY, b.top - el.strokeWidth);
        maxX = Math.max(maxX, b.left + b.width + el.strokeWidth);
        maxY = Math.max(maxY, b.top + b.height + el.strokeWidth);
      } else {
        for (const p of el.points) {
          minX = Math.min(minX, p.x - el.strokeWidth);
          minY = Math.min(minY, p.y - el.strokeWidth);
          maxX = Math.max(maxX, p.x + el.strokeWidth);
          maxY = Math.max(maxY, p.y + el.strokeWidth);
        }
      }
    } else {
      minX = Math.min(minX, el.x);
      minY = Math.min(minY, el.y);
      maxX = Math.max(maxX, el.x + el.width);
      maxY = Math.max(maxY, el.y + el.height);
    }
  }

  if (!Number.isFinite(minX) || !Number.isFinite(minY)) {
    return { x: 0, y: 0, width: 1200, height: 800 };
  }

  return {
    x: Math.floor(minX - padding),
    y: Math.floor(minY - padding),
    width: Math.ceil(Math.max(200, maxX - minX + padding * 2)),
    height: Math.ceil(Math.max(160, maxY - minY + padding * 2)),
  };
}

export function buildShapeSvgPath(
  shapeType: BoardShapeType,
  x: number,
  y: number,
  w: number,
  h: number
): string {
  switch (shapeType) {
    case 'diamond':
      return `M ${n(x + w / 2)} ${n(y)} L ${n(x + w)} ${n(y + h / 2)} L ${n(x + w / 2)} ${n(y + h)} L ${n(x)} ${n(y + h / 2)} Z`;
    case 'parallelogram': {
      const skew = Math.min(24, w * 0.16);
      return `M ${n(x + skew)} ${n(y)} L ${n(x + w)} ${n(y)} L ${n(x + w - skew)} ${n(y + h)} L ${n(x)} ${n(y + h)} Z`;
    }
    case 'hexagon': {
      const inset = Math.min(22, w * 0.16);
      return `M ${n(x + inset)} ${n(y)} L ${n(x + w - inset)} ${n(y)} L ${n(x + w)} ${n(y + h / 2)} L ${n(x + w - inset)} ${n(y + h)} L ${n(x + inset)} ${n(y + h)} L ${n(x)} ${n(y + h / 2)} Z`;
    }
    case 'document': {
      const wave = Math.min(12, h * 0.16);
      return `M ${n(x)} ${n(y)} L ${n(x + w)} ${n(y)} L ${n(x + w)} ${n(y + h - wave)} Q ${n(x + w * 0.75)} ${n(y + h + wave)}, ${n(x + w * 0.5)} ${n(y + h - wave)} T ${n(x)} ${n(y + h - wave)} Z`;
    }
    case 'callout': {
      const bodyH = Math.max(20, h - 14);
      const tailX = x + Math.min(36, w * 0.28);
      return `M ${n(x)} ${n(y)} L ${n(x + w)} ${n(y)} L ${n(x + w)} ${n(y + bodyH)} L ${n(tailX + 14)} ${n(y + bodyH)} L ${n(tailX)} ${n(y + h)} L ${n(tailX)} ${n(y + bodyH)} L ${n(x)} ${n(y + bodyH)} Z`;
    }
    case 'cloud':
      return [
        `M ${n(x + w * 0.25)} ${n(y + h * 0.78)}`,
        `C ${n(x + w * 0.06)} ${n(y + h * 0.78)}, ${n(x + w * 0.04)} ${n(y + h * 0.44)}, ${n(x + w * 0.2)} ${n(y + h * 0.4)}`,
        `C ${n(x + w * 0.22)} ${n(y + h * 0.14)}, ${n(x + w * 0.5)} ${n(y + h * 0.1)}, ${n(x + w * 0.58)} ${n(y + h * 0.28)}`,
        `C ${n(x + w * 0.76)} ${n(y + h * 0.16)}, ${n(x + w * 0.94)} ${n(y + h * 0.34)}, ${n(x + w * 0.88)} ${n(y + h * 0.54)}`,
        `C ${n(x + w * 0.98)} ${n(y + h * 0.68)}, ${n(x + w * 0.9)} ${n(y + h * 0.84)}, ${n(x + w * 0.74)} ${n(y + h * 0.78)}`,
        'Z',
      ].join(' ');
    default:
      return '';
  }
}

function renderMultilineSvgText(
  text: string,
  cx: number,
  cy: number,
  fontSize: number,
  color: string,
  fontWeight: string | number = 500,
  anchor: 'start' | 'middle' | 'end' = 'middle'
): string {
  if (containsInlineLatexMath(text)) {
    return renderTextWithInlineLatexSvg(text, {
      x: cx,
      y: cy,
      fontSize,
      color,
      fontWeight,
      anchor,
      wrapSvg: false,
    });
  }
  const lines = String(text ?? '').split(/\r?\n/);
  const lineHeight = fontSize * 1.32;
  const startY = cy - ((lines.length - 1) * lineHeight) / 2 + fontSize * 0.35;
  return lines
    .map(
      (line, idx) =>
        `<text x="${n(cx)}" y="${n(startY + idx * lineHeight)}" fill="${escapeXml(color)}" font-family="Inter, -apple-system, BlinkMacSystemFont, 'PingFang SC', sans-serif" font-size="${n(fontSize)}" font-weight="${escapeXml(String(fontWeight))}" text-anchor="${anchor}">${escapeXml(line)}</text>`
    )
    .join('');
}

function renderShapeSvg(el: IBoardShapeElement): string {
  const { x, y, width: w, height: h, fill, stroke, strokeWidth, textColor, text } = el;
  const dashAttr = el.dashed ? ' stroke-dasharray="6 4"' : '';
  const fontSize = el.fontSize ?? 13;
  const rot = el.rotation
    ? ` transform="rotate(${n(el.rotation)} ${n(x + w / 2)} ${n(y + h / 2)})"`
    : '';

  let body = '';
  if (el.shapeType === 'rect') {
    body = `<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}" rx="4" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`;
  } else if (el.shapeType === 'roundRect') {
    const rx = Math.min(16, h / 2);
    body = `<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}" rx="${n(rx)}" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`;
  } else if (el.shapeType === 'ellipse') {
    body = `<ellipse cx="${n(x + w / 2)}" cy="${n(y + h / 2)}" rx="${n(w / 2)}" ry="${n(h / 2)}" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`;
  } else if (el.shapeType === 'cylinder') {
    const ry = Math.min(12, h * 0.18);
    body = [
      `<path d="M ${n(x)} ${n(y + ry)} L ${n(x)} ${n(y + h - ry)} A ${n(w / 2)} ${n(ry)} 0 0 0 ${n(x + w)} ${n(y + h - ry)} L ${n(x + w)} ${n(y + ry)} Z" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`,
      `<ellipse cx="${n(x + w / 2)}" cy="${n(y + ry)}" rx="${n(w / 2)}" ry="${n(ry)}" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`,
    ].join('');
  } else if (el.shapeType === 'actor') {
    const cx = x + w / 2;
    const headR = Math.min(9, h * 0.15);
    const headY = y + headR + 4;
    const torsoBottom = y + h * 0.56;
    body = [
      `<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}" rx="10" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}"${dashAttr}/>`,
      `<circle cx="${n(cx)}" cy="${n(headY)}" r="${n(headR)}" fill="none" stroke="${escapeXml(stroke)}" stroke-width="1.8"/>`,
      `<path d="M ${n(cx)} ${n(headY + headR)} L ${n(cx)} ${n(torsoBottom)} M ${n(cx - 12)} ${n(headY + headR + 6)} L ${n(cx + 12)} ${n(headY + headR + 6)} M ${n(cx)} ${n(torsoBottom)} L ${n(cx - 10)} ${n(torsoBottom + 10)} M ${n(cx)} ${n(torsoBottom)} L ${n(cx + 10)} ${n(torsoBottom + 10)}" stroke="${escapeXml(stroke)}" stroke-width="1.8" stroke-linecap="round"/>`,
    ].join('');
    return `<g data-element-id="${escapeXml(el.id)}"${rot}>${body}${renderMultilineSvgText(text, cx, y + h - 10, 12, textColor, 600)}</g>`;
  } else {
    const d = buildShapeSvgPath(el.shapeType, x, y, w, h);
    body = `<path d="${d}" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeWidth)}" stroke-linejoin="round"${dashAttr}/>`;
  }

  return `<g data-element-id="${escapeXml(el.id)}"${rot}>${body}${renderMultilineSvgText(text, x + w / 2, y + h / 2, fontSize, textColor, 600)}</g>`;
}

function renderFrameSvg(el: IBoardFrameElement): string {
  const bg = el.backgroundColor ?? '#FFFFFF';
  const border = el.borderColor ?? '#CBD5E1';
  const headerW = Math.min(el.width, Math.max(140, el.title.length * 14 + 32));
  const breakoutSvg = el.breakoutGroup
    ? (() => {
        const label = `${el.breakoutGroup.groupName} (${el.breakoutGroup.assigneeNames.length})`;
        const bw = Math.min(el.width - 20, Math.max(96, label.length * 10 + 24));
        const bx = el.x + el.width - bw - 10;
        return [
          `<rect x="${n(bx)}" y="${n(el.y + 6)}" width="${n(bw)}" height="22" rx="11" fill="#EEF2FF" stroke="#818CF8" stroke-width="1"/>`,
          `<text x="${n(bx + bw / 2)}" y="${n(el.y + 20)}" fill="#3730A3" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="600" text-anchor="middle">${escapeXml(label)}</text>`,
        ].join('');
      })()
    : '';

  const concealedMaskSvg = el.concealed
    ? (() => {
        const maskX = el.x + 10;
        const maskY = el.y + 36;
        const maskW = Math.max(40, el.width - 20);
        const maskH = Math.max(32, el.height - 46);
        const cx = maskX + maskW / 2;
        const cy = maskY + maskH / 2;
        return [
          `<g class="board-frame-conceal-mask" data-concealed-frame-id="${escapeXml(el.id)}">`,
          `<rect x="${n(maskX)}" y="${n(maskY)}" width="${n(maskW)}" height="${n(maskH)}" rx="10" fill="#F1F5F9" fill-opacity="0.96" stroke="#94A3B8" stroke-width="1.5" stroke-dasharray="6 4"/>`,
          `<text x="${n(cx)}" y="${n(cy + 4)}" fill="#475569" font-family="Inter, 'PingFang SC', sans-serif" font-size="13" font-weight="600" text-anchor="middle">内容已遮罩 · 待演示揭晓</text>`,
          '</g>',
        ].join('');
      })()
    : '';

  return [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="frame"${el.concealed ? ' data-frame-concealed="true"' : ''}>`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="12" fill="${escapeXml(bg)}" stroke="${escapeXml(border)}" stroke-width="2"/>`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(headerW)}" height="30" rx="8" fill="${escapeXml(border)}" fill-opacity="0.24"/>`,
    `<text x="${n(el.x + 14)}" y="${n(el.y + 20)}" fill="#0F172A" font-family="Inter, -apple-system, 'PingFang SC', sans-serif" font-size="13" font-weight="700">${escapeXml(el.title)}</text>`,
    breakoutSvg,
    concealedMaskSvg,
    '</g>',
  ].join('');
}

function renderSwimlaneSvg(el: IBoardSwimlaneElement): string {
  const headerH = el.headerSize ?? 38;
  const border = el.borderColor ?? '#94A3B8';
  const parts: string[] = [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="swimlane">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="10" fill="${escapeXml(el.backgroundColor ?? '#FFFFFF')}" stroke="${escapeXml(border)}" stroke-width="1.8"/>`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(headerH)}" rx="10" fill="#F1F5F9" stroke="${escapeXml(border)}" stroke-width="1.2"/>`,
    `<text x="${n(el.x + 16)}" y="${n(el.y + headerH * 0.64)}" fill="#0F172A" font-family="Inter, 'PingFang SC', sans-serif" font-size="13" font-weight="700">${escapeXml(el.title)}</text>`,
  ];

  const lanes = el.lanes.length > 0 ? el.lanes : [{ id: 'l1', title: '默认泳道', size: 160 }];
  if (el.orientation === 'vertical') {
    const colW = el.width / lanes.length;
    lanes.forEach((lane, idx) => {
      const lx = el.x + idx * colW;
      const ly = el.y + headerH;
      const lh = Math.max(20, el.height - headerH);
      parts.push(
        `<rect x="${n(lx)}" y="${n(ly)}" width="${n(colW)}" height="${n(lh)}" fill="${escapeXml(lane.color ?? '#FFFFFF')}" fill-opacity="0.55" stroke="${escapeXml(border)}" stroke-width="1"/>`,
        `<rect x="${n(lx)}" y="${n(ly)}" width="${n(colW)}" height="28" fill="${escapeXml(lane.color ?? '#F8FAFC')}" stroke="${escapeXml(border)}" stroke-width="1"/>`,
        `<text x="${n(lx + colW / 2)}" y="${n(ly + 18)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="12" font-weight="600" text-anchor="middle">${escapeXml(lane.title)}</text>`
      );
    });
  } else {
    const bodyH = Math.max(40, el.height - headerH);
    const rowH = bodyH / lanes.length;
    lanes.forEach((lane, idx) => {
      const ly = el.y + headerH + idx * rowH;
      parts.push(
        `<rect x="${n(el.x)}" y="${n(ly)}" width="${n(el.width)}" height="${n(rowH)}" fill="${escapeXml(lane.color ?? '#FFFFFF')}" fill-opacity="0.5" stroke="${escapeXml(border)}" stroke-width="1"/>`,
        `<rect x="${n(el.x)}" y="${n(ly)}" width="112" height="${n(rowH)}" fill="${escapeXml(lane.color ?? '#F8FAFC')}" stroke="${escapeXml(border)}" stroke-width="1"/>`,
        `<text x="${n(el.x + 56)}" y="${n(ly + rowH / 2 + 4)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="12" font-weight="600" text-anchor="middle">${escapeXml(lane.title)}</text>`
      );
    });
  }

  parts.push('</g>');
  return parts.join('');
}

function renderContainerSvg(el: IBoardContainerElement): string {
  const cd = el.containerData;
  const fill = cd?.shapeData?.fill?.color ?? el.backgroundColor ?? '#FFFFFF';
  const stroke = cd?.shapeData?.stroke?.color ?? el.borderColor ?? '#CBD5E1';
  const strokeW = cd?.shapeData?.stroke?.width ?? 1.2;
  const title = cd?.title ?? el.title ?? '';

  if (cd?.kind === 'swimlane' && cd.swimlane) {
    const sw = cd.swimlane;
    const headerH = sw.headerSize ?? cd.headerSize ?? 40;
    const collapsedSize = sw.collapsedLaneSize ?? 36;
    const sortedLanes = [...sw.lanes].sort((a, b) => a.order - b.order);
    const parts: string[] = [
      `<g data-element-id="${escapeXml(el.id)}" data-element-type="container" data-container-kind="swimlane">`,
      `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="10" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeW)}"/>`,
      `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(headerH)}" rx="10" fill="#F8FAFC" stroke="${escapeXml(stroke)}" stroke-width="1"/>`,
      `<text x="${n(el.x + 16)}" y="${n(el.y + headerH * 0.62)}" fill="#0F172A" font-family="Inter, 'PingFang SC', sans-serif" font-size="12" font-weight="700">${escapeXml(title)}</text>`,
    ];

    if (sw.orientation === 'vertical') {
      const totalSpan = Math.max(
        1,
        sortedLanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
      );
      let cursorX = el.x;
      const ly = el.y + headerH;
      const lh = Math.max(20, el.height - headerH);
      for (const lane of sortedLanes) {
        const rawSpan = lane.collapsed ? collapsedSize : lane.size;
        const colW = (rawSpan / totalSpan) * el.width;
        parts.push(
          `<rect x="${n(cursorX)}" y="${n(ly)}" width="${n(colW)}" height="${n(lh)}" fill="${escapeXml(lane.color ?? '#FFFFFF')}" fill-opacity="0.55" stroke="${escapeXml(stroke)}" stroke-width="1"/>`,
          `<rect x="${n(cursorX)}" y="${n(ly)}" width="${n(colW)}" height="28" fill="#F8FAFC" stroke="${escapeXml(stroke)}" stroke-width="1"/>`,
          `<text x="${n(cursorX + colW / 2)}" y="${n(ly + 18)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="600" text-anchor="middle">${escapeXml(lane.title)}</text>`
        );
        cursorX += colW;
      }
    } else {
      const bodyH = Math.max(40, el.height - headerH);
      const totalSpan = Math.max(
        1,
        sortedLanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
      );
      let cursorY = el.y + headerH;
      for (const lane of sortedLanes) {
        const rawSpan = lane.collapsed ? collapsedSize : lane.size;
        const rowH = (rawSpan / totalSpan) * bodyH;
        parts.push(
          `<rect x="${n(el.x)}" y="${n(cursorY)}" width="${n(el.width)}" height="${n(rowH)}" fill="${escapeXml(lane.color ?? '#FFFFFF')}" fill-opacity="0.55" stroke="${escapeXml(stroke)}" stroke-width="1"/>`,
          `<rect x="${n(el.x)}" y="${n(cursorY)}" width="112" height="${n(rowH)}" fill="#F8FAFC" stroke="${escapeXml(stroke)}" stroke-width="1"/>`,
          `<text x="${n(el.x + 56)}" y="${n(cursorY + rowH / 2 + 4)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="600" text-anchor="middle">${escapeXml(lane.title)}</text>`
        );
        cursorY += rowH;
      }
    }

    parts.push('</g>');
    return parts.join('');
  }

  return [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="container" data-container-kind="${escapeXml(cd?.kind ?? 'generic')}">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="12" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${n(strokeW)}"/>`,
    cd?.titleVisible !== false && title
      ? `<text x="${n(el.x + 16)}" y="${n(el.y + 24)}" fill="#0F172A" font-family="Inter, -apple-system, 'PingFang SC', sans-serif" font-size="12" font-weight="700">${escapeXml(title)}</text>`
      : '',
    '</g>',
  ].join('');
}

function renderStickySvg(el: IBoardStickyElement): string {
  const palette = resolveStickyPalette(el.color);
  const fold = 16;
  const { x, y, width: w, height: h } = el;
  const path = `M ${n(x)} ${n(y)} L ${n(x + w - fold)} ${n(y)} L ${n(x + w)} ${n(y + fold)} L ${n(x + w)} ${n(y + h)} L ${n(x)} ${n(y + h)} Z`;
  const foldPath = `M ${n(x + w - fold)} ${n(y)} L ${n(x + w - fold)} ${n(y + fold)} L ${n(x + w)} ${n(y + fold)} Z`;

  const parts: string[] = [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="sticky" filter="url(#board-sticky-shadow)">`,
    `<path d="${path}" fill="${escapeXml(palette.fill)}" stroke="${escapeXml(palette.border)}" stroke-width="1.4"/>`,
    `<path d="${foldPath}" fill="${escapeXml(palette.badgeFill)}" stroke="${escapeXml(palette.border)}" stroke-width="1"/>`,
    renderMultilineSvgText(el.text, x + w / 2, y + h * 0.44, 13, palette.text, 500),
  ];

  if (el.author) {
    parts.push(
      `<text x="${n(x + 10)}" y="${n(y + h - 10)}" fill="${escapeXml(palette.text)}" opacity="0.72" font-family="Inter, 'PingFang SC', sans-serif" font-size="10">${escapeXml(el.author)}</text>`
    );
  }
  if (el.votes && el.votes.length > 0) {
    const badgeW = 36;
    parts.push(
      `<rect x="${n(x + w - badgeW - 8)}" y="${n(y + h - 24)}" width="${badgeW}" height="18" rx="9" fill="${escapeXml(palette.badgeFill)}" stroke="${escapeXml(palette.border)}" stroke-width="1"/>`,
      `<text x="${n(x + w - badgeW / 2 - 8)}" y="${n(y + h - 11)}" fill="${escapeXml(palette.text)}" font-family="Inter, sans-serif" font-size="10" font-weight="700" text-anchor="middle">+${el.votes.length}</text>`
    );
  }
  parts.push('</g>');
  return parts.join('');
}

function renderEntityCardSvg(el: IBoardEntityCardElement): string {
  const headerColor = el.headerColor ?? (el.cardKind === 'uml' ? '#7C3AED' : '#1D4ED8');
  const headerH = el.stereotype ? 44 : 34;
  const parts: string[] = [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="entityCard" filter="url(#board-sticky-shadow)">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="8" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1.5"/>`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(headerH)}" rx="8" fill="${escapeXml(headerColor)}"/>`,
  ];

  if (el.stereotype) {
    parts.push(
      `<text x="${n(el.x + el.width / 2)}" y="${n(el.y + 15)}" fill="#E2E8F0" font-family="Inter, monospace" font-size="10" text-anchor="middle">&lt;&lt;${escapeXml(el.stereotype)}&gt;&gt;</text>`,
      `<text x="${n(el.x + el.width / 2)}" y="${n(el.y + 33)}" fill="#FFFFFF" font-family="Inter, 'PingFang SC', sans-serif" font-size="13" font-weight="700" text-anchor="middle">${escapeXml(el.title)}</text>`
    );
  } else {
    parts.push(
      `<text x="${n(el.x + 12)}" y="${n(el.y + 22)}" fill="#FFFFFF" font-family="Inter, 'PingFang SC', sans-serif" font-size="13" font-weight="700">${escapeXml(el.title)}</text>`
    );
  }

  let rowY = el.y + headerH + 20;
  for (const field of el.fields) {
    if (rowY > el.y + el.height - 8) break;
    const badge = field.pk ? '[PK] ' : field.fk ? '[FK] ' : field.visibility ? `${field.visibility} ` : '';
    const badgeColor = field.pk ? '#B45309' : field.fk ? '#1D4ED8' : '#334155';
    parts.push(
      `<text x="${n(el.x + 12)}" y="${n(rowY)}" fill="${badgeColor}" font-family="Inter, monospace" font-size="11" font-weight="${field.pk ? '700' : '500'}">${escapeXml(badge + field.name)}</text>`,
      `<text x="${n(el.x + el.width - 12)}" y="${n(rowY)}" fill="#64748B" font-family="Inter, monospace" font-size="11" text-anchor="end">${escapeXml(field.type)}</text>`
    );
    rowY += 22;
  }

  if (el.methods && el.methods.length > 0 && rowY < el.y + el.height - 12) {
    parts.push(
      `<line x1="${n(el.x)}" y1="${n(rowY - 12)}" x2="${n(el.x + el.width)}" y2="${n(rowY - 12)}" stroke="#E2E8F0" stroke-width="1"/>`
    );
    for (const method of el.methods) {
      if (rowY > el.y + el.height - 6) break;
      parts.push(
        `<text x="${n(el.x + 12)}" y="${n(rowY)}" fill="#334155" font-family="Inter, monospace" font-size="11">${escapeXml(method)}</text>`
      );
      rowY += 20;
    }
  }

  parts.push('</g>');
  return parts.join('');
}

function renderMindmapBranchSvg(
  child: IBoardMindmapElement,
  parent: IBoardMindmapElement
): string {
  const isLeft = child.x + child.width / 2 < parent.x + parent.width / 2;
  const sx = isLeft ? parent.x : parent.x + parent.width;
  const sy = parent.y + parent.height / 2;
  const ex = isLeft ? child.x + child.width : child.x;
  const ey = child.y + child.height / 2;
  const mx = (sx + ex) / 2;
  const stroke = child.branchColor || parent.branchColor || '#2563EB';
  return `<path d="M ${n(sx)} ${n(sy)} C ${n(mx)} ${n(sy)}, ${n(mx)} ${n(ey)}, ${n(ex)} ${n(ey)}" fill="none" stroke="${escapeXml(stroke)}" stroke-width="2.4" stroke-linecap="round"/>`;
}

function renderMindmapNodeSvg(el: IBoardMindmapElement): string {
  const isRoot = !el.parentId;
  const fill = el.fill ?? (isRoot ? '#2563EB' : '#FFFFFF');
  const stroke = el.branchColor ?? '#2563EB';
  const textColor = el.textColor ?? (isRoot ? '#FFFFFF' : '#0F172A');
  return [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="mindmap">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="${isRoot ? '14' : '10'}" fill="${escapeXml(fill)}" stroke="${escapeXml(stroke)}" stroke-width="${isRoot ? '2.5' : '1.8'}"/>`,
    renderMultilineSvgText(el.text, el.x + el.width / 2, el.y + el.height / 2, isRoot ? 14 : 12, textColor, isRoot ? 700 : 600),
    '</g>',
  ].join('');
}

function renderTableSvg(el: IBoardTableElement): string {
  const cols = Math.max(1, el.headers.length);
  const totalRows = 1 + el.rows.length;
  const titleH = el.title ? 28 : 0;
  const gridH = Math.max(40, el.height - titleH);
  const rowH = gridH / totalRows;
  const colW = el.width / cols;
  const border = el.borderColor ?? '#CBD5E1';

  const parts: string[] = [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="table">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="8" fill="#FFFFFF" stroke="${escapeXml(border)}" stroke-width="1.5"/>`,
  ];

  if (el.title) {
    parts.push(
      `<text x="${n(el.x + 12)}" y="${n(el.y + 19)}" fill="#0F172A" font-family="Inter, 'PingFang SC', sans-serif" font-size="12" font-weight="700">${escapeXml(el.title)}</text>`
    );
  }

  const gridTop = el.y + titleH;
  parts.push(
    `<rect x="${n(el.x)}" y="${n(gridTop)}" width="${n(el.width)}" height="${n(rowH)}" fill="${escapeXml(el.headerFill ?? '#EFF6FF')}" stroke="${escapeXml(border)}" stroke-width="1"/>`
  );

  el.headers.forEach((hdr, cIdx) => {
    const cx = el.x + cIdx * colW;
    parts.push(
      `<text x="${n(cx + 10)}" y="${n(gridTop + rowH / 2 + 4)}" fill="#1E293B" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="700">${escapeXml(hdr)}</text>`
    );
    if (cIdx > 0) {
      parts.push(
        `<line x1="${n(cx)}" y1="${n(gridTop)}" x2="${n(cx)}" y2="${n(el.y + el.height)}" stroke="${escapeXml(border)}" stroke-width="1"/>`
      );
    }
  });

  el.rows.forEach((row, rIdx) => {
    const ry = gridTop + (rIdx + 1) * rowH;
    parts.push(
      `<line x1="${n(el.x)}" y1="${n(ry)}" x2="${n(el.x + el.width)}" y2="${n(ry)}" stroke="${escapeXml(border)}" stroke-width="1"/>`
    );
    for (let cIdx = 0; cIdx < cols; cIdx += 1) {
      const cell = row[cIdx] ?? '';
      parts.push(
        `<text x="${n(el.x + cIdx * colW + 10)}" y="${n(ry + rowH / 2 + 4)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="11">${escapeXml(cell)}</text>`
      );
    }
  });

  parts.push('</g>');
  return parts.join('');
}

const CHART_COLOR_PALETTE = [
  '#2563EB',
  '#7C3AED',
  '#10B981',
  '#F59E0B',
  '#EC4899',
  '#0891B2',
  '#EA580C',
];

export function renderBoardChartPlotSvg(
  el: IBoardChartElement,
  plotX: number,
  plotY: number,
  plotW: number,
  plotH: number
): string {
  const parts: string[] = [];
  const allValues = el.series.flatMap((s) => s.values);
  const maxVal = Math.max(1, ...allValues.map((v) => Math.abs(v)));
  const cats = el.categories.length > 0 ? el.categories : ['C1', 'C2', 'C3', 'C4'];

  if (el.chartType === 'pie' || el.chartType === 'doughnut') {
    const values = el.series[0]?.values?.length ? el.series[0].values : [40, 30, 30];
    const total = Math.max(1, values.reduce((a, b) => a + Math.max(0, b), 0));
    const cx = plotX + plotW / 2;
    const cy = plotY + plotH / 2 + 2;
    const r = Math.min(plotW, plotH) * 0.44;
    const innerR = el.chartType === 'doughnut' ? r * 0.54 : 0;
    let angle = -Math.PI / 2;

    values.forEach((rawV, idx) => {
      const v = Math.max(0, rawV);
      const slice = (v / total) * Math.PI * 2;
      const x1 = cx + r * Math.cos(angle);
      const y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(angle + slice);
      const y2 = cy + r * Math.sin(angle + slice);
      const largeArc = slice > Math.PI ? 1 : 0;
      const color = CHART_COLOR_PALETTE[idx % CHART_COLOR_PALETTE.length];

      if (innerR > 0) {
        const ix1 = cx + innerR * Math.cos(angle + slice);
        const iy1 = cy + innerR * Math.sin(angle + slice);
        const ix2 = cx + innerR * Math.cos(angle);
        const iy2 = cy + innerR * Math.sin(angle);
        parts.push(
          `<path class="chart-doughnut-arc" d="M ${n(x1)} ${n(y1)} A ${n(r)} ${n(r)} 0 ${largeArc} 1 ${n(x2)} ${n(y2)} L ${n(ix1)} ${n(iy1)} A ${n(innerR)} ${n(innerR)} 0 ${largeArc} 0 ${n(ix2)} ${n(iy2)} Z" fill="${color}" stroke="#FFFFFF" stroke-width="1.5"/>`
        );
      } else {
        parts.push(
          `<path class="chart-pie-slice" d="M ${n(cx)} ${n(cy)} L ${n(x1)} ${n(y1)} A ${n(r)} ${n(r)} 0 ${largeArc} 1 ${n(x2)} ${n(y2)} Z" fill="${color}" stroke="#FFFFFF" stroke-width="1.5"/>`
        );
      }
      angle += slice;
    });

    if (innerR > 0) {
      parts.push(
        `<text x="${n(cx)}" y="${n(cy + 4)}" fill="#0F172A" font-family="Inter, sans-serif" font-size="11" font-weight="700" text-anchor="middle">${n(total)}</text>`
      );
    }
  } else if (el.chartType === 'radar') {
    const cx = plotX + plotW / 2;
    const cy = plotY + plotH / 2 + 2;
    const r = Math.min(plotW, plotH) * 0.43;
    const count = Math.max(3, cats.length);
    const ringPts: string[] = [];
    for (let i = 0; i < count; i += 1) {
      const a = -Math.PI / 2 + (i * Math.PI * 2) / count;
      ringPts.push(`${n(cx + r * Math.cos(a))},${n(cy + r * Math.sin(a))}`);
    }
    parts.push(`<polygon points="${ringPts.join(' ')}" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1"/>`);
    el.series.forEach((s, sIdx) => {
      const pts = Array.from({ length: count }, (_, i) => {
        const ratio = Math.max(0, s.values[i] ?? 0) / maxVal;
        const a = -Math.PI / 2 + (i * Math.PI * 2) / count;
        return `${n(cx + r * ratio * Math.cos(a))},${n(cy + r * ratio * Math.sin(a))}`;
      });
      const color = s.color ?? CHART_COLOR_PALETTE[sIdx % CHART_COLOR_PALETTE.length];
      parts.push(
        `<polygon points="${pts.join(' ')}" fill="${escapeXml(color)}" fill-opacity="0.22" stroke="${escapeXml(color)}" stroke-width="2"/>`
      );
    });
  } else if (el.chartType === 'line' || el.chartType === 'area') {
    parts.push(
      `<line x1="${n(plotX)}" y1="${n(plotY + plotH)}" x2="${n(plotX + plotW)}" y2="${n(plotY + plotH)}" stroke="#CBD5E1" stroke-width="1"/>`
    );
    const catCount = Math.max(1, cats.length);
    el.series.forEach((s, sIdx) => {
      const color = s.color ?? CHART_COLOR_PALETTE[sIdx % CHART_COLOR_PALETTE.length];
      const coords = cats.map((_, cIdx) => {
        const px = plotX + (catCount === 1 ? plotW / 2 : (cIdx * plotW) / (catCount - 1));
        const py = plotY + plotH - (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotH;
        return { x: px, y: py };
      });
      const pts = coords.map((p) => `${n(p.x)},${n(p.y)}`);
      if (el.chartType === 'area' && coords.length >= 2) {
        const areaPts = [
          `${n(coords[0].x)},${n(plotY + plotH)}`,
          ...pts,
          `${n(coords[coords.length - 1].x)},${n(plotY + plotH)}`,
        ];
        parts.push(
          `<polygon class="chart-area-fill" points="${areaPts.join(' ')}" fill="${escapeXml(color)}" fill-opacity="0.2"/>`
        );
      }
      parts.push(`<polyline points="${pts.join(' ')}" fill="none" stroke="${escapeXml(color)}" stroke-width="2.2"/>`);
      coords.forEach((p) => {
        parts.push(`<circle cx="${n(p.x)}" cy="${n(p.y)}" r="2.8" fill="#FFFFFF" stroke="${escapeXml(color)}" stroke-width="1.8"/>`);
      });
    });
  } else if (el.chartType === 'scatter' || el.chartType === 'bubble') {
    parts.push(
      `<line x1="${n(plotX)}" y1="${n(plotY + plotH)}" x2="${n(plotX + plotW)}" y2="${n(plotY + plotH)}" stroke="#CBD5E1" stroke-width="1"/>`,
      `<line x1="${n(plotX)}" y1="${n(plotY)}" x2="${n(plotX)}" y2="${n(plotY + plotH)}" stroke="#CBD5E1" stroke-width="1"/>`
    );
    const catCount = Math.max(1, cats.length);
    el.series.forEach((s, sIdx) => {
      const color = s.color ?? CHART_COLOR_PALETTE[sIdx % CHART_COLOR_PALETTE.length];
      s.values.forEach((val, vIdx) => {
        const px = plotX + ((vIdx + 0.5) / Math.max(catCount, s.values.length)) * plotW;
        const py = plotY + plotH - (Math.max(0, val) / maxVal) * plotH;
        const radius =
          el.chartType === 'bubble' ? 4 + (Math.abs(val) / maxVal) * 8 : 4.2;
        parts.push(
          `<circle class="chart-scatter-pt" cx="${n(px)}" cy="${n(py)}" r="${n(radius)}" fill="${escapeXml(color)}" fill-opacity="0.72" stroke="${escapeXml(color)}" stroke-width="1.4"/>`
        );
      });
    });
  } else if (el.chartType === 'funnel') {
    const values = el.series[0]?.values?.length ? el.series[0].values : [100, 75, 50, 28];
    const topMax = Math.max(1, ...values);
    const stageCount = Math.max(1, values.length);
    const stageH = plotH / stageCount;
    const midX = plotX + plotW / 2;

    values.forEach((val, idx) => {
      const nextVal = values[idx + 1] ?? val * 0.68;
      const wTop = Math.max(24, (Math.max(0, val) / topMax) * plotW * 0.9);
      const wBot = Math.max(18, (Math.max(0, nextVal) / topMax) * plotW * 0.9);
      const y1 = plotY + idx * stageH;
      const y2 = y1 + stageH - 2;
      const color = CHART_COLOR_PALETTE[idx % CHART_COLOR_PALETTE.length];
      const poly = `${n(midX - wTop / 2)},${n(y1)} ${n(midX + wTop / 2)},${n(y1)} ${n(midX + wBot / 2)},${n(y2)} ${n(midX - wBot / 2)},${n(y2)}`;
      const label = cats[idx] ? `${cats[idx]}: ${val}` : String(val);
      parts.push(
        `<polygon class="chart-funnel-stage" points="${poly}" fill="${color}" fill-opacity="0.88" stroke="#FFFFFF" stroke-width="1"/>`,
        `<text x="${n(midX)}" y="${n((y1 + y2) / 2 + 3.5)}" fill="#FFFFFF" font-family="Inter, sans-serif" font-size="9.5" font-weight="600" text-anchor="middle">${escapeXml(label)}</text>`
      );
    });
  } else if (el.chartType === 'waterfall') {
    const rawVals = el.series[0]?.values?.length ? el.series[0].values : [40, 25, -18, 32];
    let running = 0;
    const steps = rawVals.map((delta) => {
      const start = running;
      running += delta;
      return { start, end: running, delta };
    });
    const minPeak = Math.min(0, ...steps.flatMap((s) => [s.start, s.end]));
    const maxPeak = Math.max(1, ...steps.flatMap((s) => [s.start, s.end]));
    const span = Math.max(1, maxPeak - minPeak);
    const mapY = (v: number) => plotY + plotH - ((v - minPeak) / span) * plotH;
    const stepW = plotW / Math.max(1, steps.length);

    parts.push(
      `<line x1="${n(plotX)}" y1="${n(mapY(0))}" x2="${n(plotX + plotW)}" y2="${n(mapY(0))}" stroke="#CBD5E1" stroke-width="1"/>`
    );

    steps.forEach((st, idx) => {
      const bx = plotX + idx * stepW + stepW * 0.18;
      const bw = Math.max(8, stepW * 0.64);
      const yTop = mapY(Math.max(st.start, st.end));
      const yBot = mapY(Math.min(st.start, st.end));
      const color = st.delta >= 0 ? '#10B981' : '#EF4444';
      parts.push(
        `<rect class="chart-waterfall-step" x="${n(bx)}" y="${n(yTop)}" width="${n(bw)}" height="${n(Math.max(3, yBot - yTop))}" rx="2" fill="${color}"/>`
      );
      if (idx < steps.length - 1) {
        const nextBx = plotX + (idx + 1) * stepW + stepW * 0.18;
        parts.push(
          `<line x1="${n(bx + bw)}" y1="${n(mapY(st.end))}" x2="${n(nextBx)}" y2="${n(mapY(st.end))}" stroke="#94A3B8" stroke-width="1" stroke-dasharray="3 2"/>`
        );
      }
    });
  } else if (el.chartType === 'treemap') {
    const vals = (el.series[0]?.values?.length ? el.series[0].values : [45, 30, 15, 10]).map((v) =>
      Math.max(1, v)
    );
    const sum = vals.reduce((a, b) => a + b, 0);
    let remX = plotX;
    let remY = plotY;
    let remW = plotW;
    let remH = plotH;
    let remSum = sum;

    vals.forEach((v, idx) => {
      const ratio = remSum > 0 ? v / remSum : 1;
      const splitHoriz = remW >= remH;
      const tw = splitHoriz ? remW * ratio : remW;
      const th = splitHoriz ? remH : remH * ratio;
      const color = CHART_COLOR_PALETTE[idx % CHART_COLOR_PALETTE.length];
      const label = cats[idx] ?? `T${idx + 1}`;

      parts.push(
        `<rect class="chart-treemap-tile" x="${n(remX)}" y="${n(remY)}" width="${n(Math.max(4, tw - 2))}" height="${n(Math.max(4, th - 2))}" rx="4" fill="${color}" fill-opacity="0.86"/>`
      );
      if (tw > 28 && th > 18) {
        parts.push(
          `<text x="${n(remX + 6)}" y="${n(remY + 14)}" fill="#FFFFFF" font-family="Inter, sans-serif" font-size="9.5" font-weight="600">${escapeXml(label)}</text>`
        );
      }
      if (splitHoriz) {
        remX += tw;
        remW = Math.max(0, remW - tw);
      } else {
        remY += th;
        remH = Math.max(0, remH - th);
      }
      remSum -= v;
    });
  } else if (el.chartType === 'gauge') {
    const rawVal = el.series[0]?.values[0] ?? 76;
    const pct = Math.max(0, Math.min(100, maxVal > 100 ? (rawVal / maxVal) * 100 : rawVal));
    const cx = plotX + plotW / 2;
    const cy = plotY + plotH * 0.78;
    const r = Math.min(plotW * 0.44, plotH * 0.68);
    const startAngle = Math.PI;
    const endAngle = Math.PI + (pct / 100) * Math.PI;
    const sx = cx + r * Math.cos(startAngle);
    const sy = cy + r * Math.sin(startAngle);
    const tx = cx + r;
    const ty = cy;
    const vx = cx + r * Math.cos(endAngle);
    const vy = cy + r * Math.sin(endAngle);
    const needleX = cx + r * 0.76 * Math.cos(endAngle);
    const needleY = cy + r * 0.76 * Math.sin(endAngle);

    parts.push(
      `<path class="chart-gauge-track" d="M ${n(sx)} ${n(sy)} A ${n(r)} ${n(r)} 0 0 1 ${n(tx)} ${n(ty)}" fill="none" stroke="#E2E8F0" stroke-width="10" stroke-linecap="round"/>`,
      `<path class="chart-gauge-value" d="M ${n(sx)} ${n(sy)} A ${n(r)} ${n(r)} 0 0 1 ${n(vx)} ${n(vy)}" fill="none" stroke="#2563EB" stroke-width="10" stroke-linecap="round"/>`,
      `<line x1="${n(cx)}" y1="${n(cy)}" x2="${n(needleX)}" y2="${n(needleY)}" stroke="#0F172A" stroke-width="2.2" stroke-linecap="round"/>`,
      `<circle cx="${n(cx)}" cy="${n(cy)}" r="4" fill="#0F172A"/>`,
      `<text x="${n(cx)}" y="${n(cy + 16)}" fill="#0F172A" font-family="Inter, sans-serif" font-size="11" font-weight="700" text-anchor="middle">${n(pct)}%</text>`
    );
  } else if (el.chartType === 'heatmap') {
    const rows = el.series.length > 0 ? el.series : [{ name: 'R1', values: [20, 60, 90, 40] }];
    const numRows = rows.length;
    const numCols = Math.max(1, cats.length);
    const cellW = plotW / numCols;
    const cellH = plotH / numRows;

    rows.forEach((row, rIdx) => {
      for (let cIdx = 0; cIdx < numCols; cIdx += 1) {
        const val = Math.max(0, row.values[cIdx] ?? 0);
        const alpha = Number((0.15 + (val / maxVal) * 0.82).toFixed(2));
        parts.push(
          `<rect class="chart-heatmap-cell" x="${n(plotX + cIdx * cellW + 1)}" y="${n(plotY + rIdx * cellH + 1)}" width="${n(Math.max(4, cellW - 2))}" height="${n(Math.max(4, cellH - 2))}" rx="3" fill="#2563EB" fill-opacity="${alpha}"/>`
        );
      }
    });
  } else if (el.chartType === 'sankey') {
    const values = (el.series[0]?.values?.length ? el.series[0].values : [45, 30, 25]).map((v) =>
      Math.max(2, v)
    );
    const total = values.reduce((a, b) => a + b, 0);
    const leftX = plotX + 6;
    const rightX = plotX + plotW - 16;
    const nodeW = 10;
    let cursorLeftY = plotY + 4;
    let cursorRightY = plotY + 6;
    const usableH = Math.max(30, plotH - 12);

    parts.push(
      `<rect x="${n(leftX)}" y="${n(plotY + 4)}" width="${nodeW}" height="${n(usableH)}" rx="3" fill="#1D4ED8"/>`
    );

    values.forEach((v, idx) => {
      const bandH = Math.max(6, (v / total) * (usableH - (values.length - 1) * 4));
      const sy = cursorLeftY + bandH / 2;
      const ey = cursorRightY + bandH / 2;
      const mx = (leftX + rightX) / 2;
      const color = CHART_COLOR_PALETTE[idx % CHART_COLOR_PALETTE.length];

      parts.push(
        `<path class="chart-sankey-link" d="M ${n(leftX + nodeW)} ${n(sy)} C ${n(mx)} ${n(sy)}, ${n(mx)} ${n(ey)}, ${n(rightX)} ${n(ey)}" fill="none" stroke="${color}" stroke-opacity="0.45" stroke-width="${n(bandH)}"/>`,
        `<rect x="${n(rightX)}" y="${n(cursorRightY)}" width="${nodeW}" height="${n(bandH)}" rx="2" fill="${color}"/>`
      );
      cursorLeftY += bandH;
      cursorRightY += bandH + 4;
    });
  } else if (el.chartType === 'stackedBar') {
    parts.push(
      `<line x1="${n(plotX)}" y1="${n(plotY + plotH)}" x2="${n(plotX + plotW)}" y2="${n(plotY + plotH)}" stroke="#CBD5E1" stroke-width="1"/>`
    );
    const catCount = Math.max(1, cats.length);
    const stackedTotals = cats.map((_, cIdx) =>
      el.series.reduce((sum, s) => sum + Math.max(0, s.values[cIdx] ?? 0), 0)
    );
    const stackedMax = Math.max(1, ...stackedTotals);
    const groupW = plotW / catCount;
    const barW = Math.max(8, groupW * 0.52);

    cats.forEach((cat, cIdx) => {
      let currentBottom = plotY + plotH;
      const bx = plotX + cIdx * groupW + (groupW - barW) / 2;
      el.series.forEach((s, sIdx) => {
        const val = Math.max(0, s.values[cIdx] ?? 0);
        const bh = (val / stackedMax) * plotH;
        const color = s.color ?? CHART_COLOR_PALETTE[sIdx % CHART_COLOR_PALETTE.length];
        parts.push(
          `<rect class="chart-stacked-bar" x="${n(bx)}" y="${n(currentBottom - bh)}" width="${n(barW)}" height="${n(Math.max(1, bh))}" fill="${escapeXml(color)}"/>`
        );
        currentBottom -= bh;
      });
      parts.push(
        `<text x="${n(plotX + cIdx * groupW + groupW / 2)}" y="${n(plotY + plotH + 14)}" fill="#64748B" font-family="Inter, sans-serif" font-size="10" text-anchor="middle">${escapeXml(cat)}</text>`
      );
    });
  } else {
    // 'bar' | 'column'
    parts.push(
      `<line x1="${n(plotX)}" y1="${n(plotY + plotH)}" x2="${n(plotX + plotW)}" y2="${n(plotY + plotH)}" stroke="#CBD5E1" stroke-width="1"/>`
    );
    const catCount = Math.max(1, cats.length);
    const groupW = plotW / catCount;
    const seriesCount = Math.max(1, el.series.length);
    const barW = Math.max(6, (groupW * 0.68) / seriesCount);

    cats.forEach((cat, cIdx) => {
      const gx = plotX + cIdx * groupW + groupW * 0.16;
      el.series.forEach((s, sIdx) => {
        const val = Math.max(0, s.values[cIdx] ?? 0);
        const bh = (val / maxVal) * plotH;
        const bx = gx + sIdx * barW;
        const by = plotY + plotH - bh;
        const color = s.color ?? (sIdx === 0 ? '#93C5FD' : '#2563EB');
        parts.push(
          `<rect x="${n(bx)}" y="${n(by)}" width="${n(Math.max(3, barW - 2))}" height="${n(Math.max(2, bh))}" rx="2" fill="${escapeXml(color)}"/>`
        );
      });
      parts.push(
        `<text x="${n(plotX + cIdx * groupW + groupW / 2)}" y="${n(plotY + plotH + 15)}" fill="#64748B" font-family="Inter, sans-serif" font-size="10" text-anchor="middle">${escapeXml(cat)}</text>`
      );
    });
  }

  return parts.join('');
}

function renderChartSvg(el: IBoardChartElement): string {
  const plotX = el.x + 28;
  const plotY = el.y + 36;
  const plotW = Math.max(60, el.width - 44);
  const plotH = Math.max(50, el.height - 60);

  return [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="chart" data-chart-type="${escapeXml(el.chartType)}">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="10" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1.5"/>`,
    `<text x="${n(el.x + 14)}" y="${n(el.y + 22)}" fill="#0F172A" font-family="Inter, 'PingFang SC', sans-serif" font-size="12" font-weight="700">${escapeXml(el.title)}</text>`,
    renderBoardChartPlotSvg(el, plotX, plotY, plotW, plotH),
    '</g>',
  ].join('');
}

function renderLatexElementSvg(el: IBoardLatexElement): string {
  const bg = el.backgroundColor ?? '#FFFFFF';
  const border = el.borderColor ?? '#CBD5E1';
  const measured = measureAndRenderBoardLatex(el.latex, {
    displayMode: el.displayMode ?? true,
    fontSize: el.fontSize ?? 18,
    color: el.color ?? '#0F172A',
    padding: 8,
  });

  const availW = Math.max(20, el.width - 12);
  const availH = Math.max(16, el.height - 12);
  const scale = Math.min(1.4, availW / Math.max(1, measured.width), availH / Math.max(1, measured.height));
  const tx = el.x + (el.width - measured.width * scale) / 2;
  const ty = el.y + (el.height - measured.height * scale) / 2;

  return [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="latex" filter="url(#board-sticky-shadow)">`,
    `<rect x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" rx="10" fill="${escapeXml(bg)}" stroke="${escapeXml(border)}" stroke-width="1.5"/>`,
    `<g transform="translate(${n(tx)}, ${n(ty)}) scale(${n(scale)})">${measured.innerGroup}</g>`,
    '</g>',
  ].join('');
}

function normalizeSvgMarkerId(marker: BoardConnectorMarker | undefined): string | null {
  if (!marker || marker === 'none') return null;
  switch (marker) {
    case 'filledArrow':
    case 'arrow':
      return 'arrow';
    case 'openArrow':
      return 'openArrow';
    case 'filledTriangle':
      return 'filledTriangle';
    case 'openTriangle':
    case 'triangle':
      return 'triangle';
    case 'openDiamond':
    case 'diamond':
      return 'diamond';
    case 'filledDiamond':
      return 'filledDiamond';
    case 'bar':
    case 'doubleBar':
    case 'crowsFootOne':
      return 'crowsFootOne';
    case 'crowFoot':
    case 'crowsFootMany':
      return 'crowsFootMany';
    default:
      return 'arrow';
  }
}

function markerUrlFor(marker: BoardConnectorMarker | undefined, pos: 'start' | 'end'): string {
  const id = normalizeSvgMarkerId(marker);
  if (!id) return '';
  return ` marker-${pos}="url(#board-marker-${id})"`;
}

function renderConnectorSvg(
  el: IBoardConnectorElement,
  elementsMap: Record<string, IBoardElement>
): string {
  const routed = computeBoardConnectorPath(el, elementsMap);
  const dashAttr = el.dashed ? ' stroke-dasharray="6 4"' : '';
  const startAttr = markerUrlFor(el.startMarker, 'start');
  const endAttr = markerUrlFor(el.endMarker, 'end');

  const parts: string[] = [
    `<g data-element-id="${escapeXml(el.id)}" data-element-type="connector">`,
    `<path d="${routed.svgPath}" fill="none" stroke="${escapeXml(el.stroke)}" stroke-width="${n(el.strokeWidth)}" stroke-linecap="round" stroke-linejoin="round"${dashAttr}${startAttr}${endAttr}/>`,
  ];

  const labels = el.connectorData?.labels;
  if (labels && labels.length > 0) {
    labels.forEach((lbl, idx) => {
      const text = extractConnectorLabelText(lbl.content);
      if (!text) return;
      const ratio =
        typeof lbl.placement?.pathRatio === 'number'
          ? lbl.placement.pathRatio
          : labels.length === 1
            ? 0.5
            : (idx + 1) / (labels.length + 1);
      const pt =
        ratio <= 0.25 && routed.points.length >= 2
          ? {
              x: routed.points[0].x * 0.75 + routed.points[1].x * 0.25,
              y: routed.points[0].y * 0.75 + routed.points[1].y * 0.25,
            }
          : ratio >= 0.75 && routed.points.length >= 2
            ? {
                x:
                  routed.points[routed.points.length - 1].x * 0.75 +
                  routed.points[routed.points.length - 2].x * 0.25,
                y:
                  routed.points[routed.points.length - 1].y * 0.75 +
                  routed.points[routed.points.length - 2].y * 0.25,
              }
            : routed.labelPosition;
      const lw = Math.max(44, text.length * 9 + 16);
      const lh = 22;
      const fillBg = lbl.style?.fill?.color ?? '#FFFFFF';
      parts.push(
        `<rect x="${n(pt.x - lw / 2)}" y="${n(pt.y - lh / 2)}" width="${n(lw)}" height="${n(lh)}" rx="6" fill="${escapeXml(fillBg)}" stroke="#CBD5E1" stroke-width="1"/>`,
        `<text x="${n(pt.x)}" y="${n(pt.y + 4)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="600" text-anchor="middle">${escapeXml(text)}</text>`
      );
    });
  } else if (el.label) {
    const lw = Math.max(44, el.label.length * 11 + 16);
    const lh = 22;
    const lx = routed.labelPosition.x - lw / 2;
    const ly = routed.labelPosition.y - lh / 2;
    parts.push(
      `<rect x="${n(lx)}" y="${n(ly)}" width="${n(lw)}" height="${n(lh)}" rx="6" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1"/>`,
      `<text x="${n(routed.labelPosition.x)}" y="${n(routed.labelPosition.y + 4)}" fill="#334155" font-family="Inter, 'PingFang SC', sans-serif" font-size="11" font-weight="600" text-anchor="middle">${escapeXml(el.label)}</text>`
    );
  }

  parts.push('</g>');
  return parts.join('');
}

function renderInkSvg(el: IBoardInkElement): string {
  const bezierPath =
    el.pathData ||
    (el.penModel && el.penModel.anchors.length > 0
      ? buildPenSvgPath(el.penModel, { x: 0, y: 0 })
      : '');
  if (bezierPath) {
    return `<path data-element-id="${escapeXml(el.id)}" d="${escapeXml(bezierPath)}" fill="none" stroke="${escapeXml(el.stroke)}" stroke-width="${n(el.strokeWidth)}" stroke-linecap="round" stroke-linejoin="round" opacity="${n(el.opacity)}"/>`;
  }
  if (el.points.length === 0) return '';
  const d =
    el.points.length === 1
      ? `M ${n(el.points[0].x)} ${n(el.points[0].y)} L ${n(el.points[0].x + 0.5)} ${n(el.points[0].y + 0.5)}`
      : el.points.map((p, i) => `${i === 0 ? 'M' : 'L'} ${n(p.x)} ${n(p.y)}`).join(' ');
  return `<path data-element-id="${escapeXml(el.id)}" d="${d}" fill="none" stroke="${escapeXml(el.stroke)}" stroke-width="${n(el.strokeWidth)}" stroke-linecap="round" stroke-linejoin="round" opacity="${n(el.opacity)}"/>`;
}

/**
 * Exports the entire board or a specific `frameId` to a standalone, crisp vector `.svg` document.
 */
export function exportBoardToSvg(
  snapshot: IBoardUnitData,
  options?: IExportBoardSvgOptions
): string {
  const filterIdSet =
    options?.elementIds && options.elementIds.length > 0
      ? new Set<string>(options.elementIds)
      : null;

  const effectiveSnapshot: IBoardUnitData = filterIdSet
    ? {
        ...snapshot,
        elements: Object.fromEntries(
          Object.entries(snapshot.elements).filter(([id]) => filterIdSet.has(id))
        ),
        elementOrder: snapshot.elementOrder.filter((id) => filterIdSet.has(id)),
        frameOrder: snapshot.frameOrder.filter((id) => filterIdSet.has(id)),
      }
    : snapshot;

  const padding = options?.frameId ? (options.padding ?? 0) : (options?.padding ?? 40);
  const bounds = computeBoardBounds(effectiveSnapshot, options?.frameId, padding);
  const includeBg = options?.includeBackground ?? true;
  const includeGrid = options?.includeGrid ?? effectiveSnapshot.gridStyle !== 'none';

  const orderedIds = effectiveSnapshot.elementOrder.length
    ? effectiveSnapshot.elementOrder
    : Object.keys(effectiveSnapshot.elements);

  const visibleElements: IBoardElement[] = [];
  const seen = new Set<string>();
  for (const id of orderedIds) {
    const el = effectiveSnapshot.elements[id];
    if (!el || el.hidden || seen.has(id)) continue;
    seen.add(id);
    if (!options?.revealConcealedFrames && isElementConcealedByFrame(el, effectiveSnapshot)) {
      continue;
    }
    if (options?.frameId) {
      const frame = effectiveSnapshot.elements[options.frameId];
      if (frame && frame.type === 'frame' && el.id !== frame.id) {
        const insideByRef = el.frameId === frame.id;
        const cx = el.x + el.width / 2;
        const cy = el.y + el.height / 2;
        const insideByGeo =
          cx >= frame.x &&
          cx <= frame.x + frame.width &&
          cy >= frame.y &&
          cy <= frame.y + frame.height;
        if (!insideByRef && !insideByGeo) continue;
      }
    }
    visibleElements.push(el);
  }

  const frames = visibleElements.filter((e): e is IBoardFrameElement => e.type === 'frame');
  const containers = visibleElements.filter(
    (e): e is IBoardContainerElement => e.type === 'container'
  );
  const swimlanes = visibleElements.filter((e): e is IBoardSwimlaneElement => e.type === 'swimlane');
  const mindmaps = visibleElements.filter(
    (e): e is IBoardMindmapElement =>
      e.type === 'mindmap' && !isMindmapNodeCollapsedHidden(e, snapshot.elements)
  );
  const regularNodes = visibleElements.filter(
    (e) =>
      e.type !== 'frame' &&
      e.type !== 'container' &&
      e.type !== 'swimlane' &&
      e.type !== 'connector' &&
      e.type !== 'mindmap' &&
      e.type !== 'ink'
  );
  const connectors = visibleElements.filter((e): e is IBoardConnectorElement => e.type === 'connector');
  const inks = visibleElements.filter((e): e is IBoardInkElement => e.type === 'ink');

  const defs = [
    '<defs>',
    '<filter id="board-sticky-shadow" x="-8%" y="-8%" width="118%" height="122%">',
    '<feDropShadow dx="0" dy="3" stdDeviation="4" flood-color="#0F172A" flood-opacity="0.09"/>',
    '</filter>',
    snapshot.gridStyle === 'lines'
      ? '<pattern id="board-grid-pattern" width="24" height="24" patternUnits="userSpaceOnUse"><path d="M 24 0 L 0 0 0 24" fill="none" stroke="#E2E8F0" stroke-width="1"/></pattern>'
      : '<pattern id="board-grid-pattern" width="24" height="24" patternUnits="userSpaceOnUse"><circle cx="2" cy="2" r="1.2" fill="#CBD5E1"/></pattern>',
    '<marker id="board-marker-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M 0 1.5 L 9 5 L 0 8.5 z" fill="context-stroke"/></marker>',
    '<marker id="board-marker-openArrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M 1 1.5 L 9 5 L 1 8.5" fill="none" stroke="context-stroke" stroke-width="1.6"/></marker>',
    '<marker id="board-marker-filledTriangle" viewBox="0 0 12 12" refX="11" refY="6" markerWidth="9" markerHeight="9" orient="auto-start-reverse"><path d="M 1 1.5 L 11 6 L 1 10.5 z" fill="context-stroke"/></marker>',
    '<marker id="board-marker-triangle" viewBox="0 0 12 12" refX="11" refY="6" markerWidth="9" markerHeight="9" orient="auto-start-reverse"><path d="M 1 1.5 L 11 6 L 1 10.5 z" fill="#FFFFFF" stroke="context-stroke" stroke-width="1.5"/></marker>',
    '<marker id="board-marker-diamond" viewBox="0 0 14 10" refX="13" refY="5" markerWidth="10" markerHeight="8" orient="auto-start-reverse"><path d="M 1 5 L 7 1 L 13 5 L 7 9 z" fill="#FFFFFF" stroke="context-stroke" stroke-width="1.5"/></marker>',
    '<marker id="board-marker-filledDiamond" viewBox="0 0 14 10" refX="13" refY="5" markerWidth="10" markerHeight="8" orient="auto-start-reverse"><path d="M 1 5 L 7 1 L 13 5 L 7 9 z" fill="context-stroke"/></marker>',
    '<marker id="board-marker-crowsFootOne" viewBox="0 0 12 12" refX="10" refY="6" markerWidth="9" markerHeight="9" orient="auto-start-reverse"><path d="M 6 1 L 6 11 M 10 1 L 10 11" fill="none" stroke="context-stroke" stroke-width="1.6"/></marker>',
    '<marker id="board-marker-crowsFootMany" viewBox="0 0 14 12" refX="12" refY="6" markerWidth="10" markerHeight="9" orient="auto-start-reverse"><path d="M 2 6 L 12 1 M 2 6 L 12 6 M 2 6 L 12 11 M 2 1 L 2 11" fill="none" stroke="context-stroke" stroke-width="1.5"/></marker>',
    '</defs>',
  ].join('');

  const svgParts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="${n(bounds.width)}" height="${n(bounds.height)}" viewBox="${n(bounds.x)} ${n(bounds.y)} ${n(bounds.width)} ${n(bounds.height)}">`,
    defs,
  ];

  if (includeBg) {
    const bgColor = options?.backgroundColorOverride ?? snapshot.backgroundColor ?? '#F8FAFC';
    svgParts.push(
      `<rect x="${n(bounds.x)}" y="${n(bounds.y)}" width="${n(bounds.width)}" height="${n(bounds.height)}" fill="${escapeXml(bgColor)}"/>`
    );
  }
  if (includeGrid && snapshot.gridStyle !== 'none') {
    svgParts.push(
      `<rect x="${n(bounds.x)}" y="${n(bounds.y)}" width="${n(bounds.width)}" height="${n(bounds.height)}" fill="url(#board-grid-pattern)"/>`
    );
  }

  for (const frame of frames) {
    svgParts.push(renderFrameSvg(frame));
  }
  for (const container of containers) {
    svgParts.push(renderContainerSvg(container));
  }
  for (const swimlane of swimlanes) {
    svgParts.push(renderSwimlaneSvg(swimlane));
  }

  // Mindmap bezier branches behind mindmap nodes
  for (const mm of mindmaps) {
    if (mm.parentId) {
      const parent = snapshot.elements[mm.parentId];
      if (parent && parent.type === 'mindmap' && !parent.collapsed) {
        svgParts.push(renderMindmapBranchSvg(mm, parent));
      }
    }
  }

  for (const el of regularNodes) {
    if (el.type === 'shape') {
      svgParts.push(renderShapeSvg(el));
    } else if (el.type === 'sticky') {
      svgParts.push(renderStickySvg(el));
    } else if (el.type === 'entityCard') {
      svgParts.push(renderEntityCardSvg(el));
    } else if (el.type === 'table') {
      svgParts.push(renderTableSvg(el));
    } else if (el.type === 'chart') {
      svgParts.push(renderChartSvg(el));
    } else if (el.type === 'text') {
      const anchor = el.align === 'center' ? 'middle' : el.align === 'right' ? 'end' : 'start';
      const tx =
        el.align === 'center'
          ? el.x + el.width / 2
          : el.align === 'right'
            ? el.x + el.width
            : el.x;
      svgParts.push(
        `<g data-element-id="${escapeXml(el.id)}">${renderMultilineSvgText(el.text, tx, el.y + el.height / 2, el.fontSize, el.color, el.fontWeight, anchor)}</g>`
      );
    } else if (el.type === 'latex') {
      svgParts.push(renderLatexElementSvg(el));
    } else if (el.type === 'image') {
      const resolvedHref = resolveBoardResourceDataUri(el.src);
      svgParts.push(
        `<g data-element-id="${escapeXml(el.id)}" data-element-type="image"><image href="${escapeXml(resolvedHref)}" x="${n(el.x)}" y="${n(el.y)}" width="${n(el.width)}" height="${n(el.height)}" preserveAspectRatio="${el.fit === 'cover' ? 'xMidYMid slice' : 'xMidYMid meet'}"/></g>`
      );
    }
  }

  for (const mm of mindmaps) {
    svgParts.push(renderMindmapNodeSvg(mm));
  }

  for (const conn of connectors) {
    svgParts.push(renderConnectorSvg(conn, snapshot.elements));
  }

  for (const ink of inks) {
    svgParts.push(renderInkSvg(ink));
  }

  if (options?.includeComments) {
    for (const pin of snapshot.comments) {
      if (!options.revealConcealedFrames) {
        const attached = pin.elementId ? effectiveSnapshot.elements[pin.elementId] : undefined;
        if (attached && isElementConcealedByFrame(attached, effectiveSnapshot)) {
          continue;
        }
        const insideConcealedFrame = frames.some(
          (f) =>
            f.concealed &&
            pin.x >= f.x &&
            pin.x <= f.x + f.width &&
            pin.y >= f.y &&
            pin.y <= f.y + f.height
        );
        if (insideConcealedFrame) {
          continue;
        }
      }
      svgParts.push(
        `<g data-comment-id="${escapeXml(pin.id)}"><circle cx="${n(pin.x)}" cy="${n(pin.y)}" r="11" fill="#F59E0B" stroke="#FFFFFF" stroke-width="2"/><text x="${n(pin.x)}" y="${n(pin.y + 4)}" fill="#FFFFFF" font-family="Inter, sans-serif" font-size="11" font-weight="700" text-anchor="middle">!</text></g>`
      );
    }
  }

  svgParts.push('</svg>');
  return svgParts.join('\n');
}
