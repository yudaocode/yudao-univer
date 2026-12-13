import type { IDocumentData } from '@univerjs/core';
import type {
  IBasicShapeData,
  IChartErrorBars,
  IChartResourceSnapshot,
  IFrozenSlideTableTheme,
  IObjectPermissionPolicy,
  IShapeData,
  IShapeLineStyle,
  ISlideChartDataSource,
  ISlideChartInfo,
  ISlideDrawingTransform,
  ISlideGradientStop,
  ISlideHandoutMasterPage,
  ISlideHeaderFooterData,
  ISlideLayoutPage,
  ISlideMasterPage,
  ISlideNotesMasterPage,
  ISlidePageSize,
  ISlidePlaceholderData,
  ISlidePresentationBackgroundGraphic,
  ISlideResourceEntry,
  ISlideTableCellStyle,
  ISlideTableStyleOptions,
  ISlideThemeData,
  ISmartArtData,
  ISmartArtPresentationShape,
  ISmartArtShapeData,
  PageTypeEnum,
  ShapeTypeEnum,
  SlideCustomData,
  SlideTransitionDirectionEnum,
  SlideTransitionSpeedEnum,
  SlideTransitionTypeEnum,
} from './pro-enums-and-types';

export * from './pro-enums-and-types';

export const UNIVER_SLIDE_SCHEMA = 'univer.slide.v1' as const;
export const UNIVER_SLIDE_SCHEMA_VERSION = 1 as const;

export type SlideSizePreset = '16:9' | '4:3' | 'A4' | 'custom';

export interface ISlideSize {
  preset: SlideSizePreset;
  widthPt: number;
  heightPt: number;
}

export const SLIDE_SIZE_PRESETS: Record<Exclude<SlideSizePreset, 'custom'>, ISlideSize> = {
  '16:9': { preset: '16:9', widthPt: 960, heightPt: 540 },
  '4:3': { preset: '4:3', widthPt: 960, heightPt: 720 },
  A4: { preset: 'A4', widthPt: 841.89, heightPt: 595.28 },
};

export interface ISlideThemeColors {
  primary: string;
  secondary: string;
  accent1: string;
  accent2: string;
  accent3: string;
  accent4: string;
  accent5: string;
  accent6: string;
  background: string;
  text: string;
}

export interface ISlideTheme {
  name: string;
  colors: ISlideThemeColors;
  majorFont: string;
  minorFont: string;
}

export const SLIDE_THEME_PRESETS: ISlideTheme[] = [
  {
    name: '商务深蓝 (Executive Blue)',
    colors: {
      primary: '#1d4ed8',
      secondary: '#0f172a',
      accent1: '#2563eb',
      accent2: '#0ea5e9',
      accent3: '#10b981',
      accent4: '#f59e0b',
      accent5: '#8b5cf6',
      accent6: '#ec4899',
      background: '#ffffff',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '极简石墨 (Modern Slate)',
    colors: {
      primary: '#334155',
      secondary: '#0f172a',
      accent1: '#475569',
      accent2: '#2563eb',
      accent3: '#0d9488',
      accent4: '#ea580c',
      accent5: '#6366f1',
      accent6: '#e11d48',
      background: '#f8fafc',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '翡翠增长 (Emerald Growth)',
    colors: {
      primary: '#047857',
      secondary: '#064e3b',
      accent1: '#10b981',
      accent2: '#0284c7',
      accent3: '#f59e0b',
      accent4: '#6366f1',
      accent5: '#14b8a6',
      accent6: '#f43f5e',
      background: '#ffffff',
      text: '#0f172a',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '琥珀暖金 (Warm Amber)',
    colors: {
      primary: '#b45309',
      secondary: '#451a03',
      accent1: '#d97706',
      accent2: '#2563eb',
      accent3: '#059669',
      accent4: '#dc2626',
      accent5: '#7c3aed',
      accent6: '#0891b2',
      background: '#fffbeb',
      text: '#1c1917',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
  {
    name: '暗夜科技 (Dark Tech)',
    colors: {
      primary: '#38bdf8',
      secondary: '#e2e8f0',
      accent1: '#38bdf8',
      accent2: '#818cf8',
      accent3: '#34d399',
      accent4: '#fbbf24',
      accent5: '#f472b6',
      accent6: '#fb7185',
      background: '#0f172a',
      text: '#f8fafc',
    },
    majorFont: 'PingFang SC, Microsoft YaHei, Helvetica Neue, Arial, sans-serif',
    minorFont: 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif',
  },
];

export type SlideLayoutType =
  | 'title'
  | 'titleAndContent'
  | 'sectionHeader'
  | 'twoColumn'
  | 'comparison'
  | 'blank';

export type SlidePlaceholderRole =
  | 'title'
  | 'subtitle'
  | 'body'
  | 'leftColumn'
  | 'rightColumn'
  | 'leftHeader'
  | 'rightHeader'
  | 'caption';

export interface ISlidePlaceholderSlot {
  id: string;
  role: SlidePlaceholderRole;
  x: number;
  y: number;
  width: number;
  height: number;
  defaultText?: string;
  fontSize?: number;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
}

export interface ISlideBackground {
  type: 'none' | 'solid' | 'gradient' | 'image' | 'pattern';
  color?: string;
  alpha?: number;
  gradientFrom?: string;
  gradientTo?: string;
  gradientAngleDeg?: number;
  angle?: number;
  stops?: ISlideGradientStop[];
  imageSrc?: string;
  source?: string;
  imageOpacity?: number;
  pattern?: string;
  foregroundColor?: string;
  backgroundColor?: string;
}

export interface ISlideMaster {
  id: string;
  name: string;
  background?: ISlideBackground;
  accentBar?: boolean;
  footerText?: string;
  masterElements?: ISlideElement[];
  backgroundGraphics?: ISlidePresentationBackgroundGraphic[];
}

export interface ISlideLayout {
  id: string;
  masterId: string;
  type: SlideLayoutType;
  name: string;
  placeholders: ISlidePlaceholderSlot[];
  background?: ISlideBackground;
  layoutElements?: ISlideElement[];
}

export interface ISlideSection {
  id: string;
  title: string;
  slideIds: string[];
  collapsed?: boolean;
}

export type SlideTransitionType =
  | 'none'
  | 'fade'
  | 'push'
  | 'wipe'
  | 'cut'
  | 'cover'
  | 'uncover'
  | 'reveal'
  | 'split'
  | 'zoom'
  | 'morph';

export type SlideDirection = 'left' | 'right' | 'up' | 'down';

export interface ISlideTransition {
  type: SlideTransitionType | SlideTransitionTypeEnum;
  direction?: SlideDirection | SlideTransitionDirectionEnum;
  durationMs?: number;
  duration?: number;
  advanceAfterMs?: number;
  advanceAfterTime?: number;
  advanceOnClick?: boolean;
  speed?: SlideTransitionSpeedEnum;
}

export type SlideAnimationCategory = 'entrance' | 'emphasis' | 'exit' | 'motionPath';

export type SlideAnimationEffect =
  | 'appear'
  | 'fadeIn'
  | 'flyIn'
  | 'zoomIn'
  | 'wipe'
  | 'pulse'
  | 'fadeOut'
  | 'motionLine'
  | 'motionArc'
  | 'motionLoop'
  | 'motionCustom';

export type SlideAnimationTrigger = 'onClick' | 'withPrevious' | 'afterPrevious';

export interface ISlideAnimation {
  id: string;
  elementId: string;
  category: SlideAnimationCategory;
  effect: SlideAnimationEffect;
  trigger: SlideAnimationTrigger;
  durationMs: number;
  delayMs: number;
  direction?: SlideDirection;
  /** SVG or OOXML motion path string (`M x0 y0 L x1 y1 ...` in normalized `0..1` or `pt` coordinates) */
  motionPathSvg?: string;
  /** Interactive object click trigger: clicking `triggerElementId` triggers this animation on `elementId` */
  triggerElementId?: string;
}

interface IMotionPathSegment {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  length: number;
}

function roundMotionCoord(val: number): number {
  const rounded = Number(val.toFixed(4));
  return Object.is(rounded, -0) ? 0 : rounded;
}

function pushMotionSegment(
  segments: IMotionPathSegment[],
  x1: number,
  y1: number,
  x2: number,
  y2: number
): void {
  const length = Math.hypot(x2 - x1, y2 - y1);
  segments.push({ x1, y1, x2, y2, length });
}

function appendEllipticalArcSegments(
  segments: IMotionPathSegment[],
  x1: number,
  y1: number,
  rawRx: number,
  rawRy: number,
  xAxisRotDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  x2: number,
  y2: number,
  steps = 48
): void {
  let rx = Math.abs(rawRx);
  let ry = Math.abs(rawRy);
  if (rx < 1e-7 || ry < 1e-7 || (Math.abs(x1 - x2) < 1e-9 && Math.abs(y1 - y2) < 1e-9)) {
    pushMotionSegment(segments, x1, y1, x2, y2);
    return;
  }

  const phi = (xAxisRotDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);

  const dx2 = (x1 - x2) / 2;
  const dy2 = (y1 - y2) / 2;
  const x1p = cosPhi * dx2 + sinPhi * dy2;
  const y1p = -sinPhi * dx2 + cosPhi * dy2;

  const rxSq = rx * rx;
  const rySq = ry * ry;
  const x1pSq = x1p * x1p;
  const y1pSq = y1p * y1p;

  const lambda = x1pSq / rxSq + y1pSq / rySq;
  if (lambda > 1) {
    const scale = Math.sqrt(lambda);
    rx *= scale;
    ry *= scale;
  }

  const rxSqAdj = rx * rx;
  const rySqAdj = ry * ry;
  const num = Math.max(0, rxSqAdj * rySqAdj - rxSqAdj * y1pSq - rySqAdj * x1pSq);
  const den = rxSqAdj * y1pSq + rySqAdj * x1pSq;
  const coefSign = Boolean(largeArcFlag) === Boolean(sweepFlag) ? -1 : 1;
  const coef = den > 1e-12 ? coefSign * Math.sqrt(num / den) : 0;

  const cxp = coef * ((rx * y1p) / ry);
  const cyp = coef * (-(ry * x1p) / rx);

  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2;

  const vecAngle = (ux: number, uy: number, vx: number, vy: number): number => {
    const dot = ux * vx + uy * vy;
    const len = Math.hypot(ux, uy) * Math.hypot(vx, vy);
    const cos = len > 1e-12 ? Math.max(-1, Math.min(1, dot / len)) : 1;
    const sign = ux * vy - uy * vx < 0 ? -1 : 1;
    return sign * Math.acos(cos);
  };

  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;

  const theta1 = vecAngle(1, 0, ux, uy);
  let dTheta = vecAngle(ux, uy, vx, vy);
  if (!sweepFlag && dTheta > 0) dTheta -= Math.PI * 2;
  else if (sweepFlag && dTheta < 0) dTheta += Math.PI * 2;

  let prevX = x1;
  let prevY = y1;
  for (let i = 1; i <= steps; i++) {
    const frac = i / steps;
    const angle = theta1 + dTheta * frac;
    const ex = rx * Math.cos(angle);
    const ey = ry * Math.sin(angle);
    const nx = i === steps ? x2 : cosPhi * ex - sinPhi * ey + cx;
    const ny = i === steps ? y2 : sinPhi * ex + cosPhi * ey + cy;
    pushMotionSegment(segments, prevX, prevY, nx, ny);
    prevX = nx;
    prevY = ny;
  }
}

/**
 * Evaluates a point along an SVG or OOXML motion path (`M`, `L`, `H`, `V`, `Q`, `C`, `A`, `Z`, `E`)
 * at normalized `progress ∈ [0, 1]` using arc-length parameterization.
 */
export function evaluateMotionPathPoint(
  pathD: string,
  progress: number
): { dx: number; dy: number } {
  if (!pathD || typeof pathD !== 'string') {
    return { dx: 0, dy: 0 };
  }

  const tokens = pathD.match(
    /[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[MmLlHhVvQqCcAaZzEe]/g
  );
  if (!tokens || tokens.length === 0) {
    return { dx: 0, dy: 0 };
  }

  const isNumberToken = (tok: string | undefined): boolean =>
    tok !== undefined && /^[-+.\d]/.test(tok);

  const segments: IMotionPathSegment[] = [];
  let idx = 0;
  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;
  let hasOrigin = false;
  const curveSteps = 64;

  while (idx < tokens.length) {
    const cmd = tokens[idx];
    if (isNumberToken(cmd)) {
      idx += 1;
      continue;
    }
    idx += 1;

    if (cmd === 'E' || cmd === 'e') {
      continue;
    }

    if (cmd === 'Z' || cmd === 'z') {
      if (hasOrigin && (Math.abs(startX - curX) > 1e-9 || Math.abs(startY - curY) > 1e-9)) {
        pushMotionSegment(segments, curX, curY, startX, startY);
      }
      curX = startX;
      curY = startY;
      continue;
    }

    if (cmd === 'M' || cmd === 'm') {
      const rel = cmd === 'm';
      if (isNumberToken(tokens[idx]) && isNumberToken(tokens[idx + 1])) {
        const rawX = Number(tokens[idx]);
        const rawY = Number(tokens[idx + 1]);
        idx += 2;
        curX = rel && hasOrigin ? curX + rawX : rawX;
        curY = rel && hasOrigin ? curY + rawY : rawY;
        startX = curX;
        startY = curY;
        hasOrigin = true;

        while (isNumberToken(tokens[idx]) && isNumberToken(tokens[idx + 1])) {
          const lx = Number(tokens[idx]);
          const ly = Number(tokens[idx + 1]);
          idx += 2;
          const nx = rel ? curX + lx : lx;
          const ny = rel ? curY + ly : ly;
          pushMotionSegment(segments, curX, curY, nx, ny);
          curX = nx;
          curY = ny;
        }
      }
      continue;
    }

    if (cmd === 'L' || cmd === 'l') {
      const rel = cmd === 'l';
      while (isNumberToken(tokens[idx]) && isNumberToken(tokens[idx + 1])) {
        const lx = Number(tokens[idx]);
        const ly = Number(tokens[idx + 1]);
        idx += 2;
        const nx = rel ? curX + lx : lx;
        const ny = rel ? curY + ly : ly;
        hasOrigin = true;
        pushMotionSegment(segments, curX, curY, nx, ny);
        curX = nx;
        curY = ny;
      }
      continue;
    }

    if (cmd === 'H' || cmd === 'h') {
      const rel = cmd === 'h';
      while (isNumberToken(tokens[idx])) {
        const hx = Number(tokens[idx]);
        idx += 1;
        const nx = rel ? curX + hx : hx;
        hasOrigin = true;
        pushMotionSegment(segments, curX, curY, nx, curY);
        curX = nx;
      }
      continue;
    }

    if (cmd === 'V' || cmd === 'v') {
      const rel = cmd === 'v';
      while (isNumberToken(tokens[idx])) {
        const vy = Number(tokens[idx]);
        idx += 1;
        const ny = rel ? curY + vy : vy;
        hasOrigin = true;
        pushMotionSegment(segments, curX, curY, curX, ny);
        curY = ny;
      }
      continue;
    }

    if (cmd === 'Q' || cmd === 'q') {
      const rel = cmd === 'q';
      while (
        isNumberToken(tokens[idx]) &&
        isNumberToken(tokens[idx + 1]) &&
        isNumberToken(tokens[idx + 2]) &&
        isNumberToken(tokens[idx + 3])
      ) {
        const cx1 = (rel ? curX : 0) + Number(tokens[idx]);
        const cy1 = (rel ? curY : 0) + Number(tokens[idx + 1]);
        const ex = (rel ? curX : 0) + Number(tokens[idx + 2]);
        const ey = (rel ? curY : 0) + Number(tokens[idx + 3]);
        idx += 4;
        hasOrigin = true;
        const x0 = curX;
        const y0 = curY;
        let px = x0;
        let py = y0;
        for (let s = 1; s <= curveSteps; s++) {
          const t = s / curveSteps;
          const mt = 1 - t;
          const nx = s === curveSteps ? ex : mt * mt * x0 + 2 * mt * t * cx1 + t * t * ex;
          const ny = s === curveSteps ? ey : mt * mt * y0 + 2 * mt * t * cy1 + t * t * ey;
          pushMotionSegment(segments, px, py, nx, ny);
          px = nx;
          py = ny;
        }
        curX = ex;
        curY = ey;
      }
      continue;
    }

    if (cmd === 'C' || cmd === 'c') {
      const rel = cmd === 'c';
      while (
        isNumberToken(tokens[idx]) &&
        isNumberToken(tokens[idx + 1]) &&
        isNumberToken(tokens[idx + 2]) &&
        isNumberToken(tokens[idx + 3]) &&
        isNumberToken(tokens[idx + 4]) &&
        isNumberToken(tokens[idx + 5])
      ) {
        const cx1 = (rel ? curX : 0) + Number(tokens[idx]);
        const cy1 = (rel ? curY : 0) + Number(tokens[idx + 1]);
        const cx2 = (rel ? curX : 0) + Number(tokens[idx + 2]);
        const cy2 = (rel ? curY : 0) + Number(tokens[idx + 3]);
        const ex = (rel ? curX : 0) + Number(tokens[idx + 4]);
        const ey = (rel ? curY : 0) + Number(tokens[idx + 5]);
        idx += 6;
        hasOrigin = true;
        const x0 = curX;
        const y0 = curY;
        let px = x0;
        let py = y0;
        for (let s = 1; s <= curveSteps; s++) {
          const t = s / curveSteps;
          const mt = 1 - t;
          const nx =
            s === curveSteps
              ? ex
              : mt * mt * mt * x0 +
                3 * mt * mt * t * cx1 +
                3 * mt * t * t * cx2 +
                t * t * t * ex;
          const ny =
            s === curveSteps
              ? ey
              : mt * mt * mt * y0 +
                3 * mt * mt * t * cy1 +
                3 * mt * t * t * cy2 +
                t * t * t * ey;
          pushMotionSegment(segments, px, py, nx, ny);
          px = nx;
          py = ny;
        }
        curX = ex;
        curY = ey;
      }
      continue;
    }

    if (cmd === 'A' || cmd === 'a') {
      const rel = cmd === 'a';
      while (
        isNumberToken(tokens[idx]) &&
        isNumberToken(tokens[idx + 1]) &&
        isNumberToken(tokens[idx + 2]) &&
        isNumberToken(tokens[idx + 3]) &&
        isNumberToken(tokens[idx + 4]) &&
        isNumberToken(tokens[idx + 5]) &&
        isNumberToken(tokens[idx + 6])
      ) {
        const rx = Number(tokens[idx]);
        const ry = Number(tokens[idx + 1]);
        const rot = Number(tokens[idx + 2]);
        const largeArc = Number(tokens[idx + 3]);
        const sweep = Number(tokens[idx + 4]);
        const ex = (rel ? curX : 0) + Number(tokens[idx + 5]);
        const ey = (rel ? curY : 0) + Number(tokens[idx + 6]);
        idx += 7;
        hasOrigin = true;
        appendEllipticalArcSegments(
          segments,
          curX,
          curY,
          rx,
          ry,
          rot,
          largeArc,
          sweep,
          ex,
          ey,
          curveSteps
        );
        curX = ex;
        curY = ey;
      }
    }
  }

  if (!hasOrigin) {
    return { dx: 0, dy: 0 };
  }
  if (segments.length === 0) {
    return { dx: roundMotionCoord(startX), dy: roundMotionCoord(startY) };
  }

  const clamped = Number.isFinite(progress) ? Math.max(0, Math.min(1, progress)) : 0;
  if (clamped <= 0) {
    return { dx: roundMotionCoord(segments[0].x1), dy: roundMotionCoord(segments[0].y1) };
  }
  if (clamped >= 1) {
    const last = segments[segments.length - 1];
    return { dx: roundMotionCoord(last.x2), dy: roundMotionCoord(last.y2) };
  }

  const totalLength = segments.reduce((sum, seg) => sum + seg.length, 0);
  if (totalLength <= 1e-9) {
    return { dx: roundMotionCoord(segments[0].x1), dy: roundMotionCoord(segments[0].y1) };
  }

  const targetDist = clamped * totalLength;
  let accumulated = 0;
  for (const seg of segments) {
    if (accumulated + seg.length >= targetDist - 1e-12) {
      const localT = seg.length > 1e-9 ? (targetDist - accumulated) / seg.length : 0;
      const px = seg.x1 + (seg.x2 - seg.x1) * localT;
      const py = seg.y1 + (seg.y2 - seg.y1) * localT;
      return { dx: roundMotionCoord(px), dy: roundMotionCoord(py) };
    }
    accumulated += seg.length;
  }

  const tail = segments[segments.length - 1];
  return { dx: roundMotionCoord(tail.x2), dy: roundMotionCoord(tail.y2) };
}

export type SlideElementType =
  | 'text'
  | 'shape'
  | 'connector'
  | 'image'
  | 'svg'
  | 'table'
  | 'chart'
  | 'smartArt'
  | 'codeBlock'
  | 'sheetEmbed'
  | 'video'
  | 'audio'
  | 'group';

export type SlideActionTrigger = 'click' | 'hover';

export type SlideActionType =
  | 'none'
  | 'nextSlide'
  | 'prevSlide'
  | 'firstSlide'
  | 'lastSlide'
  | 'slide'
  | 'endShow'
  | 'url';

export interface ISlideElementAction {
  trigger: SlideActionTrigger;
  type: SlideActionType;
  targetSlideId?: string;
  url?: string;
  tooltip?: string;
}

export interface ISlideElementBase {
  id: string;
  type: SlideElementType;
  name?: string;
  description?: string;
  morphName?: string;
  action?: ISlideElementAction;
  altText?: string;
  isDecorative?: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number;
  opacity?: number;
  locked?: boolean;
  hidden?: boolean;
  visible?: boolean;
  selectable?: boolean;
  transform?: ISlideDrawingTransform;
  shapeData?: IShapeData;
  placeholderRole?: SlidePlaceholderRole;
  placeholder?: ISlidePlaceholderData;
  datasetBinding?: string;
  custom?: SlideCustomData;
}

export interface ISlideTextRun {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  highlightColor?: string;
}

export interface ISlideParagraph {
  runs: ISlideTextRun[];
  bullet?: boolean | 'disc' | 'number' | 'square';
  level?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  spaceAfterPt?: number;
}

export interface ISlideWordArtStyle {
  enabled: boolean;
  gradientFrom: string;
  gradientTo: string;
  gradientAngleDeg?: number;
  strokeColor?: string;
  strokeWidth?: number;
  shadowColor?: string;
  shadowBlur?: number;
  shadowOffsetX?: number;
  shadowOffsetY?: number;
}

export type SlideTextWarpPreset =
  | 'none'
  | 'archUp'
  | 'archDown'
  | 'wave'
  | 'inflate'
  | 'slantUp';

export interface ISlideTextElement extends ISlideElementBase {
  type: 'text';
  text: string;
  paragraphs?: ISlideParagraph[];
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold' | number;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  bullet?: boolean | 'disc' | 'number' | 'square';
  lineHeight?: number;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  borderRadius?: number;
  paddingPt?: number;
  wordArt?: ISlideWordArtStyle;
  textWarp?: SlideTextWarpPreset;
}

export type SlideShapeKind =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'parallelogram'
  | 'pentagon'
  | 'hexagon'
  | 'octagon'
  | 'star5'
  | 'star'
  | 'rightArrow'
  | 'arrowRight'
  | 'leftArrow'
  | 'chevron'
  | 'callout'
  | 'cloud'
  | 'plus'
  | 'custom';

export type SlideShapeBooleanMode = 'union' | 'combine' | 'intersect' | 'subtract' | 'fragment';

export interface ISlideShapeElement extends ISlideElementBase {
  type: 'shape';
  shapeType: SlideShapeKind;
  fillColor: string;
  fillOpacity?: number;
  gradientFrom?: string;
  gradientTo?: string;
  strokeColor: string;
  strokeWidth: number;
  strokeDash?: 'solid' | 'dashed' | 'dotted';
  cornerRadius?: number;
  customPath?: string;
  /** Normalized `[0..1]` polygon contours (outer + optional hole rings) for proportional resizing of merged custom shapes */
  customPolygons?: Array<Array<{ x: number; y: number }>>;
  text?: string;
  textColor?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  textAlign?: 'left' | 'center' | 'right';
  textWarp?: SlideTextWarpPreset;
  shapeData?: IShapeData;
}

export type SlideConnectorKind = 'straight' | 'elbow' | 'curved';

export interface ISlideConnectorElement extends ISlideElementBase {
  type: 'connector';
  connectorType: SlideConnectorKind;
  routing?: SlideConnectorKind;
  fromElementId?: string;
  toElementId?: string;
  fromPort?: 'top' | 'left' | 'bottom' | 'right';
  toPort?: 'top' | 'left' | 'bottom' | 'right';
  startX?: number;
  startY?: number;
  endX?: number;
  endY?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  strokeColor: string;
  strokeWidth: number;
  strokeDash?: 'solid' | 'dashed' | 'dotted';
  label?: string;
  labelColor?: string;
}

export interface ISlideImageCrop {
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

export interface ISlideImageElement extends ISlideElementBase {
  type: 'image' | 'svg';
  src: string;
  source?: string;
  imageSourceType?: string | number;
  svgContent?: string;
  fit?: 'contain' | 'cover' | 'fill';
  crop?: ISlideImageCrop;
  prstGeom?: ShapeTypeEnum | string;
  adjustValues?: Record<string, number>;
  shapeData?: IShapeData;
  borderRadius?: number;
  altText?: string;
}

export interface ISlideTableCell {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  fontFamily?: string;
  color?: string;
  bg?: string;
  fontSize?: number;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  rowSpan?: number;
  colSpan?: number;
  mergedInto?: { r: number; c: number };
  style?: ISlideTableCellStyle;
  textData?: IDocumentData;
}

export interface ISlideTableElement extends ISlideElementBase {
  type: 'table';
  tableId?: string;
  rows: number;
  cols: number;
  colWidths: number[];
  rowHeights: number[];
  cells: ISlideTableCell[][];
  headerRow?: boolean;
  headerBg?: string;
  headerColor?: string;
  borderColor?: string;
  zebraBg?: string;
  styleId?: string | null;
  options?: ISlideTableStyleOptions;
  tableOptions?: ISlideTableStyleOptions;
  frozenTheme?: IFrozenSlideTableTheme;
  placeholder?: ISlidePlaceholderData;
  datasetLoopCode?: string;
}

export type SlideChartType =
  | 'column'
  | 'columnStacked'
  | 'column3d'
  | 'bar'
  | 'barStacked'
  | 'bar3d'
  | 'line'
  | 'area'
  | 'pie'
  | 'pie3d'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'combo'
  | 'funnel'
  | 'waterfall'
  | 'treemap'
  | 'sunburst'
  | 'histogram'
  | 'boxplot'
  | 'sankey'
  | 'heatmap'
  | 'gauge'
  | 'candlestick';

export const SLIDE_CHART_TYPES: readonly SlideChartType[] = [
  'column',
  'columnStacked',
  'column3d',
  'bar',
  'barStacked',
  'bar3d',
  'line',
  'area',
  'pie',
  'pie3d',
  'doughnut',
  'scatter',
  'bubble',
  'radar',
  'combo',
  'funnel',
  'waterfall',
  'treemap',
  'sunburst',
  'histogram',
  'boxplot',
  'sankey',
  'heatmap',
  'gauge',
  'candlestick',
] as const;

export interface ISlideChartSeries {
  name: string;
  values: number[];
  color?: string;
  seriesType?: 'column' | 'line';
}

export interface ISlideChartValueFieldBinding {
  field: string;
  name?: string;
  color?: string;
  seriesType?: 'column' | 'line';
}

export interface ISlideChartElement extends ISlideElementBase {
  type: 'chart';
  chartId?: string;
  chartType: SlideChartType;
  title?: string;
  subtitle?: string;
  categories: string[];
  series: ISlideChartSeries[];
  colors?: string[];
  showLegend?: boolean;
  legendPosition?: 'top' | 'bottom' | 'left' | 'right';
  showGrid?: boolean;
  showValues?: boolean;
  placeholder?: ISlidePlaceholderData;
  stroke?: IShapeLineStyle;
  errorBars?: IChartErrorBars[];
  dataSource?: ISlideChartDataSource;
  chartResource?: IChartResourceSnapshot;
  chartInfo?: ISlideChartInfo;
  datasetCode?: string;
  categoryField?: string;
  valueFields?: ISlideChartValueFieldBinding[];
}

export type SlideSmartArtLayout =
  | 'process'
  | 'cycle'
  | 'hierarchy'
  | 'list'
  | 'pyramid'
  | 'matrix'
  | 'funnel'
  | 'timeline';

export interface ISlideSmartArtItem {
  id: string;
  title: string;
  subtitle?: string;
  color?: string;
  children?: ISlideSmartArtItem[];
}

export interface ISlideSmartArtElement extends ISlideElementBase {
  type: 'smartArt';
  layout: SlideSmartArtLayout;
  smartArtType?: SlideSmartArtLayout;
  layoutId?: string;
  items: ISlideSmartArtItem[];
  title?: string;
  accentColor?: string;
  smartArtData?: ISmartArtData;
  presentationShapes?: Record<string, ISmartArtPresentationShape>;
  presentationShapeOrder?: string[];
  shapeData?: IShapeData;
}

export interface ISlideCodeBlockElement extends ISlideElementBase {
  type: 'codeBlock';
  language: string;
  code: string;
  codeTheme?: 'dark' | 'light';
  fontSize?: number;
  title?: string;
}

export interface ISlideSheetEmbedElement extends ISlideElementBase {
  type: 'sheetEmbed';
  title?: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  sourceUnitId?: string;
  accentColor?: string;
}

export interface ISlideMediaBookmark {
  id: string;
  timeSec: number;
  label: string;
}

export interface ISlideMediaElement extends ISlideElementBase {
  type: 'video' | 'audio';
  src: string;
  poster?: string;
  autoPlay?: boolean;
  loop?: boolean;
  muted?: boolean;
  startTimeSec?: number;
  endTimeSec?: number;
  trimStartSec?: number;
  trimEndSec?: number;
  fadeInMs?: number;
  fadeOutMs?: number;
  volume?: number;
  bookmarks?: ISlideMediaBookmark[];
}

export interface ISlideGroupElement extends ISlideElementBase {
  type: 'group';
  /** Child elements stored in group-local coordinates relative to `(0, 0) .. (childExtentWidth ?? width, childExtentHeight ?? height)` */
  children: ISlideElement[];
  /** Reference width of child local coordinate space (mirrors OOXML `<a:chExt cx>`) for proportional scaling */
  childExtentWidth?: number;
  /** Reference height of child local coordinate space (mirrors OOXML `<a:chExt cy>`) for proportional scaling */
  childExtentHeight?: number;
}

export type ISlideElement =
  | ISlideTextElement
  | ISlideShapeElement
  | ISlideConnectorElement
  | ISlideImageElement
  | ISlideTableElement
  | ISlideChartElement
  | ISlideSmartArtElement
  | ISlideCodeBlockElement
  | ISlideSheetEmbedElement
  | ISlideMediaElement
  | ISlideGroupElement;

export interface ISlideCommentReply {
  id: string;
  author: string;
  text: string;
  createdAt: string;
}

export interface ISlideCommentThread {
  id: string;
  x: number;
  y: number;
  elementId?: string;
  author: string;
  text: string;
  resolved?: boolean;
  createdAt: string;
  replies: ISlideCommentReply[];
}

export interface ISlideDeckPermissionConfig {
  readOnly?: boolean;
  protectedSlideIds?: string[];
  lockedElementIds?: string[];
  allowedEditors?: string[];
  currentActor?: string;
  unitPermissions?: Record<string, boolean>;
  points?: Record<string, boolean>;
  masterViewLocked?: boolean;
  objectPolicies?: Record<string, IObjectPermissionPolicy>;
}

export type SlideFindMatchTarget = 'element' | 'tableCell' | 'smartArt' | 'notes';

export interface ISlideFindOptions {
  includeNotes?: boolean;
  includeSpeakerNotes?: boolean;
  matchCase?: boolean;
  wholeWord?: boolean;
  slideId?: string;
}

export interface ISlideFindMatch {
  slideId: string;
  slideIndex: number;
  target: SlideFindMatchTarget;
  elementId?: string;
  groupId?: string;
  row?: number;
  col?: number;
  snippet: string;
  count: number;
}

export type SlideAccessibilityIssueSeverity = 'error' | 'warning';

export type SlideAccessibilityIssueCode =
  | 'MISSING_ALT_TEXT'
  | 'MISSING_SLIDE_TITLE'
  | 'DUPLICATE_SLIDE_TITLE'
  | 'SMALL_FONT_SIZE';

export interface ISlideAccessibilityIssue {
  code: SlideAccessibilityIssueCode;
  severity: SlideAccessibilityIssueSeverity;
  slideId: string;
  slideIndex: number;
  elementId?: string;
  message: string;
}

export interface ISlideAccessibilityInspectionResult {
  passed: boolean;
  score: number;
  issues: ISlideAccessibilityIssue[];
  readingOrderBySlide: Record<string, string[]>;
}

export type SlideSpellCheckIssueCode =
  | 'SPELLING_TYPO'
  | 'REPEATED_WORD'
  | 'UNCLOSED_BRACKET_OR_QUOTE'
  | 'INCONSISTENT_TERM'
  | 'SPEAKER_NOTE_ISSUE';

export type SlideSpellCheckIssueSeverity = 'error' | 'warning';

export type SlideSpellCheckTarget =
  | 'slideTitle'
  | 'element'
  | 'tableCell'
  | 'smartArt'
  | 'notes';

export interface ISlideSpellCheckOptions {
  /** Custom brand/terminology mapping from non-preferred variant -> canonical preferred term */
  customGlossary?: Record<string, string>;
  /** Case-insensitive words to skip during spelling typo checks */
  ignoreWords?: string[];
  /** Include speaker notes in checks (default `true`) */
  includeNotes?: boolean;
  /** Include hidden slides in checks (default `true`) */
  includeHiddenSlides?: boolean;
  /** Warn when visible slides have empty speaker notes (default `false`) */
  requireSpeakerNotes?: boolean;
  /** Restrict inspection to a single slide ID */
  slideId?: string;
}

export interface ISlideSpellCheckIssue {
  code: SlideSpellCheckIssueCode;
  severity: SlideSpellCheckIssueSeverity;
  slideId: string;
  slideIndex: number;
  target: SlideSpellCheckTarget;
  elementId?: string;
  groupId?: string;
  row?: number;
  col?: number;
  found: string;
  suggestion?: string;
  snippet: string;
  message: string;
}

export interface ISlideSpellCheckResult {
  passed: boolean;
  issueCount: number;
  issues: ISlideSpellCheckIssue[];
  byCode: Record<SlideSpellCheckIssueCode, number>;
}

export interface ISlideShowSettings {
  autoAdvanceDefaultMs?: number;
  loopContinuously?: boolean;
  showMediaControls?: boolean;
}

export interface ISlidePage {
  id: string;
  pageType?: PageTypeEnum.Slide | string;
  title: string;
  name?: string;
  layoutId: string;
  layoutPageId?: string;
  masterPageId?: string;
  themeId?: string;
  pageSize?: ISlidePageSize;
  headerFooter?: ISlideHeaderFooterData;
  showMasterSp?: boolean;
  hidden?: boolean;
  skipped?: boolean;
  visible?: boolean;
  showSlideNumber?: boolean;
  speakerNotes?: string;
  background?: ISlideBackground;
  transition?: ISlideTransition;
  animations: ISlideAnimation[];
  elementOrder: string[];
  readingOrder?: string[];
  elements: Record<string, ISlideElement>;
  comments?: ISlideCommentThread[];
  custom?: SlideCustomData;
}

export interface ISlideUnitData {
  schema?: string;
  schemaVersion?: number;
  id: string;
  name: string;
  rev: number;
  appVersion?: string;
  locale?: string;
  zoomRatio?: number;
  activeSlideId: string;
  slideSize: ISlideSize;
  defaultPageSize?: ISlidePageSize;
  theme: ISlideTheme;
  themes?: Record<string, ISlideThemeData>;
  masters: ISlideMaster[];
  masterPageOrder?: string[];
  masterPages?: Record<string, ISlideMasterPage>;
  layouts: ISlideLayout[];
  layoutPageOrder?: string[];
  layoutPages?: Record<string, ISlideLayoutPage>;
  handoutMasterPageOrder?: string[];
  handoutMasterPages?: Record<string, ISlideHandoutMasterPage>;
  notesMasterPageOrder?: string[];
  notesMasterPages?: Record<string, ISlideNotesMasterPage>;
  transitionRecords?: Record<string, ISlideTransition>;
  slideTransitionRefs?: Record<string, string>;
  resources?: ISlideResourceEntry[];
  sections: ISlideSection[];
  slideOrder: string[];
  slides: Record<string, ISlidePage>;
  slideshowSettings?: ISlideShowSettings;
  permissions?: ISlideDeckPermissionConfig;
  metadata?: Record<string, unknown>;
  custom?: SlideCustomData;
}
