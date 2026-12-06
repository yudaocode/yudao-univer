import { Tools } from '@univerjs/core';
import type {
  ISlideBackground,
  ISlideCodeBlockElement,
  ISlideConnectorElement,
  ISlideElement,
  ISlideImageElement,
  ISlidePage,
  ISlideShapeElement,
  ISlideSheetEmbedElement,
  ISlideSmartArtElement,
  ISlideTextElement,
} from '../types/slide-data';

export type SlideMorphMatchReason = 'morphName' | 'id' | 'signature';

export interface IMorphMatchedPair {
  key: string;
  matchReason: SlideMorphMatchReason;
  fromElement: ISlideElement;
  toElement: ISlideElement;
}

export interface IMorphSlideMatchResult {
  pairs: IMorphMatchedPair[];
  unmatchedFrom: ISlideElement[];
  unmatchedTo: ISlideElement[];
}

interface IRgbChannel {
  r: number;
  g: number;
  b: number;
}

/**
 * Cubic ease-in-out curve mapping `t ∈ [0, 1]` smoothly with zero velocity at endpoints.
 * Exact landmarks: `f(0) = 0`, `f(0.5) = 0.5`, `f(1) = 1`.
 */
export function cubicEaseInOut(t: number): number {
  const clamped = Math.max(0, Math.min(1, Number.isFinite(t) ? t : 1));
  return clamped < 0.5
    ? 4 * clamped * clamped * clamped
    : 1 - Math.pow(-2 * clamped + 2, 3) / 2;
}

function lerpNum(from: number, to: number, t: number, precision = 2): number {
  const val = from + (to - from) * t;
  const factor = Math.pow(10, precision);
  return Math.round(val * factor) / factor;
}

export function parseCssHexOrRgb(color?: string): IRgbChannel | null {
  if (!color) return null;
  const trimmed = color.trim();
  const hexMatch = trimmed.match(/^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$/);
  if (hexMatch) {
    let h = hexMatch[1];
    if (h.length === 3) {
      h = `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
    }
    return {
      r: parseInt(h.slice(0, 2), 16),
      g: parseInt(h.slice(2, 4), 16),
      b: parseInt(h.slice(4, 6), 16),
    };
  }
  const rgbMatch = trimmed.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    return {
      r: Math.max(0, Math.min(255, Number(rgbMatch[1]))),
      g: Math.max(0, Math.min(255, Number(rgbMatch[2]))),
      b: Math.max(0, Math.min(255, Number(rgbMatch[3]))),
    };
  }
  return null;
}

export function interpolateHexColor(
  fromColor: string | undefined,
  toColor: string | undefined,
  easedT: number
): string | undefined {
  if (!fromColor && !toColor) return undefined;
  const c1 = parseCssHexOrRgb(fromColor);
  const c2 = parseCssHexOrRgb(toColor);
  if (c1 && c2) {
    const r = Math.round(c1.r + (c2.r - c1.r) * easedT)
      .toString(16)
      .padStart(2, '0');
    const g = Math.round(c1.g + (c2.g - c1.g) * easedT)
      .toString(16)
      .padStart(2, '0');
    const b = Math.round(c1.b + (c2.b - c1.b) * easedT)
      .toString(16)
      .padStart(2, '0');
    return `#${r}${g}${b}`;
  }
  return easedT < 0.5 ? (fromColor ?? toColor) : (toColor ?? fromColor);
}

/**
 * Extracts explicit Morph key from `element.morphName` or PowerPoint `!!name` convention on `element.name`.
 */
export function resolveExplicitMorphKey(el: ISlideElement): string | null {
  if (el.morphName && el.morphName.trim().length > 0) {
    const raw = el.morphName.trim();
    const stripped = raw.startsWith('!!') ? raw.slice(2).trim() : raw;
    if (stripped.length > 0) return stripped;
  }
  if (el.name && el.name.trim().startsWith('!!')) {
    const stripped = el.name.trim().slice(2).trim();
    if (stripped.length > 0) return stripped;
  }
  return null;
}

function getElementDetailedSignature(el: ISlideElement): string {
  switch (el.type) {
    case 'shape':
      return `shape:${el.shapeType}:${(el.text || el.name || '').trim()}`;
    case 'text':
      return `text:${el.placeholderRole || ''}:${(el.name || el.text.slice(0, 32) || '').trim()}`;
    case 'chart':
      return `chart:${el.chartType}:${(el.title || el.name || '').trim()}`;
    case 'smartArt':
      return `smartArt:${el.layout}:${(el.title || el.name || '').trim()}`;
    case 'image':
    case 'svg':
      return `${el.type}:${(el.src || el.name || '').trim()}`;
    case 'video':
    case 'audio':
      return `${el.type}:${(el.src || el.name || '').trim()}`;
    case 'table':
      return `table:${el.rows}x${el.cols}:${(el.name || '').trim()}`;
    case 'connector':
      return `connector:${el.connectorType}:${(el.label || el.name || '').trim()}`;
    case 'codeBlock':
      return `codeBlock:${el.language}:${(el.title || el.name || '').trim()}`;
    case 'sheetEmbed':
      return `sheetEmbed:${(el.title || el.name || '').trim()}`;
    case 'group':
      return `group:${el.children.length}:${(el.name || '').trim()}`;
  }
}

function getElementCoarseSignature(el: ISlideElement): string {
  switch (el.type) {
    case 'shape':
      return `shape:${el.shapeType}`;
    case 'text':
      return `text:${el.placeholderRole || 'freeform'}`;
    case 'chart':
      return `chart:${el.chartType}`;
    case 'smartArt':
      return `smartArt:${el.layout}`;
    default:
      return `${el.type}:${(el.name || '').trim()}`;
  }
}

function getOrderedVisibleElements(slide: ISlidePage): ISlideElement[] {
  const ordered: ISlideElement[] = [];
  const seen = new Set<string>();
  for (const id of slide.elementOrder) {
    const el = slide.elements[id];
    if (el && !el.hidden) {
      ordered.push(el);
      seen.add(id);
    }
  }
  for (const [id, el] of Object.entries(slide.elements)) {
    if (!seen.has(id) && el && !el.hidden) {
      ordered.push(el);
    }
  }
  return ordered;
}

/**
 * Matches elements between `fromSlide` and `toSlide` for Cross-Slide Morph transitions:
 * 1. Explicit `morphName` (including PowerPoint `!!name` convention)
 * 2. Identical element `id`
 * 3. Unique `(type, shapeKind/title)` signature
 */
export function matchMorphSlidePairs(
  fromSlide: ISlidePage,
  toSlide: ISlidePage
): IMorphSlideMatchResult {
  const fromList = getOrderedVisibleElements(fromSlide);
  const toList = getOrderedVisibleElements(toSlide);

  const usedFrom = new Set<string>();
  const usedTo = new Set<string>();
  const pairs: IMorphMatchedPair[] = [];

  // Pass (a): Explicit morphName / `!!name`
  for (const fromEl of fromList) {
    const key = resolveExplicitMorphKey(fromEl);
    if (!key) continue;
    const candidate = toList.find(
      (toEl) => !usedTo.has(toEl.id) && resolveExplicitMorphKey(toEl) === key
    );
    if (candidate) {
      usedFrom.add(fromEl.id);
      usedTo.add(candidate.id);
      pairs.push({
        key: `morph:${key}`,
        matchReason: 'morphName',
        fromElement: fromEl,
        toElement: candidate,
      });
    }
  }

  // Pass (b): Identical element `id`
  const toById = new Map<string, ISlideElement>();
  for (const toEl of toList) {
    if (!usedTo.has(toEl.id)) toById.set(toEl.id, toEl);
  }
  for (const fromEl of fromList) {
    if (usedFrom.has(fromEl.id)) continue;
    const sameIdEl = toById.get(fromEl.id);
    if (sameIdEl && !usedTo.has(sameIdEl.id)) {
      usedFrom.add(fromEl.id);
      usedTo.add(sameIdEl.id);
      pairs.push({
        key: `id:${fromEl.id}`,
        matchReason: 'id',
        fromElement: fromEl,
        toElement: sameIdEl,
      });
    }
  }

  // Pass (c1): Unique detailed `(type, shapeKind/title)` signature
  const matchUniqueBySignatureFn = (sigFn: (el: ISlideElement) => string) => {
    const fromSigMap = new Map<string, ISlideElement[]>();
    const toSigMap = new Map<string, ISlideElement[]>();

    for (const fromEl of fromList) {
      if (usedFrom.has(fromEl.id)) continue;
      const sig = sigFn(fromEl);
      const arr = fromSigMap.get(sig) ?? [];
      arr.push(fromEl);
      fromSigMap.set(sig, arr);
    }
    for (const toEl of toList) {
      if (usedTo.has(toEl.id)) continue;
      const sig = sigFn(toEl);
      const arr = toSigMap.get(sig) ?? [];
      arr.push(toEl);
      toSigMap.set(sig, arr);
    }

    for (const [sig, fArr] of fromSigMap.entries()) {
      const tArr = toSigMap.get(sig);
      if (fArr.length === 1 && tArr && tArr.length === 1) {
        const fEl = fArr[0];
        const tEl = tArr[0];
        usedFrom.add(fEl.id);
        usedTo.add(tEl.id);
        pairs.push({
          key: `sig:${sig}`,
          matchReason: 'signature',
          fromElement: fEl,
          toElement: tEl,
        });
      }
    }
  };

  matchUniqueBySignatureFn(getElementDetailedSignature);
  matchUniqueBySignatureFn(getElementCoarseSignature);

  const unmatchedFrom = fromList.filter((el) => !usedFrom.has(el.id));
  const unmatchedTo = toList.filter((el) => !usedTo.has(el.id));

  return { pairs, unmatchedFrom, unmatchedTo };
}

function interpolateElementPair(
  fromEl: ISlideElement,
  toEl: ISlideElement,
  easedT: number
): ISlideElement {
  const base: ISlideElement = Tools.deepClone(easedT < 0.5 ? fromEl : toEl);
  base.id = toEl.id;
  if (toEl.morphName || fromEl.morphName) {
    base.morphName = toEl.morphName ?? fromEl.morphName;
  }

  base.x = lerpNum(fromEl.x, toEl.x, easedT);
  base.y = lerpNum(fromEl.y, toEl.y, easedT);
  base.width = Math.max(1, lerpNum(fromEl.width, toEl.width, easedT));
  base.height = Math.max(1, lerpNum(fromEl.height, toEl.height, easedT));
  base.rotation = lerpNum(fromEl.rotation ?? 0, toEl.rotation ?? 0, easedT);
  base.opacity = lerpNum(fromEl.opacity ?? 1, toEl.opacity ?? 1, easedT, 4);

  if (base.type === 'shape' && fromEl.type === 'shape' && toEl.type === 'shape') {
    const s = base as ISlideShapeElement;
    s.cornerRadius = lerpNum(fromEl.cornerRadius ?? 8, toEl.cornerRadius ?? 8, easedT);
    s.strokeWidth = lerpNum(fromEl.strokeWidth ?? 1, toEl.strokeWidth ?? 1, easedT);
    s.fontSize = lerpNum(fromEl.fontSize ?? 16, toEl.fontSize ?? 16, easedT);
    s.fillColor =
      interpolateHexColor(fromEl.fillColor, toEl.fillColor, easedT) ?? s.fillColor;
    s.strokeColor =
      interpolateHexColor(fromEl.strokeColor, toEl.strokeColor, easedT) ?? s.strokeColor;
    const textClr = interpolateHexColor(fromEl.textColor, toEl.textColor, easedT);
    if (textClr) s.textColor = textClr;
    if (fromEl.gradientFrom || toEl.gradientFrom) {
      s.gradientFrom = interpolateHexColor(
        fromEl.gradientFrom ?? fromEl.fillColor,
        toEl.gradientFrom ?? toEl.fillColor,
        easedT
      );
    }
    if (fromEl.gradientTo || toEl.gradientTo) {
      s.gradientTo = interpolateHexColor(
        fromEl.gradientTo ?? fromEl.fillColor,
        toEl.gradientTo ?? toEl.fillColor,
        easedT
      );
    }
  } else if (base.type === 'text' && fromEl.type === 'text' && toEl.type === 'text') {
    const tx = base as ISlideTextElement;
    tx.fontSize = lerpNum(fromEl.fontSize ?? 18, toEl.fontSize ?? 18, easedT);
    const nextColor = interpolateHexColor(fromEl.color, toEl.color, easedT);
    if (nextColor) tx.color = nextColor;
    if (fromEl.fillColor || toEl.fillColor) {
      tx.fillColor = interpolateHexColor(fromEl.fillColor, toEl.fillColor, easedT);
    }
    if (fromEl.strokeColor || toEl.strokeColor) {
      tx.strokeColor = interpolateHexColor(fromEl.strokeColor, toEl.strokeColor, easedT);
    }
    if (fromEl.strokeWidth !== undefined || toEl.strokeWidth !== undefined) {
      tx.strokeWidth = lerpNum(fromEl.strokeWidth ?? 0, toEl.strokeWidth ?? 0, easedT);
    }
    if (fromEl.borderRadius !== undefined || toEl.borderRadius !== undefined) {
      tx.borderRadius = lerpNum(fromEl.borderRadius ?? 4, toEl.borderRadius ?? 4, easedT);
    }
    if (tx.paragraphs) {
      for (const p of tx.paragraphs) {
        for (const r of p.runs) {
          r.fontSize = tx.fontSize;
          if (nextColor) r.color = nextColor;
        }
      }
    }
  } else if (
    base.type === 'connector' &&
    fromEl.type === 'connector' &&
    toEl.type === 'connector'
  ) {
    const c = base as ISlideConnectorElement;
    c.strokeWidth = lerpNum(fromEl.strokeWidth ?? 2, toEl.strokeWidth ?? 2, easedT);
    c.strokeColor =
      interpolateHexColor(fromEl.strokeColor, toEl.strokeColor, easedT) ?? c.strokeColor;
    if (fromEl.labelColor || toEl.labelColor) {
      c.labelColor = interpolateHexColor(fromEl.labelColor, toEl.labelColor, easedT);
    }
    c.startX = lerpNum(fromEl.startX ?? fromEl.x, toEl.startX ?? toEl.x, easedT);
    c.startY = lerpNum(fromEl.startY ?? fromEl.y, toEl.startY ?? toEl.y, easedT);
    c.endX = lerpNum(
      fromEl.endX ?? fromEl.x + fromEl.width,
      toEl.endX ?? toEl.x + toEl.width,
      easedT
    );
    c.endY = lerpNum(
      fromEl.endY ?? fromEl.y + fromEl.height,
      toEl.endY ?? toEl.y + toEl.height,
      easedT
    );
  } else if (
    (base.type === 'image' || base.type === 'svg') &&
    (fromEl.type === 'image' || fromEl.type === 'svg') &&
    (toEl.type === 'image' || toEl.type === 'svg')
  ) {
    const img = base as ISlideImageElement;
    if (fromEl.borderRadius !== undefined || toEl.borderRadius !== undefined) {
      img.borderRadius = lerpNum(fromEl.borderRadius ?? 0, toEl.borderRadius ?? 0, easedT);
    }
  } else if (
    base.type === 'codeBlock' &&
    fromEl.type === 'codeBlock' &&
    toEl.type === 'codeBlock'
  ) {
    const cb = base as ISlideCodeBlockElement;
    cb.fontSize = lerpNum(fromEl.fontSize ?? 12, toEl.fontSize ?? 12, easedT);
  } else if (
    base.type === 'smartArt' &&
    fromEl.type === 'smartArt' &&
    toEl.type === 'smartArt'
  ) {
    const sa = base as ISlideSmartArtElement;
    if (fromEl.accentColor || toEl.accentColor) {
      sa.accentColor = interpolateHexColor(fromEl.accentColor, toEl.accentColor, easedT);
    }
  } else if (
    base.type === 'sheetEmbed' &&
    fromEl.type === 'sheetEmbed' &&
    toEl.type === 'sheetEmbed'
  ) {
    const se = base as ISlideSheetEmbedElement;
    if (fromEl.accentColor || toEl.accentColor) {
      se.accentColor = interpolateHexColor(fromEl.accentColor, toEl.accentColor, easedT);
    }
  }

  return base;
}

function interpolateSlideBackground(
  fromBg: ISlideBackground | undefined,
  toBg: ISlideBackground | undefined,
  easedT: number
): ISlideBackground | undefined {
  if (!fromBg && !toBg) return undefined;
  if (fromBg?.type === 'solid' && toBg?.type === 'solid') {
    return {
      type: 'solid',
      color: interpolateHexColor(fromBg.color, toBg.color, easedT) ?? toBg.color,
    };
  }
  if (fromBg?.type === 'gradient' && toBg?.type === 'gradient') {
    return {
      type: 'gradient',
      gradientFrom: interpolateHexColor(fromBg.gradientFrom, toBg.gradientFrom, easedT),
      gradientTo: interpolateHexColor(fromBg.gradientTo, toBg.gradientTo, easedT),
      gradientAngleDeg: lerpNum(
        fromBg.gradientAngleDeg ?? 135,
        toBg.gradientAngleDeg ?? 135,
        easedT
      ),
    };
  }
  return Tools.deepClone(easedT < 0.5 ? (fromBg ?? toBg) : (toBg ?? fromBg));
}

/**
 * Computes an interpolated `ISlidePage` snapshot at `progress ∈ [0, 1]` using cubic ease-in-out:
 * - Matched elements morph geometry, rotation, opacity, cornerRadius, fontSize, and RGB colors;
 * - Unmatched `fromSlide` elements fade out (`opacity: 1 -> 0`);
 * - Unmatched `toSlide` elements fade in (`opacity: 0 -> 1`).
 */
export function computeMorphInterpolatedSlide(
  fromSlide: ISlidePage,
  toSlide: ISlidePage,
  progress: number
): ISlidePage {
  const clamped = Math.max(0, Math.min(1, Number.isFinite(progress) ? progress : 1));
  const eased = cubicEaseInOut(clamped);
  const { pairs, unmatchedFrom, unmatchedTo } = matchMorphSlidePairs(fromSlide, toSlide);

  const elements: Record<string, ISlideElement> = {};
  const elementOrder: string[] = [];

  const toPairMap = new Map<string, IMorphMatchedPair>();
  for (const p of pairs) {
    toPairMap.set(p.toElement.id, p);
  }

  // 1. Fade out unmatched `fromSlide` elements behind incoming content
  for (const outEl of unmatchedFrom) {
    const clone = Tools.deepClone(outEl);
    const outId = elements[clone.id] ? `morph-out-${clone.id}` : clone.id;
    clone.id = outId;
    clone.opacity = lerpNum(outEl.opacity ?? 1, 0, eased, 4);
    elements[outId] = clone;
    elementOrder.push(outId);
  }

  // 2. Render matched pairs & fading-in `toSlide` elements in `toSlide` Z-order
  const orderedTo = getOrderedVisibleElements(toSlide);
  const unmatchedToIds = new Set(unmatchedTo.map((e) => e.id));

  for (const toEl of orderedTo) {
    const pair = toPairMap.get(toEl.id);
    if (pair) {
      const morphed = interpolateElementPair(pair.fromElement, pair.toElement, eased);
      const id = elements[morphed.id] ? `morph-pair-${morphed.id}` : morphed.id;
      morphed.id = id;
      elements[id] = morphed;
      elementOrder.push(id);
    } else if (unmatchedToIds.has(toEl.id)) {
      const clone = Tools.deepClone(toEl);
      const inId = elements[clone.id] ? `morph-in-${clone.id}` : clone.id;
      clone.id = inId;
      clone.opacity = lerpNum(0, toEl.opacity ?? 1, eased, 4);
      elements[inId] = clone;
      elementOrder.push(inId);
    }
  }

  const background = interpolateSlideBackground(fromSlide.background, toSlide.background, eased);

  return {
    id: `morph-${fromSlide.id}-${toSlide.id}`,
    title: clamped < 0.5 ? fromSlide.title : toSlide.title,
    layoutId: toSlide.layoutId,
    hidden: false,
    showSlideNumber: toSlide.showSlideNumber,
    speakerNotes: toSlide.speakerNotes,
    ...(background ? { background } : {}),
    transition: toSlide.transition ? Tools.deepClone(toSlide.transition) : undefined,
    animations: [],
    elementOrder,
    elements,
  };
}
