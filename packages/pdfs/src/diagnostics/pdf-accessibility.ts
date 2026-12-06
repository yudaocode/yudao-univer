import { LocaleType, Tools } from '@univerjs/core';
import { formatPdfTableCell, resolveDynamicTableRawRows } from '../exporter/pdf-exporter';
import {
  type IPdfDocumentData,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfTableElement,
  PdfElementType,
} from '../types/pdf-data';
import { parsePdfColorWithAlpha } from '../utils/pdf-schema-enhancements';

export type PdfStructureTagRole =
  | 'Document'
  | 'Part'
  | 'Sect'
  | 'H1'
  | 'H2'
  | 'H3'
  | 'H4'
  | 'H5'
  | 'H6'
  | 'P'
  | 'L'
  | 'LI'
  | 'Table'
  | 'TR'
  | 'TH'
  | 'TD'
  | 'Figure'
  | 'Form'
  | 'Annot'
  | 'Div';

export interface IPdfStructureTagNode {
  id: string;
  role: PdfStructureTagRole;
  pageIndex: number;
  pageId?: string;
  elementId?: string;
  spanId?: string;
  title?: string;
  text?: string;
  altText?: string;
  lang?: string;
  headingLevel?: 1 | 2 | 3 | 4 | 5 | 6;
  bbox?: {
    left: number;
    top: number;
    width: number;
    height: number;
  };
  children?: IPdfStructureTagNode[];
}

export type PdfAccessibilityIssueCode =
  | 'MISSING_DOCUMENT_TITLE'
  | 'MISSING_DOCUMENT_LANG'
  | 'FIGURE_MISSING_ALT_TEXT'
  | 'FORM_FIELD_MISSING_LABEL'
  | 'LOW_TEXT_CONTRAST'
  | 'HEADING_ORDER_SKIP';

export interface IPdfAccessibilityIssue {
  code: PdfAccessibilityIssueCode;
  severity: 'error' | 'warning';
  message: string;
  pageIndex?: number;
  pageId?: string;
  elementId?: string;
  contrastRatio?: number;
  expectedMinContrast?: number;
  headingFromLevel?: number;
  headingToLevel?: number;
}

export interface IPdfAccessibilityReport {
  compliant: boolean;
  valid: boolean;
  score: number;
  title?: string;
  lang?: string;
  taggedPdf: boolean;
  issues: IPdfAccessibilityIssue[];
  tagTree: IPdfStructureTagNode[];
}

export interface IPdfAutoFixAccessibilityOptions {
  defaultLang?: string;
  generateFallbackAltText?: boolean;
}

const LOCALE_TO_BCP47: Record<string, string> = {
  zhCN: 'zh-CN',
  zhTW: 'zh-TW',
  enUS: 'en-US',
  jaJP: 'ja-JP',
  koKR: 'ko-KR',
  frFR: 'fr-FR',
  deDE: 'de-DE',
  esES: 'es-ES',
  ruRU: 'ru-RU',
};

export function normalizePdfBcp47Lang(rawLang?: unknown): string | undefined {
  if (typeof rawLang !== 'string') return undefined;
  const trimmed = rawLang.trim();
  if (!trimmed) return undefined;
  if (LOCALE_TO_BCP47[trimmed]) {
    return LOCALE_TO_BCP47[trimmed];
  }
  return trimmed.replace(/_/g, '-');
}

export function resolveDocumentExplicitLang(unit: IPdfDocumentData): string | undefined {
  return normalizePdfBcp47Lang(
    unit.document?.metadata?.lang ?? unit.metadata?.lang ?? unit.locale
  );
}

function isUntitledDocumentName(name?: string): boolean {
  if (!name) return true;
  const norm = name.trim().toLowerCase();
  return norm.length === 0 || norm === 'untitled pdf' || norm === 'untitled';
}

function resolveDocumentEffectiveTitle(unit: IPdfDocumentData): string | undefined {
  const metaTitle =
    typeof unit.document?.metadata?.title === 'string' && unit.document.metadata.title.trim()
      ? unit.document.metadata.title.trim()
      : typeof unit.metadata?.title === 'string' && unit.metadata.title.trim()
        ? unit.metadata.title.trim()
        : undefined;
  if (metaTitle && !isUntitledDocumentName(metaTitle)) {
    return metaTitle;
  }
  if (!isUntitledDocumentName(unit.name)) {
    return unit.name.trim();
  }
  return undefined;
}

function srgbChannelToLinear(channel01: number): number {
  const c = Math.max(0, Math.min(1, channel01));
  return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
}

function relativeLuminance(r01: number, g01: number, b01: number): number {
  return (
    0.2126 * srgbChannelToLinear(r01) +
    0.7152 * srgbChannelToLinear(g01) +
    0.0722 * srgbChannelToLinear(b01)
  );
}

/**
 * Computes WCAG 2.1 contrast ratio (`1..21`) between foreground text color and background surface color.
 */
export function computeWcagContrastRatio(fgColor?: string, bgColor?: string): number {
  const bg = parsePdfColorWithAlpha(bgColor || '#FFFFFF') ?? { r: 1, g: 1, b: 1, a: 1 };
  const effBg =
    bg.a < 1
      ? {
          r: bg.r * bg.a + 1 * (1 - bg.a),
          g: bg.g * bg.a + 1 * (1 - bg.a),
          b: bg.b * bg.a + 1 * (1 - bg.a),
        }
      : { r: bg.r, g: bg.g, b: bg.b };

  const fg = parsePdfColorWithAlpha(fgColor || '#1B1C1F') ?? {
    r: 0.106,
    g: 0.11,
    b: 0.122,
    a: 1,
  };
  const effFg =
    fg.a < 1
      ? {
          r: fg.r * fg.a + effBg.r * (1 - fg.a),
          g: fg.g * fg.a + effBg.g * (1 - fg.a),
          b: fg.b * fg.a + effBg.b * (1 - fg.a),
        }
      : { r: fg.r, g: fg.g, b: fg.b };

  const lumFg = relativeLuminance(effFg.r, effFg.g, effFg.b);
  const lumBg = relativeLuminance(effBg.r, effBg.g, effBg.b);
  const lighter = Math.max(lumFg, lumBg);
  const darker = Math.min(lumFg, lumBg);
  return Math.round(((lighter + 0.05) / (darker + 0.05)) * 100) / 100;
}

export function isInteractiveFormElement(el: IPdfPageElement): boolean {
  if (
    el.type === PdfElementType.CHECKBOX ||
    el.type === PdfElementType.CIRCLE_MARK ||
    el.type === PdfElementType.RADIO_GROUP ||
    el.type === PdfElementType.SELECT ||
    el.type === PdfElementType.DATE_TIME ||
    el.type === PdfElementType.SIGNATURE
  ) {
    return true;
  }
  if (el.type === PdfElementType.TEXT && Boolean(el.formFieldName || el.fieldKey)) {
    return true;
  }
  return false;
}

export function resolveFormElementAccessibleLabel(el: IPdfPageElement): string | undefined {
  if (el.altText && el.altText.trim()) {
    return el.altText.trim();
  }
  const meta = el.metadata;
  if (meta) {
    for (const key of ['tooltip', 'ariaLabel', 'accessibleLabel', 'label']) {
      const val = meta[key];
      if (typeof val === 'string' && val.trim()) {
        return val.trim();
      }
    }
  }
  if (el.type === PdfElementType.CHECKBOX && el.label && el.label.trim()) {
    return el.label.trim();
  }
  if (el.type === PdfElementType.SIGNATURE && el.label && el.label.trim()) {
    return el.label.trim();
  }
  return undefined;
}

export function resolveHeadingLevelForText(
  fontSize: number,
  bold: boolean,
  explicitMetadata?: Record<string, unknown>
): 1 | 2 | 3 | 4 | 5 | 6 | null {
  const explicitLevel = Number(explicitMetadata?.headingLevel);
  if (Number.isInteger(explicitLevel) && explicitLevel >= 1 && explicitLevel <= 6) {
    return explicitLevel as 1 | 2 | 3 | 4 | 5 | 6;
  }
  const explicitRole =
    typeof explicitMetadata?.role === 'string'
      ? explicitMetadata.role
      : typeof explicitMetadata?.structRole === 'string'
        ? explicitMetadata.structRole
        : '';
  const roleMatch = explicitRole.match(/^H([1-6])$/i);
  if (roleMatch) {
    return Number(roleMatch[1]) as 1 | 2 | 3 | 4 | 5 | 6;
  }

  if (fontSize >= 20) return 1;
  if (fontSize >= 16) return 2;
  if (fontSize >= 14) return 3;
  if (bold && fontSize >= 13) return 4;
  return null;
}

interface IPositionedReadingCandidate {
  left: number;
  top: number;
  width: number;
  height: number;
  node: IPdfStructureTagNode;
}

/**
 * Sorts page reading candidates in top-to-bottom, multi-column aware reading order (recursive XY-cut):
 * 1. Full-width spanning blocks split the page into vertical bands.
 * 2. Within each band, attempts a vertical X-gutter cut first when at least one column stacks >= 2 items.
 * 3. If a bridging element prevents a full-band X-cut, splits at the largest horizontal Y-whitespace gap
 *    and recurses on each sub-band so mixed 2-column + 1-column/3-column zones resolve cleanly.
 */
function sortReadingCandidatesMultiColumn(
  candidates: IPositionedReadingCandidate[],
  pageWidthPt: number
): IPositionedReadingCandidate[] {
  if (candidates.length <= 1) return [...candidates];

  const minX = Math.min(...candidates.map((c) => c.left));
  const maxX = Math.max(...candidates.map((c) => c.left + c.width));
  const contentSpanW = Math.max(120, maxX - minX, pageWidthPt * 0.5);

  const isFullWidthItem = (c: IPositionedReadingCandidate) => c.width >= contentSpanW * 0.56;

  const resolveBandRecursive = (
    band: IPositionedReadingCandidate[],
    depth = 0
  ): IPositionedReadingCandidate[] => {
    if (band.length <= 1) return [...band];
    if (depth > 8) {
      return [...band].sort((a, b) =>
        Math.abs(a.top - b.top) <= 5 ? a.left - b.left : a.top - b.top
      );
    }

    // 1. Try vertical X-gutter column cut across this band
    const intervals = band
      .map((item) => ({ start: item.left, end: item.left + item.width }))
      .sort((a, b) => a.start - b.start || a.end - b.end);

    const mergedXCols: Array<{ start: number; end: number }> = [];
    for (const iv of intervals) {
      const last = mergedXCols[mergedXCols.length - 1];
      if (last && iv.start <= last.end + 8) {
        last.end = Math.max(last.end, iv.end);
      } else {
        mergedXCols.push({ start: iv.start, end: iv.end });
      }
    }

    if (mergedXCols.length >= 2) {
      const colBuckets: IPositionedReadingCandidate[][] = mergedXCols.map(() => []);
      for (const item of band) {
        const cx = item.left + item.width / 2;
        let colIdx = mergedXCols.findIndex((col) => cx >= col.start - 4 && cx <= col.end + 4);
        if (colIdx < 0) colIdx = 0;
        colBuckets[colIdx].push(item);
      }

      const hasMultiRowColumn = colBuckets.some((bucket) => bucket.length >= 2);
      if (hasMultiRowColumn) {
        const out: IPositionedReadingCandidate[] = [];
        for (const bucket of colBuckets) {
          out.push(...resolveBandRecursive(bucket, depth + 1));
        }
        return out;
      }
    }

    // 2. If no multi-row X-cut was found, look for the largest horizontal Y-whitespace gap (> 8pt)
    const sortedY = [...band].sort((a, b) => a.top - b.top || a.left - b.left);
    let maxRunningBottom = sortedY[0].top + sortedY[0].height;
    let bestSplitIdx = -1;
    let bestYGap = 8;

    const prefixMaxBottom: number[] = new Array(sortedY.length);
    for (let i = 0; i < sortedY.length; i++) {
      maxRunningBottom =
        i === 0
          ? sortedY[i].top + sortedY[i].height
          : Math.max(maxRunningBottom, sortedY[i].top + sortedY[i].height);
      prefixMaxBottom[i] = maxRunningBottom;
    }

    for (let i = 0; i + 1 < sortedY.length; i++) {
      const yGap = sortedY[i + 1].top - prefixMaxBottom[i];
      if (yGap > bestYGap) {
        bestYGap = yGap;
        bestSplitIdx = i + 1;
      }
    }

    if (bestSplitIdx > 0) {
      return [
        ...resolveBandRecursive(sortedY.slice(0, bestSplitIdx), depth + 1),
        ...resolveBandRecursive(sortedY.slice(bestSplitIdx), depth + 1),
      ];
    }

    return sortedY.sort((a, b) =>
      Math.abs(a.top - b.top) <= 5 ? a.left - b.left : a.top - b.top
    );
  };

  // Partition into bands separated by full-width spanning elements
  const byTop = [...candidates].sort((a, b) => a.top - b.top || a.left - b.left);
  const result: IPositionedReadingCandidate[] = [];
  let bandBuffer: IPositionedReadingCandidate[] = [];

  for (const item of byTop) {
    if (isFullWidthItem(item)) {
      if (bandBuffer.length > 0) {
        result.push(...resolveBandRecursive(bandBuffer));
        bandBuffer = [];
      }
      result.push(item);
    } else {
      bandBuffer.push(item);
    }
  }
  if (bandBuffer.length > 0) {
    result.push(...resolveBandRecursive(bandBuffer));
  }

  return result;
}

function buildTableStructureNode(
  el: IPdfTableElement,
  pageIndex: number,
  pageId: string,
  sampleData?: Record<string, unknown>
): IPdfStructureTagNode {
  const cols = el.columns?.length
    ? el.columns
    : [{ id: 'col-1', header: 'Column 1', field: 'col1', widthRatio: 1 }];
  const rawRows = resolveDynamicTableRawRows(el, sampleData);
  const trNodes: IPdfStructureTagNode[] = [];

  if (el.showHead !== false) {
    const thNodes: IPdfStructureTagNode[] = cols.map((col, ci) => ({
      id: `tag-${el.id}-th-${ci}`,
      role: 'TH',
      pageIndex,
      pageId,
      elementId: el.id,
      text: col.header ?? '',
      title: col.header ?? '',
    }));
    trNodes.push({
      id: `tag-${el.id}-tr-head`,
      role: 'TR',
      pageIndex,
      pageId,
      elementId: el.id,
      children: thNodes,
    });
  }

  rawRows.forEach((row, rIdx) => {
    const tdNodes: IPdfStructureTagNode[] = cols.map((col, ci) => ({
      id: `tag-${el.id}-r${rIdx}-td-${ci}`,
      role: 'TD',
      pageIndex,
      pageId,
      elementId: el.id,
      text: formatPdfTableCell(row[ci], col),
    }));
    trNodes.push({
      id: `tag-${el.id}-tr-${rIdx}`,
      role: 'TR',
      pageIndex,
      pageId,
      elementId: el.id,
      children: tdNodes,
    });
  });

  return {
    id: `tag-${el.id}`,
    role: 'Table',
    pageIndex,
    pageId,
    elementId: el.id,
    title: el.name || 'Table',
    ...(el.altText ? { altText: el.altText } : {}),
    bbox: {
      left: el.transform.left,
      top: el.transform.top,
      width: el.transform.width,
      height: el.transform.height,
    },
    children: trNodes,
  };
}

/**
 * Builds a PDF/UA structure tag tree (`IPdfStructureTagNode[]`) across all pages in
 * top-to-bottom, multi-column aware reading order.
 */
export function buildPdfReadingOrderTree(unit: IPdfDocumentData): IPdfStructureTagNode[] {
  const allNodes: IPdfStructureTagNode[] = [];
  const suppressedSet = new Set(unit.editState.suppressedSourceIds ?? []);
  const layersById = new Map((unit.layers ?? []).map((l) => [l.id, l]));
  const sampleData = unit.metadata?.sampleData;
  const rawSpansByPage: Record<string, IPdfNativeTextSpan[]> =
    unit.metadata?.nativeTextSpansByPage ?? unit.editState.nativeTextSpansByPage ?? {};

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageMeta = unit.document.pages[pageId];
    const pageWidthPt = pageMeta?.pageSize?.width ?? unit.document.pageSize.width ?? 595.28;
    const candidates: IPositionedReadingCandidate[] = [];

    // 1. Native base-PDF text spans (non-suppressed)
    for (const sp of rawSpansByPage[pageId] ?? []) {
      if (sp.suppressed || suppressedSet.has(sp.id)) continue;
      const txt = (sp.text ?? '').trim();
      if (!txt) continue;
      const fs = sp.fontSize || 11;
      const hLevel = resolveHeadingLevelForText(fs, fs >= 15);
      const role: PdfStructureTagRole = hLevel ? (`H${hLevel}` as PdfStructureTagRole) : 'P';
      candidates.push({
        left: sp.left,
        top: sp.top,
        width: sp.width,
        height: sp.height,
        node: {
          id: `tag-span-${sp.id}`,
          role,
          pageIndex,
          pageId,
          spanId: sp.id,
          text: txt,
          ...(hLevel ? { headingLevel: hLevel } : {}),
          bbox: { left: sp.left, top: sp.top, width: sp.width, height: sp.height },
        },
      });
    }

    // 2. Overlay page elements
    const elMap = unit.editState.elementsByPage[pageId] ?? {};
    const elOrder = unit.editState.elementOrderByPage[pageId] ?? Object.keys(elMap);

    for (const elId of elOrder) {
      const el = elMap[elId];
      if (!el || el.hidden) continue;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer && layer.visible === false && layer.printable === false) continue;
      }

      const bbox = {
        left: el.transform.left,
        top: el.transform.top,
        width: el.transform.width,
        height: el.transform.height,
      };

      if (isInteractiveFormElement(el)) {
        const label = resolveFormElementAccessibleLabel(el);
        const fieldTitle = el.formFieldName || el.fieldKey || el.name || el.id;
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'Form',
            pageIndex,
            pageId,
            elementId: el.id,
            title: fieldTitle,
            ...(label ? { altText: label } : {}),
            bbox,
          },
        });
        continue;
      }

      if (el.type === PdfElementType.TEXT) {
        const txt = (el.content ?? '').trim();
        const fs = el.style?.fontSize ?? 12;
        const isBold = el.style?.fontWeight === 'bold';
        const hLevel = resolveHeadingLevelForText(fs, isBold, el.metadata);
        const role: PdfStructureTagRole = hLevel ? (`H${hLevel}` as PdfStructureTagRole) : 'P';
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role,
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.name,
            text: txt,
            ...(el.altText ? { altText: el.altText } : {}),
            ...(hLevel ? { headingLevel: hLevel } : {}),
            bbox,
          },
        });
      } else if (el.type === PdfElementType.LIST) {
        const liNodes: IPdfStructureTagNode[] = (el.items ?? []).map((item, idx) => ({
          id: `tag-${el.id}-li-${idx}`,
          role: 'LI',
          pageIndex,
          pageId,
          elementId: el.id,
          text: item,
        }));
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'L',
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.name || 'List',
            bbox,
            children: liNodes,
          },
        });
      } else if (el.type === PdfElementType.TABLE) {
        candidates.push({
          ...bbox,
          node: buildTableStructureNode(el, pageIndex, pageId, sampleData),
        });
      } else if (
        el.type === PdfElementType.IMAGE ||
        el.type === PdfElementType.SVG ||
        el.type === PdfElementType.STAMP
      ) {
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'Figure',
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.name,
            ...(el.altText?.trim() ? { altText: el.altText.trim() } : {}),
            bbox,
          },
        });
      } else if (el.type === PdfElementType.QRCODE || el.type === PdfElementType.BARCODE) {
        const fallbackCodeAlt =
          el.type === PdfElementType.BARCODE
            ? `${el.barcodeFormat || 'BARCODE'}: ${el.content}`
            : `QR Code: ${el.content}`;
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'Figure',
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.name || (el.type === PdfElementType.BARCODE ? 'Barcode' : 'QR Code'),
            altText: el.altText?.trim() || fallbackCodeAlt,
            bbox,
          },
        });
      } else if (el.type === PdfElementType.ANNOTATION) {
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'Annot',
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.author || el.name,
            text: el.comment ?? '',
            bbox,
          },
        });
      } else if (el.altText?.trim()) {
        candidates.push({
          ...bbox,
          node: {
            id: `tag-${el.id}`,
            role: 'Figure',
            pageIndex,
            pageId,
            elementId: el.id,
            title: el.name,
            altText: el.altText.trim(),
            bbox,
          },
        });
      }
    }

    const ordered = sortReadingCandidatesMultiColumn(candidates, pageWidthPt);
    for (const item of ordered) {
      allNodes.push(item.node);
    }
  });

  return allNodes;
}

/**
 * Inspects an `IPdfDocumentData` unit against PDF/UA & WCAG 2.1 AA accessibility checks:
 * - `MISSING_DOCUMENT_TITLE`
 * - `MISSING_DOCUMENT_LANG`
 * - `FIGURE_MISSING_ALT_TEXT`
 * - `FORM_FIELD_MISSING_LABEL`
 * - `LOW_TEXT_CONTRAST` (< 4.5:1)
 * - `HEADING_ORDER_SKIP` (e.g. H1 -> H3)
 */
export function inspectPdfAccessibility(unit: IPdfDocumentData): IPdfAccessibilityReport {
  const issues: IPdfAccessibilityIssue[] = [];
  const effectiveTitle = resolveDocumentEffectiveTitle(unit);
  const effectiveLang = resolveDocumentExplicitLang(unit);
  const taggedPdf = Boolean(
    unit.accessibilityTagged ??
      unit.document?.metadata?.taggedPdf ??
      unit.metadata?.taggedPdf ??
      unit.metadata?.accessibilityTagged
  );

  if (!effectiveTitle) {
    issues.push({
      code: 'MISSING_DOCUMENT_TITLE',
      severity: 'error',
      message: 'Document is missing a descriptive title required for PDF/UA DisplayDocTitle.',
    });
  }

  if (!effectiveLang) {
    issues.push({
      code: 'MISSING_DOCUMENT_LANG',
      severity: 'error',
      message: 'Document is missing a primary natural language (/Lang, e.g. "zh-CN" or "en-US").',
    });
  }

  const layersById = new Map((unit.layers ?? []).map((l) => [l.id, l]));

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageMeta = unit.document.pages[pageId];
    const pageBg = pageMeta?.backgroundColor || '#FFFFFF';
    const elMap = unit.editState.elementsByPage[pageId] ?? {};
    const elOrder = unit.editState.elementOrderByPage[pageId] ?? Object.keys(elMap);

    for (const elId of elOrder) {
      const el = elMap[elId];
      if (!el || el.hidden) continue;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer && layer.visible === false && layer.printable === false) continue;
      }

      // 1. Figures / Images / Stamps without altText
      if (
        el.type === PdfElementType.IMAGE ||
        el.type === PdfElementType.SVG ||
        el.type === PdfElementType.STAMP
      ) {
        if (!el.altText || !el.altText.trim()) {
          issues.push({
            code: 'FIGURE_MISSING_ALT_TEXT',
            severity: 'error',
            pageIndex,
            pageId,
            elementId: el.id,
            message: `${el.type.toUpperCase()} element "${el.name || el.id}" on page ${pageIndex + 1} is missing altText (/Alt).`,
          });
        }
      }

      // 2. Interactive form fields without accessible label/tooltip
      if (isInteractiveFormElement(el)) {
        const label = resolveFormElementAccessibleLabel(el);
        if (!label) {
          issues.push({
            code: 'FORM_FIELD_MISSING_LABEL',
            severity: 'error',
            pageIndex,
            pageId,
            elementId: el.id,
            message: `Interactive form field "${el.formFieldName || el.fieldKey || el.name || el.id}" on page ${pageIndex + 1} is missing an accessible label or tooltip.`,
          });
        }
      }

      // 3. Low text-to-background contrast (< 4.5:1)
      if (el.type === PdfElementType.TEXT && (el.content ?? '').trim().length > 0) {
        const fgColor = el.style?.color ?? '#1B1C1F';
        const rawBg = el.style?.backgroundColor;
        const effectiveBg =
          rawBg && rawBg !== 'transparent' && rawBg !== 'none' ? rawBg : pageBg;
        const ratio = computeWcagContrastRatio(fgColor, effectiveBg);
        if (ratio < 4.5) {
          issues.push({
            code: 'LOW_TEXT_CONTRAST',
            severity: 'warning',
            pageIndex,
            pageId,
            elementId: el.id,
            contrastRatio: ratio,
            expectedMinContrast: 4.5,
            message: `Text element "${el.name || el.id}" on page ${pageIndex + 1} has contrast ratio ${ratio}:1 (minimum 4.5:1).`,
          });
        }
      } else if (el.type === PdfElementType.LIST && (el.items ?? []).length > 0) {
        const fgColor = el.style?.color ?? '#1B1C1F';
        const rawBg = el.style?.backgroundColor;
        const effectiveBg =
          rawBg && rawBg !== 'transparent' && rawBg !== 'none' ? rawBg : pageBg;
        const ratio = computeWcagContrastRatio(fgColor, effectiveBg);
        if (ratio < 4.5) {
          issues.push({
            code: 'LOW_TEXT_CONTRAST',
            severity: 'warning',
            pageIndex,
            pageId,
            elementId: el.id,
            contrastRatio: ratio,
            expectedMinContrast: 4.5,
            message: `List element "${el.name || el.id}" on page ${pageIndex + 1} has contrast ratio ${ratio}:1 (minimum 4.5:1).`,
          });
        }
      }
    }
  });

  // 4. Skipped heading hierarchy in reading order (e.g. H1 -> H3)
  const tagTree = buildPdfReadingOrderTree(unit);
  let prevHeadingLevel = 0;
  for (const node of tagTree) {
    if (node.headingLevel) {
      if (prevHeadingLevel > 0 && node.headingLevel > prevHeadingLevel + 1) {
        issues.push({
          code: 'HEADING_ORDER_SKIP',
          severity: 'warning',
          pageIndex: node.pageIndex,
          pageId: node.pageId,
          elementId: node.elementId,
          headingFromLevel: prevHeadingLevel,
          headingToLevel: node.headingLevel,
          message: `Heading hierarchy skipped from H${prevHeadingLevel} to H${node.headingLevel} on page ${node.pageIndex + 1}.`,
        });
      }
      prevHeadingLevel = node.headingLevel;
    }
  }

  const compliant = issues.length === 0;
  const penalty = issues.reduce((sum, issue) => sum + (issue.severity === 'error' ? 18 : 10), 0);
  const score = Math.max(0, Math.min(100, 100 - penalty));

  return {
    compliant,
    valid: compliant,
    score,
    ...(effectiveTitle ? { title: effectiveTitle } : {}),
    ...(effectiveLang ? { lang: effectiveLang } : {}),
    taggedPdf,
    issues,
    tagTree,
  };
}

function buildFallbackAltTextForFigure(el: IPdfPageElement): string {
  if (el.type === PdfElementType.STAMP) {
    const parts = [el.primaryText, el.secondaryText, el.signer].filter(Boolean);
    return parts.length > 0 ? `Approval stamp: ${parts.join(' - ')}` : `Official stamp (${el.name || el.id})`;
  }
  if (el.type === PdfElementType.SVG) {
    return el.name && el.name !== 'SVG' ? `Vector graphic: ${el.name}` : `Vector graphic (${el.id})`;
  }
  if (el.type === PdfElementType.IMAGE) {
    return el.name && el.name !== 'Image' ? `Image: ${el.name}` : `Document figure (${el.id})`;
  }
  return el.name || `Figure (${el.id})`;
}

/**
 * Automatically remediates PDF/UA accessibility issues on a cloned `IPdfDocumentData` unit:
 * populates missing document title & `/Lang`, enables `taggedPdf` / `accessibilityTagged`,
 * generates fallback `altText` & form field accessible labels, fixes low contrast text colors,
 * and repairs skipped heading levels.
 */
export function autoFixPdfAccessibilityUnit(
  unit: IPdfDocumentData,
  options?: IPdfAutoFixAccessibilityOptions
): IPdfDocumentData {
  const next = Tools.deepClone(unit);
  const defaultLang = normalizePdfBcp47Lang(options?.defaultLang) || 'zh-CN';
  const generateFallbackAltText = options?.generateFallbackAltText !== false;

  // 1. Ensure descriptive document title
  if (!resolveDocumentEffectiveTitle(next)) {
    let derivedTitle = next.sourceDocumentRef?.fileName?.replace(/\.pdf$/i, '').trim() || '';
    if (!derivedTitle) {
      for (const pid of next.document.pageOrder) {
        const els = Object.values(next.editState.elementsByPage[pid] ?? {});
        const firstText = els.find(
          (e) => !e.hidden && e.type === PdfElementType.TEXT && (e.content ?? '').trim().length > 0
        );
        if (firstText && firstText.type === PdfElementType.TEXT) {
          derivedTitle = firstText.content.trim().split('\n')[0].slice(0, 60).trim();
          break;
        }
      }
    }
    next.name = derivedTitle || 'Accessible PDF Document';
  }

  // 2. Ensure document `/Lang` and tagged PDF flags
  const existingLang = resolveDocumentExplicitLang(next) || defaultLang;
  if (!next.locale) {
    next.locale = existingLang.toLowerCase().startsWith('en')
      ? LocaleType.EN_US
      : LocaleType.ZH_CN;
  }
  next.accessibilityTagged = true;
  next.metadata = {
    ...(next.metadata ?? {}),
    lang: existingLang,
    accessibilityTagged: true,
    taggedPdf: true,
  };
  next.document.metadata = {
    ...(next.document.metadata ?? {}),
    lang: existingLang,
    taggedPdf: true,
  };

  // 3. Fix missing figure altText, missing form labels, and low text contrast
  for (const pageId of next.document.pageOrder) {
    const pageMeta = next.document.pages[pageId];
    const pageBg = pageMeta?.backgroundColor || '#FFFFFF';
    const elMap = next.editState.elementsByPage[pageId] ?? {};

    for (const el of Object.values(elMap)) {
      if (!el || el.hidden) continue;

      if (
        generateFallbackAltText &&
        (el.type === PdfElementType.IMAGE ||
          el.type === PdfElementType.SVG ||
          el.type === PdfElementType.STAMP) &&
        (!el.altText || !el.altText.trim())
      ) {
        el.altText = buildFallbackAltTextForFigure(el);
      }

      if (isInteractiveFormElement(el) && !resolveFormElementAccessibleLabel(el)) {
        const rawField =
          el.formFieldName ||
          el.fieldKey ||
          el.bindingField ||
          (el.name && el.name !== 'Text' ? el.name : '') ||
          el.id;
        const friendlyLabel = rawField.replace(/[_.-]+/g, ' ').trim() || 'Form input field';
        el.altText = friendlyLabel;
        el.metadata = {
          ...(el.metadata ?? {}),
          tooltip: friendlyLabel,
        };
        if (el.type === PdfElementType.CHECKBOX && !el.label?.trim()) {
          el.label = friendlyLabel;
        } else if (el.type === PdfElementType.SIGNATURE && !el.label?.trim()) {
          el.label = friendlyLabel;
        }
      }

      if (
        (el.type === PdfElementType.TEXT && (el.content ?? '').trim().length > 0) ||
        (el.type === PdfElementType.LIST && (el.items ?? []).length > 0)
      ) {
        const fgColor = el.style?.color ?? '#1B1C1F';
        const rawBg = el.style?.backgroundColor;
        const effectiveBg =
          rawBg && rawBg !== 'transparent' && rawBg !== 'none' ? rawBg : pageBg;
        if (computeWcagContrastRatio(fgColor, effectiveBg) < 4.5) {
          const parsedBg = parsePdfColorWithAlpha(effectiveBg) ?? { r: 1, g: 1, b: 1, a: 1 };
          const bgLum = relativeLuminance(parsedBg.r, parsedBg.g, parsedBg.b);
          const highContrastFg = bgLum > 0.45 ? '#1B1C1F' : '#FFFFFF';
          el.style = {
            ...(el.style ?? {}),
            color: highContrastFg,
          };
        }
      }
    }
  }

  // 4. Normalize skipped heading levels in reading order
  const orderedNodes = buildPdfReadingOrderTree(next);
  let prevHeadingLevel = 0;
  for (const node of orderedNodes) {
    if (!node.headingLevel) continue;
    let targetLevel = node.headingLevel;
    if (prevHeadingLevel > 0 && targetLevel > prevHeadingLevel + 1) {
      targetLevel = Math.min(6, prevHeadingLevel + 1) as 1 | 2 | 3 | 4 | 5 | 6;
      if (node.pageId && node.elementId) {
        const targetEl = next.editState.elementsByPage[node.pageId]?.[node.elementId];
        if (targetEl) {
          targetEl.metadata = {
            ...(targetEl.metadata ?? {}),
            headingLevel: targetLevel,
          };
        }
      }
    }
    prevHeadingLevel = targetLevel;
  }

  next.rev = (next.rev || 1) + 1;
  return next;
}
