import { generateRandomId, Tools } from '@univerjs/core';
import {
  PDFArray,
  PDFCheckBox,
  PDFDict,
  PDFDocument,
  PDFDropdown,
  PDFHexString,
  PDFName,
  PDFNumber,
  type PDFObject,
  PDFOptionList,
  PDFRadioGroup,
  PDFRef,
  PDFString,
  PDFTextField,
} from 'pdf-lib';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfDocumentData,
  type IPdfNativeTextSpan,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  mmToPt,
  type PdfDateTimeKind,
  PdfElementType,
  ptToMm,
} from '../types/pdf-data';
import { extractPdfFormValues, fillPdfFormValues, formatPdfTableCell } from './pdf-exporter';
import { extractNativeTextSpansFromPdfBytes, rectsIntersect } from './pdf-native-text';

export const PDF_DIFF_COLORS = {
  added: '#16A34A',
  removed: '#DC2626',
  modified: '#2C53F1',
  moved: '#2C53F1',
} as const;

export interface IPdfElementDiffItem {
  pageIndex: number;
  id: string;
  status: 'added' | 'removed' | 'modified' | 'moved';
  summary: string;
  color: string;
}

export interface IPdfTextDiffItem {
  pageIndex: number;
  before: string;
  after: string;
  xMm: number;
  yMm: number;
  status: 'added' | 'removed' | 'modified';
  color?: string;
}

export interface IPdfComparisonResult {
  identical: boolean;
  pageCountBefore: number;
  pageCountAfter: number;
  pageCountChanged: boolean;
  addedPages: number[];
  removedPages: number[];
  elementDiffs: IPdfElementDiffItem[];
  textDiffs: IPdfTextDiffItem[];
}

export interface IPdfFormFieldIssue {
  pageIndex: number;
  pageId: string;
  elementId: string;
  fieldName: string;
  reason: 'required' | 'pattern';
  message: string;
}

export interface IPdfFormValidationResult {
  valid: boolean;
  issues: IPdfFormFieldIssue[];
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function summarizeElementText(el: IPdfPageElement): string {
  if (el.type === PdfElementType.TEXT) return el.content ?? '';
  if (el.type === PdfElementType.DATE_TIME) return el.value ?? '';
  if (el.type === PdfElementType.CHECKBOX) return `${el.label ?? ''}:${el.checked ? 'true' : 'false'}`;
  if (el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT) return el.value ?? '';
  if (el.type === PdfElementType.SIGNATURE) return el.signerName ?? el.label ?? '';
  if (el.type === PdfElementType.LIST) return (el.items ?? []).join(' | ');
  if (el.type === PdfElementType.QRCODE || el.type === PdfElementType.BARCODE) return el.content ?? '';
  if (el.type === PdfElementType.TABLE) {
    const head = el.columns.map((c) => c.header).join(',');
    const body = (el.rows ?? []).map((r) => r.join(',')).join(';');
    return `${head}|${body}`;
  }
  if (el.type === PdfElementType.STAMP) return `${el.primaryText} ${el.secondaryText ?? ''}`.trim();
  if (el.type === PdfElementType.ANNOTATION) return el.comment ?? el.annotationType;
  if (el.type === PdfElementType.REDACTION) return el.overlayLabel ?? '[REDACTED]';
  return '';
}

function canonicalElementContentSignature(el: IPdfPageElement): string {
  const clone: Record<string, unknown> = { ...Tools.deepClone(el) };
  delete clone.id;
  delete clone.transform;
  delete clone.metadata;
  return JSON.stringify(clone);
}

function hasGeometryChanged(a: IPdfPageElement, b: IPdfPageElement, tolPt = 0.5): boolean {
  const ta = a.transform;
  const tb = b.transform;
  return (
    Math.abs(ta.left - tb.left) > tolPt ||
    Math.abs(ta.top - tb.top) > tolPt ||
    Math.abs(ta.width - tb.width) > tolPt ||
    Math.abs(ta.height - tb.height) > tolPt ||
    Math.abs((ta.angle ?? 0) - (tb.angle ?? 0)) > tolPt
  );
}

/**
 * Compares two `IPdfDocumentData` snapshots page-by-page across both overlay elements and native text spans.
 */
export function comparePdfUnits(
  beforeUnit: IPdfDocumentData,
  afterUnit: IPdfDocumentData
): IPdfComparisonResult {
  const beforeOrder = beforeUnit.document.pageOrder ?? [];
  const afterOrder = afterUnit.document.pageOrder ?? [];
  const pageCountBefore = beforeOrder.length;
  const pageCountAfter = afterOrder.length;
  const pageCountChanged = pageCountBefore !== pageCountAfter;

  const addedPages: number[] = [];
  const removedPages: number[] = [];
  const elementDiffs: IPdfElementDiffItem[] = [];
  const textDiffs: IPdfTextDiffItem[] = [];

  for (let i = pageCountBefore; i < pageCountAfter; i++) {
    addedPages.push(i);
  }
  for (let i = pageCountAfter; i < pageCountBefore; i++) {
    removedPages.push(i);
  }

  const beforeNativeMap =
    beforeUnit.metadata?.nativeTextSpansByPage ?? beforeUnit.editState.nativeTextSpansByPage ?? {};
  const afterNativeMap =
    afterUnit.metadata?.nativeTextSpansByPage ?? afterUnit.editState.nativeTextSpansByPage ?? {};
  const beforeSuppressed = new Set(beforeUnit.editState.suppressedSourceIds ?? []);
  const afterSuppressed = new Set(afterUnit.editState.suppressedSourceIds ?? []);

  const maxPages = Math.max(pageCountBefore, pageCountAfter);

  for (let pIdx = 0; pIdx < maxPages; pIdx++) {
    const bPageId = beforeOrder[pIdx];
    const aPageId = afterOrder[pIdx];

    const bElsMap = bPageId ? (beforeUnit.editState.elementsByPage[bPageId] ?? {}) : {};
    const aElsMap = aPageId ? (afterUnit.editState.elementsByPage[aPageId] ?? {}) : {};
    const bOrder = bPageId
      ? (beforeUnit.editState.elementOrderByPage[bPageId] ?? Object.keys(bElsMap))
      : [];
    const aOrder = aPageId
      ? (afterUnit.editState.elementOrderByPage[aPageId] ?? Object.keys(aElsMap))
      : [];

    const bList = bOrder.map((id) => bElsMap[id]).filter((el): el is IPdfPageElement => Boolean(el && !el.hidden));
    const aList = aOrder.map((id) => aElsMap[id]).filter((el): el is IPdfPageElement => Boolean(el && !el.hidden));

    if (!bPageId && aPageId) {
      for (const el of aList) {
        const txt = summarizeElementText(el);
        elementDiffs.push({
          pageIndex: pIdx,
          id: el.id,
          status: 'added',
          summary: `Added ${el.type} (${el.name || el.id}) on added page ${pIdx + 1}`,
          color: PDF_DIFF_COLORS.added,
        });
        if (txt) {
          textDiffs.push({
            pageIndex: pIdx,
            before: '',
            after: txt,
            xMm: ptToMm(el.transform.left),
            yMm: ptToMm(el.transform.top),
            status: 'added',
            color: PDF_DIFF_COLORS.added,
          });
        }
      }
      for (const sp of (afterNativeMap[aPageId] ?? []).filter((s) => !s.suppressed && !afterSuppressed.has(s.id))) {
        textDiffs.push({
          pageIndex: pIdx,
          before: '',
          after: sp.text,
          xMm: ptToMm(sp.left),
          yMm: ptToMm(sp.top),
          status: 'added',
          color: PDF_DIFF_COLORS.added,
        });
      }
      continue;
    }

    if (bPageId && !aPageId) {
      for (const el of bList) {
        const txt = summarizeElementText(el);
        elementDiffs.push({
          pageIndex: pIdx,
          id: el.id,
          status: 'removed',
          summary: `Removed ${el.type} (${el.name || el.id}) from removed page ${pIdx + 1}`,
          color: PDF_DIFF_COLORS.removed,
        });
        if (txt) {
          textDiffs.push({
            pageIndex: pIdx,
            before: txt,
            after: '',
            xMm: ptToMm(el.transform.left),
            yMm: ptToMm(el.transform.top),
            status: 'removed',
            color: PDF_DIFF_COLORS.removed,
          });
        }
      }
      for (const sp of (beforeNativeMap[bPageId] ?? []).filter((s) => !s.suppressed && !beforeSuppressed.has(s.id))) {
        textDiffs.push({
          pageIndex: pIdx,
          before: sp.text,
          after: '',
          xMm: ptToMm(sp.left),
          yMm: ptToMm(sp.top),
          status: 'removed',
          color: PDF_DIFF_COLORS.removed,
        });
      }
      continue;
    }

    // Match elements on common page by ID first, then by (type + fieldName) fallback
    const matchedBeforeIds = new Set<string>();
    const matchedAfterIds = new Set<string>();
    const pairs: Array<{ before: IPdfPageElement; after: IPdfPageElement }> = [];

    const aById = new Map(aList.map((e) => [e.id, e]));
    for (const bEl of bList) {
      const exact = aById.get(bEl.id);
      if (exact) {
        matchedBeforeIds.add(bEl.id);
        matchedAfterIds.add(exact.id);
        pairs.push({ before: bEl, after: exact });
      }
    }

    for (const bEl of bList) {
      if (matchedBeforeIds.has(bEl.id)) continue;
      const bField = bEl.formFieldName || bEl.fieldKey || bEl.bindingField;
      const candidate = aList.find((aEl) => {
        if (matchedAfterIds.has(aEl.id) || aEl.type !== bEl.type) return false;
        const aField = aEl.formFieldName || aEl.fieldKey || aEl.bindingField;
        if (bField && aField && bField === aField) return true;
        return (
          Math.abs(aEl.transform.left - bEl.transform.left) <= 4 &&
          Math.abs(aEl.transform.top - bEl.transform.top) <= 4
        );
      });
      if (candidate) {
        matchedBeforeIds.add(bEl.id);
        matchedAfterIds.add(candidate.id);
        pairs.push({ before: bEl, after: candidate });
      }
    }

    for (const { before: bEl, after: aEl } of pairs) {
      const contentChanged = canonicalElementContentSignature(bEl) !== canonicalElementContentSignature(aEl);
      const moved = hasGeometryChanged(bEl, aEl);
      const bTxt = summarizeElementText(bEl);
      const aTxt = summarizeElementText(aEl);

      if (contentChanged) {
        elementDiffs.push({
          pageIndex: pIdx,
          id: aEl.id,
          status: 'modified',
          summary:
            bTxt !== aTxt
              ? `Modified ${aEl.type} "${aEl.name || aEl.id}": "${bTxt}" -> "${aTxt}"`
              : `Modified ${aEl.type} "${aEl.name || aEl.id}" properties`,
          color: PDF_DIFF_COLORS.modified,
        });
        if (bTxt !== aTxt) {
          textDiffs.push({
            pageIndex: pIdx,
            before: bTxt,
            after: aTxt,
            xMm: ptToMm(aEl.transform.left),
            yMm: ptToMm(aEl.transform.top),
            status: 'modified',
            color: PDF_DIFF_COLORS.modified,
          });
        }
      } else if (moved) {
        elementDiffs.push({
          pageIndex: pIdx,
          id: aEl.id,
          status: 'moved',
          summary: `Moved ${aEl.type} "${aEl.name || aEl.id}" from (${ptToMm(bEl.transform.left)}, ${ptToMm(bEl.transform.top)})mm to (${ptToMm(aEl.transform.left)}, ${ptToMm(aEl.transform.top)})mm`,
          color: PDF_DIFF_COLORS.moved,
        });
      }
    }

    for (const bEl of bList) {
      if (matchedBeforeIds.has(bEl.id)) continue;
      const bTxt = summarizeElementText(bEl);
      elementDiffs.push({
        pageIndex: pIdx,
        id: bEl.id,
        status: 'removed',
        summary: `Removed ${bEl.type} "${bEl.name || bEl.id}"`,
        color: PDF_DIFF_COLORS.removed,
      });
      if (bTxt) {
        textDiffs.push({
          pageIndex: pIdx,
          before: bTxt,
          after: '',
          xMm: ptToMm(bEl.transform.left),
          yMm: ptToMm(bEl.transform.top),
          status: 'removed',
          color: PDF_DIFF_COLORS.removed,
        });
      }
    }

    for (const aEl of aList) {
      if (matchedAfterIds.has(aEl.id)) continue;
      const aTxt = summarizeElementText(aEl);
      elementDiffs.push({
        pageIndex: pIdx,
        id: aEl.id,
        status: 'added',
        summary: `Added ${aEl.type} "${aEl.name || aEl.id}"`,
        color: PDF_DIFF_COLORS.added,
      });
      if (aTxt) {
        textDiffs.push({
          pageIndex: pIdx,
          before: '',
          after: aTxt,
          xMm: ptToMm(aEl.transform.left),
          yMm: ptToMm(aEl.transform.top),
          status: 'added',
          color: PDF_DIFF_COLORS.added,
        });
      }
    }

    // Compare non-suppressed native text spans on common page
    const bSpans = (beforeNativeMap[bPageId] ?? []).filter((s) => !s.suppressed && !beforeSuppressed.has(s.id));
    const aSpans = (afterNativeMap[aPageId] ?? []).filter((s) => !s.suppressed && !afterSuppressed.has(s.id));
    const usedASpans = new Set<number>();
    const usedBSpans = new Set<number>();

    // Pass 1: exact text + close position
    bSpans.forEach((bs, bi) => {
      const exactIdx = aSpans.findIndex(
        (as, ai) =>
          !usedASpans.has(ai) &&
          as.text === bs.text &&
          Math.abs(as.left - bs.left) <= 12 &&
          Math.abs(as.top - bs.top) <= 8
      );
      if (exactIdx >= 0) {
        usedBSpans.add(bi);
        usedASpans.add(exactIdx);
      }
    });

    // Pass 2: same position/baseline modified text
    bSpans.forEach((bs, bi) => {
      if (usedBSpans.has(bi)) return;
      const modIdx = aSpans.findIndex(
        (as, ai) =>
          !usedASpans.has(ai) &&
          Math.abs(as.top - bs.top) <= 6 &&
          Math.abs(as.left - bs.left) <= 36
      );
      if (modIdx >= 0) {
        const as = aSpans[modIdx];
        usedBSpans.add(bi);
        usedASpans.add(modIdx);
        if (bs.text !== as.text) {
          textDiffs.push({
            pageIndex: pIdx,
            before: bs.text,
            after: as.text,
            xMm: ptToMm(as.left),
            yMm: ptToMm(as.top),
            status: 'modified',
            color: PDF_DIFF_COLORS.modified,
          });
        }
      }
    });

    // Pass 3: remaining unmatched native spans
    bSpans.forEach((bs, bi) => {
      if (usedBSpans.has(bi)) return;
      textDiffs.push({
        pageIndex: pIdx,
        before: bs.text,
        after: '',
        xMm: ptToMm(bs.left),
        yMm: ptToMm(bs.top),
        status: 'removed',
        color: PDF_DIFF_COLORS.removed,
      });
    });

    aSpans.forEach((as, ai) => {
      if (usedASpans.has(ai)) return;
      textDiffs.push({
        pageIndex: pIdx,
        before: '',
        after: as.text,
        xMm: ptToMm(as.left),
        yMm: ptToMm(as.top),
        status: 'added',
        color: PDF_DIFF_COLORS.added,
      });
    });
  }

  const identical = !pageCountChanged && elementDiffs.length === 0 && textDiffs.length === 0;

  return {
    identical,
    pageCountBefore,
    pageCountAfter,
    pageCountChanged,
    addedPages,
    removedPages,
    elementDiffs,
    textDiffs,
  };
}

/**
 * Compares two raw PDF binaries (`Uint8Array`) page-by-page across extracted native text spans and AcroForm widgets.
 */
export async function comparePdfBytes(
  beforePdfBytes: Uint8Array,
  afterPdfBytes: Uint8Array
): Promise<IPdfComparisonResult> {
  const [unitBefore, unitAfter] = await Promise.all([
    importAcroFormPdfToUnit(beforePdfBytes, { unitId: 'cmp-before', title: 'Before' }),
    importAcroFormPdfToUnit(afterPdfBytes, { unitId: 'cmp-after', title: 'After' }),
  ]);
  return comparePdfUnits(unitBefore, unitAfter);
}

function decodePdfNameOrText(obj: unknown): string {
  if (!obj) return '';
  if (obj instanceof PDFHexString || obj instanceof PDFString) {
    return obj.decodeText();
  }
  if (obj instanceof PDFName) {
    return obj.decodeText();
  }
  return String(obj);
}

function lookupInheritedDictEntry(doc: PDFDocument, dict: PDFDict, key: string): PDFObject | undefined {
  let cur: PDFDict | undefined = dict;
  let guard = 0;
  while (cur && guard < 12) {
    const val = cur.get(PDFName.of(key));
    if (val !== undefined) return val;
    cur = doc.context.lookupMaybe(cur.get(PDFName.of('Parent')), PDFDict);
    guard++;
  }
  return undefined;
}

function resolveFullFieldName(doc: PDFDocument, dict: PDFDict): string {
  const parts: string[] = [];
  let cur: PDFDict | undefined = dict;
  let guard = 0;
  while (cur && guard < 12) {
    const tObj = cur.get(PDFName.of('T'));
    const part = decodePdfNameOrText(tObj).trim();
    if (part) parts.unshift(part);
    cur = doc.context.lookupMaybe(cur.get(PDFName.of('Parent')), PDFDict);
    guard++;
  }
  return parts.join('.');
}

function parseRectBottomUpToTopDownMm(
  rectArr: PDFArray | undefined,
  mediaBox: { x: number; y: number; width: number; height: number }
): { xMm: number; yMm: number; widthMm: number; heightMm: number; leftPt: number; topPt: number; widthPt: number; heightPt: number } | null {
  if (!rectArr || rectArr.size() < 4) return null;
  const nums: number[] = [];
  for (let i = 0; i < 4; i++) {
    const item = rectArr.get(i);
    nums.push(item instanceof PDFNumber ? item.asNumber() : Number(String(item)) || 0);
  }
  const x1 = Math.min(nums[0], nums[2]) - mediaBox.x;
  const y1 = Math.min(nums[1], nums[3]) - mediaBox.y;
  const widthPt = Math.max(4, Math.abs(nums[2] - nums[0]));
  const heightPt = Math.max(4, Math.abs(nums[3] - nums[1]));
  const leftPt = Math.max(0, x1);
  const topPt = Math.max(0, mediaBox.height - y1 - heightPt);

  const xMm = ptToMm(leftPt);
  const yMm = ptToMm(topPt);
  const widthMm = ptToMm(widthPt);
  const heightMm = ptToMm(heightPt);

  return {
    xMm,
    yMm,
    widthMm,
    heightMm,
    leftPt: mmToPt(xMm),
    topPt: mmToPt(yMm),
    widthPt: mmToPt(widthMm),
    heightPt: mmToPt(heightMm),
  };
}

/**
 * Parses an existing interactive AcroForm PDF (`Uint8Array`), converting `/AcroForm` `/Fields` &
 * page `/Annots` `/Subtype /Widget` (`/FT /Tx`, `/FT /Btn`, `/FT /Ch`, `/FT /Sig`) bottom-up `/Rect`
 * points into top-down millimeter-aligned editable Univer PDF elements while keeping `pdfBytes` as `basePdf`.
 */
export async function importAcroFormPdfToUnit(
  pdfBytes: Uint8Array,
  options?: { unitId?: string; title?: string }
): Promise<IPdfDocumentData> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const rawPages = doc.getPages();
  const pageCount = Math.max(1, rawPages.length);
  const dataUri = `data:application/pdf;base64,${bytesToBase64(pdfBytes)}`;

  const pages: Record<string, IPdfPage> = {};
  const pageOrder: string[] = [];
  const elementsByPage: Record<string, Record<string, IPdfPageElement>> = {};
  const elementOrderByPage: Record<string, string[]> = {};
  const pageRefToIndex = new Map<string, number>();
  const annotRefToPageIndex = new Map<string, number>();

  const refKey = (r: PDFRef) => `${r.objectNumber}:${r.generationNumber}`;

  const pageMediaBoxes: Array<{ x: number; y: number; width: number; height: number }> = [];
  for (let i = 0; i < pageCount; i++) {
    const pid = `page-${generateRandomId(6)}`;
    pageOrder.push(pid);
    elementsByPage[pid] = {};
    elementOrderByPage[pid] = [];

    if (rawPages[i]) {
      const mb = rawPages[i].getMediaBox();
      pageMediaBoxes.push(mb);
      pageRefToIndex.set(refKey(rawPages[i].ref), i);
      const annots = rawPages[i].node.Annots();
      if (annots) {
        for (let ai = 0; ai < annots.size(); ai++) {
          const item = annots.get(ai);
          if (item instanceof PDFRef) {
            annotRefToPageIndex.set(refKey(item), i);
          }
        }
      }
      pages[pid] = {
        id: pid,
        title: `Page ${i + 1}`,
        sourcePageNumber: i + 1,
        pageSize: { width: mb.width, height: mb.height, preset: 'CUSTOM' },
        backgroundColor: '#ffffff',
      };
    } else {
      pageMediaBoxes.push({ x: 0, y: 0, width: 595.28, height: 841.89 });
      pages[pid] = {
        id: pid,
        title: `Page ${i + 1}`,
        sourcePageNumber: i + 1,
        backgroundColor: '#ffffff',
      };
    }
  }

  const nativeTextSpansByPage = await extractNativeTextSpansFromPdfBytes(pdfBytes, pageOrder);
  const handledWidgetRefs = new Set<string>();
  const handledFieldNames = new Set<string>();

  const resolveWidgetPageIndex = (widgetDict: PDFDict, widgetRef?: PDFRef): number => {
    const pRef = widgetDict.get(PDFName.of('P'));
    if (pRef instanceof PDFRef && pageRefToIndex.has(refKey(pRef))) {
      return pageRefToIndex.get(refKey(pRef))!;
    }
    if (widgetRef && annotRefToPageIndex.has(refKey(widgetRef))) {
      return annotRefToPageIndex.get(refKey(widgetRef))!;
    }
    return 0;
  };

  const pushElement = (pageIndex: number, el: IPdfPageElement) => {
    const pid = pageOrder[Math.max(0, Math.min(pageOrder.length - 1, pageIndex))];
    elementsByPage[pid][el.id] = el;
    elementOrderByPage[pid].push(el.id);
  };

  const readWidgetRotationDeg = (fieldOrWidgetDict: PDFDict, altWidgetDict?: PDFDict): number => {
    for (const d of [fieldOrWidgetDict, altWidgetDict]) {
      if (!d) continue;
      const meta = doc.context.lookupMaybe(d.get(PDFName.of('YudaoMeta')), PDFDict);
      const metaAngle = meta?.get(PDFName.of('Angle'));
      if (metaAngle instanceof PDFNumber) return metaAngle.asNumber();
      const mkDict = doc.context.lookupMaybe(d.get(PDFName.of('MK')), PDFDict);
      const mkR = mkDict?.get(PDFName.of('R'));
      if (mkR instanceof PDFNumber) return mkR.asNumber();
    }
    return 0;
  };

  const readYudaoMetaDict = (fieldOrWidgetDict: PDFDict, altWidgetDict?: PDFDict): PDFDict | undefined => {
    return (
      doc.context.lookupMaybe(fieldOrWidgetDict.get(PDFName.of('YudaoMeta')), PDFDict) ??
      (altWidgetDict
        ? doc.context.lookupMaybe(altWidgetDict.get(PDFName.of('YudaoMeta')), PDFDict)
        : undefined)
    );
  };

  const readMetaNumber = (meta: PDFDict | undefined, key: string): number | undefined => {
    const v = meta?.get(PDFName.of(key));
    return v instanceof PDFNumber ? v.asNumber() : undefined;
  };

  // 1. High-level pdf-lib AcroForm fields (`PDFTextField`, `PDFCheckBox`, `PDFRadioGroup`, `PDFDropdown`, `PDFOptionList`)
  try {
    const form = doc.getForm();
    for (const field of form.getFields()) {
      const name = field.getName() || `field_${generateRandomId(4)}`;
      const widgets = field.acroField.getWidgets();
      const ffObj = lookupInheritedDictEntry(doc, field.acroField.dict, 'Ff');
      const ff = ffObj instanceof PDFNumber ? ffObj.asNumber() : 0;
      const isReadOnly = Boolean(ff & 1) || field.isReadOnly();
      const isRequired = Boolean(ff & 2) || field.isRequired();

      if (field instanceof PDFRadioGroup && widgets.length > 0) {
        handledFieldNames.add(name);
        const firstWidget = widgets[0];
        const pIdx = resolveWidgetPageIndex(firstWidget.dict);
        const mb = pageMediaBoxes[pIdx] ?? pageMediaBoxes[0];
        let minX1 = Infinity;
        let minY1 = Infinity;
        let maxX2 = -Infinity;
        let maxY2 = -Infinity;

        for (const w of widgets) {
          const r = w.getRectangle();
          minX1 = Math.min(minX1, r.x);
          minY1 = Math.min(minY1, r.y);
          maxX2 = Math.max(maxX2, r.x + r.width);
          maxY2 = Math.max(maxY2, r.y + r.height);
        }

        // Mark widget refs handled
        const kidsArr = doc.context.lookupMaybe(field.acroField.dict.get(PDFName.of('Kids')), PDFArray);
        if (kidsArr) {
          for (let k = 0; k < kidsArr.size(); k++) {
            const kr = kidsArr.get(k);
            if (kr instanceof PDFRef) handledWidgetRefs.add(refKey(kr));
          }
        }

        const rgMeta = readYudaoMetaDict(field.acroField.dict, firstWidget.dict);
        const rgAngle = readWidgetRotationDeg(field.acroField.dict, firstWidget.dict);
        const metaDir = rgMeta ? decodePdfNameOrText(rgMeta.get(PDFName.of('Direction'))) : '';
        const spanX = Math.max(24, maxX2 - minX1);
        const spanY = Math.max(16, maxY2 - minY1);
        const direction: 'horizontal' | 'vertical' =
          metaDir === 'vertical' || metaDir === 'horizontal'
            ? metaDir
            : widgets.length > 1 && spanY > spanX
              ? 'vertical'
              : 'horizontal';
        const leftPt = readMetaNumber(rgMeta, 'Left') ?? Math.max(0, minX1 - mb.x);
        const topPt = readMetaNumber(rgMeta, 'Top') ?? Math.max(0, mb.height - (minY1 - mb.y) - spanY);
        const fullWPt = readMetaNumber(rgMeta, 'Width') ?? Math.max(80, spanX);
        const fullHPt = readMetaNumber(rgMeta, 'Height') ?? spanY;
        const xMm = ptToMm(leftPt);
        const yMm = ptToMm(topPt);
        const widthMm = ptToMm(fullWPt);
        const heightMm = ptToMm(fullHPt);
        const opts = field.getOptions();

        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.RADIO_GROUP,
          name,
          fieldKey: name,
          formFieldName: name,
          locked: isReadOnly,
          required: isRequired,
          options: opts.length > 0 ? opts : ['Option1', 'Option2'],
          value: field.getSelected() ?? '',
          direction,
          metadata: { xMm, yMm, widthMm, heightMm, acroFieldType: 'Btn' },
          transform: {
            left: mmToPt(xMm),
            top: mmToPt(yMm),
            width: mmToPt(widthMm),
            height: mmToPt(heightMm),
            angle: rgAngle,
          },
        });
        continue;
      }

      if (widgets.length === 0) continue;
      const w0 = widgets[0];
      const pIdx = resolveWidgetPageIndex(w0.dict);
      const mb = pageMediaBoxes[pIdx] ?? pageMediaBoxes[0];
      const rect = w0.getRectangle();
      const yMeta = readYudaoMetaDict(field.acroField.dict, w0.dict);
      const rotAngle = readWidgetRotationDeg(field.acroField.dict, w0.dict);

      const leftPt = readMetaNumber(yMeta, 'Left') ?? Math.max(0, rect.x - mb.x);
      const topPt = readMetaNumber(yMeta, 'Top') ?? Math.max(0, mb.height - (rect.y - mb.y) - rect.height);
      const widthPt = readMetaNumber(yMeta, 'Width') ?? Math.max(8, rect.width);
      const heightPt = readMetaNumber(yMeta, 'Height') ?? Math.max(8, rect.height);

      const xMm = ptToMm(leftPt);
      const yMm = ptToMm(topPt);
      const widthMm = ptToMm(widthPt);
      const heightMm = ptToMm(heightPt);
      const baseTransform = {
        left: mmToPt(xMm),
        top: mmToPt(yMm),
        width: mmToPt(widthMm),
        height: mmToPt(heightMm),
        angle: rotAngle,
      };
      const metaElemType = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('ElementType'))) : '';
      const tuTooltip = decodePdfNameOrText(lookupInheritedDictEntry(doc, field.acroField.dict, 'TU'));

      if (field instanceof PDFTextField) {
        handledFieldNames.add(name);
        if (metaElemType === 'dateTime' || tuTooltip.startsWith('dateTime:')) {
          let dateKind: PdfDateTimeKind = 'date';
          let dtFormat = 'YYYY-MM-DD';
          let dtLocale: string | undefined;
          if (metaElemType === 'dateTime' && yMeta) {
            const dk = decodePdfNameOrText(yMeta.get(PDFName.of('DateKind')));
            if (dk === 'date' || dk === 'time' || dk === 'dateTime') dateKind = dk;
            dtFormat = decodePdfNameOrText(yMeta.get(PDFName.of('Format'))) || 'YYYY-MM-DD';
            const loc = decodePdfNameOrText(yMeta.get(PDFName.of('Locale')));
            if (loc) dtLocale = loc;
          } else if (tuTooltip.startsWith('dateTime:')) {
            const parts = tuTooltip.slice('dateTime:'.length).split('|');
            if (parts[0] === 'date' || parts[0] === 'time' || parts[0] === 'dateTime') {
              dateKind = parts[0];
            }
            if (parts[1]) dtFormat = parts[1];
            if (parts[2]) dtLocale = parts[2];
          }
          const rawMetaVal = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('RawValue'))) : '';
          const dtVal = rawMetaVal || field.getText() || '';
          const metaAlign = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('Align'))) : '';
          const metaFs = readMetaNumber(yMeta, 'FontSize');
          const metaTc = readMetaNumber(yMeta, 'CharacterSpacing');

          pushElement(pIdx, {
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.DATE_TIME,
            name,
            fieldKey: name,
            formFieldName: name,
            locked: isReadOnly,
            required: isRequired,
            dateKind,
            format: dtFormat,
            value: dtVal,
            ...(dtLocale ? { locale: dtLocale } : {}),
            ...(metaAlign === 'left' || metaAlign === 'center' || metaAlign === 'right'
              ? { align: metaAlign }
              : {}),
            ...(metaFs !== undefined ? { fontSize: metaFs } : {}),
            ...(metaTc !== undefined ? { characterSpacing: metaTc } : {}),
            metadata: { xMm, yMm, widthMm, heightMm, acroFieldType: 'Tx' },
            transform: baseTransform,
          });
        } else {
          pushElement(pIdx, {
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.TEXT,
            name,
            fieldKey: name,
            formFieldName: name,
            locked: isReadOnly,
            required: isRequired,
            content: field.getText() ?? '',
            metadata: { xMm, yMm, widthMm, heightMm, acroFieldType: 'Tx' },
            style: {
              fontSize: 11,
              color: '#1B1C1F',
              backgroundColor: '#FFFFFF',
              borderColor: '#CBD5E1',
              borderWidth: 0.75,
              padding: 3,
            },
            transform: baseTransform,
          });
        }
      } else if (field instanceof PDFCheckBox) {
        handledFieldNames.add(name);
        const restoredLabel = yMeta
          ? decodePdfNameOrText(yMeta.get(PDFName.of('Label')))
          : (tuTooltip || name);
        const boxWidthPt = readMetaNumber(yMeta, 'BoxWidth') ?? Math.max(8, rect.width);
        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.CHECKBOX,
          name,
          fieldKey: name,
          formFieldName: name,
          locked: isReadOnly,
          required: isRequired,
          label: restoredLabel,
          checked: field.isChecked(),
          metadata: {
            xMm,
            yMm,
            widthMm,
            heightMm,
            acroFieldType: 'Btn',
            boxWidth: boxWidthPt,
            boxWidthPt,
          },
          transform: {
            ...baseTransform,
            width: yMeta ? baseTransform.width : Math.max(baseTransform.width, mmToPt(12)),
          },
        });
      } else if (field instanceof PDFDropdown || field instanceof PDFOptionList) {
        handledFieldNames.add(name);
        const opts = field.getOptions();
        const sel = field.getSelected();
        const placeholder = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('Placeholder'))) : '';
        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.SELECT,
          name,
          fieldKey: name,
          formFieldName: name,
          locked: isReadOnly,
          required: isRequired,
          options: opts.length > 0 ? opts : ['Option1'],
          value: sel[0] ?? '',
          ...(placeholder ? { placeholder } : {}),
          metadata: { xMm, yMm, widthMm, heightMm, acroFieldType: 'Ch' },
          transform: baseTransform,
        });
      }
    }
  } catch {
    // Fall through to raw `/Annots` `/Subtype /Widget` inspection
  }

  // 2. Low-level `/Annots` `/Subtype /Widget` scan (captures `/FT /Sig` and standalone raw widgets)
  for (let pIdx = 0; pIdx < rawPages.length; pIdx++) {
    const annots = rawPages[pIdx].node.Annots();
    if (!annots) continue;
    const mb = pageMediaBoxes[pIdx];

    for (let ai = 0; ai < annots.size(); ai++) {
      const entry = annots.get(ai);
      if (entry instanceof PDFRef && handledWidgetRefs.has(refKey(entry))) continue;
      const wDict = doc.context.lookupMaybe(entry, PDFDict);
      if (!wDict) continue;

      const subtype = decodePdfNameOrText(wDict.get(PDFName.of('Subtype')));
      if (subtype !== 'Widget') continue;

      const fieldName = resolveFullFieldName(doc, wDict) || `widget_${pIdx + 1}_${ai + 1}`;
      if (handledFieldNames.has(fieldName)) continue;

      const ft = decodePdfNameOrText(lookupInheritedDictEntry(doc, wDict, 'FT'));
      const rectArr = doc.context.lookupMaybe(wDict.get(PDFName.of('Rect')), PDFArray);
      const geom = parseRectBottomUpToTopDownMm(rectArr, mb);
      if (!geom) continue;

      const yMeta = readYudaoMetaDict(wDict);
      const rotAngle = readWidgetRotationDeg(wDict);

      const ffObj = lookupInheritedDictEntry(doc, wDict, 'Ff');
      const ff = ffObj instanceof PDFNumber ? ffObj.asNumber() : 0;
      const isReadOnly = Boolean(ff & 1);
      const isRequired = Boolean(ff & 2);
      const rawVal = lookupInheritedDictEntry(doc, wDict, 'V');

      const leftPt = readMetaNumber(yMeta, 'Left') ?? geom.leftPt;
      const topPt = readMetaNumber(yMeta, 'Top') ?? geom.topPt;
      const widthPt = readMetaNumber(yMeta, 'Width') ?? geom.widthPt;
      const heightPt = readMetaNumber(yMeta, 'Height') ?? geom.heightPt;

      const baseTransform = {
        left: mmToPt(ptToMm(leftPt)),
        top: mmToPt(ptToMm(topPt)),
        width: mmToPt(ptToMm(widthPt)),
        height: mmToPt(ptToMm(heightPt)),
        angle: rotAngle,
      };
      const meta = {
        xMm: ptToMm(leftPt),
        yMm: ptToMm(topPt),
        widthMm: ptToMm(widthPt),
        heightMm: ptToMm(heightPt),
        acroFieldType: ft || 'Tx',
      };

      if (ft === 'Sig') {
        handledFieldNames.add(fieldName);
        let signerName = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('SignerName'))) : '';
        let signedAt = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('SignedAt'))) : '';
        let reason = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('Reason'))) : '';
        const sigDataUri = yMeta ? decodePdfNameOrText(yMeta.get(PDFName.of('SignatureDataUri'))) : '';
        const sigLabel = yMeta
          ? decodePdfNameOrText(yMeta.get(PDFName.of('Label'))) || fieldName
          : (decodePdfNameOrText(wDict.get(PDFName.of('TU'))) || fieldName);

        const sigDict = doc.context.lookupMaybe(rawVal, PDFDict);
        if (sigDict) {
          if (!signerName) signerName = decodePdfNameOrText(sigDict.get(PDFName.of('Name')));
          if (!signedAt) signedAt = decodePdfNameOrText(sigDict.get(PDFName.of('M')));
          if (!reason) reason = decodePdfNameOrText(sigDict.get(PDFName.of('Reason')));
        }
        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.SIGNATURE,
          name: fieldName,
          fieldKey: fieldName,
          formFieldName: fieldName,
          locked: isReadOnly,
          required: isRequired,
          label: sigLabel,
          ...(signerName ? { signerName } : {}),
          ...(signedAt ? { signedAt } : {}),
          ...(reason ? { reason } : {}),
          ...(sigDataUri ? { signatureDataUri: sigDataUri } : {}),
          metadata: meta,
          transform: baseTransform,
        });
      } else if (ft === 'Btn') {
        handledFieldNames.add(fieldName);
        const valName = decodePdfNameOrText(rawVal);
        const isRadio = Boolean(ff & 32768);
        if (isRadio) {
          pushElement(pIdx, {
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.RADIO_GROUP,
            name: fieldName,
            fieldKey: fieldName,
            formFieldName: fieldName,
            locked: isReadOnly,
            required: isRequired,
            options: valName && valName !== 'Off' ? [valName, 'Option2'] : ['Option1', 'Option2'],
            value: valName && valName !== 'Off' ? valName : '',
            metadata: meta,
            transform: baseTransform,
          });
        } else {
          pushElement(pIdx, {
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.CHECKBOX,
            name: fieldName,
            fieldKey: fieldName,
            formFieldName: fieldName,
            locked: isReadOnly,
            required: isRequired,
            label: fieldName,
            checked: Boolean(valName && valName !== 'Off' && valName !== 'No' && valName !== 'false'),
            metadata: meta,
            transform: baseTransform,
          });
        }
      } else if (ft === 'Ch') {
        handledFieldNames.add(fieldName);
        const optArr = doc.context.lookupMaybe(lookupInheritedDictEntry(doc, wDict, 'Opt'), PDFArray);
        const opts: string[] = [];
        if (optArr) {
          for (let oi = 0; oi < optArr.size(); oi++) {
            const item = optArr.get(oi);
            const subArr = doc.context.lookupMaybe(item, PDFArray);
            if (subArr && subArr.size() > 0) {
              opts.push(decodePdfNameOrText(subArr.get(subArr.size() - 1)));
            } else {
              opts.push(decodePdfNameOrText(item));
            }
          }
        }
        const curVal = decodePdfNameOrText(rawVal);
        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.SELECT,
          name: fieldName,
          fieldKey: fieldName,
          formFieldName: fieldName,
          locked: isReadOnly,
          required: isRequired,
          options: opts.length > 0 ? opts : ['Option1'],
          value: curVal,
          metadata: meta,
          transform: baseTransform,
        });
      } else if (ft === 'Tx') {
        handledFieldNames.add(fieldName);
        pushElement(pIdx, {
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.TEXT,
          name: fieldName,
          fieldKey: fieldName,
          formFieldName: fieldName,
          locked: isReadOnly,
          required: isRequired,
          content: decodePdfNameOrText(rawVal),
          metadata: meta,
          style: {
            fontSize: 11,
            color: '#1B1C1F',
            backgroundColor: '#FFFFFF',
            borderColor: '#CBD5E1',
            borderWidth: 0.75,
            padding: 3,
          },
          transform: baseTransform,
        });
      }
    }
  }

  const primaryPageSize: IPdfPageSize = pages[pageOrder[0]]?.pageSize ?? {
    width: 595.28,
    height: 841.89,
    preset: 'A4',
  };

  return createDefaultPdfUnitData({
    id: options?.unitId,
    name: options?.title ?? doc.getTitle() ?? 'Imported AcroForm PDF',
    sourceDocumentRef: {
      id: `src-${generateRandomId(6)}`,
      fileName: `${options?.title || 'acroform'}.pdf`,
      mimeType: 'application/pdf',
      dataUri,
      pageCount,
    },
    document: {
      pageSize: primaryPageSize,
      pages,
      pageOrder,
    },
    editState: {
      elementsByPage,
      elementOrderByPage,
      nativeTextSpansByPage,
    },
    metadata: {
      basePdf: dataUri,
      importedAcroFormBase: true,
      nativeTextSpansByPage: Tools.deepClone(nativeTextSpansByPage),
    },
  });
}

function slugifyFieldName(rawLabel: string, index: number, used: Set<string>): string {
  const cleaned = rawLabel
    .replace(/[:：_＿[\]\u2610\u25A1()\s]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .toLowerCase();
  const base = cleaned || `field_${index + 1}`;
  if (!used.has(base)) {
    used.add(base);
    return base;
  }
  let n = 2;
  while (used.has(`${base}_${n}`)) n++;
  const candidate = `${base}_${n}`;
  used.add(candidate);
  return candidate;
}

/**
 * Analyzes native text spans (and static label elements) on `pageIndex` for trailing `：` / `:` labels,
 * `____` underlines, `[ ]` checkboxes, and signature prompts, returning aligned interactive form elements.
 */
export function detectFormFieldsFromPageSpans(
  unit: IPdfDocumentData,
  pageIndex: number
): IPdfPageElement[] {
  const pageId = unit.document.pageOrder[pageIndex];
  if (!pageId) return [];
  const pageMeta = unit.document.pages[pageId];
  const pageSize = pageMeta?.pageSize ?? unit.document.pageSize;

  const existingMap = unit.editState.elementsByPage[pageId] ?? {};
  const existingElements = Object.values(existingMap).filter((e) => !e.hidden);
  const usedNames = new Set<string>(
    existingElements.map((e) => e.formFieldName || e.fieldKey || e.name || '').filter(Boolean)
  );

  const suppressed = new Set(unit.editState.suppressedSourceIds ?? []);
  const rawSpans =
    unit.metadata?.nativeTextSpansByPage?.[pageId] ??
    unit.editState.nativeTextSpansByPage?.[pageId] ??
    [];
  const candidateSpans: IPdfNativeTextSpan[] = rawSpans
    .filter((s) => !s.suppressed && !suppressed.has(s.id))
    .map((s) => ({ ...s }));

  // Fallback: also inspect non-form static TEXT elements if no native spans exist
  if (candidateSpans.length === 0) {
    existingElements.forEach((el, idx) => {
      if (el.type === PdfElementType.TEXT && !el.formFieldName && !el.fieldKey) {
        candidateSpans.push({
          id: `static-${el.id}`,
          pageId,
          pageIndex,
          text: el.content,
          left: el.transform.left,
          top: el.transform.top,
          width: el.transform.width,
          height: el.transform.height,
          fontSize: el.style?.fontSize ?? 12,
        });
      }
      void idx;
    });
  }

  candidateSpans.sort((a, b) => a.top - b.top || a.left - b.left);

  const created: IPdfPageElement[] = [];
  const occupiedRects = existingElements
    .filter((e) => Boolean(e.formFieldName || e.fieldKey || e.type !== PdfElementType.TEXT))
    .map((e) => ({
      left: e.transform.left,
      top: e.transform.top,
      width: e.transform.width,
      height: e.transform.height,
    }));

  const isAreaFree = (rect: { left: number; top: number; width: number; height: number }): boolean =>
    !occupiedRects.some((r) => rectsIntersect(r, rect));

  for (let i = 0; i < candidateSpans.length; i++) {
    const span = candidateSpans[i];
    const txt = span.text.trim();
    if (!txt) continue;

    // Case 1: Checkbox marker (`[ ] Label`, `\u2610 Label`, `\u25A1 Label`)
    const cbMatch = txt.match(/^(?:\[\s*\]|\u2610|\u25A1)\s*(.+)$/);
    if (cbMatch) {
      const labelText = cbMatch[1].trim();
      const rect = {
        left: span.left,
        top: Math.max(0, span.top - 2),
        width: Math.max(80, span.width + 16),
        height: Math.max(18, span.height + 4),
      };
      if (isAreaFree(rect)) {
        const fname = slugifyFieldName(labelText, created.length, usedNames);
        occupiedRects.push(rect);
        created.push({
          id: `el-${generateRandomId(6)}`,
          type: PdfElementType.CHECKBOX,
          name: labelText,
          fieldKey: fname,
          formFieldName: fname,
          label: labelText,
          checked: false,
          transform: { ...rect, angle: 0 },
        });
      }
      continue;
    }

    // Case 2: Inline underline (`Label: ________` or standalone `________`)
    const underlineMatch = txt.match(/^(.*?)(_{3,}|＿{3,})\s*$/);
    if (underlineMatch) {
      const prefix = underlineMatch[1].trim();
      const underscores = underlineMatch[2];
      let labelBase = prefix.replace(/[:：]\s*$/, '').trim();
      if (!labelBase) {
        // Look for preceding label span on same baseline
        const prevOnLine = candidateSpans
          .slice(0, i)
          .reverse()
          .find((p) => Math.abs(p.top - span.top) <= 6 && p.left < span.left);
        if (prevOnLine) {
          labelBase = prevOnLine.text.replace(/[:：]\s*$/, '').trim();
        }
      }
      const prefixRatio = txt.length > 0 ? prefix.length / txt.length : 0;
      const fieldLeft = Math.round((span.left + span.width * prefixRatio + (prefix ? 4 : 0)) * 100) / 100;
      const fieldWidth = Math.max(
        72,
        Math.round(Math.max(span.width * (1 - prefixRatio), underscores.length * span.fontSize * 0.55) * 100) / 100
      );
      const fieldHeight = Math.max(18, Math.round((span.height + 4) * 100) / 100);
      const rect = {
        left: fieldLeft,
        top: Math.max(0, Math.round((span.top - 2) * 100) / 100),
        width: Math.min(fieldWidth, Math.max(72, pageSize.width - fieldLeft - 24)),
        height: fieldHeight,
      };

      if (isAreaFree(rect)) {
        const fname = slugifyFieldName(labelBase || 'underline_field', created.length, usedNames);
        const isSig = /签名|签章|签字|signature|sign\b/i.test(labelBase);
        occupiedRects.push(rect);
        if (isSig) {
          created.push({
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.SIGNATURE,
            name: labelBase || fname,
            fieldKey: fname,
            formFieldName: fname,
            label: labelBase || 'Signature',
            transform: { ...rect, height: Math.max(28, rect.height), angle: 0 },
          });
        } else {
          created.push({
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.TEXT,
            name: labelBase || fname,
            altText: labelBase || fname,
            fieldKey: fname,
            formFieldName: fname,
            content: '',
            style: {
              fontSize: Math.max(9, Math.min(13, span.fontSize)),
              color: '#1B1C1F',
              backgroundColor: 'transparent',
              borderColor: '#2C53F1',
              borderWidth: 0.75,
              padding: 2,
            },
            transform: { ...rect, angle: 0 },
          });
        }
      }
      continue;
    }

    // Case 3: Label ending with `:` or `：` (e.g. `Customer Name:`, `联系电话：`, `Authorized Signature:`)
    const colonMatch = txt.match(/^(.+?)\s*[:：]$/);
    if (colonMatch) {
      const labelBase = colonMatch[1].trim();
      // Skip if next span on the same line is an underline span (will be handled by Case 2) or non-blank value immediately adjacent
      const sameLineRight = candidateSpans.filter(
        (other, idx) => idx !== i && Math.abs(other.top - span.top) <= 6 && other.left >= span.left + span.width - 2
      );
      if (sameLineRight.some((s) => /^(?:_{3,}|＿{3,})$/.test(s.text.trim()))) {
        continue;
      }

      const nextRightSpan = sameLineRight[0];
      const fieldLeft = Math.round((span.left + span.width + 6) * 100) / 100;
      if (fieldLeft >= pageSize.width - 48) continue;

      // If there's already printed value text immediately within 12pt to the right (not a blank form label), skip only if gap < 12pt and not ending in colon
      if (nextRightSpan && nextRightSpan.left - (span.left + span.width) < 12 && !/[:：]$/.test(nextRightSpan.text.trim())) {
        continue;
      }

      const maxAvailW = nextRightSpan
        ? Math.max(64, nextRightSpan.left - fieldLeft - 8)
        : Math.min(180, pageSize.width - fieldLeft - 36);
      const isSig = /签名|签章|签字|signature|sign\b/i.test(labelBase);
      const rect = {
        left: fieldLeft,
        top: Math.max(0, Math.round((span.top - 2) * 100) / 100),
        width: Math.round(maxAvailW * 100) / 100,
        height: isSig ? Math.max(28, Math.round(span.height + 10)) : Math.max(18, Math.round(span.height + 4)),
      };

      if (isAreaFree(rect)) {
        const fname = slugifyFieldName(labelBase, created.length, usedNames);
        occupiedRects.push(rect);
        if (isSig) {
          created.push({
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.SIGNATURE,
            name: labelBase,
            fieldKey: fname,
            formFieldName: fname,
            label: labelBase,
            transform: { ...rect, angle: 0 },
          });
        } else {
          created.push({
            id: `el-${generateRandomId(6)}`,
            type: PdfElementType.TEXT,
            name: labelBase,
            altText: labelBase,
            fieldKey: fname,
            formFieldName: fname,
            content: '',
            style: {
              fontSize: Math.max(9, Math.min(13, span.fontSize)),
              color: '#1B1C1F',
              backgroundColor: '#FFFFFF',
              borderColor: '#CBD5E1',
              borderWidth: 0.75,
              padding: 2,
            },
            transform: { ...rect, angle: 0 },
          });
        }
      }
    }
  }

  return created;
}

/**
 * Analyzes native text labels ending with `：` / `:` or `____` underlines on `pageIndex`
 * and returns a cloned `IPdfDocumentData` populated with aligned interactive form fields.
 */
export function autoDetectFormFieldsOnPage(
  unit: IPdfDocumentData,
  pageIndex: number
): IPdfDocumentData {
  const next = Tools.deepClone(unit);
  const pageId = next.document.pageOrder[pageIndex];
  if (!pageId) return next;

  const detected = detectFormFieldsFromPageSpans(next, pageIndex);
  if (detected.length === 0) return next;

  if (!next.editState.elementsByPage[pageId]) next.editState.elementsByPage[pageId] = {};
  if (!next.editState.elementOrderByPage[pageId]) next.editState.elementOrderByPage[pageId] = [];

  for (const el of detected) {
    next.editState.elementsByPage[pageId][el.id] = el;
    next.editState.elementOrderByPage[pageId].push(el.id);
  }
  next.rev = (next.rev || 1) + 1;
  return next;
}

type CalcToken =
  | { type: 'num'; val: number }
  | { type: 'id'; name: string }
  | { type: 'op'; op: '+' | '-' | '*' | '/' | '(' | ')' | ',' };

function tokenizeCalcExpr(expr: string): CalcToken[] {
  const cleaned = expr.trim().replace(/^=/, '').trim();
  const tokens: CalcToken[] = [];
  let i = 0;
  while (i < cleaned.length) {
    const ch = cleaned[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '(' || ch === ')' || ch === ',') {
      tokens.push({ type: 'op', op: ch });
      i++;
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let numStr = '';
      while (i < cleaned.length && /[0-9.]/.test(cleaned[i])) {
        numStr += cleaned[i++];
      }
      tokens.push({ type: 'num', val: parseFloat(numStr) || 0 });
      continue;
    }
    if (/[a-zA-Z_\u4e00-\u9fa5$]/.test(ch)) {
      let id = '';
      while (i < cleaned.length && /[a-zA-Z0-9_.\u4e00-\u9fa5$]/.test(cleaned[i])) {
        id += cleaned[i++];
      }
      tokens.push({ type: 'id', name: id });
      continue;
    }
    i++;
  }
  return tokens;
}

/**
 * Safe recursive-descent arithmetic evaluator for PDF form `calcExpression` formulas (zero `eval`).
 */
export function evaluatePdfFormExpression(
  expression: string,
  fieldNumbers: Record<string, number>
): number {
  const tokens = tokenizeCalcExpr(expression);
  if (tokens.length === 0) return 0;
  let pos = 0;

  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  const parseExpr = (): number => {
    let val = parseTerm();
    while (peek()?.type === 'op' && (peek() as any).op !== undefined) {
      const op = (peek() as any).op;
      if (op !== '+' && op !== '-') break;
      consume();
      const rhs = parseTerm();
      val = op === '+' ? val + rhs : val - rhs;
    }
    return val;
  };

  const parseTerm = (): number => {
    let val = parseFactor();
    while (peek()?.type === 'op') {
      const op = (peek() as any).op;
      if (op !== '*' && op !== '/') break;
      consume();
      const rhs = parseFactor();
      val = op === '*' ? val * rhs : rhs === 0 ? 0 : val / rhs;
    }
    return val;
  };

  const parseFactor = (): number => {
    const tok = peek();
    if (!tok) return 0;
    if (tok.type === 'op' && tok.op === '+') {
      consume();
      return parseFactor();
    }
    if (tok.type === 'op' && tok.op === '-') {
      consume();
      return -parseFactor();
    }
    if (tok.type === 'op' && tok.op === '(') {
      consume();
      const inner = parseExpr();
      if (peek()?.type === 'op' && (peek() as any).op === ')') consume();
      return inner;
    }
    if (tok.type === 'num') {
      consume();
      return tok.val;
    }
    if (tok.type === 'id') {
      consume();
      const next = peek();
      if (next?.type === 'op' && next.op === '(') {
        consume();
        const args: number[] = [];
        if (!(peek()?.type === 'op' && (peek() as any).op === ')')) {
          args.push(parseExpr());
          while (peek()?.type === 'op' && (peek() as any).op === ',') {
            consume();
            args.push(parseExpr());
          }
        }
        if (peek()?.type === 'op' && (peek() as any).op === ')') consume();
        const fn = tok.name.toUpperCase();
        if (fn === 'SUM') return args.reduce((a, b) => a + b, 0);
        if (fn === 'AVG' || fn === 'AVERAGE') return args.length ? args.reduce((a, b) => a + b, 0) / args.length : 0;
        if (fn === 'MIN') return args.length ? Math.min(...args) : 0;
        if (fn === 'MAX') return args.length ? Math.max(...args) : 0;
        if (fn === 'ABS') return Math.abs(args[0] ?? 0);
        if (fn === 'ROUND') {
          const d = Math.max(0, Math.min(8, Math.floor(args[1] ?? 0)));
          const factor = 10 ** d;
          return Math.round((args[0] ?? 0) * factor) / factor;
        }
        return args[0] ?? 0;
      }
      return fieldNumbers[tok.name] ?? 0;
    }
    consume();
    return 0;
  };

  const result = parseExpr();
  return Number.isFinite(result) ? result : 0;
}

function parseNumericFormValue(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  if (typeof raw === 'boolean') return raw ? 1 : 0;
  if (typeof raw === 'string') {
    const cleaned = raw.replace(/[¥$€£,\s%]/g, '').trim();
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }
  return 0;
}

/**
 * Evaluates `calcExpression` across all named PDF form fields (multi-pass dependency convergence)
 * and formats results according to optional `valueFormat` & `decimals`.
 */
export function recalculatePdfFormFields(unit: IPdfDocumentData): IPdfDocumentData {
  const next = Tools.deepClone(unit);
  const allElements: IPdfPageElement[] = [];
  for (const pid of next.document.pageOrder) {
    const map = next.editState.elementsByPage[pid] ?? {};
    const order = next.editState.elementOrderByPage[pid] ?? Object.keys(map);
    for (const id of order) {
      if (map[id] && !map[id].hidden) allElements.push(map[id]);
    }
  }

  const calcElements = allElements.filter((el) => Boolean(el.calcExpression?.trim()));
  if (calcElements.length === 0) return next;

  for (let pass = 0; pass < 5; pass++) {
    const numericMap: Record<string, number> = {};
    const rawValues = extractPdfFormValues(next);
    for (const [k, v] of Object.entries(rawValues)) {
      numericMap[k] = parseNumericFormValue(v);
    }
    for (const el of allElements) {
      const num =
        el.type === PdfElementType.TEXT
          ? parseNumericFormValue(el.content)
          : el.type === PdfElementType.CHECKBOX
            ? el.checked
              ? 1
              : 0
            : el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT
              ? parseNumericFormValue(el.value)
              : 0;
      for (const alias of [el.formFieldName, el.fieldKey, el.bindingField, el.name]) {
        if (alias) numericMap[alias] = num;
      }
    }

    let anyChanged = false;
    for (const el of calcElements) {
      const evaluated = evaluatePdfFormExpression(el.calcExpression!, numericMap);
      let formatted: string;
      if (el.valueFormat && el.valueFormat !== 'text') {
        formatted = formatPdfTableCell(evaluated, {
          id: el.id,
          header: el.name || el.id,
          field: el.formFieldName || el.fieldKey || el.id,
          widthRatio: 1,
          format: el.valueFormat,
          decimals: el.decimals,
        });
      } else if (el.decimals !== undefined) {
        formatted = evaluated.toFixed(Math.max(0, Math.min(8, el.decimals)));
      } else {
        formatted = String(Math.round(evaluated * 1000000) / 1000000);
      }

      if (el.type === PdfElementType.TEXT && el.content !== formatted) {
        el.content = formatted;
        anyChanged = true;
      }
    }
    if (!anyChanged) break;
  }

  next.rev = (next.rev || 1) + 1;
  return next;
}

/**
 * Validates `required` and `validationPattern` constraints across all interactive PDF form fields.
 */
export function validatePdfFormFields(unit: IPdfDocumentData): IPdfFormValidationResult {
  const issues: IPdfFormFieldIssue[] = [];

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const map = unit.editState.elementsByPage[pageId] ?? {};
    const order = unit.editState.elementOrderByPage[pageId] ?? Object.keys(map);

    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;

      const isFormEl =
        el.type === PdfElementType.CHECKBOX ||
        el.type === PdfElementType.RADIO_GROUP ||
        el.type === PdfElementType.SELECT ||
        el.type === PdfElementType.SIGNATURE ||
        Boolean(
          el.type === PdfElementType.TEXT &&
            (el.formFieldName || el.fieldKey || el.required || el.validationPattern)
        );
      if (!isFormEl) continue;

      const fieldName = el.formFieldName || el.fieldKey || el.bindingField || el.name || el.id;

      if (el.type === PdfElementType.CHECKBOX) {
        if (el.required && !el.checked) {
          issues.push({
            pageIndex,
            pageId,
            elementId: el.id,
            fieldName,
            reason: 'required',
            message: `Required checkbox "${fieldName}" must be checked.`,
          });
        }
        continue;
      }

      if (el.type === PdfElementType.SIGNATURE) {
        if (el.required && !el.signerName && !el.signatureDataUri) {
          issues.push({
            pageIndex,
            pageId,
            elementId: el.id,
            fieldName,
            reason: 'required',
            message: `Required signature "${fieldName}" is unsigned.`,
          });
        }
        continue;
      }

      const strVal =
        el.type === PdfElementType.TEXT
          ? (el.content ?? '')
          : el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT
            ? (el.value ?? '')
            : '';

      if (el.required && strVal.trim() === '') {
        issues.push({
          pageIndex,
          pageId,
          elementId: el.id,
          fieldName,
          reason: 'required',
          message: `Required form field "${fieldName}" is empty.`,
        });
        continue;
      }

      if (el.validationPattern && strVal.trim() !== '') {
        try {
          const re = new RegExp(el.validationPattern);
          if (!re.test(strVal)) {
            issues.push({
              pageIndex,
              pageId,
              elementId: el.id,
              fieldName,
              reason: 'pattern',
              message: `Form field "${fieldName}" value "${strVal}" does not match pattern /${el.validationPattern}/.`,
            });
          }
        } catch {
          issues.push({
            pageIndex,
            pageId,
            elementId: el.id,
            fieldName,
            reason: 'pattern',
            message: `Form field "${fieldName}" has invalid validationPattern "${el.validationPattern}".`,
          });
        }
      }
    }
  });

  return {
    valid: issues.length === 0,
    issues,
  };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

/**
 * Exports all interactive form field values from `unit` to standard Adobe XFDF XML (`http://ns.adobe.com/xfdf/`).
 */
export function exportFormDataToXfdf(unit: IPdfDocumentData): string {
  const values = extractPdfFormValues(unit);
  const fieldLines = Object.entries(values).map(([name, val]) => {
    const strVal = typeof val === 'boolean' ? (val ? 'true' : 'false') : String(val ?? '');
    return `    <field name="${escapeXml(name)}"><value>${escapeXml(strVal)}</value></field>`;
  });

  return [
    '<?xml version="1.0" encoding="UTF-8"?>',
    '<xfdf xmlns="http://ns.adobe.com/xfdf/" xml:space="preserve">',
    '  <fields>',
    ...fieldLines,
    '  </fields>',
    '</xfdf>',
  ].join('\n');
}

/**
 * Parses standard Adobe XFDF XML (supporting flat & nested `<field name="..."><value>...</value></field>`)
 * and populates form values into a cloned `IPdfDocumentData` (triggering `recalculatePdfFormFields` automatically).
 */
export function importFormDataFromXfdf(unit: IPdfDocumentData, xfdfXml: string): IPdfDocumentData {
  const values: Record<string, string | boolean> = {};

  // Parse hierarchical or flat <field name="..."> tags via lightweight tag scanner
  const tagRe = /<\s*(\/?)\s*(?:[\w-]+:)?(field|value)\b([^>]*?)(\/?)>/gi;
  const fieldStack: string[] = [];
  let inValue = false;
  let valueStartIdx = -1;
  let match: RegExpExecArray | null;

  while ((match = tagRe.exec(xfdfXml)) !== null) {
    const isClosing = match[1] === '/';
    const tagName = match[2].toLowerCase();
    const attrs = match[3] || '';
    const isSelfClosing = match[4] === '/';

    if (tagName === 'field') {
      if (!isClosing) {
        const nameMatch = attrs.match(/\bname\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
        const rawName = unescapeXml(nameMatch?.[1] ?? nameMatch?.[2] ?? '');
        if (!isSelfClosing) {
          fieldStack.push(rawName);
        }
      } else {
        fieldStack.pop();
      }
    } else if (tagName === 'value') {
      if (!isClosing) {
        if (isSelfClosing) {
          const fullKey = fieldStack.filter(Boolean).join('.');
          if (fullKey) values[fullKey] = '';
        } else {
          inValue = true;
          valueStartIdx = tagRe.lastIndex;
        }
      } else if (inValue) {
        const rawVal = unescapeXml(xfdfXml.slice(valueStartIdx, match.index));
        const fullKey = fieldStack.filter(Boolean).join('.');
        if (fullKey) {
          if (rawVal === 'true' || rawVal === 'Yes') values[fullKey] = true;
          else if (rawVal === 'false' || rawVal === 'Off') values[fullKey] = false;
          else values[fullKey] = rawVal;
        }
        inValue = false;
      }
    }
  }

  const filled = fillPdfFormValues(unit, values);
  return recalculatePdfFormFields(filled);
}

function encodeFdfStringOrHex(str: string): string {
  for (let i = 0; i < str.length; i++) {
    if (str.charCodeAt(i) > 127) {
      let hex = 'FEFF';
      for (let j = 0; j < str.length; j++) {
        hex += str.charCodeAt(j).toString(16).padStart(4, '0').toUpperCase();
      }
      return `<${hex}>`;
    }
  }
  const escaped = str
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)')
    .replace(/\r/g, '\\r')
    .replace(/\n/g, '\\n');
  return `(${escaped})`;
}

function decodeFdfToken(token: string): string {
  const trimmed = token.trim();
  if (trimmed.startsWith('<') && trimmed.endsWith('>')) {
    const hex = trimmed.slice(1, -1).replace(/\s+/g, '');
    if (hex.toUpperCase().startsWith('FEFF')) {
      const units: number[] = [];
      for (let i = 4; i + 3 < hex.length; i += 4) {
        units.push(parseInt(hex.slice(i, i + 4), 16));
      }
      return String.fromCharCode(...units);
    }
    let out = '';
    for (let i = 0; i + 1 < hex.length; i += 2) {
      out += String.fromCharCode(parseInt(hex.slice(i, i + 2), 16));
    }
    return out;
  }
  if (trimmed.startsWith('(') && trimmed.endsWith(')')) {
    const inner = trimmed.slice(1, -1);
    let out = '';
    for (let i = 0; i < inner.length; i++) {
      if (inner[i] === '\\' && i + 1 < inner.length) {
        const nx = inner[++i];
        if (nx === 'n') out += '\n';
        else if (nx === 'r') out += '\r';
        else if (nx === 't') out += '\t';
        else out += nx;
      } else {
        out += inner[i];
      }
    }
    return out;
  }
  if (trimmed.startsWith('/')) {
    return trimmed.slice(1);
  }
  return trimmed;
}

/**
 * Exports all interactive form field values from `unit` to standard Adobe FDF 1.2 format (`%FDF-1.2`).
 */
export function exportFormDataToFdf(unit: IPdfDocumentData): string {
  const values = extractPdfFormValues(unit);
  const entries = Object.entries(values).map(([name, val]) => {
    const encodedT = encodeFdfStringOrHex(name);
    const encodedV =
      typeof val === 'boolean' ? (val ? '/Yes' : '/Off') : encodeFdfStringOrHex(String(val ?? ''));
    return `<< /T ${encodedT} /V ${encodedV} >>`;
  });

  return [
    '%FDF-1.2',
    '1 0 obj',
    '<< /FDF << /Fields [',
    ...entries,
    '] >> >>',
    'endobj',
    'trailer',
    '<< /Root 1 0 R >>',
    '%%EOF',
  ].join('\n');
}

/**
 * Imports form field values from standard Adobe FDF 1.2 text into a cloned `IPdfDocumentData`.
 */
export function importFormDataFromFdf(unit: IPdfDocumentData, fdfContent: string): IPdfDocumentData {
  const values: Record<string, string | boolean> = {};
  const fieldBlockRe = /<<([\s\S]*?)>>/g;
  let blockMatch: RegExpExecArray | null;

  while ((blockMatch = fieldBlockRe.exec(fdfContent)) !== null) {
    const body = blockMatch[1];
    const tMatch = body.match(/\/T\s*(\((?:\\.|[^\\)])*\)|<[0-9A-Fa-f\s]*>)/);
    const vMatch = body.match(/\/V\s*(\((?:\\.|[^\\)])*\)|<[0-9A-Fa-f\s]*>|\/[^\s/<>[\]()]+)/);
    if (!tMatch || !vMatch) continue;

    const key = decodeFdfToken(tMatch[1]);
    const rawValToken = vMatch[1].trim();
    if (!key) continue;

    if (rawValToken.startsWith('/')) {
      const nameVal = rawValToken.slice(1);
      if (nameVal === 'Yes' || nameVal === 'On' || nameVal === 'true') values[key] = true;
      else if (nameVal === 'Off' || nameVal === 'No' || nameVal === 'false') values[key] = false;
      else values[key] = nameVal;
    } else {
      values[key] = decodeFdfToken(rawValToken);
    }
  }

  const filled = fillPdfFormValues(unit, values);
  return recalculatePdfFormFields(filled);
}
