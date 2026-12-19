import {
  CommandType,
  ICommandService,
  type IDocumentData,
  IUniverInstanceService,
  type IWorkbookData,
  UniverInstanceType,
} from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { exportBaseToPdfBytes, type IBaseUnitData } from '@yudaocode/univer-bases';
import {
  computeBoardConnectorPath,
  exportBoardToPdfBytes,
  type IBoardConnectorElement,
  type IBoardElement,
  type IBoardUnitData,
} from '@yudaocode/univer-boards';
import { exportDocToPdfBytes } from '@yudaocode/univer-docs';
import {
  exportPdfBytes,
  exportPdfUnitToBytes,
  inspectPdfBytePageSizes,
  type IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import { exportWorkbookToPdfBytes } from '@yudaocode/univer-sheets';
import {
  exportSlidesToPdfBytes,
  type ISlideElement,
  type ISlideGroupElement,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
} from '@yudaocode/univer-slides';
import { deepCloneSnapshot } from './history-compare';
import {
  type IPreparedContentExecutionProgram,
  prepareSnapshotFacadeProgram,
  UNIVER_FACADE_API_CATALOG,
} from './mcp-agent-tools';
import type { DesignerType } from './types';
import {
  inspectBoardConnectorRouteLint,
  inspectSlideGlyphInkLint,
} from './unit-screenshot-and-lint';

export {
  exportSlidesToPdfBytes as exportSlideDeckToPdfBytes,
  exportPdfUnitToBytes,
};

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function fnv1aHex(input: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash.toString(16).padStart(8, '0');
}

// ============================================================================
// 1. `Univer 1.6.3 unit-pdf-printer` Programmatic Factory
// ============================================================================

export type UnitPdfPrinterErrorCode =
  | 'INVALID_INPUT'
  | 'UNSUPPORTED_UNIT_TYPE'
  | 'MAX_PAGES_EXCEEDED'
  | 'INVALID_PDF_OUTPUT';

export class UnitPdfPrinterError extends Error {
  readonly code: UnitPdfPrinterErrorCode;

  constructor(code: UnitPdfPrinterErrorCode, message: string) {
    super(message);
    this.name = 'UnitPdfPrinterError';
    this.code = code;
  }
}

export function isUnitPdfPrinterError(error: unknown): error is UnitPdfPrinterError {
  return (
    error instanceof UnitPdfPrinterError ||
    Boolean(
      error &&
        typeof error === 'object' &&
        (error as { name?: unknown }).name === 'UnitPdfPrinterError' &&
        typeof (error as { code?: unknown }).code === 'string'
    )
  );
}

export type CanonicalUnitPdfType = 'sheet' | 'doc' | 'slide' | 'base' | 'board' | 'pdf';

export interface UnitPdfPrintInput {
  readonly unitType: CanonicalUnitPdfType | DesignerType | UniverInstanceType | string;
  readonly unitData?: unknown;
  readonly snapshot?: unknown;
  readonly unitId?: string;
  readonly name?: string;
  readonly runtimeData?: Record<string, unknown>;
  readonly exportOptions?: Record<string, unknown>;
}

export interface UnitPdfPrintResult {
  readonly bytes: Uint8Array;
  readonly pdfBytes: Uint8Array;
  readonly mediaType: 'application/pdf';
  readonly mimeType: 'application/pdf';
  readonly name: string;
  readonly pageCount: number;
  readonly unitId: string;
  readonly unitType: CanonicalUnitPdfType;
  readonly warnings: readonly string[];
  readonly metadata: Readonly<Record<string, unknown>>;
}

export interface UniverPrintPdfRuntime {
  printPdf(
    input: UnitPdfPrintInput
  ): Promise<
    | Uint8Array
    | {
        bytes: Uint8Array;
        pageCount?: number;
        warnings?: readonly string[];
        metadata?: Readonly<Record<string, unknown>>;
      }
  >;
}

export interface UnitPdfPrinterOptions {
  readonly maxPages?: number;
  readonly runtime?: UniverPrintPdfRuntime;
}

export interface UnitPdfPrinter {
  print(input: UnitPdfPrintInput): Promise<UnitPdfPrintResult>;
}

function normalizeCanonicalPrintUnitType(raw: unknown): CanonicalUnitPdfType {
  if (typeof raw === 'number') {
    if (raw === UniverInstanceType.UNIVER_SHEET) return 'sheet';
    if (raw === UniverInstanceType.UNIVER_DOC) return 'doc';
    if (raw === UniverInstanceType.UNIVER_SLIDE) return 'slide';
    throw new UnitPdfPrinterError(
      'UNSUPPORTED_UNIT_TYPE',
      `Unsupported numeric UniverInstanceType "${raw}" for UnitPdfPrinter.`
    );
  }
  if (typeof raw !== 'string' || !raw.trim()) {
    throw new UnitPdfPrinterError(
      'INVALID_INPUT',
      'UnitPdfPrintInput requires a non-empty unitType.'
    );
  }
  const lower = raw.trim().toLowerCase();
  if (lower === 'sheet' || lower === 'sheets' || lower === 'excel') return 'sheet';
  if (lower === 'doc' || lower === 'docs' || lower === 'word') return 'doc';
  if (lower === 'slide' || lower === 'slides') return 'slide';
  if (lower === 'base' || lower === 'bases') return 'base';
  if (lower === 'board' || lower === 'boards') return 'board';
  if (lower === 'pdf' || lower === 'pdfs') return 'pdf';
  throw new UnitPdfPrinterError(
    'UNSUPPORTED_UNIT_TYPE',
    `Unsupported unitType "${raw}" for UnitPdfPrinter; expected one of sheet, doc, slide, base, board, pdf.`
  );
}

function countPdfPagesFallback(bytes: Uint8Array): number {
  const latin1 = new TextDecoder('latin1').decode(bytes);
  const directPages = latin1.match(/\/Type\s*\/Page(?![A-Za-z])/g);
  if (directPages && directPages.length > 0) {
    return directPages.length;
  }
  const counts = Array.from(latin1.matchAll(/\/Type\s*\/Pages\b[\s\S]{0,160}?\/Count\s+(\d+)/g)).map(
    (m) => Number(m[1])
  );
  const maxCount = counts.length > 0 ? Math.max(...counts) : 0;
  return maxCount > 0 ? maxCount : 1;
}

async function validateAndCountPdfBytes(bytes: unknown): Promise<{
  pdfBytes: Uint8Array;
  pageCount: number;
  pageSizes?: Array<{ widthPt: number; heightPt: number }>;
}> {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength < 8) {
    throw new UnitPdfPrinterError(
      'INVALID_PDF_OUTPUT',
      'PDF exporter did not produce a valid non-empty Uint8Array.'
    );
  }
  const header = new TextDecoder('ascii').decode(bytes.subarray(0, 5));
  if (header !== '%PDF-') {
    throw new UnitPdfPrinterError(
      'INVALID_PDF_OUTPUT',
      `PDF output is missing "%PDF-" magic header (received "${header}").`
    );
  }
  try {
    const inspected = await inspectPdfBytePageSizes(bytes);
    if (inspected.length > 0) {
      return {
        pdfBytes: bytes,
        pageCount: inspected.length,
        pageSizes: inspected.map((p) => ({ widthPt: p.widthPt, heightPt: p.heightPt })),
      };
    }
  } catch {
    // Fallback to dictionary token scan for custom minimal streams
  }
  return {
    pdfBytes: bytes,
    pageCount: countPdfPagesFallback(bytes),
  };
}

export function createUnitPdfPrinter(options: UnitPdfPrinterOptions = {}): UnitPdfPrinter {
  if (options !== undefined && (typeof options !== 'object' || options === null)) {
    throw new UnitPdfPrinterError(
      'INVALID_INPUT',
      'UnitPdfPrinterOptions must be an object when provided.'
    );
  }
  if (
    options.maxPages !== undefined &&
    (!Number.isInteger(options.maxPages) || options.maxPages <= 0)
  ) {
    throw new UnitPdfPrinterError(
      'INVALID_INPUT',
      `UnitPdfPrinterOptions.maxPages must be a positive integer, received "${String(options.maxPages)}".`
    );
  }

  return {
    async print(input: UnitPdfPrintInput): Promise<UnitPdfPrintResult> {
      if (!input || typeof input !== 'object' || Array.isArray(input)) {
        throw new UnitPdfPrinterError(
          'INVALID_INPUT',
          'UnitPdfPrinter.print() requires a non-null input object.'
        );
      }

      const unitType = normalizeCanonicalPrintUnitType(input.unitType);
      const rawData = input.unitData ?? input.snapshot;
      if (!rawData || typeof rawData !== 'object' || Array.isArray(rawData)) {
        throw new UnitPdfPrinterError(
          'INVALID_INPUT',
          `UnitPdfPrinter.print() for "${unitType}" requires a non-null unitData or snapshot object.`
        );
      }

      const dataRecord = rawData as Record<string, unknown>;
      const unitId =
        (typeof input.unitId === 'string' && input.unitId.trim()) ||
        (typeof dataRecord.id === 'string' && dataRecord.id.trim()) ||
        `${unitType}-unit`;
      const rawName =
        (typeof input.name === 'string' && input.name.trim()) ||
        (typeof dataRecord.name === 'string' && dataRecord.name.trim()) ||
        (typeof dataRecord.title === 'string' && dataRecord.title.trim()) ||
        unitId;
      const pdfFileName = rawName.toLowerCase().endsWith('.pdf') ? rawName : `${rawName}.pdf`;

      const warnings: string[] = [];
      let customMeta: Record<string, unknown> = {};
      let rawBytes: Uint8Array;

      if (options.runtime && typeof options.runtime.printPdf === 'function') {
        const runtimeOut = await options.runtime.printPdf(input);
        if (runtimeOut instanceof Uint8Array) {
          rawBytes = runtimeOut;
        } else {
          rawBytes = runtimeOut.bytes;
          if (runtimeOut.warnings?.length) warnings.push(...runtimeOut.warnings);
          if (runtimeOut.metadata) customMeta = { ...runtimeOut.metadata };
        }
      } else {
        switch (unitType) {
          case 'sheet':
            rawBytes = exportWorkbookToPdfBytes(
              rawData as IWorkbookData,
              input.exportOptions as any
            );
            break;
          case 'doc':
            rawBytes = exportDocToPdfBytes(
              rawData as IDocumentData,
              input.exportOptions as any
            );
            break;
          case 'slide':
            rawBytes = await exportSlidesToPdfBytes(
              rawData as ISlideUnitData,
              input.exportOptions as any
            );
            break;
          case 'base':
            rawBytes = exportBaseToPdfBytes(
              rawData as IBaseUnitData,
              input.exportOptions as any
            );
            break;
          case 'board':
            rawBytes = await exportBoardToPdfBytes(
              rawData as IBoardUnitData,
              input.exportOptions as any
            );
            break;
          case 'pdf':
            rawBytes = await (typeof exportPdfUnitToBytes === 'function'
              ? exportPdfUnitToBytes(
                  rawData as IPdfUnitData,
                  input.runtimeData,
                  input.exportOptions as any
                )
              : exportPdfBytes(
                  rawData as IPdfUnitData,
                  input.runtimeData,
                  input.exportOptions as any
                ));
            break;
        }
      }

      const validated = await validateAndCountPdfBytes(rawBytes);

      if (options.maxPages !== undefined && validated.pageCount > options.maxPages) {
        throw new UnitPdfPrinterError(
          'MAX_PAGES_EXCEEDED',
          `Printed "${unitType}" PDF has ${validated.pageCount} pages, exceeding maxPages (${options.maxPages}).`
        );
      }

      return {
        bytes: validated.pdfBytes,
        pdfBytes: validated.pdfBytes,
        mediaType: 'application/pdf',
        mimeType: 'application/pdf',
        name: pdfFileName,
        pageCount: validated.pageCount,
        unitId,
        unitType,
        warnings,
        metadata: {
          byteLength: validated.pdfBytes.byteLength,
          ...(validated.pageSizes ? { pageSizes: validated.pageSizes } : {}),
          ...customMeta,
        },
      };
    },
  };
}

// ============================================================================
// 2. `Univer 1.6.3 unit-layout-lint` Programmatic Factory
// ============================================================================

export type UnitLayoutLintErrorCode = 'INVALID_INPUT' | 'INVALID_RENDER_RESULT';

export class UnitLayoutLintError extends Error {
  readonly code: UnitLayoutLintErrorCode;

  constructor(code: UnitLayoutLintErrorCode, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = 'UnitLayoutLintError';
    this.code = code;
  }
}

export function isUnitLayoutLintError(value: unknown): value is UnitLayoutLintError {
  return (
    value instanceof UnitLayoutLintError ||
    Boolean(
      value &&
        typeof value === 'object' &&
        (value as { name?: unknown }).name === 'UnitLayoutLintError' &&
        typeof (value as { code?: unknown }).code === 'string'
    )
  );
}

export type SlideLayoutLintRule =
  | 'text-off-page'
  | 'text-escapes-container'
  | 'text-overlaps-text';

export type SlideLayoutLintPageSelector = number | string;

export interface SlideLayoutLintBox {
  readonly height: number;
  readonly left: number;
  readonly top: number;
  readonly width: number;
}

export interface SlideLayoutLintText {
  readonly color?: string;
  readonly content: string;
  readonly id: string;
  readonly ink: SlideLayoutLintBox;
  readonly opacity?: number;
}

export interface SlideLayoutLintContainer {
  readonly box: SlideLayoutLintBox;
  readonly fill?: {
    readonly color?: string;
    readonly opacity?: number;
    readonly type?: string;
  };
  readonly id: string;
  readonly type: string;
}

export interface SlideLayoutLintOverflow {
  readonly bottom?: number;
  readonly left?: number;
  readonly right?: number;
  readonly top?: number;
}

export interface SlideLayoutLintFinding {
  readonly container?: SlideLayoutLintContainer;
  readonly detail: string;
  readonly fingerprint: string;
  readonly id: string;
  readonly other?: SlideLayoutLintText;
  readonly overflow?: SlideLayoutLintOverflow;
  readonly overlapRatio?: number;
  readonly page: number;
  readonly pageBox?: SlideLayoutLintBox;
  readonly pageId: string;
  readonly related?: string;
  readonly rule: SlideLayoutLintRule;
  readonly severity: 'warning';
  readonly text: SlideLayoutLintText;
}

export interface UniverRenderFormulaReferenceUnit {
  readonly unitId: string;
  readonly unitType?: string;
  readonly unitData: unknown;
}

export interface UniverRenderEmbeddedUnit {
  readonly unitId: string;
  readonly unitType: string;
  readonly unitData: unknown;
}

export interface SlideUnitLayoutLintInput {
  readonly formulaReferenceUnits?: readonly UniverRenderFormulaReferenceUnit[];
  readonly pages?: readonly SlideLayoutLintPageSelector[];
  readonly signal?: AbortSignal;
  readonly unitData: Partial<ISlideUnitData>;
  readonly unitType: 'slide' | 'slides';
}

export type BoardLayoutLintMode = 'model' | 'rendered' | 'both';

export interface BoardLayoutPlanOptions {
  readonly padding?: number;
  readonly gridStep?: number;
  readonly avoidConnectorCrossings?: boolean;
}

export interface BoardUnitLayoutLintInput {
  readonly embeddedUnits?: readonly UniverRenderEmbeddedUnit[];
  readonly formulaReferenceUnits?: readonly UniverRenderFormulaReferenceUnit[];
  readonly mode?: BoardLayoutLintMode;
  readonly layoutPlan?: BoardLayoutPlanOptions;
  readonly includeLabelPlan?: boolean;
  readonly includePortPlan?: boolean;
  readonly textPlanElementIds?: readonly string[];
  readonly textPlanMaximumWidthGrowth?: number;
  readonly maximumAutomaticLabelDistance?: number;
  readonly pages?: readonly SlideLayoutLintPageSelector[];
  readonly signal?: AbortSignal;
  readonly unitData: Partial<IBoardUnitData>;
  readonly unitType: 'board' | 'boards';
}

export type UnitLayoutLintInput = SlideUnitLayoutLintInput | BoardUnitLayoutLintInput;

export type UnitLayoutLintSource =
  | Omit<SlideUnitLayoutLintInput, 'pages'>
  | Omit<
      BoardUnitLayoutLintInput,
      | 'pages'
      | 'mode'
      | 'layoutPlan'
      | 'includeLabelPlan'
      | 'includePortPlan'
      | 'textPlanElementIds'
      | 'textPlanMaximumWidthGrowth'
      | 'maximumAutomaticLabelDistance'
    >;

export interface SlideUnitLayoutLintReport {
  readonly coverage: {
    readonly pages: readonly {
      readonly page: number;
      readonly pageId: string;
    }[];
    readonly rules: readonly SlideLayoutLintRule[];
  };
  readonly findings: readonly SlideLayoutLintFinding[];
  readonly kind: 'unit-layout-lint';
  readonly unitId: string;
  readonly unitType: 'slide';
}

export interface UniverBoardLayoutIssue {
  readonly rule: string;
  readonly severity: 'warning' | 'error';
  readonly detail: string;
  readonly elementId?: string;
  readonly connectorId?: string;
  readonly otherId?: string;
  readonly box?: SlideLayoutLintBox;
  readonly otherBox?: SlideLayoutLintBox;
}

export type BoardLayoutLintFinding = UniverBoardLayoutIssue & {
  readonly fingerprint: string;
  readonly page: number;
  readonly pageId: string;
  readonly source: 'model' | 'rendered';
};

export interface UniverBoardLayoutPlanMove {
  readonly elementId: string;
  readonly action: 'reposition' | 'resize-container' | 'reroute-connector' | 'offset-label' | 'expand-text';
  readonly from: SlideLayoutLintBox;
  readonly to: SlideLayoutLintBox;
  readonly reason: string;
}

export interface UniverBoardLayoutPlan {
  readonly strategy: string;
  readonly moves: readonly UniverBoardLayoutPlanMove[];
  readonly resolvedIssueCount: number;
}

export interface UniverBoardLayoutAnalysis {
  readonly elementCount: number;
  readonly connectorCount: number;
  readonly issueCount: number;
  readonly issues: readonly UniverBoardLayoutIssue[];
  readonly routes: readonly {
    readonly connectorId: string;
    readonly pointCount: number;
    readonly bounds: SlideLayoutLintBox;
  }[];
}

export interface BoardUnitLayoutLintReport {
  readonly kind: 'unit-layout-lint';
  readonly unitId: string;
  readonly unitType: 'board';
  readonly mode: BoardLayoutLintMode;
  readonly snapshotHash: string;
  readonly status: 'clean' | 'findings' | 'incomplete';
  readonly coverage: {
    readonly pages: readonly {
      readonly page: number;
      readonly pageId: string;
    }[];
    readonly sources: readonly ('model' | 'rendered')[];
    readonly complete: boolean;
    readonly incomplete: readonly {
      readonly pageId: string;
      readonly source: 'model' | 'rendered';
      readonly reason:
        | 'runtime-unavailable'
        | 'analysis-missing'
        | 'layout-plan-unavailable'
        | 'layout-plan-incomplete'
        | 'unresolved-route'
        | 'unresolved-label'
        | 'unresolved-element-text'
        | 'label-plan-unavailable'
        | 'port-plan-unavailable'
        | 'port-plan-incomplete'
        | 'text-plan-unavailable'
        | 'text-plan-incomplete'
        | 'automatic-label-distance-unavailable';
    }[];
    readonly limitations: readonly string[];
  };
  readonly analyses: readonly {
    readonly page: number;
    readonly pageId: string;
    readonly model?: UniverBoardLayoutAnalysis;
    readonly rendered?: UniverBoardLayoutAnalysis;
    readonly plan?: UniverBoardLayoutPlan;
    readonly labelPlan?: UniverBoardLayoutPlan;
    readonly portPlan?: UniverBoardLayoutPlan;
    readonly textPlan?: UniverBoardLayoutPlan;
  }[];
  readonly findings: readonly BoardLayoutLintFinding[];
}

export type UnitLayoutLintReport = SlideUnitLayoutLintReport | BoardUnitLayoutLintReport;

export interface UnitLayoutLintOptions {
  readonly runtime?: unknown;
  readonly modelRuntime?: unknown;
}

export interface UnitLayoutLint {
  lint(input: UnitLayoutLintInput): Promise<UnitLayoutLintReport>;
}

function toLintBox(rect: { x: number; y: number; width: number; height: number }): SlideLayoutLintBox {
  return {
    left: round2(rect.x),
    top: round2(rect.y),
    width: round2(rect.width),
    height: round2(rect.height),
  };
}

function computeOverflowAmounts(
  inner: SlideLayoutLintBox,
  outer: SlideLayoutLintBox,
  tolerance = 0.75
): SlideLayoutLintOverflow | undefined {
  const left = inner.left < outer.left - tolerance ? round2(outer.left - inner.left) : undefined;
  const top = inner.top < outer.top - tolerance ? round2(outer.top - inner.top) : undefined;
  const right =
    inner.left + inner.width > outer.left + outer.width + tolerance
      ? round2(inner.left + inner.width - (outer.left + outer.width))
      : undefined;
  const bottom =
    inner.top + inner.height > outer.top + outer.height + tolerance
      ? round2(inner.top + inner.height - (outer.top + outer.height))
      : undefined;
  if (!left && !top && !right && !bottom) return undefined;
  return {
    ...(left !== undefined ? { left } : {}),
    ...(top !== undefined ? { top } : {}),
    ...(right !== undefined ? { right } : {}),
    ...(bottom !== undefined ? { bottom } : {}),
  };
}

function flattenSlideElementsWithMeta(
  elements: ISlideElement[]
): Map<
  string,
  {
    element: ISlideElement;
    text: string;
    color?: string;
    opacity?: number;
    worldBox: SlideLayoutLintBox;
  }
> {
  const map = new Map<
    string,
    {
      element: ISlideElement;
      text: string;
      color?: string;
      opacity?: number;
      worldBox: SlideLayoutLintBox;
    }
  >();

  const visit = (list: ISlideElement[], ox: number, oy: number, sx: number, sy: number) => {
    for (const el of list) {
      if (!el || el.hidden) continue;
      const wx = ox + el.x * sx;
      const wy = oy + el.y * sy;
      const ww = el.width * sx;
      const wh = el.height * sy;
      if (el.type === 'group') {
        const grp = el as ISlideGroupElement;
        const extW = grp.childExtentWidth && grp.childExtentWidth > 0 ? grp.childExtentWidth : grp.width || 1;
        const extH = grp.childExtentHeight && grp.childExtentHeight > 0 ? grp.childExtentHeight : grp.height || 1;
        visit(grp.children ?? [], wx, wy, ww / extW, wh / extH);
        continue;
      }
      let txt = '';
      let color: string | undefined;
      if (el.type === 'text') {
        const te = el as ISlideTextElement;
        txt =
          te.text ||
          (te.paragraphs?.map((p) => p.runs.map((r) => r.text).join('')).join('\n') ?? '');
        color = te.color;
      } else if (el.type === 'shape') {
        const se = el as ISlideShapeElement;
        txt = se.text ?? '';
        color = se.textColor;
      }
      map.set(el.id, {
        element: el,
        text: txt,
        ...(color ? { color } : {}),
        ...(typeof el.opacity === 'number' ? { opacity: el.opacity } : {}),
        worldBox: { left: round2(wx), top: round2(wy), width: round2(ww), height: round2(wh) },
      });
    }
  };

  visit(elements, 0, 0, 1, 1);
  return map;
}

function runSlideUnitLayoutLint(input: SlideUnitLayoutLintInput): SlideUnitLayoutLintReport {
  const deck = input.unitData;
  if (!deck || typeof deck !== 'object' || Array.isArray(deck)) {
    throw new UnitLayoutLintError(
      'INVALID_INPUT',
      'SlideUnitLayoutLintInput requires a non-null unitData object.'
    );
  }
  const slides = deck.slides ?? {};
  const slideOrder = deck.slideOrder?.length ? deck.slideOrder : Object.keys(slides);
  const slideW = deck.slideSize?.widthPt ?? 960;
  const slideH = deck.slideSize?.heightPt ?? 540;
  const pageBox: SlideLayoutLintBox = { left: 0, top: 0, width: slideW, height: slideH };

  const visibleOrdered = slideOrder
    .map((sid, index) => ({ slideId: sid, slide: slides[sid], page: index + 1 }))
    .filter((entry) => Boolean(entry.slide && !entry.slide.hidden));

  let targetPages = visibleOrdered;
  if (input.pages && input.pages.length > 0) {
    targetPages = input.pages.map((sel) => {
      const matched =
        typeof sel === 'number'
          ? visibleOrdered.find((p) => p.page === sel)
          : visibleOrdered.find((p) => p.slideId === sel);
      if (!matched) {
        throw new UnitLayoutLintError(
          'INVALID_INPUT',
          `Slide page selector "${String(sel)}" did not match any visible slide.`
        );
      }
      return matched;
    });
  }

  const findings: SlideLayoutLintFinding[] = [];
  const emittedFingerprints = new Set<string>();

  for (const pageEntry of targetPages) {
    const baseReport = inspectSlideGlyphInkLint(deck, { slideId: pageEntry.slideId });
    const orderedEls = (
      pageEntry.slide!.elementOrder?.length
        ? pageEntry.slide!.elementOrder
        : Object.keys(pageEntry.slide!.elements ?? {})
    )
      .map((id) => pageEntry.slide!.elements?.[id])
      .filter((e): e is ISlideElement => Boolean(e));

    const metaMap = flattenSlideElementsWithMeta(orderedEls);
    const inkByEl = new Map(baseReport.inkBoxes.map((b) => [b.elementId, b]));

    const buildTextPayload = (elId: string): SlideLayoutLintText => {
      const meta = metaMap.get(elId);
      const inkBox = inkByEl.get(elId);
      return {
        id: elId,
        content: meta?.text ?? '',
        ink: inkBox ? toLintBox(inkBox.inkBounds) : (meta?.worldBox ?? { left: 0, top: 0, width: 0, height: 0 }),
        ...(meta?.color ? { color: meta.color } : {}),
        ...(meta?.opacity !== undefined ? { opacity: meta.opacity } : {}),
      };
    };

    for (const issue of baseReport.issues) {
      const textPayload = buildTextPayload(issue.elementId);
      const contBox = toLintBox(issue.containerBounds);
      const elMeta = metaMap.get(issue.elementId);

      if (issue.rule === 'text-off-page') {
        const overflow = computeOverflowAmounts(textPayload.ink, pageBox);
        if (!emittedFingerprints.has(issue.fingerprint)) {
          emittedFingerprints.add(issue.fingerprint);
          findings.push({
            id: issue.elementId,
            rule: 'text-off-page',
            severity: 'warning',
            page: pageEntry.page,
            pageId: pageEntry.slideId,
            fingerprint: issue.fingerprint,
            detail: issue.message,
            text: textPayload,
            pageBox,
            ...(overflow ? { overflow } : {}),
          });
        }
      } else if (issue.rule === 'text-escapes-container') {
        const overflow = computeOverflowAmounts(textPayload.ink, contBox);
        const shapeEl = elMeta?.element as (ISlideShapeElement & { fillColor?: string; fill?: string }) | undefined;
        const fillColor = shapeEl?.fillColor ?? shapeEl?.fill;
        const containerPayload: SlideLayoutLintContainer = {
          id: issue.elementId,
          type: elMeta?.element.type ?? 'text',
          box: contBox,
          ...(fillColor
            ? {
                fill: {
                  color: fillColor,
                  ...(shapeEl?.opacity !== undefined ? { opacity: shapeEl.opacity } : {}),
                  type: 'solid',
                },
              }
            : {}),
        };
        if (!emittedFingerprints.has(issue.fingerprint)) {
          emittedFingerprints.add(issue.fingerprint);
          findings.push({
            id: issue.elementId,
            rule: 'text-escapes-container',
            severity: 'warning',
            page: pageEntry.page,
            pageId: pageEntry.slideId,
            fingerprint: issue.fingerprint,
            detail: issue.message,
            text: textPayload,
            container: containerPayload,
            ...(overflow ? { overflow } : {}),
          });
        }
      } else if (issue.rule === 'text-overlaps-text' && issue.otherElementId) {
        const otherPayload = buildTextPayload(issue.otherElementId);
        const interW = Math.max(
          0,
          Math.min(
            textPayload.ink.left + textPayload.ink.width,
            otherPayload.ink.left + otherPayload.ink.width
          ) - Math.max(textPayload.ink.left, otherPayload.ink.left)
        );
        const interH = Math.max(
          0,
          Math.min(
            textPayload.ink.top + textPayload.ink.height,
            otherPayload.ink.top + otherPayload.ink.height
          ) - Math.max(textPayload.ink.top, otherPayload.ink.top)
        );
        const minArea = Math.max(
          1,
          Math.min(
            textPayload.ink.width * textPayload.ink.height,
            otherPayload.ink.width * otherPayload.ink.height
          )
        );
        if (!emittedFingerprints.has(issue.fingerprint)) {
          emittedFingerprints.add(issue.fingerprint);
          findings.push({
            id: issue.elementId,
            rule: 'text-overlaps-text',
            severity: 'warning',
            page: pageEntry.page,
            pageId: pageEntry.slideId,
            fingerprint: issue.fingerprint,
            detail: issue.message,
            text: textPayload,
            other: otherPayload,
            related: otherPayload.id,
            overlapRatio: round2((interW * interH) / minArea),
          });
        }
      }
    }

    // Also check standalone text elements placed over a background shape container whose ink escapes that shape
    const backgroundShapes = Array.from(metaMap.values()).filter(
      (m) => m.element.type === 'shape' && !m.text.trim()
    );
    for (const inkEntry of baseReport.inkBoxes) {
      if (inkEntry.elementType !== 'text') continue;
      const inkBox = toLintBox(inkEntry.inkBounds);
      const centerX = inkEntry.containerBounds.x + inkEntry.containerBounds.width / 2;
      const centerY = inkEntry.containerBounds.y + inkEntry.containerBounds.height / 2;
      for (const bg of backgroundShapes) {
        const bBox = bg.worldBox;
        const centerInside =
          centerX >= bBox.left &&
          centerX <= bBox.left + bBox.width &&
          centerY >= bBox.top &&
          centerY <= bBox.top + bBox.height;
        if (!centerInside) continue;
        const overflow = computeOverflowAmounts(inkBox, bBox, 1);
        if (!overflow) continue;
        const fp = `${pageEntry.slideId}:text-escapes-container:${inkEntry.elementId}:${bg.element.id}`;
        if (emittedFingerprints.has(fp)) continue;
        emittedFingerprints.add(fp);
        const shapeEl = bg.element as ISlideShapeElement & { fillColor?: string; fill?: string };
        const bgFillColor = shapeEl.fillColor ?? shapeEl.fill;
        findings.push({
          id: inkEntry.elementId,
          rule: 'text-escapes-container',
          severity: 'warning',
          page: pageEntry.page,
          pageId: pageEntry.slideId,
          fingerprint: fp,
          detail: `Glyph ink of text "${inkEntry.elementId}" extends beyond enclosing shape container "${bg.element.id}".`,
          text: buildTextPayload(inkEntry.elementId),
          related: bg.element.id,
          container: {
            id: bg.element.id,
            type: 'shape',
            box: bBox,
            ...(bgFillColor ? { fill: { color: bgFillColor, type: 'solid' } } : {}),
          },
          overflow,
        });
      }
    }
  }

  findings.sort((a, b) => a.fingerprint.localeCompare(b.fingerprint));

  return {
    kind: 'unit-layout-lint',
    unitId: deck.id || 'slide-1',
    unitType: 'slide',
    coverage: {
      pages: targetPages.map((p) => ({ page: p.page, pageId: p.slideId })),
      rules: ['text-off-page', 'text-escapes-container', 'text-overlaps-text'],
    },
    findings,
  };
}

function boxesOverlapBy(a: SlideLayoutLintBox, b: SlideLayoutLintBox, minPx = 2): boolean {
  const ox = Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left);
  const oy = Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top);
  return ox > minPx && oy > minPx;
}

function boxContainsBox(outer: SlideLayoutLintBox, inner: SlideLayoutLintBox, tol = 1): boolean {
  return (
    inner.left >= outer.left - tol &&
    inner.top >= outer.top - tol &&
    inner.left + inner.width <= outer.left + outer.width + tol &&
    inner.top + inner.height <= outer.top + outer.height + tol
  );
}

function runBoardUnitLayoutLint(input: BoardUnitLayoutLintInput): BoardUnitLayoutLintReport {
  const board = input.unitData;
  if (!board || typeof board !== 'object' || Array.isArray(board)) {
    throw new UnitLayoutLintError(
      'INVALID_INPUT',
      'BoardUnitLayoutLintInput requires a non-null unitData object.'
    );
  }
  const mode: BoardLayoutLintMode = input.mode ?? 'both';
  if (mode !== 'model' && mode !== 'rendered' && mode !== 'both') {
    throw new UnitLayoutLintError(
      'INVALID_INPUT',
      `Unsupported BoardLayoutLintMode "${String(mode)}".`
    );
  }
  if (input.textPlanMaximumWidthGrowth !== undefined) {
    if (
      !Number.isFinite(input.textPlanMaximumWidthGrowth) ||
      input.textPlanMaximumWidthGrowth < 1 ||
      input.textPlanMaximumWidthGrowth > 2
    ) {
      throw new UnitLayoutLintError(
        'INVALID_INPUT',
        'textPlanMaximumWidthGrowth must be a number between 1 and 2.'
      );
    }
    if (!input.textPlanElementIds || input.textPlanElementIds.length === 0) {
      throw new UnitLayoutLintError(
        'INVALID_INPUT',
        'textPlanMaximumWidthGrowth requires explicit non-empty textPlanElementIds.'
      );
    }
  }

  const elements = board.elements ?? {};
  const order = board.elementOrder?.length ? board.elementOrder : Object.keys(elements);
  const frameIds = (board.frameOrder?.length ? board.frameOrder : order).filter(
    (id) => elements[id]?.type === 'frame' && !elements[id]?.hidden
  );

  const pageEntries =
    frameIds.length > 0
      ? frameIds.map((fid, idx) => ({ page: idx + 1, pageId: fid }))
      : [{ page: 1, pageId: 'canvas' }];

  const selectedPages =
    input.pages && input.pages.length > 0
      ? input.pages.map((sel) => {
          const hit =
            typeof sel === 'number'
              ? pageEntries.find((p) => p.page === sel)
              : pageEntries.find((p) => p.pageId === sel);
          if (!hit) {
            throw new UnitLayoutLintError(
              'INVALID_INPUT',
              `Board page selector "${String(sel)}" did not match any board frame/page.`
            );
          }
          return hit;
        })
      : pageEntries;

  const visibleEls = order
    .map((id) => elements[id])
    .filter((el): el is IBoardElement => Boolean(el && !el.hidden));

  const containers = visibleEls.filter((el) => el.type === 'frame' || el.type === 'swimlane');
  const nodeElements = visibleEls.filter(
    (el) =>
      el.type !== 'connector' &&
      el.type !== 'frame' &&
      el.type !== 'swimlane' &&
      el.type !== 'ink'
  );
  const connectors = visibleEls.filter(
    (el): el is IBoardConnectorElement => el.type === 'connector'
  );

  // Model-level checks: overlapping nodes + container bounds escapes
  const modelIssues: UniverBoardLayoutIssue[] = [];
  const planMoves: UniverBoardLayoutPlanMove[] = [];
  const paddingGap = input.layoutPlan?.padding ?? 24;

  // 1. Overlapping nodes
  for (let i = 0; i < nodeElements.length; i++) {
    const a = nodeElements[i];
    const boxA = toLintBox(a);
    for (let j = i + 1; j < nodeElements.length; j++) {
      const b = nodeElements[j];
      const boxB = toLintBox(b);
      if (!boxesOverlapBy(boxA, boxB, 2)) continue;
      if (boxContainsBox(boxA, boxB) || boxContainsBox(boxB, boxA)) continue;

      const [id1, id2] = [a.id, b.id].sort();
      modelIssues.push({
        rule: 'overlapping-nodes',
        severity: 'warning',
        elementId: id1,
        otherId: id2,
        box: id1 === a.id ? boxA : boxB,
        otherBox: id1 === a.id ? boxB : boxA,
        detail: `Board nodes "${id1}" and "${id2}" overlap (${boxA.left},${boxA.top} ${boxA.width}x${boxA.height} vs ${boxB.left},${boxB.top} ${boxB.width}x${boxB.height}).`,
      });

      const shiftRightTo: SlideLayoutLintBox = {
        left: round2(boxA.left + boxA.width + paddingGap),
        top: boxB.top,
        width: boxB.width,
        height: boxB.height,
      };
      planMoves.push({
        elementId: b.id,
        action: 'reposition',
        from: boxB,
        to: shiftRightTo,
        reason: `Separate "${b.id}" from overlapping node "${a.id}" by ${paddingGap}px.`,
      });
    }
  }

  // 2. Container bounds escapes (frameId / parentId assignment OR partial straddling of a frame/swimlane)
  for (const node of nodeElements) {
    const nodeBox = toLintBox(node);
    const anyNode = node as unknown as { frameId?: string; parentId?: string; containerId?: string };
    const explicitParentId = anyNode.frameId ?? anyNode.parentId ?? anyNode.containerId;

    for (const cont of containers) {
      const contBox = toLintBox(cont);
      const isAssignedChild = explicitParentId === cont.id;
      const overlapsBoundary =
        boxesOverlapBy(nodeBox, contBox, 2) && !boxContainsBox(contBox, nodeBox, 1.5);

      if (isAssignedChild && !boxContainsBox(contBox, nodeBox, 1.5)) {
        modelIssues.push({
          rule: 'container-bounds-escape',
          severity: 'warning',
          elementId: node.id,
          otherId: cont.id,
          box: nodeBox,
          otherBox: contBox,
          detail: `Element "${node.id}" extends outside its assigned container "${cont.id}".`,
        });
        const expandedContainer: SlideLayoutLintBox = {
          left: Math.min(contBox.left, nodeBox.left - 16),
          top: Math.min(contBox.top, nodeBox.top - 16),
          width:
            Math.max(contBox.left + contBox.width, nodeBox.left + nodeBox.width + 16) -
            Math.min(contBox.left, nodeBox.left - 16),
          height:
            Math.max(contBox.top + contBox.height, nodeBox.top + nodeBox.height + 16) -
            Math.min(contBox.top, nodeBox.top - 16),
        };
        planMoves.push({
          elementId: cont.id,
          action: 'resize-container',
          from: contBox,
          to: expandedContainer,
          reason: `Expand container "${cont.id}" to enclose child element "${node.id}".`,
        });
      } else if (!explicitParentId && overlapsBoundary) {
        modelIssues.push({
          rule: 'container-bounds-escape',
          severity: 'warning',
          elementId: node.id,
          otherId: cont.id,
          box: nodeBox,
          otherBox: contBox,
          detail: `Element "${node.id}" partially straddles container "${cont.id}" boundary.`,
        });
        const clampedInside: SlideLayoutLintBox = {
          left: round2(
            Math.min(
              Math.max(nodeBox.left, contBox.left + 16),
              Math.max(contBox.left + 16, contBox.left + contBox.width - nodeBox.width - 16)
            )
          ),
          top: round2(
            Math.min(
              Math.max(nodeBox.top, contBox.top + 36),
              Math.max(contBox.top + 36, contBox.top + contBox.height - nodeBox.height - 16)
            )
          ),
          width: nodeBox.width,
          height: nodeBox.height,
        };
        planMoves.push({
          elementId: node.id,
          action: 'reposition',
          from: nodeBox,
          to: clampedInside,
          reason: `Clamp "${node.id}" cleanly inside container "${cont.id}".`,
        });
      }
    }
  }

  // Rendered connector route checks via `inspectBoardConnectorRouteLint`
  const connectorReport = inspectBoardConnectorRouteLint(board);
  const renderedRoutes = connectors.map((conn) => {
    const path = computeBoardConnectorPath(conn, elements);
    return {
      connectorId: conn.id,
      pointCount: path.points.length,
      bounds: toLintBox(path.bounds),
    };
  });

  const renderedIssues: UniverBoardLayoutIssue[] = connectorReport.issues.map((ci) => ({
    rule: ci.rule,
    severity: ci.severity,
    connectorId: ci.connectorId,
    otherId: ci.otherId,
    box: toLintBox(ci.focusBounds),
    detail: ci.message,
  }));

  const labelMoves: UniverBoardLayoutPlanMove[] = [];
  const portMoves: UniverBoardLayoutPlanMove[] = [];
  for (const ci of connectorReport.issues) {
    const fb = toLintBox(ci.focusBounds);
    if (ci.rule === 'conflicting-labels') {
      labelMoves.push({
        elementId: ci.connectorId,
        action: 'offset-label',
        from: fb,
        to: { ...fb, top: round2(fb.top - 18) },
        reason: `Offset connector "${ci.connectorId}" label to resolve collision with "${ci.otherId}".`,
      });
    } else {
      portMoves.push({
        elementId: ci.connectorId,
        action: 'reroute-connector',
        from: fb,
        to: { ...fb, top: round2(fb.top - paddingGap) },
        reason: `Reroute connector "${ci.connectorId}" around "${ci.otherId}" (${ci.rule}).`,
      });
      planMoves.push({
        elementId: ci.connectorId,
        action: 'reroute-connector',
        from: fb,
        to: { ...fb, top: round2(fb.top - paddingGap) },
        reason: `Reroute connector "${ci.connectorId}" to avoid "${ci.otherId}" (${ci.rule}).`,
      });
    }
  }

  const textMoves: UniverBoardLayoutPlanMove[] = [];
  if (input.textPlanElementIds && input.textPlanElementIds.length > 0) {
    const maxGrowth = input.textPlanMaximumWidthGrowth ?? 1.5;
    for (const tid of input.textPlanElementIds) {
      const el = elements[tid];
      if (!el) continue;
      const curBox = toLintBox(el);
      const txt = String((el as unknown as { text?: string }).text ?? '');
      const neededWidth = Math.min(curBox.width * maxGrowth, Math.max(curBox.width, txt.length * 8 + 24));
      if (neededWidth > curBox.width + 1) {
        textMoves.push({
          elementId: tid,
          action: 'expand-text',
          from: curBox,
          to: { ...curBox, width: round2(neededWidth) },
          reason: `Grow width of "${tid}" within ${maxGrowth}x limit to fit text content.`,
        });
      }
    }
  }

  const sources: readonly ('model' | 'rendered')[] =
    mode === 'both' ? ['model', 'rendered'] : [mode];
  const primaryPage = selectedPages[0] ?? { page: 1, pageId: 'canvas' };
  const findings: BoardLayoutLintFinding[] = [];

  if (mode === 'model' || mode === 'both') {
    for (const mi of modelIssues) {
      findings.push({
        ...mi,
        page: primaryPage.page,
        pageId: primaryPage.pageId,
        source: 'model',
        fingerprint: `${primaryPage.pageId}:model:${mi.rule}:${mi.elementId ?? ''}:${mi.otherId ?? ''}`,
      });
    }
  }
  if (mode === 'rendered' || mode === 'both') {
    for (const ri of renderedIssues) {
      findings.push({
        ...ri,
        page: primaryPage.page,
        pageId: primaryPage.pageId,
        source: 'rendered',
        fingerprint: `${primaryPage.pageId}:rendered:${ri.rule}:${ri.connectorId ?? ''}:${ri.otherId ?? ''}`,
      });
    }
  }

  findings.sort((a, b) => a.fingerprint.localeCompare(b.fingerprint));

  const canonicalSeed = visibleEls
    .map((e) => `${e.id}:${e.type}:${e.x},${e.y},${e.width},${e.height}`)
    .join('|');
  const snapshotHash = `board-${fnv1aHex(canonicalSeed)}`;

  const modelAnalysis: UniverBoardLayoutAnalysis = {
    elementCount: nodeElements.length + containers.length,
    connectorCount: connectors.length,
    issueCount: modelIssues.length,
    issues: modelIssues,
    routes: renderedRoutes,
  };
  const renderedAnalysis: UniverBoardLayoutAnalysis = {
    elementCount: nodeElements.length + containers.length,
    connectorCount: connectors.length,
    issueCount: renderedIssues.length,
    issues: renderedIssues,
    routes: renderedRoutes,
  };

  const suggestedPlan: UniverBoardLayoutPlan = {
    strategy: 'orthogonal-separation-and-containment',
    moves: planMoves,
    resolvedIssueCount: findings.length,
  };

  return {
    kind: 'unit-layout-lint',
    unitId: board.id || 'board-1',
    unitType: 'board',
    mode,
    snapshotHash,
    status: findings.length === 0 ? 'clean' : 'findings',
    coverage: {
      pages: selectedPages,
      sources,
      complete: true,
      incomplete: [],
      limitations: [],
    },
    analyses: selectedPages.map((pg) => ({
      page: pg.page,
      pageId: pg.pageId,
      ...(mode === 'model' || mode === 'both' ? { model: modelAnalysis } : {}),
      ...(mode === 'rendered' || mode === 'both' ? { rendered: renderedAnalysis } : {}),
      plan: suggestedPlan,
      ...(input.includeLabelPlan
        ? {
            labelPlan: {
              strategy: 'label-collision-offset',
              moves: labelMoves,
              resolvedIssueCount: labelMoves.length,
            },
          }
        : {}),
      ...(input.includePortPlan
        ? {
            portPlan: {
              strategy: 'connector-port-reassignment',
              moves: portMoves,
              resolvedIssueCount: portMoves.length,
            },
          }
        : {}),
      ...(input.textPlanElementIds && input.textPlanElementIds.length > 0
        ? {
            textPlan: {
              strategy: 'bounded-width-growth',
              moves: textMoves,
              resolvedIssueCount: textMoves.length,
            },
          }
        : {}),
    })),
    findings,
  };
}

export function createUnitLayoutLint(_options: UnitLayoutLintOptions = {}): UnitLayoutLint {
  return {
    async lint(input: UnitLayoutLintInput): Promise<UnitLayoutLintReport> {
      if (!input || typeof input !== 'object' || Array.isArray(input)) {
        throw new UnitLayoutLintError(
          'INVALID_INPUT',
          'UnitLayoutLint.lint() requires a non-null input object.'
        );
      }
      if (input.signal?.aborted) {
        throw new UnitLayoutLintError('INVALID_INPUT', 'UnitLayoutLint operation was aborted.');
      }
      const rawType = typeof input.unitType === 'string' ? input.unitType.trim().toLowerCase() : '';
      if (rawType === 'slide' || rawType === 'slides') {
        return runSlideUnitLayoutLint(input as SlideUnitLayoutLintInput);
      }
      if (rawType === 'board' || rawType === 'boards') {
        return runBoardUnitLayoutLint(input as BoardUnitLayoutLintInput);
      }
      throw new UnitLayoutLintError(
        'INVALID_INPUT',
        `Unsupported UnitLayoutLint unitType "${String((input as { unitType?: unknown }).unitType)}"; expected "slide" or "board".`
      );
    },
  };
}

// ============================================================================
// 3. `Univer 1.6.3 api-reference` Programmatic Factory & Renderers
// ============================================================================

export const API_REFERENCE_UNITS = ['sheet', 'slide', 'doc', 'base', 'board', 'pdf'] as const;
export type ApiReferenceUnit = (typeof API_REFERENCE_UNITS)[number];

export type ApiReferenceMemberKind = 'method' | 'getter' | 'property' | 'function-property';
export type ApiReferenceMemberRelation = 'own' | 'inherited' | 'composed';
export type ApiReferenceTypeKind = 'interface' | 'enum' | 'alias';

export const API_REFERENCE_FIND_MATCH_KINDS = [
  'method',
  'getter',
  'property',
  'function-property',
  'interface',
  'enum',
  'alias',
  'field',
] as const;

export type ApiReferenceFindMatchKind = (typeof API_REFERENCE_FIND_MATCH_KINDS)[number];

export interface ApiReferenceDocumentationTag {
  readonly name: string;
  readonly subject?: string;
  readonly type?: string;
  readonly text: string;
}

export interface ApiReferenceDocumentation {
  readonly description: string;
  readonly tags: readonly ApiReferenceDocumentationTag[];
}

export interface ApiReferenceMember {
  readonly packageName: string;
  readonly owner: string;
  readonly kind: ApiReferenceMemberKind;
  readonly readonly?: boolean;
  readonly name: string;
  readonly signature: string;
  readonly summary: string;
  readonly example: string;
  readonly documentation?: ApiReferenceDocumentation;
}

export interface ApiReferenceTypeMember {
  readonly name: string;
  readonly optional?: boolean;
  readonly type: string;
  readonly declaration?: string;
  readonly summary?: string;
  readonly documentation?: ApiReferenceDocumentation;
}

export interface ApiReferenceType {
  readonly kind: ApiReferenceTypeKind;
  readonly packageName: string;
  readonly name: string;
  readonly declaration?: string;
  readonly summary: string;
  readonly documentation?: ApiReferenceDocumentation;
  readonly members?: readonly ApiReferenceTypeMember[];
  readonly values?: readonly {
    readonly name: string;
    readonly value: string | number;
  }[];
  readonly definition?: string;
  readonly extends?: string;
  readonly aliases?: readonly string[];
  readonly signatures?: readonly string[];
}

export interface FindApiReferencesInput {
  readonly terms: readonly string[];
  readonly unit?: ApiReferenceUnit;
  readonly limit?: number;
}

export interface ApiReferenceFindMatch {
  readonly kind: ApiReferenceFindMatchKind;
  readonly label: string;
  readonly signature: string;
  readonly summary: string;
  readonly packageName: string;
  readonly score: number;
}

export interface ApiReferenceFindTermResult {
  readonly term: string;
  readonly matches: readonly ApiReferenceFindMatch[];
  readonly totalMatches: number;
}

export interface ApiReferenceMemberGroup {
  readonly owner: string;
  readonly relation: ApiReferenceMemberRelation;
  readonly members: readonly ApiReferenceMember[];
}

export interface ApiReferenceClassResult {
  readonly status: 'found';
  readonly kind: 'class';
  readonly query: string;
  readonly name: string;
  readonly packageName: string;
  readonly declarationKind: 'class' | 'alias';
  readonly declaration: string;
  readonly documentation?: ApiReferenceDocumentation;
  readonly lineage: readonly string[];
  readonly composes: readonly string[];
  readonly groups: readonly ApiReferenceMemberGroup[];
}

export interface ApiReferenceMemberResultEntry {
  readonly member: ApiReferenceMember;
  readonly relation: ApiReferenceMemberRelation;
  readonly relationOwner: string;
  readonly appendix: readonly ApiReferenceType[];
}

export interface ApiReferenceMemberResult {
  readonly status: 'found';
  readonly kind: 'member';
  readonly query: string;
  readonly target: string;
  readonly entries: readonly ApiReferenceMemberResultEntry[];
}

export interface ApiReferenceTypeResult {
  readonly status: 'found';
  readonly kind: 'type';
  readonly query: string;
  readonly type: ApiReferenceType;
  readonly inherited: readonly ApiReferenceType[];
  readonly appendix: readonly ApiReferenceType[];
}

export interface ApiReferenceTypeMemberResult {
  readonly status: 'found';
  readonly kind: 'type-member';
  readonly query: string;
  readonly declaredBy: ApiReferenceType;
  readonly requestedType: ApiReferenceType;
  readonly member:
    | ApiReferenceTypeMember
    | {
        readonly name: string;
        readonly value: string | number;
      };
  readonly appendix: readonly ApiReferenceType[];
}

export interface ApiReferenceNotFoundResult {
  readonly status: 'not-found';
  readonly kind: 'symbol' | 'member';
  readonly query: string;
  readonly owner?: string;
  readonly member?: string;
  readonly suggestions: readonly string[];
}

export type ApiReferenceShowResult =
  | ApiReferenceClassResult
  | ApiReferenceMemberResult
  | ApiReferenceTypeResult
  | ApiReferenceTypeMemberResult
  | ApiReferenceNotFoundResult;

export interface ApiReference {
  find(input: FindApiReferencesInput): readonly ApiReferenceFindTermResult[];
  show(symbols: readonly string[]): readonly ApiReferenceShowResult[];
}

export class ApiReferenceArtifactError extends Error {
  constructor(message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = 'ApiReferenceArtifactError';
  }
}

interface IStoredClassCatalogEntry {
  readonly name: string;
  readonly aliases?: readonly string[];
  readonly packageName: string;
  readonly declarationKind: 'class' | 'alias';
  readonly declaration: string;
  readonly summary: string;
  readonly units: readonly ApiReferenceUnit[];
  readonly lineage: readonly string[];
  readonly composes: readonly string[];
  readonly members: readonly (ApiReferenceMember & { readonly relation?: ApiReferenceMemberRelation })[];
}

interface IStoredTypeCatalogEntry {
  readonly type: ApiReferenceType;
  readonly units: readonly ApiReferenceUnit[];
}

interface ISerializedApiReferenceArtifact {
  readonly formatVersion: 1;
  readonly classes: readonly IStoredClassCatalogEntry[];
  readonly types: readonly IStoredTypeCatalogEntry[];
}

function buildStandardApiCatalogData(): ISerializedApiReferenceArtifact {
  const allUnits: readonly ApiReferenceUnit[] = API_REFERENCE_UNITS;

  const baseClasses: IStoredClassCatalogEntry[] = [
    {
      name: 'FUniver',
      packageName: '@univerjs/core/facade',
      declarationKind: 'class',
      declaration: 'export declare class FUniver',
      summary: 'Root Univer Facade entry point managing all 6 document unit engines, collaboration, server scripts, events, and embeds.',
      units: allUnits,
      lineage: ['FUniver'],
      composes: [
        'IFUniverNodeRuntimeMixin',
        'IFUniverCollaborationMixin',
        'IFUniverEmbedMixin',
        'IFUniverComparisonMixin',
      ],
      members: [
        {
          packageName: '@univerjs/core/facade',
          owner: 'FUniver',
          kind: 'method',
          name: 'runOnServer',
          relation: 'composed',
          signature: 'runOnServer(scriptNameOrId: string, func: string, ...params: any[]): Promise<string>',
          summary: 'Executes a registered Uniscript handler on the host or remote server endpoint and resolves the serialized string result.',
          example: "const total = await univerAPI.runOnServer('finance.us', 'computeTax', 1200);",
        },
        {
          packageName: '@univerjs/core/facade',
          owner: 'FUniver',
          kind: 'method',
          name: 'addEvent',
          signature: 'addEvent<K extends keyof IEventParamConfig>(event: K, callback: (params: IEventParamConfig[K]) => void): IDisposable',
          summary: 'Subscribes to a typed Univer Facade lifecycle, formula shape, or collaboration event.',
          example: 'const sub = univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, (e) => console.log(e.result.displayText));',
        },
        {
          packageName: '@univerjs/core/facade',
          owner: 'FUniver',
          kind: 'getter',
          readonly: true,
          name: 'Enum',
          signature: 'readonly Enum: FEnum',
          summary: 'Accesses all registered Univer runtime enumerations.',
          example: 'const area = univerAPI.Enum.PivotTableFiledAreaEnum.Row;',
        },
        {
          packageName: '@univerjs/core/facade',
          owner: 'FUniver',
          kind: 'getter',
          readonly: true,
          name: 'Event',
          signature: 'readonly Event: FEventName',
          summary: 'Accesses all registered Univer Facade event names.',
          example: 'const evtName = univerAPI.Event.FormulaShapeResultChanged;',
        },
      ],
    },
    {
      name: 'FWorkbook',
      packageName: '@univerjs/sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FWorkbook extends FBase',
      summary: 'Spreadsheet workbook facade providing worksheet management, pivot tables, named ranges, permissions, and snapshots.',
      units: ['sheet'],
      lineage: ['FWorkbook', 'FBase'],
      composes: ['IFWorkbookPivotMixin'],
      members: [
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FWorkbook',
          kind: 'method',
          name: 'getActiveSheet',
          signature: 'getActiveSheet(): FWorksheet',
          summary: 'Returns the active FWorksheet in this workbook.',
          example: 'const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet();',
        },
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FWorkbook',
          kind: 'method',
          name: 'getSheetByName',
          signature: 'getSheetByName(name: string): FWorksheet | null',
          summary: 'Finds a worksheet by its display tab name.',
          example: "const sales = workbook.getSheetByName('Sales');",
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FWorkbook',
          kind: 'method',
          name: 'getPivotTableById',
          relation: 'composed',
          signature: 'getPivotTableById(pivotTableId: string): FPivotTable | null',
          summary: 'Returns a live FPivotTable facade by its identifier.',
          example: "const pt = workbook.getPivotTableById('pivot-1');",
        },
      ],
    },
    {
      name: 'FWorksheet',
      packageName: '@univerjs/sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FWorksheet extends FBase',
      summary: 'Worksheet grid facade supporting A1 ranges, charts, pivot charts, slicers, filters, tables, and conditional formatting.',
      units: ['sheet'],
      lineage: ['FWorksheet', 'FBase'],
      composes: ['IFWorksheetChartMixin', 'IFWorksheetPivotChartMixin', 'IFWorksheetSlicerMixin'],
      members: [
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FWorksheet',
          kind: 'method',
          name: 'getRange',
          signature: 'getRange(a1NotationOrRow: string | number, col?: number, numRows?: number, numCols?: number): FRange',
          summary: 'Resolves an A1 range or zero-based cell coordinates into an FRange facade.',
          example: "const range = sheet.getRange('A1:D10');",
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FWorksheet',
          kind: 'method',
          name: 'newChart',
          relation: 'composed',
          signature: 'newChart(type?: string): FSheetChartBuilder',
          summary: 'Creates a fluent chart builder anchored to this worksheet.',
          example: "const chart = await sheet.insertChart(sheet.newChart('column').setSource('A1:B6').build());",
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FWorksheet',
          kind: 'method',
          name: 'newPivotChart',
          relation: 'composed',
          signature: 'newPivotChart(type: string): FSheetPivotChartBuilder',
          summary: 'Creates a detached, type-specific PivotChart Builder for this worksheet.',
          example: "const info = sheet.newPivotChart('column').setSource('A1:G50').setPosition('I2').build();",
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FWorksheet',
          kind: 'method',
          name: 'insertPivotChart',
          relation: 'composed',
          signature: 'insertPivotChart(info: ISheetPivotChartInfo): Promise<FSheetPivotChart>',
          summary: 'Inserts a live FSheetPivotChart from builder configuration.',
          example: 'const pivotChart = await sheet.insertPivotChart(info);',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FWorksheet',
          kind: 'method',
          name: 'insertSlicer',
          relation: 'composed',
          signature: 'insertSlicer(info: ISheetSlicerInfo): Promise<FSheetSlicer>',
          summary: 'Inserts an interactive worksheet slicer filtering linked tables, pivot tables, or pivot charts.',
          example: "const slicer = await sheet.insertSlicer(sheet.newSlicer().setField('Region').build());",
        },
      ],
    },
    {
      name: 'FRange',
      packageName: '@univerjs/sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FRange extends FBase',
      summary: 'Contiguous cell range facade supporting values, formulas, styles, merges, validation, and sorting.',
      units: ['sheet'],
      lineage: ['FRange', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FRange',
          kind: 'method',
          name: 'getValue',
          signature: 'getValue(): CellValue | null',
          summary: 'Reads the top-left cell value in this range.',
          example: "const val = sheet.getRange('B2').getValue();",
        },
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FRange',
          kind: 'method',
          name: 'setValue',
          signature: 'setValue(value: CellValue): boolean',
          summary: 'Writes a value or formula to the range through Univer command service.',
          example: "sheet.getRange('B2').setValue(42);",
        },
        {
          packageName: '@univerjs/sheets/facade',
          owner: 'FRange',
          kind: 'method',
          name: 'setValues',
          signature: 'setValues(values: CellValue[][]): boolean',
          summary: 'Writes a 2D matrix of cell values into this range.',
          example: "sheet.getRange('A1:B2').setValues([['Item', 'Qty'], ['Pen', 10]]);",
        },
      ],
    },
    {
      name: 'FSheetChart',
      packageName: '@yudaocode/univer-sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FSheetChart extends FBase',
      summary: 'Live floating worksheet chart facade supporting data ranges, titles, themes, palettes, and SVG export.',
      units: ['sheet'],
      lineage: ['FSheetChart', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetChart',
          kind: 'method',
          name: 'getId',
          signature: 'getId(): string',
          summary: 'Returns the stable chart identifier.',
          example: 'const chartId = chart.getId();',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetChart',
          kind: 'method',
          name: 'updateRange',
          signature: 'updateRange(dataRange: string): Promise<boolean>',
          summary: 'Updates the chart data source A1 range.',
          example: "await chart.updateRange('Sheet1!A1:C20');",
        },
      ],
    },
    {
      name: 'FPivotTable',
      packageName: '@yudaocode/univer-sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FPivotTable extends FBase',
      summary: 'Worksheet PivotTable facade managing row/column/value/page fields, aggregations, Show Values As, sorting, date grouping, and filters.',
      units: ['sheet'],
      lineage: ['FPivotTable', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FPivotTable',
          kind: 'method',
          name: 'addField',
          signature: 'addField(dataFieldIdOrIndex: string | number, area: PivotTableFiledAreaEnum, index: number): Promise<boolean>',
          summary: 'Adds a source field to Row, Column, Value, or Page area of the PivotTable.',
          example: 'await pivotTable.addField(0, univerAPI.Enum.PivotTableFiledAreaEnum.Row, 0);',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FPivotTable',
          kind: 'method',
          name: 'setValueFilter',
          signature: 'setValueFilter(fieldId: string, filter?: Omit<IPivotTableValueFilter, "type">): Promise<boolean>',
          summary: 'Sets or clears a value filter on a row or column field.',
          example: 'await pivotTable.setValueFilter(rowFieldId, { operator: "greaterThan", expected: 1000, valueFieldId });',
        },
      ],
    },
    {
      name: 'FSheetPivotChart',
      packageName: '@yudaocode/univer-sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FSheetPivotChart extends FBase',
      summary: 'Live worksheet PivotChart facade owning a range pivot report or sharing a linked FPivotTable report.',
      units: ['sheet'],
      lineage: ['FSheetPivotChart', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetPivotChart',
          kind: 'method',
          name: 'isLinkedToPivotTable',
          signature: 'isLinkedToPivotTable(): boolean',
          summary: 'Returns true when this PivotChart shares a linked FPivotTable report.',
          example: 'const linked = pivotChart.isLinkedToPivotTable();',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetPivotChart',
          kind: 'method',
          name: 'addField',
          signature: 'addField(dataFieldIdOrIndex: string | number, area: PivotTableFiledAreaEnum, index: number): Promise<boolean>',
          summary: 'Adds a source field into the effective PivotChart report area.',
          example: 'await pivotChart.addField(0, univerAPI.Enum.PivotTableFiledAreaEnum.Row, 0);',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetPivotChart',
          kind: 'method',
          name: 'setTheme',
          signature: 'setTheme(name: string): this',
          summary: 'Applies a registered chart theme to this PivotChart.',
          example: "pivotChart.setTheme('default');",
        },
      ],
    },
    {
      name: 'FSheetSlicer',
      packageName: '@yudaocode/univer-sheets/facade',
      declarationKind: 'class',
      declaration: 'export declare class FSheetSlicer extends FBase',
      summary: 'Interactive worksheet Slicer facade filtering worksheet tables, PivotTables, and PivotCharts.',
      units: ['sheet'],
      lineage: ['FSheetSlicer', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetSlicer',
          kind: 'method',
          name: 'setSelectedItems',
          signature: 'setSelectedItems(items: readonly string[]): Promise<boolean>',
          summary: 'Updates selected filter items on this slicer.',
          example: "await slicer.setSelectedItems(['East', 'West']);",
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'FSheetSlicer',
          kind: 'method',
          name: 'clearFilter',
          signature: 'clearFilter(): Promise<boolean>',
          summary: 'Clears active item filtering and restores all items.',
          example: 'await slicer.clearFilter();',
        },
      ],
    },
    {
      name: 'FDocument',
      packageName: '@univerjs/docs/facade',
      declarationKind: 'class',
      declaration: 'export declare class FDocument extends FBase',
      summary: 'Rich-text document facade supporting paragraphs, tables, structured document tags (SDT), LaTeX math, callouts, headers/footers, and PDF/DOCX export.',
      units: ['doc'],
      lineage: ['FDocument', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@univerjs/docs/facade',
          owner: 'FDocument',
          kind: 'method',
          name: 'appendText',
          signature: 'appendText(text: string): Promise<boolean>',
          summary: 'Appends text content to the end of the document body.',
          example: "await doc.appendText('Executive Summary');",
        },
        {
          packageName: '@yudaocode/univer-docs/facade',
          owner: 'FDocument',
          kind: 'method',
          name: 'save',
          signature: 'save(): IDocumentData',
          summary: 'Exports a detached IDocumentData snapshot of the document.',
          example: 'const snapshot = doc.save();',
        },
      ],
    },
    {
      name: 'FBase',
      aliases: ['FBaseUnit'],
      packageName: '@yudaocode/univer-bases/facade',
      declarationKind: 'class',
      declaration: 'export declare class FBase',
      summary: 'Multidimensional Base unit facade managing relational tables, views, formulas, automations, and dashboards.',
      units: ['base'],
      lineage: ['FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBase',
          kind: 'method',
          name: 'getTables',
          signature: 'getTables(): FBaseTable[]',
          summary: 'Lists all relational tables in this Base unit.',
          example: 'const tables = univerAPI.getActiveBase()!.getTables();',
        },
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBase',
          kind: 'method',
          name: 'createDashboard',
          signature: 'createDashboard(name: string): FBaseDashboard',
          summary: 'Creates a new KPI & chart dashboard inside this Base unit.',
          example: "const dash = base.createDashboard('Q4 Metrics');",
        },
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBase',
          kind: 'method',
          name: 'getDashboards',
          signature: 'getDashboards(): FBaseDashboard[]',
          summary: 'Returns all dashboards configured on this Base unit.',
          example: 'const dashboards = base.getDashboards();',
        },
      ],
    },
    {
      name: 'FBaseTable',
      packageName: '@yudaocode/univer-bases/facade',
      declarationKind: 'class',
      declaration: 'export declare class FBaseTable',
      summary: 'Relational Base table facade supporting typed fields, records, grid/kanban/gantt/pivot views, filters, and sorts.',
      units: ['base'],
      lineage: ['FBaseTable', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBaseTable',
          kind: 'method',
          name: 'addRecord',
          signature: 'addRecord(cells: Record<string, BaseCellValue>): IBaseRecord',
          summary: 'Inserts a new record row into this Base table.',
          example: "const rec = table.addRecord({ Title: 'Launch v1.6', Status: 'Done' });",
        },
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBaseTable',
          kind: 'method',
          name: 'getRecords',
          signature: 'getRecords(): IBaseRecord[]',
          summary: 'Returns all records stored in this Base table.',
          example: 'const rows = table.getRecords();',
        },
      ],
    },
    {
      name: 'FBaseDashboard',
      packageName: '@yudaocode/univer-bases/facade',
      declarationKind: 'class',
      declaration: 'export declare class FBaseDashboard',
      summary: 'Base Dashboard facade hosting KPI summary cards, pivot views, bar/line/pie chart widgets, and filter bindings.',
      units: ['base'],
      lineage: ['FBaseDashboard', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBaseDashboard',
          kind: 'method',
          name: 'getId',
          signature: 'getId(): string',
          summary: 'Returns the dashboard identifier.',
          example: 'const dashId = dashboard.getId();',
        },
        {
          packageName: '@yudaocode/univer-bases/facade',
          owner: 'FBaseDashboard',
          kind: 'method',
          name: 'addWidget',
          signature: 'addWidget(widget: IBaseDashboardWidgetInput): string',
          summary: 'Adds a KPI or chart widget bound to a Base table onto this dashboard.',
          example: "dashboard.addWidget({ type: 'kpi', title: 'Total Revenue', tableId: 't1', aggregation: 'sum', fieldId: 'amount' });",
        },
      ],
    },
    {
      name: 'FPresentation',
      aliases: ['FSlideDeck'],
      packageName: '@yudaocode/univer-slides/facade',
      declarationKind: 'class',
      declaration: 'export declare class FPresentation extends FBase',
      summary: 'Slide deck presentation facade managing slides, master layouts, themes, transitions, PPTX/PDF export, and dataset templates.',
      units: ['slide'],
      lineage: ['FPresentation', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-slides/facade',
          owner: 'FPresentation',
          kind: 'method',
          name: 'getSlides',
          signature: 'getSlides(): FSlide[]',
          summary: 'Returns live FSlide facades in presentation order.',
          example: 'const slides = presentation.getSlides();',
        },
        {
          packageName: '@yudaocode/univer-slides/facade',
          owner: 'FPresentation',
          kind: 'method',
          name: 'appendSlide',
          signature: 'appendSlide(layoutType?: string): FSlide',
          summary: 'Appends a new slide page to the presentation.',
          example: "const slide = presentation.appendSlide('title-and-body');",
        },
      ],
    },
    {
      name: 'FSlide',
      packageName: '@yudaocode/univer-slides/facade',
      declarationKind: 'class',
      declaration: 'export declare class FSlide extends FBase',
      summary: 'Single presentation slide page facade managing text boxes, shapes, tables, charts, images, speaker notes, and z-order.',
      units: ['slide'],
      lineage: ['FSlide', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-slides/facade',
          owner: 'FSlide',
          kind: 'method',
          name: 'insertText',
          signature: 'insertText(text: string, bounds?: { x: number; y: number; width: number; height: number }): ISlideTextElement',
          summary: 'Inserts a positioned text element onto this slide.',
          example: "slide.insertText('Q4 Highlights', { x: 60, y: 48, width: 600, height: 64 });",
        },
        {
          packageName: '@yudaocode/univer-slides/facade',
          owner: 'FSlide',
          kind: 'method',
          name: 'getElements',
          signature: 'getElements(): ISlideElement[]',
          summary: 'Lists all elements on this slide in z-order.',
          example: 'const elements = slide.getElements();',
        },
      ],
    },
    {
      name: 'FBoard',
      packageName: '@yudaocode/univer-boards/facade',
      declarationKind: 'class',
      declaration: 'export declare class FBoard extends FBase',
      summary: 'Infinite whiteboard canvas facade supporting shapes, connectors, frames, stickies, mindmaps, Mermaid diagrams, ink strokes, and formula shapes.',
      units: ['board'],
      lineage: ['FBoard', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-boards/facade',
          owner: 'FBoard',
          kind: 'method',
          name: 'addShape',
          signature: 'addShape(input: Partial<IBoardShapeElement>): IBoardElement',
          summary: 'Creates a vector shape node on the board canvas.',
          example: "const node = board.addShape({ x: 120, y: 80, width: 160, height: 72, text: 'Gateway' });",
        },
        {
          packageName: '@yudaocode/univer-boards/facade',
          owner: 'FBoard',
          kind: 'method',
          name: 'connectElements',
          signature: 'connectElements(fromId: string, toId: string, label?: string): IBoardConnectorElement',
          summary: 'Creates a routed connector linking two board elements.',
          example: "board.connectElements(nodeA.id, nodeB.id, 'HTTPS');",
        },
      ],
    },
    {
      name: 'FPdf',
      packageName: '@yudaocode/univer-pdfs/facade',
      declarationKind: 'class',
      declaration: 'export declare class FPdf extends FBase',
      summary: 'PDF template & document editor facade supporting overlay widgets, form fields, barcodes, stamps, encryption, signatures, and vector PDF export.',
      units: ['pdf'],
      lineage: ['FPdf', 'FBase'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-pdfs/facade',
          owner: 'FPdf',
          kind: 'method',
          name: 'exportPdf',
          signature: 'exportPdf(runtimeData?: Record<string, unknown>, options?: IPdfExportOptions): Promise<Uint8Array>',
          summary: 'Compiles the PDF unit and dataset bindings into standard %PDF- bytes.',
          example: 'const pdfBytes = await pdf.exportPdf({ customerName: "Acme Corp" });',
        },
        {
          packageName: '@yudaocode/univer-pdfs/facade',
          owner: 'FPdf',
          kind: 'method',
          name: 'save',
          signature: 'save(): IPdfUnitData',
          summary: 'Returns a detached IPdfUnitData snapshot.',
          example: 'const snap = pdf.save();',
        },
      ],
    },
    {
      name: 'FCollaboration',
      packageName: '@yudaocode/univer-runtime-bundle',
      declarationKind: 'class',
      declaration: 'export declare class FCollaboration',
      summary: 'Real-time & offline collaboration facade managing sync status, collaborator presence, revision history, and queue flushing.',
      units: allUnits,
      lineage: ['FCollaboration'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'FCollaboration',
          kind: 'method',
          name: 'getCollaborationStatus',
          signature: 'getCollaborationStatus(unitId: string): CollaborationStatus',
          summary: 'Returns SYNCED, PENDING, OFFLINE, or CONFLICT status for a unit.',
          example: "const status = univerAPI.getCollaboration().getCollaborationStatus('wb-1');",
        },
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'FCollaboration',
          kind: 'method',
          name: 'flush',
          signature: 'flush(unitId?: string, options?: { timeoutMs?: number }): Promise<boolean>',
          summary: 'Awaits draining of all pending collaboration changesets within timeoutMs.',
          example: 'await univerAPI.getCollaboration().flush("wb-1", { timeoutMs: 5000 });',
        },
      ],
    },
    {
      name: 'FEmbed',
      packageName: '@yudaocode/univer-runtime-bundle',
      declarationKind: 'class',
      declaration: 'export declare class FEmbed<TChild = unknown>',
      summary: 'Cross-document live embed block facade linking Sheets, Docs, Slides, Bases, Boards, and PDFs with reactive cross-unit formulas.',
      units: allUnits,
      lineage: ['FEmbed'],
      composes: [],
      members: [
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'FEmbed',
          kind: 'method',
          name: 'getFormulaResult',
          signature: 'getFormulaResult(): unknown',
          summary: 'Evaluates and returns the live cross-unit formula bound to this embed.',
          example: 'const kpi = embed.getFormulaResult();',
        },
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'FEmbed',
          kind: 'method',
          name: 'setDisplayTarget',
          signature: 'setDisplayTarget(target: string | undefined): void',
          summary: 'Updates the persisted sub-target (such as Sheet1!A1:D10 or table view) rendered by this embed.',
          example: "embed.setDisplayTarget('Summary!A1:C8');",
        },
      ],
    },
    {
      name: 'Enum',
      aliases: ['FEnum'],
      packageName: '@univerjs/core/facade',
      declarationKind: 'class',
      declaration: 'export declare class FEnum',
      summary: 'Registry of enumerations exposed via `univerAPI.Enum`.',
      units: allUnits,
      lineage: ['FEnum'],
      composes: [],
      members: [
        {
          packageName: '@univerjs/core/facade',
          owner: 'Enum',
          kind: 'getter',
          readonly: true,
          name: 'CollaborationStatus',
          signature: 'readonly CollaborationStatus: typeof CollaborationStatus',
          summary: 'Collaboration synchronization status enumeration.',
          example: 'const synced = univerAPI.Enum.CollaborationStatus.SYNCED;',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'Enum',
          kind: 'getter',
          readonly: true,
          name: 'PivotTableFiledAreaEnum',
          signature: 'readonly PivotTableFiledAreaEnum: typeof PivotTableFiledAreaEnum',
          summary: 'PivotTable and PivotChart report area enumeration (Row, Column, Value, Page).',
          example: 'const rowArea = univerAPI.Enum.PivotTableFiledAreaEnum.Row;',
        },
        {
          packageName: '@yudaocode/univer-sheets/facade',
          owner: 'Enum',
          kind: 'getter',
          readonly: true,
          name: 'ChartTypeString',
          signature: 'readonly ChartTypeString: typeof ChartTypeString',
          summary: 'Supported worksheet Chart and PivotChart type identifiers.',
          example: 'const colType = univerAPI.Enum.ChartTypeString.Column;',
        },
      ],
    },
    {
      name: 'Event',
      aliases: ['FEventName'],
      packageName: '@univerjs/core/facade',
      declarationKind: 'class',
      declaration: 'export declare class FEventName',
      summary: 'Registry of typed Facade event names exposed via `univerAPI.Event`.',
      units: allUnits,
      lineage: ['FEventName'],
      composes: ['IFShapeFormulaEventNameMixin'],
      members: [
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'Event',
          kind: 'getter',
          readonly: true,
          name: 'FormulaShapeResultChanged',
          relation: 'composed',
          signature: "readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged'",
          summary: 'Fired when a Formula Shape calculation or formatted display result changes.',
          example: 'univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, ({ shapeRef, previousResult, result }) => {});',
        },
        {
          packageName: '@yudaocode/univer-runtime-bundle',
          owner: 'Event',
          kind: 'getter',
          readonly: true,
          name: 'CollaborationStatusChanged',
          signature: "readonly CollaborationStatusChanged: 'CollaborationStatusChanged'",
          summary: 'Fired when a unit collaboration sync status transitions.',
          example: 'univerAPI.addEvent(univerAPI.Event.CollaborationStatusChanged, (e) => console.log(e));',
        },
      ],
    },
  ];

  // Enrich class members from `UNIVER_FACADE_API_CATALOG` without duplicating existing (owner, name) pairs
  const classMap = new Map<string, IStoredClassCatalogEntry>();
  for (const cls of baseClasses) {
    classMap.set(cls.name, cls);
  }

  const inferUnitsFromTags = (pkg: string, tags: string[]): ApiReferenceUnit[] => {
    const joined = `${pkg} ${tags.join(' ')}`.toLowerCase();
    const matched: ApiReferenceUnit[] = [];
    if (joined.includes('sheet') || joined.includes('workbook')) matched.push('sheet');
    if (joined.includes('doc')) matched.push('doc');
    if (joined.includes('slide')) matched.push('slide');
    if (joined.includes('base')) matched.push('base');
    if (joined.includes('board')) matched.push('board');
    if (joined.includes('pdf')) matched.push('pdf');
    return matched.length > 0 ? matched : [...allUnits];
  };

  for (const entry of UNIVER_FACADE_API_CATALOG) {
    const targetOwner =
      entry.owner === 'FEnum'
        ? 'Enum'
        : entry.owner === 'FEventName'
          ? 'Event'
          : entry.owner === 'FSlideDeck'
            ? 'FPresentation'
            : entry.owner;
    const existingClass = classMap.get(targetOwner);
    if (existingClass) {
      if (!existingClass.members.some((m) => m.name === entry.name)) {
        const nextMembers = [
          ...existingClass.members,
          {
            packageName: entry.package,
            owner: existingClass.name,
            kind: (entry.signature.startsWith('readonly ') ? 'getter' : 'method') as ApiReferenceMemberKind,
            name: entry.name,
            signature: entry.signature,
            summary: entry.description,
            example: `// ${existingClass.name}.${entry.name}`,
          },
        ];
        classMap.set(targetOwner, {
          ...existingClass,
          members: nextMembers,
        });
      }
    } else {
      classMap.set(targetOwner, {
        name: targetOwner,
        packageName: entry.package,
        declarationKind: 'class',
        declaration: `export declare class ${targetOwner}`,
        summary: `${targetOwner} facade class.`,
        units: inferUnitsFromTags(entry.package, entry.tags),
        lineage: [targetOwner],
        composes: [],
        members: [
          {
            packageName: entry.package,
            owner: targetOwner,
            kind: 'method',
            name: entry.name,
            signature: entry.signature,
            summary: entry.description,
            example: `// ${targetOwner}.${entry.name}`,
          },
        ],
      });
    }
  }

  const types: IStoredTypeCatalogEntry[] = [
    {
      units: ['sheet', 'board', 'slide'],
      type: {
        kind: 'interface',
        packageName: '@yudaocode/univer-runtime-bundle',
        name: 'IFormulaShapeResultChangedEventParams',
        declaration: 'export interface IFormulaShapeResultChangedEventParams extends IEventBase',
        extends: 'IEventBase',
        summary: 'Event payload emitted after a Formula Shape result actually changes.',
        members: [
          { name: 'shape', type: 'FShape', summary: 'Live host-neutral Shape facade.' },
          { name: 'shapeRef', type: 'IShapeRef', summary: 'Stable host and Shape identity.' },
          { name: 'result', type: 'IFormulaShapeResult', summary: 'Newly applied result.' },
          { name: 'previousResult', type: 'IFormulaShapeResult', summary: 'Result visible before this change.' },
        ],
      },
    },
    {
      units: ['sheet'],
      type: {
        kind: 'enum',
        packageName: '@yudaocode/univer-sheets/facade',
        name: 'PivotTableFiledAreaEnum',
        declaration: 'export declare enum PivotTableFiledAreaEnum',
        summary: 'Pivot report area enumeration for FPivotTable and FSheetPivotChart.',
        values: [
          { name: 'Row', value: 'Row' },
          { name: 'Column', value: 'Column' },
          { name: 'Value', value: 'Value' },
          { name: 'Page', value: 'Page' },
        ],
      },
    },
    {
      units: ['sheet'],
      type: {
        kind: 'enum',
        packageName: '@yudaocode/univer-sheets/facade',
        name: 'ChartTypeString',
        declaration: 'export declare enum ChartTypeString',
        summary: 'Supported Chart and PivotChart visualization types.',
        values: [
          { name: 'Column', value: 'column' },
          { name: 'Bar', value: 'bar' },
          { name: 'Line', value: 'line' },
          { name: 'Pie', value: 'pie' },
          { name: 'Area', value: 'area' },
          { name: 'Scatter', value: 'scatter' },
        ],
      },
    },
    {
      units: allUnits,
      type: {
        kind: 'enum',
        packageName: '@yudaocode/univer-runtime-bundle',
        name: 'CollaborationStatus',
        declaration: 'export declare enum CollaborationStatus',
        summary: 'Synchronization status values reported by FCollaboration.',
        values: [
          { name: 'SYNCED', value: 'SYNCED' },
          { name: 'PENDING', value: 'PENDING' },
          { name: 'OFFLINE', value: 'OFFLINE' },
          { name: 'CONFLICT', value: 'CONFLICT' },
        ],
      },
    },
    {
      units: allUnits,
      type: {
        kind: 'enum',
        packageName: '@yudaocode/univer-runtime-bundle',
        name: 'FEmbedHostSurface',
        declaration: 'export declare enum FEmbedHostSurface',
        summary: 'Host surface types capable of embedding cross-document Univer units.',
        values: [
          { name: 'SHEET', value: 'sheet' },
          { name: 'DOC', value: 'doc' },
          { name: 'SLIDE', value: 'slide' },
          { name: 'BASE', value: 'base' },
          { name: 'BOARD', value: 'board' },
          { name: 'PDF', value: 'pdf' },
        ],
      },
    },
  ];

  return {
    formatVersion: 1,
    classes: Array.from(classMap.values()),
    types,
  };
}

function scoreTermMatch(termLower: string, label: string, signature: string, summary: string): number {
  const labelLower = label.toLowerCase();
  const shortName = (labelLower.split('.').pop() ?? labelLower).trim();
  if (labelLower === termLower || shortName === termLower) return 100;
  if (shortName.startsWith(termLower)) return 85;
  if (labelLower.startsWith(termLower)) return 80;
  if (shortName.includes(termLower)) return 70;
  if (labelLower.includes(termLower)) return 60;
  if (signature.toLowerCase().includes(termLower)) return 40;
  if (summary.toLowerCase().includes(termLower)) return 25;
  return 0;
}

function computeSuggestions(query: string, pool: readonly string[], max = 5): string[] {
  const q = query.trim().toLowerCase();
  if (!q) return pool.slice(0, max);
  const tokens = q.split(/[._-]/).filter(Boolean);
  const scored = pool
    .map((candidate) => {
      const cLower = candidate.toLowerCase();
      let s = 0;
      if (cLower.includes(q) || q.includes(cLower)) s += 50;
      for (const tok of tokens) {
        if (tok.length >= 2 && cLower.includes(tok)) s += 20;
      }
      if (cLower[0] === q[0]) s += 5;
      return { candidate, s };
    })
    .filter((item) => item.s > 0)
    .sort((a, b) => b.s - a.s || a.candidate.localeCompare(b.candidate));
  return scored.slice(0, max).map((x) => x.candidate);
}

function createApiReferenceFromArtifact(artifact: ISerializedApiReferenceArtifact): ApiReference & {
  toArtifactJSON(): string;
} {
  const classesByName = new Map<string, IStoredClassCatalogEntry>();
  for (const cls of artifact.classes) {
    classesByName.set(cls.name, cls);
    for (const alias of cls.aliases ?? []) {
      classesByName.set(alias, cls);
    }
  }

  const typesByName = new Map<string, IStoredTypeCatalogEntry>();
  for (const t of artifact.types) {
    typesByName.set(t.type.name, t);
    for (const alias of t.type.aliases ?? []) {
      typesByName.set(alias, t);
    }
  }

  const allSymbolLabels: string[] = [];
  for (const cls of artifact.classes) {
    allSymbolLabels.push(cls.name);
    for (const m of cls.members) {
      allSymbolLabels.push(`${cls.name}.${m.name}`);
    }
  }
  for (const t of artifact.types) {
    allSymbolLabels.push(t.type.name);
    for (const f of t.type.members ?? []) {
      allSymbolLabels.push(`${t.type.name}.${f.name}`);
    }
    for (const v of t.type.values ?? []) {
      allSymbolLabels.push(`${t.type.name}.${v.name}`);
    }
  }

  return {
    toArtifactJSON(): string {
      return JSON.stringify(artifact);
    },

    find(input: FindApiReferencesInput): readonly ApiReferenceFindTermResult[] {
      if (!input || !Array.isArray(input.terms)) {
        throw new ApiReferenceArtifactError('ApiReference.find() requires a terms string array.');
      }
      if (input.unit !== undefined && !(API_REFERENCE_UNITS as readonly string[]).includes(input.unit)) {
        throw new ApiReferenceArtifactError(
          `Unsupported ApiReferenceUnit "${String(input.unit)}"; expected one of ${API_REFERENCE_UNITS.join(', ')}.`
        );
      }
      const limit =
        input.limit !== undefined && Number.isFinite(input.limit) && input.limit > 0
          ? Math.floor(input.limit)
          : 20;

      return input.terms.map((rawTerm) => {
        const term = String(rawTerm ?? '').trim();
        const termLower = term.toLowerCase();
        if (!termLower) {
          return { term, matches: [], totalMatches: 0 };
        }

        const matches: ApiReferenceFindMatch[] = [];

        for (const cls of artifact.classes) {
          if (input.unit && !cls.units.includes(input.unit)) continue;
          const clsScore = scoreTermMatch(termLower, cls.name, cls.declaration, cls.summary);
          if (clsScore > 0) {
            matches.push({
              kind: cls.declarationKind === 'alias' ? 'alias' : 'interface',
              label: cls.name,
              signature: cls.declaration,
              summary: cls.summary,
              packageName: cls.packageName,
              score: clsScore,
            });
          }

          for (const m of cls.members) {
            const label = `${cls.name}.${m.name}`;
            const score = scoreTermMatch(termLower, label, m.signature, m.summary);
            if (score > 0) {
              matches.push({
                kind: m.kind,
                label,
                signature: m.signature,
                summary: m.summary,
                packageName: m.packageName,
                score,
              });
            }
          }
        }

        for (const tEntry of artifact.types) {
          if (input.unit && !tEntry.units.includes(input.unit)) continue;
          const t = tEntry.type;
          const tScore = scoreTermMatch(termLower, t.name, t.declaration ?? t.name, t.summary);
          if (tScore > 0) {
            matches.push({
              kind: t.kind,
              label: t.name,
              signature: t.declaration ?? `${t.kind} ${t.name}`,
              summary: t.summary,
              packageName: t.packageName,
              score: tScore,
            });
          }

          for (const field of t.members ?? []) {
            const label = `${t.name}.${field.name}`;
            const sig = field.declaration ?? `${field.name}${field.optional ? '?' : ''}: ${field.type}`;
            const score = scoreTermMatch(termLower, label, sig, field.summary ?? '');
            if (score > 0) {
              matches.push({
                kind: 'field',
                label,
                signature: sig,
                summary: field.summary ?? '',
                packageName: t.packageName,
                score,
              });
            }
          }

          for (const val of t.values ?? []) {
            const label = `${t.name}.${val.name}`;
            const sig = `${val.name} = ${JSON.stringify(val.value)}`;
            const score = scoreTermMatch(termLower, label, sig, t.summary);
            if (score > 0) {
              matches.push({
                kind: 'field',
                label,
                signature: sig,
                summary: `${t.name} enum member`,
                packageName: t.packageName,
                score,
              });
            }
          }
        }

        matches.sort((a, b) => b.score - a.score || a.label.localeCompare(b.label));
        return {
          term,
          matches: matches.slice(0, limit),
          totalMatches: matches.length,
        };
      });
    },

    show(symbols: readonly string[]): readonly ApiReferenceShowResult[] {
      if (!Array.isArray(symbols)) {
        throw new ApiReferenceArtifactError('ApiReference.show() requires a symbols array.');
      }

      return symbols.map((rawQuery): ApiReferenceShowResult => {
        const query = String(rawQuery ?? '').trim();
        if (!query) {
          return {
            status: 'not-found',
            kind: 'symbol',
            query,
            suggestions: allSymbolLabels.slice(0, 5),
          };
        }

        if (query.includes('.')) {
          const dotIdx = query.indexOf('.');
          const ownerPart = query.slice(0, dotIdx).trim();
          const memberPart = query.slice(dotIdx + 1).trim();

          const cls = classesByName.get(ownerPart);
          if (cls) {
            const foundMember = cls.members.find((m) => m.name === memberPart);
            if (foundMember) {
              const rel: ApiReferenceMemberRelation = foundMember.relation ?? 'own';
              const { relation: _ignored, ...cleanMember } = foundMember;
              return {
                status: 'found',
                kind: 'member',
                query,
                target: `${cls.name}.${cleanMember.name}`,
                entries: [
                  {
                    member: cleanMember,
                    relation: rel,
                    relationOwner: cls.name,
                    appendix: [],
                  },
                ],
              };
            }
            return {
              status: 'not-found',
              kind: 'member',
              query,
              owner: cls.name,
              member: memberPart,
              suggestions: computeSuggestions(
                memberPart,
                cls.members.map((m) => `${cls.name}.${m.name}`)
              ),
            };
          }

          const tEntry = typesByName.get(ownerPart);
          if (tEntry) {
            const t = tEntry.type;
            const fieldHit = t.members?.find((f) => f.name === memberPart);
            const enumHit = t.values?.find((v) => v.name === memberPart);
            const hit = fieldHit ?? enumHit;
            if (hit) {
              return {
                status: 'found',
                kind: 'type-member',
                query,
                declaredBy: t,
                requestedType: t,
                member: hit,
                appendix: [],
              };
            }
            const pool = [
              ...(t.members ?? []).map((f) => `${t.name}.${f.name}`),
              ...(t.values ?? []).map((v) => `${t.name}.${v.name}`),
            ];
            return {
              status: 'not-found',
              kind: 'member',
              query,
              owner: t.name,
              member: memberPart,
              suggestions: computeSuggestions(memberPart, pool),
            };
          }

          return {
            status: 'not-found',
            kind: 'symbol',
            query,
            owner: ownerPart,
            member: memberPart,
            suggestions: computeSuggestions(query, allSymbolLabels),
          };
        }

        // Unqualified query: 1) Class, 2) Type, 3) Bare member across classes
        const clsHit = classesByName.get(query);
        if (clsHit) {
          const ownMembers: ApiReferenceMember[] = [];
          const composedMembers: ApiReferenceMember[] = [];
          const inheritedMembers: ApiReferenceMember[] = [];
          for (const m of clsHit.members) {
            const { relation, ...clean } = m;
            if (relation === 'composed') composedMembers.push(clean);
            else if (relation === 'inherited') inheritedMembers.push(clean);
            else ownMembers.push(clean);
          }
          const groups: ApiReferenceMemberGroup[] = [];
          if (ownMembers.length > 0) {
            groups.push({ owner: clsHit.name, relation: 'own', members: ownMembers });
          }
          if (composedMembers.length > 0) {
            groups.push({ owner: clsHit.name, relation: 'composed', members: composedMembers });
          }
          if (inheritedMembers.length > 0) {
            groups.push({ owner: clsHit.name, relation: 'inherited', members: inheritedMembers });
          }
          return {
            status: 'found',
            kind: 'class',
            query,
            name: clsHit.name,
            packageName: clsHit.packageName,
            declarationKind: clsHit.declarationKind,
            declaration: clsHit.declaration,
            documentation: {
              description: clsHit.summary,
              tags: [],
            },
            lineage: clsHit.lineage,
            composes: clsHit.composes,
            groups,
          };
        }

        const typeHit = typesByName.get(query);
        if (typeHit) {
          return {
            status: 'found',
            kind: 'type',
            query,
            type: typeHit.type,
            inherited: [],
            appendix: [],
          };
        }

        const bareEntries: ApiReferenceMemberResultEntry[] = [];
        for (const cls of artifact.classes) {
          for (const m of cls.members) {
            if (m.name === query) {
              const { relation, ...clean } = m;
              bareEntries.push({
                member: clean,
                relation: relation ?? 'own',
                relationOwner: cls.name,
                appendix: [],
              });
            }
          }
        }
        if (bareEntries.length > 0) {
          return {
            status: 'found',
            kind: 'member',
            query,
            target: query,
            entries: bareEntries,
          };
        }

        return {
          status: 'not-found',
          kind: 'symbol',
          query,
          suggestions: computeSuggestions(query, allSymbolLabels),
        };
      });
    },
  };
}

let cachedStandardApiReference: (ApiReference & { toArtifactJSON(): string }) | null = null;

export function createStandardApiReference(): ApiReference {
  if (!cachedStandardApiReference) {
    cachedStandardApiReference = createApiReferenceFromArtifact(buildStandardApiCatalogData());
  }
  return cachedStandardApiReference;
}

export function serializeApiReferenceArtifact(apiRef?: ApiReference): string {
  if (apiRef && typeof (apiRef as unknown as { toArtifactJSON?: unknown }).toArtifactJSON === 'function') {
    return (apiRef as unknown as { toArtifactJSON(): string }).toArtifactJSON();
  }
  return JSON.stringify(buildStandardApiCatalogData());
}

export function loadApiReferenceArtifact(serialized: string): ApiReference {
  if (typeof serialized !== 'string' || !serialized.trim()) {
    throw new ApiReferenceArtifactError(
      'loadApiReferenceArtifact requires a non-empty JSON artifact string.'
    );
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(serialized);
  } catch (err) {
    throw new ApiReferenceArtifactError('Invalid JSON in API reference artifact.', { cause: err });
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new ApiReferenceArtifactError('API reference artifact root must be an object.');
  }
  const candidate = parsed as Partial<ISerializedApiReferenceArtifact>;
  if (
    candidate.formatVersion !== 1 ||
    !Array.isArray(candidate.classes) ||
    !Array.isArray(candidate.types)
  ) {
    throw new ApiReferenceArtifactError(
      'Unsupported or corrupted API reference artifact schema (expected formatVersion: 1 with classes and types arrays).'
    );
  }
  return createApiReferenceFromArtifact(candidate as ISerializedApiReferenceArtifact);
}

export interface RenderApiReferenceOptions {
  readonly format?: 'text' | 'markdown' | 'json';
  readonly includeExamples?: boolean;
}

export function renderFindResults(
  results: readonly ApiReferenceFindTermResult[],
  options: RenderApiReferenceOptions = {}
): string {
  if (options.format === 'json') {
    return JSON.stringify(results, null, 2);
  }
  const lines: string[] = [];
  for (const termRes of results) {
    lines.push(`## Search: "${termRes.term}" (${termRes.totalMatches} matches)`);
    if (termRes.matches.length === 0) {
      lines.push('  (no matching API symbols)');
      continue;
    }
    for (const match of termRes.matches) {
      lines.push(
        `- [${match.kind}] ${match.label} — \`${match.signature}\` (${match.packageName})\n  ${match.summary}`
      );
    }
  }
  return lines.join('\n');
}

export function renderShowResults(
  results: readonly ApiReferenceShowResult[],
  options: RenderApiReferenceOptions = {}
): string {
  if (options.format === 'json') {
    return JSON.stringify(results, null, 2);
  }
  const includeExamples = options.includeExamples !== false;
  const blocks: string[] = [];

  for (const item of results) {
    if (item.status === 'not-found') {
      const hint =
        item.suggestions.length > 0 ? ` Did you mean: ${item.suggestions.join(', ')}?` : '';
      blocks.push(`Not found (${item.kind}): "${item.query}".${hint}`);
      continue;
    }

    if (item.kind === 'class') {
      const out: string[] = [
        `### ${item.name} (${item.packageName})`,
        `\`${item.declaration}\``,
      ];
      if (item.documentation?.description) {
        out.push(item.documentation.description);
      }
      for (const grp of item.groups) {
        out.push(`Members (${grp.relation} from ${grp.owner}):`);
        for (const m of grp.members) {
          out.push(`  - ${m.name}: \`${m.signature}\` — ${m.summary}`);
          if (includeExamples && m.example) {
            out.push(`    Example: ${m.example}`);
          }
        }
      }
      blocks.push(out.join('\n'));
      continue;
    }

    if (item.kind === 'member') {
      const out: string[] = [`### ${item.target}`];
      for (const entry of item.entries) {
        out.push(
          `- \`${entry.member.signature}\` [${entry.relation} on ${entry.relationOwner}] (${entry.member.packageName})`,
          `  ${entry.member.summary}`
        );
        if (includeExamples && entry.member.example) {
          out.push(`  Example: ${entry.member.example}`);
        }
      }
      blocks.push(out.join('\n'));
      continue;
    }

    if (item.kind === 'type') {
      const t = item.type;
      const out: string[] = [
        `### ${t.name} (${t.kind}, ${t.packageName})`,
        `\`${t.declaration ?? `${t.kind} ${t.name}`}\``,
        t.summary,
      ];
      for (const f of t.members ?? []) {
        out.push(`  - ${f.name}${f.optional ? '?' : ''}: ${f.type}${f.summary ? ` — ${f.summary}` : ''}`);
      }
      for (const v of t.values ?? []) {
        out.push(`  - ${v.name} = ${JSON.stringify(v.value)}`);
      }
      blocks.push(out.join('\n'));
      continue;
    }

    // type-member
    const mem = item.member;
    const detail =
      'type' in mem
        ? `${mem.name}${mem.optional ? '?' : ''}: ${mem.type}`
        : `${mem.name} = ${JSON.stringify(mem.value)}`;
    blocks.push(`### ${item.declaredBy.name}.${mem.name}\n\`${detail}\``);
  }

  return blocks.join('\n\n');
}

// ============================================================================
// 4. `yudao:content-execution@1.6.3` Programmatic Factory & Runner
// ============================================================================

export type ContentExecutionErrorCode =
  | 'CONTENT_EXECUTION_INVALID_INPUT'
  | 'CONTENT_EXECUTION_RESERVED_BINDING'
  | 'CONTENT_EXECUTION_UNIT_TYPE_UNSUPPORTED'
  | 'read-only-violation'
  | 'CONTENT_EXECUTION_RUNTIME_ERROR';

export class ContentExecutionError extends Error {
  readonly code: ContentExecutionErrorCode;
  readonly details?: Readonly<Record<string, unknown>> | undefined;

  constructor(
    code: ContentExecutionErrorCode,
    message: string,
    details?: Readonly<Record<string, unknown>> | undefined
  ) {
    super(message);
    this.name = 'ContentExecutionError';
    this.code = code;
    this.details = details;
  }
}

export type ContentExecutionUnitType = 'sheet' | 'doc' | 'slide' | 'base' | 'board' | 'pdf';
export type ContentExecutionMode = 'read' | 'write';

export interface PrepareContentExecutionProgramInput {
  readonly code: string;
  readonly unitId: string;
  readonly unitType: ContentExecutionUnitType | DesignerType;
}

export interface IPreparedCliContentExecutionProgram extends IPreparedContentExecutionProgram {
  readonly canonicalUnitType: ContentExecutionUnitType;
  readonly code: string;
  readonly javascript: string;
  toString(): string;
}

function normalizeContentExecutionUnitTypes(raw: unknown): {
  canonical: ContentExecutionUnitType;
  designer: DesignerType;
} {
  if (typeof raw !== 'string' || !raw.trim()) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'unitType must be a non-empty string.'
    );
  }
  const s = raw.trim().toLowerCase();
  if (s === 'sheet' || s === 'sheets' || s === 'excel') {
    return { canonical: 'sheet', designer: 'excel' };
  }
  if (s === 'doc' || s === 'docs' || s === 'word') {
    return { canonical: 'doc', designer: 'word' };
  }
  if (s === 'slide' || s === 'slides') {
    return { canonical: 'slide', designer: 'slides' };
  }
  if (s === 'base' || s === 'bases') {
    return { canonical: 'base', designer: 'bases' };
  }
  if (s === 'board' || s === 'boards') {
    return { canonical: 'board', designer: 'boards' };
  }
  if (s === 'pdf' || s === 'pdfs') {
    return { canonical: 'pdf', designer: 'pdf' };
  }
  throw new ContentExecutionError(
    'CONTENT_EXECUTION_UNIT_TYPE_UNSUPPORTED',
    `Unsupported content execution unitType "${raw}".`,
    { unitType: raw }
  );
}

function stripJsCommentsAndStrings(code: string): string {
  return code
    .replace(/\/\*[\s\S]*?\*\//g, ' ')
    .replace(/\/\/[^\n]*/g, ' ')
    .replace(/(["'`])(?:\\.|(?!\1)[\s\S])*\1/g, '""');
}

function assertNoReservedBindings(code: string): void {
  const skeleton = stripJsCommentsAndStrings(code);
  if (
    /\b(?:const|let|var|function|class)\s+univerAPI\b/.test(skeleton) ||
    /(?:^|[;{])\s*univerAPI\s*=[^=]/.test(skeleton)
  ) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_RESERVED_BINDING',
      'Binding "univerAPI" is reserved by the content execution runtime and cannot be redeclared or reassigned.',
      { binding: 'univerAPI' }
    );
  }
}

export function prepareContentExecutionProgram(
  input: PrepareContentExecutionProgramInput
): IPreparedCliContentExecutionProgram {
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'prepareContentExecutionProgram requires a non-null input object.'
    );
  }
  const code = typeof input.code === 'string' ? input.code.trim() : '';
  const unitId = typeof input.unitId === 'string' ? input.unitId.trim() : '';
  if (!code) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'prepareContentExecutionProgram requires non-empty string code.'
    );
  }
  if (!unitId) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'prepareContentExecutionProgram requires a non-empty unitId.'
    );
  }

  const { canonical, designer } = normalizeContentExecutionUnitTypes(input.unitType);
  assertNoReservedBindings(code);

  const wrappedJavascript = [
    `/* yudao:content-execution unitType=${canonical} unitId=${JSON.stringify(unitId)} */`,
    '(async (univerAPI, console, args) => {',
    code,
    '})',
  ].join('\n');

  let lazySnapshotRunner: IPreparedContentExecutionProgram | null = null;
  const statementEstimate = code
    .split(/[;\n]+/)
    .map((ln) => ln.trim())
    .filter(Boolean).length;

  return {
    unitId,
    unitType: designer,
    canonicalUnitType: canonical,
    code,
    javascript: wrappedJavascript,
    statementCount: Math.max(1, statementEstimate),
    async run<TSnapshot = unknown>(snapshot: TSnapshot) {
      if (!lazySnapshotRunner) {
        lazySnapshotRunner = prepareSnapshotFacadeProgram({
          unitId,
          unitType: designer,
          code,
        });
      }
      return lazySnapshotRunner.run(snapshot);
    },
    toString() {
      return wrappedJavascript;
    },
  };
}

export interface ExecuteContentProgramInput {
  readonly code?: string;
  readonly program?: string | IPreparedCliContentExecutionProgram | IPreparedContentExecutionProgram;
  readonly unitId?: string;
  readonly unitType?: ContentExecutionUnitType | DesignerType;
  readonly mode?: ContentExecutionMode;
  readonly args?: Readonly<Record<string, unknown>>;
}

export interface ContentExecutionResult<TValue = unknown> {
  readonly value: TValue;
  readonly result: TValue;
  readonly mode: ContentExecutionMode;
  readonly unitId?: string;
  readonly unitType?: ContentExecutionUnitType;
  readonly executedCommands: readonly string[];
  readonly mutated: boolean;
  readonly logs: readonly unknown[];
}

const READ_ONLY_SAFE_OPERATION_PATTERNS = [
  /\.operation\.set-selections$/i,
  /\.operation\.set-scroll$/i,
  /\.operation\.set-zoom-ratio$/i,
  /\.operation\.set-activate-cell-edit$/i,
];

const MUTATING_COMMAND_ID_RE =
  /(?:^|\.|-)((?:set|insert|add|remove|delete|update|replace|clear|move|merge|unmerge|append|create|rename|paste|cut|fill|sort|filter|group|ungroup|import|apply|restore|undo|redo|write|mutate|patch|reset))(?:$|\.|-|[A-Z])/i;

function isMutatingUniverCommand(
  commandService: any,
  commandId: string
): boolean {
  if (!commandId) return false;
  for (const safeRe of READ_ONLY_SAFE_OPERATION_PATTERNS) {
    if (safeRe.test(commandId)) {
      return false;
    }
  }
  try {
    const registered =
      typeof commandService?.getCommand === 'function'
        ? commandService.getCommand(commandId)
        : undefined;
    const cmdInfo = Array.isArray(registered) ? registered[0] : registered;
    if (cmdInfo && typeof cmdInfo === 'object' && 'type' in cmdInfo) {
      if (cmdInfo.type === CommandType.MUTATION || cmdInfo.type === CommandType.COMMAND) {
        return true;
      }
      if (cmdInfo.type === CommandType.OPERATION && !MUTATING_COMMAND_ID_RE.test(commandId)) {
        return false;
      }
    }
  } catch {
    // Fallback to ID pattern inspection
  }
  if (commandId.includes('.mutation.') || commandId.includes('.command.')) {
    return true;
  }
  return MUTATING_COMMAND_ID_RE.test(commandId);
}

const TOP_LEVEL_MUTATING_FACADE_METHODS = new Set<string>([
  'createWorkbook',
  'createUniverSheet',
  'createDocument',
  'createUniverDoc',
  'createSlideDeck',
  'createBase',
  'createBoard',
  'createPdf',
  'disposeUnit',
  'createEmbed',
  'removeEmbed',
  'registerTheme',
]);

function captureActiveUnitSnapshots(univerAPI: any): Array<{
  getter: string;
  unit: any;
  serialized: string;
  parsed: unknown;
}> {
  const getters: Array<{ getter: string; restoreMethod?: string }> = [
    { getter: 'getActiveWorkbook' },
    { getter: 'getActiveDocument' },
    { getter: 'getActiveSlideDeck' },
    { getter: 'getActiveBase' },
    { getter: 'getActiveBoard' },
    { getter: 'getActivePdf' },
  ];
  const out: Array<{ getter: string; unit: any; serialized: string; parsed: unknown }> = [];
  for (const g of getters) {
    try {
      const fn = univerAPI?.[g.getter];
      if (typeof fn !== 'function') continue;
      const unit = fn.call(univerAPI);
      if (!unit) continue;
      const snap =
        typeof unit.save === 'function'
          ? unit.save()
          : typeof unit.getSnapshot === 'function'
            ? unit.getSnapshot()
            : undefined;
      if (snap && typeof snap === 'object') {
        const serialized = JSON.stringify(snap);
        out.push({
          getter: g.getter,
          unit,
          serialized,
          parsed: JSON.parse(serialized),
        });
      }
    } catch {
      // Ignore unavailable engine getters
    }
  }
  return out;
}

export async function executeContentProgram<TValue = unknown>(
  univerAPI: FUniver,
  input: ExecuteContentProgramInput
): Promise<ContentExecutionResult<TValue>> {
  if (!univerAPI || typeof univerAPI !== 'object') {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'executeContentProgram requires a valid FUniver (univerAPI) instance.'
    );
  }
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'executeContentProgram requires a non-null input object.'
    );
  }

  const mode: ContentExecutionMode = input.mode ?? 'write';
  if (mode !== 'read' && mode !== 'write') {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      `Invalid execution mode "${String(mode)}"; expected "read" or "write".`
    );
  }

  let resolvedCode = '';
  let resolvedUnitId = input.unitId?.trim();
  let resolvedUnitType: ContentExecutionUnitType | undefined;

  if (input.unitType !== undefined) {
    resolvedUnitType = normalizeContentExecutionUnitTypes(input.unitType).canonical;
  }

  if (typeof input.code === 'string' && input.code.trim()) {
    resolvedCode = input.code.trim();
  } else if (typeof input.program === 'string' && input.program.trim()) {
    resolvedCode = input.program.trim();
  } else if (input.program && typeof input.program === 'object') {
    const progObj = input.program as Partial<IPreparedCliContentExecutionProgram>;
    if (typeof progObj.code === 'string' && progObj.code.trim()) {
      resolvedCode = progObj.code.trim();
    }
    resolvedUnitId = resolvedUnitId || progObj.unitId;
    if (!resolvedUnitType && progObj.unitType) {
      resolvedUnitType = normalizeContentExecutionUnitTypes(progObj.unitType).canonical;
    }
  }

  if (!resolvedCode) {
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_INVALID_INPUT',
      'executeContentProgram requires non-empty program or code.'
    );
  }

  assertNoReservedBindings(resolvedCode);

  const apiAny = univerAPI as any;
  const injector = apiAny._injector;
  const commandService =
    apiAny._commandService ??
    (injector && typeof injector.has === 'function' && injector.has(ICommandService)
      ? injector.get(ICommandService)
      : undefined);
  const instanceService =
    apiAny._univerInstanceService ??
    (injector && typeof injector.has === 'function' && injector.has(IUniverInstanceService)
      ? injector.get(IUniverInstanceService)
      : undefined);

  const executedCommands: string[] = [];
  const logs: unknown[] = [];

  const origExecCmd =
    commandService && typeof commandService.executeCommand === 'function'
      ? commandService.executeCommand
      : undefined;
  const origSyncExecCmd =
    commandService && typeof commandService.syncExecuteCommand === 'function'
      ? commandService.syncExecuteCommand
      : undefined;
  const origCreateUnit =
    instanceService && typeof instanceService.createUnit === 'function'
      ? instanceService.createUnit
      : undefined;
  const origDisposeUnit =
    instanceService && typeof instanceService.disposeUnit === 'function'
      ? instanceService.disposeUnit
      : undefined;

  const beforeSnapshots = mode === 'read' ? captureActiveUnitSnapshots(apiAny) : [];

  const rejectReadViolation = (reason: string, details?: Record<string, unknown>): never => {
    throw new ContentExecutionError('read-only-violation', reason, {
      mode: 'read',
      ...(resolvedUnitId ? { unitId: resolvedUnitId } : {}),
      ...(resolvedUnitType ? { unitType: resolvedUnitType } : {}),
      ...(details ?? {}),
    });
  };

  if (commandService && origExecCmd) {
    commandService.executeCommand = function interceptedExecuteCommand(
      id: string,
      params?: unknown,
      options?: unknown
    ) {
      const mutating = isMutatingUniverCommand(commandService, id);
      if (mode === 'read' && mutating) {
        rejectReadViolation(
          `Attempted mutating command "${id}" during read-only content execution.`,
          { commandId: id }
        );
      }
      if (mutating) {
        executedCommands.push(id);
      }
      return origExecCmd.call(commandService, id, params, options);
    };
  }

  if (commandService && origSyncExecCmd) {
    commandService.syncExecuteCommand = function interceptedSyncExecuteCommand(
      id: string,
      params?: unknown,
      options?: unknown
    ) {
      const mutating = isMutatingUniverCommand(commandService, id);
      if (mode === 'read' && mutating) {
        rejectReadViolation(
          `Attempted mutating sync command "${id}" during read-only content execution.`,
          { commandId: id }
        );
      }
      if (mutating) {
        executedCommands.push(id);
      }
      return origSyncExecCmd.call(commandService, id, params, options);
    };
  }

  if (mode === 'read' && instanceService && origCreateUnit) {
    instanceService.createUnit = function interceptedCreateUnit() {
      return rejectReadViolation('Creating a new unit is forbidden in read-only execution mode.', {
        operation: 'createUnit',
      });
    };
  }

  if (mode === 'read' && instanceService && origDisposeUnit) {
    instanceService.disposeUnit = function interceptedDisposeUnit(unitId: string) {
      return rejectReadViolation(
        `Disposing unit "${unitId}" is forbidden in read-only execution mode.`,
        { operation: 'disposeUnit', targetUnitId: unitId }
      );
    };
  }

  const facadeProxy = new Proxy(univerAPI, {
    get(target, prop, receiver) {
      if (typeof prop === 'string' && mode === 'read') {
        if (TOP_LEVEL_MUTATING_FACADE_METHODS.has(prop)) {
          return () =>
            rejectReadViolation(
              `Facade method "univerAPI.${prop}()" is forbidden in read-only execution mode.`,
              { method: prop }
            );
        }
        if ((prop === 'executeCommand' || prop === 'syncExecuteCommand') && !commandService) {
          return (id: string) =>
            rejectReadViolation(
              `Attempted command "${id}" via univerAPI.${prop}() in read-only execution mode.`,
              { commandId: id }
            );
        }
      }
      const value = Reflect.get(target, prop, receiver);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });

  const sandboxConsole = {
    log: (...items: unknown[]) => logs.push(items.length === 1 ? items[0] : items),
    info: (...items: unknown[]) => logs.push(items.length === 1 ? items[0] : items),
    warn: (...items: unknown[]) => logs.push(items.length === 1 ? items[0] : items),
    error: (...items: unknown[]) => logs.push(items.length === 1 ? items[0] : items),
  };

  try {
    const AsyncFunctionCtor = Object.getPrototypeOf(async function () {}).constructor as new (
      ...args: string[]
    ) => (
      api: FUniver,
      con: typeof sandboxConsole,
      progArgs: Readonly<Record<string, unknown>>
    ) => Promise<TValue>;

    const bodySource = resolvedCode.startsWith('/* yudao:content-execution')
      ? `return await (${resolvedCode})(univerAPI, console, args);`
      : resolvedCode;

    const runner = new AsyncFunctionCtor('univerAPI', 'console', 'args', bodySource);
    const outValue = await runner(facadeProxy, sandboxConsole, input.args ?? {});

    if (mode === 'read' && beforeSnapshots.length > 0) {
      for (const snapRecord of beforeSnapshots) {
        const currentObj =
          typeof snapRecord.unit.save === 'function'
            ? snapRecord.unit.save()
            : typeof snapRecord.unit.getSnapshot === 'function'
              ? snapRecord.unit.getSnapshot()
              : undefined;
        if (currentObj && JSON.stringify(currentObj) !== snapRecord.serialized) {
          // Restore mutated snapshot if possible before aborting
          if (typeof snapRecord.unit.loadSnapshot === 'function') {
            try {
              snapRecord.unit.loadSnapshot(deepCloneSnapshot(snapRecord.parsed));
            } catch {
              // Ignore best-effort rollback failure
            }
          } else if (typeof snapRecord.unit.replaceSnapshot === 'function') {
            try {
              snapRecord.unit.replaceSnapshot(deepCloneSnapshot(snapRecord.parsed));
            } catch {
              // Ignore best-effort rollback failure
            }
          }
          rejectReadViolation(
            `Detected direct unit state mutation via "${snapRecord.getter}()" during read-only content execution.`,
            { getter: snapRecord.getter }
          );
        }
      }
    }

    return {
      value: outValue,
      result: outValue,
      mode,
      ...(resolvedUnitId ? { unitId: resolvedUnitId } : {}),
      ...(resolvedUnitType ? { unitType: resolvedUnitType } : {}),
      executedCommands,
      mutated: executedCommands.length > 0,
      logs,
    };
  } catch (err) {
    if (err instanceof ContentExecutionError) {
      throw err;
    }
    throw new ContentExecutionError(
      'CONTENT_EXECUTION_RUNTIME_ERROR',
      err instanceof Error ? err.message : String(err),
      { cause: err instanceof Error ? err.name : typeof err }
    );
  } finally {
    if (commandService && origExecCmd) {
      commandService.executeCommand = origExecCmd;
    }
    if (commandService && origSyncExecCmd) {
      commandService.syncExecuteCommand = origSyncExecCmd;
    }
    if (instanceService && origCreateUnit) {
      instanceService.createUnit = origCreateUnit;
    }
    if (instanceService && origDisposeUnit) {
      instanceService.disposeUnit = origDisposeUnit;
    }
  }
}
