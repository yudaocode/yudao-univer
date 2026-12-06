import {
  type ICellData,
  type IDocumentData,
  type IWorkbookData,
  type IWorksheetData,
  UniverInstanceType,
} from '@univerjs/core';
import { type IBaseTable, type IBaseUnitData, queryBaseTableView } from '@yudaocode/univer-bases';
import type { IBoardTableElement, IBoardUnitData } from '@yudaocode/univer-boards';
import { listDocTables } from '@yudaocode/univer-docs';
import type { IPdfTableElement, IPdfUnitData } from '@yudaocode/univer-pdfs';
import {
  a1ToCellCoords,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  parseA1Range,
  splitFormulaTopArgs,
} from '@yudaocode/univer-sheets';
import type {
  ISlideSheetEmbedElement,
  ISlideTableElement,
  ISlideUnitData,
} from '@yudaocode/univer-slides';
import {
  deepCloneSnapshot,
  extractDocParagraphs,
  FUnitComparison,
  type IFUniverComparisonMixin,
  type IUnitComparisonInput,
  type IUnitComparisonQueryResult,
  prepareUnitComparison,
} from './history-compare';
import { parseResourceRef } from './resource-catalog';
import type { DesignerType } from './types';

export enum FEmbedHostSurface {
  DocBlock = 'doc-block',
  SheetTab = 'sheet-tab',
  SheetFloating = 'sheet-float',
  BaseTable = 'base-table',
  SlidePage = 'slide-page',
  SlideFloating = 'slide-element',
  BoardFloating = 'board-element',
}

export type EmbedSurfaceType =
  | 'doc-block'
  | 'sheet-float'
  | 'sheet-tab'
  | 'base-table'
  | 'slide-page'
  | 'pdf-page'
  | 'slide-element'
  | 'board-element';

export type EmbedHostEntry =
  | 'docs-custom-block'
  | 'sheets-sheet-tab'
  | 'sheets-drawing'
  | 'bases-table'
  | 'slides-page'
  | 'slides-drawing'
  | 'boards-drawing'
  | 'pdfs-page';

export type EmbedDisplayTarget =
  | string
  | { subUnitId: string }
  | { pageId: string }
  | { tableId: string; viewId?: string; dashboardId?: string }
  | { dashboardId: string; tableId?: string; viewId?: string };

export interface IEmbedDescriptorSnapshot {
  embedId: string;
  hostUnitId: string;
  hostType: UniverInstanceType;
  entry: EmbedHostEntry;
  anchorId: string;
  content: {
    unitType: UniverInstanceType;
    ref: string;
    childUnitId: string;
  };
  displayTarget?: EmbedDisplayTarget;
  context: {
    resolved: boolean;
    surface: EmbedSurfaceType;
    subUnitId?: string;
    pageId?: string;
    blockId?: string;
    bounds?: IEmbedRect;
    placement?: IEmbedPlacement;
  };
}

export type UnitResourceRefType = 'sheet' | 'doc' | 'pdf' | 'bases' | 'slides' | 'boards';

export interface IUnitResourceRef {
  unitId: string;
  type: UnitResourceRefType;
}

export interface IEmbedRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface IPdfPageEmbedPlacement extends IEmbedRect {
  pageId: string;
}

export interface ISlideElementEmbedPlacement extends IEmbedRect {
  slideId?: string;
  pageId?: string;
  elementId?: string;
}

export interface IBoardElementEmbedPlacement extends IEmbedRect {
  frameId?: string;
  elementId?: string;
}

export interface IDocBlockEmbedPlacement {
  blockId?: string;
  paragraphIndex?: number;
  offset?: number;
  width?: number;
  height?: number;
}

export interface ISheetFloatEmbedPlacement extends IEmbedRect {
  subUnitId?: string;
  sheetId?: string;
}

export interface ISheetTabEmbedPlacement {
  tabIndex?: number;
  tabName?: string;
}

export type IEmbedPlacement =
  | IPdfPageEmbedPlacement
  | ISlideElementEmbedPlacement
  | IBoardElementEmbedPlacement
  | IDocBlockEmbedPlacement
  | ISheetFloatEmbedPlacement
  | ISheetTabEmbedPlacement
  | Record<string, unknown>;

export interface IEmbedHostDescriptor {
  unitId: string;
  surface: EmbedSurfaceType;
  subUnitId?: string;
  pageId?: string;
  blockId?: string;
  placement?: IEmbedPlacement;
}

export interface ICreateEmbedOptions {
  id?: string;
  embedId?: string;
  hostUnitId: string;
  surface: EmbedSurfaceType;
  targetUnitId?: string;
  targetUnitType?: DesignerType | UnitResourceRefType | UniverInstanceType | string;
  resourceRef?: string;
  displayTarget?: EmbedDisplayTarget;
  localNavigation?: string;
  formula?: string;
  rect?: IEmbedRect;
  bounds?: IEmbedRect;
  pageId?: string;
  subUnitId?: string;
  blockId?: string;
  placement?: IEmbedPlacement;
  host?: Partial<IEmbedHostDescriptor> & { context?: Record<string, unknown> };
  onUpdate?: (event: IEmbedUpdateEvent) => void;
}

export interface ICanonicalCreateEmbedInput {
  embedId?: string;
  id?: string;
  host: {
    unitId: string;
    surface: FEmbedHostSurface | EmbedSurfaceType;
    context?: Record<string, unknown>;
  };
  content: {
    unitType: UniverInstanceType | DesignerType | UnitResourceRefType | string;
    ref: string;
  };
  displayTarget?: EmbedDisplayTarget;
  localNavigation?: string;
  formula?: string;
  onUpdate?: (event: IEmbedUpdateEvent) => void;
}

export interface IFacadeCreateEmbedOptions extends Omit<ICreateEmbedOptions, 'hostUnitId' | 'surface'> {
  hostUnitId?: string;
  surface?: EmbedSurfaceType;
}

export interface IEmbedResolvedPreview {
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: string;
  value?: unknown;
  grid?: unknown[][];
  excerpt?: string;
  elementCount?: number;
}

export interface IEmbedRecord {
  id: string;
  resourceRef: string;
  hostUnitId: string;
  surface: EmbedSurfaceType;
  host: IEmbedHostDescriptor;
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: EmbedDisplayTarget;
  formula?: string;
  rect?: IEmbedRect;
  placement?: IEmbedPlacement;
  refreshCount: number;
  updatedAt: string;
  resolvedPreview: IEmbedResolvedPreview;
}

export interface IEmbedJSON {
  id: string;
  resourceRef: string;
  hostUnitId: string;
  surface: EmbedSurfaceType;
  host: IEmbedHostDescriptor;
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: EmbedDisplayTarget;
  formula?: string;
  rect?: IEmbedRect;
  placement?: IEmbedPlacement;
  updatedAt: string;
}

export interface IEmbedUpdateEvent {
  embedId: string;
  hostUnitId: string;
  targetUnitId: string;
  surface: EmbedSurfaceType;
  refreshCount: number;
  updatedAt: string;
  resolvedPreview: IEmbedResolvedPreview;
}

export interface IRegisteredEmbedUnit {
  unitId: string;
  unitType: DesignerType;
  name?: string;
  revision: number;
  snapshot: unknown;
}

export interface ILoadedEmbedUnitPayload {
  snapshot: unknown;
  type?: DesignerType | UnitResourceRefType;
  alias?: string;
}

export type EmbedUnitLoader = (params: {
  unitId: string;
  type: UnitResourceRefType;
  targetUnitType: DesignerType;
  resourceRef: string;
}) => Promise<ILoadedEmbedUnitPayload | unknown> | ILoadedEmbedUnitPayload | unknown;

export interface IEmbedRegistry {
  registerUnit(
    unitId: string,
    unitType: DesignerType,
    snapshot: unknown,
    options?: { alias?: string }
  ): IRegisteredEmbedUnit;
  updateUnitSnapshot(unitId: string, nextSnapshot: unknown): IRegisteredEmbedUnit;
  getUnit(unitIdOrName: string): IRegisteredEmbedUnit | undefined;
  listUnits(): IRegisteredEmbedUnit[];
  createEmbed(options: ICreateEmbedOptions | ICanonicalCreateEmbedInput): IEmbedRecord;
  getEmbed(embedId: string): IEmbedRecord | undefined;
  listEmbeds(hostUnitId?: string): IEmbedRecord[];
  removeEmbed(embedId: string): boolean;
  updateEmbedDisplayTarget(embedId: string, displayTarget: EmbedDisplayTarget | undefined): IEmbedRecord;
  updateEmbedBounds(embedId: string, bounds: IEmbedRect): IEmbedRecord;
  updateEmbedPlacement(embedId: string, placement: IEmbedPlacement): IEmbedRecord;
  getEmbedLocalNavigation(embedId: string): string | undefined;
  setEmbedLocalNavigation(embedId: string, localTarget: string | undefined): void;
  subscribeHost(hostUnitId: string, listener: (event: IEmbedUpdateEvent) => void): () => void;
  onEmbedUpdate(listener: (event: IEmbedUpdateEvent) => void): () => void;
  evaluateCrossUnitFormula(expression: string): number | string | boolean;
}

export interface IFUniverEmbedMixin extends IFUniverComparisonMixin {
  createEmbed<TChild = unknown>(
    options: ICanonicalCreateEmbedInput | IFacadeCreateEmbedOptions
  ): FEmbed<TChild>;
  getEmbed(
    embedIdOrQuery: string | { hostUnitId: string; embedId: string }
  ): FEmbed | undefined;
  listEmbeds(hostUnitIdOrFilter?: string | { hostUnitId?: string }): FEmbed[];
  removeEmbed(
    embedIdOrQuery: string | { hostUnitId: string; embedId: string }
  ): boolean;
  loadUnitAsync(
    refOrUnitId: string,
    expectedTypeOrOptions?:
      | UnitResourceRefType
      | DesignerType
      | { unitType?: UniverInstanceType | UnitResourceRefType | DesignerType | string }
  ): Promise<IRegisteredEmbedUnit>;
  getEmbedRegistry(): IEmbedRegistry;
}

const ALLOWED_RESOURCE_REF_KEYS = new Set(['unit', 'type']);
const CANONICAL_RESOURCE_REF_TYPES = new Set<UnitResourceRefType>([
  'sheet',
  'doc',
  'pdf',
  'bases',
  'slides',
  'boards',
]);

/**
 * Normalizes `'sheet' | 'doc' | 'pdf' | 'bases' | 'slides' | 'boards'` or `'excel' | 'word'` into canonical `UnitResourceRefType`.
 */
export function normalizeResourceRefType(
  rawType: UnitResourceRefType | DesignerType | string
): UnitResourceRefType {
  if (rawType === 'sheet' || rawType === 'excel') return 'sheet';
  if (rawType === 'doc' || rawType === 'word') return 'doc';
  if (rawType === 'pdf') return 'pdf';
  if (rawType === 'bases') return 'bases';
  if (rawType === 'slides') return 'slides';
  if (rawType === 'boards') return 'boards';
  throw new Error(
    `Invalid unit resource ref type "${String(rawType)}"; expected "sheet", "doc", "pdf", "bases", "slides", or "boards".`
  );
}

/**
 * Maps canonical `UnitResourceRefType` to runtime `DesignerType`.
 */
export function resourceRefTypeToDesignerType(type: UnitResourceRefType): DesignerType {
  if (type === 'sheet') return 'excel';
  if (type === 'doc') return 'word';
  if (type === 'pdf') return 'pdf';
  if (type === 'bases') return 'bases';
  if (type === 'slides') return 'slides';
  if (type === 'boards') return 'boards';
  throw new Error(`Unsupported unit resource ref type: "${String(type)}".`);
}

function resolveAnyUnitTypeToDesignerType(
  rawType: UniverInstanceType | DesignerType | UnitResourceRefType | string
): DesignerType {
  const enumMap = UniverInstanceType as unknown as Record<string, number>;
  if (typeof rawType === 'number') {
    if (rawType === UniverInstanceType.UNIVER_SHEET) return 'excel';
    if (rawType === UniverInstanceType.UNIVER_DOC) return 'word';
    if (rawType === UniverInstanceType.UNIVER_SLIDE) return 'slides';
    if (enumMap.UNIVER_BASE !== undefined && rawType === enumMap.UNIVER_BASE) return 'bases';
    if (enumMap.UNIVER_BOARD !== undefined && rawType === enumMap.UNIVER_BOARD) return 'boards';
    if (enumMap.UNIVER_PDF !== undefined && rawType === enumMap.UNIVER_PDF) return 'pdf';
    throw new Error(`Unsupported UniverInstanceType "${String(rawType)}" for embed content.`);
  }
  const s = String(rawType).trim().toLowerCase();
  if (s === 'sheet' || s === 'sheets' || s === 'excel') return 'excel';
  if (s === 'doc' || s === 'docs' || s === 'word') return 'word';
  if (s === 'slide' || s === 'slides') return 'slides';
  if (s === 'base' || s === 'bases') return 'bases';
  if (s === 'board' || s === 'boards') return 'boards';
  if (s === 'pdf' || s === 'pdfs') return 'pdf';
  throw new Error(`Unsupported embed unitType "${String(rawType)}".`);
}

function designerTypeToUniverInstanceType(unitType: DesignerType): UniverInstanceType {
  const enumMap = UniverInstanceType as unknown as Record<string, number>;
  if (unitType === 'excel') return UniverInstanceType.UNIVER_SHEET;
  if (unitType === 'word') return UniverInstanceType.UNIVER_DOC;
  if (unitType === 'slides') return UniverInstanceType.UNIVER_SLIDE;
  if (unitType === 'bases') {
    return (enumMap.UNIVER_BASE ?? 10) as UniverInstanceType;
  }
  if (unitType === 'boards') {
    return (enumMap.UNIVER_BOARD ?? 11) as UniverInstanceType;
  }
  if (unitType === 'pdf') {
    return (enumMap.UNIVER_PDF ?? 12) as UniverInstanceType;
  }
  return UniverInstanceType.UNIVER_UNKNOWN;
}

function surfaceToDefaultHostDesignerType(surface: EmbedSurfaceType): DesignerType {
  if (surface === 'sheet-float' || surface === 'sheet-tab') return 'excel';
  if (surface === 'doc-block') return 'word';
  if (surface === 'slide-element' || surface === 'slide-page') return 'slides';
  if (surface === 'base-table') return 'bases';
  if (surface === 'board-element') return 'boards';
  return 'pdf';
}

function surfaceToEmbedHostEntry(surface: EmbedSurfaceType): EmbedHostEntry {
  if (surface === 'doc-block') return 'docs-custom-block';
  if (surface === 'sheet-tab') return 'sheets-sheet-tab';
  if (surface === 'sheet-float') return 'sheets-drawing';
  if (surface === 'base-table') return 'bases-table';
  if (surface === 'slide-page') return 'slides-page';
  if (surface === 'slide-element') return 'slides-drawing';
  if (surface === 'board-element') return 'boards-drawing';
  return 'pdfs-page';
}

function formatDisplayTargetForPreview(displayTarget?: EmbedDisplayTarget): string | undefined {
  if (displayTarget === undefined) return undefined;
  if (typeof displayTarget === 'string') return displayTarget;
  if ('subUnitId' in displayTarget && displayTarget.subUnitId) {
    return displayTarget.subUnitId;
  }
  if ('pageId' in displayTarget && displayTarget.pageId) {
    return displayTarget.pageId;
  }
  if ('tableId' in displayTarget && displayTarget.tableId) {
    return displayTarget.viewId
      ? `${displayTarget.tableId}::${displayTarget.viewId}`
      : displayTarget.tableId;
  }
  if ('dashboardId' in displayTarget && displayTarget.dashboardId) {
    return displayTarget.dashboardId;
  }
  return undefined;
}

function isCanonicalCreateEmbedInput(
  options: ICreateEmbedOptions | ICanonicalCreateEmbedInput | IFacadeCreateEmbedOptions
): options is ICanonicalCreateEmbedInput {
  return Boolean(
    options &&
      typeof options === 'object' &&
      'content' in options &&
      (options as ICanonicalCreateEmbedInput).content &&
      typeof (options as ICanonicalCreateEmbedInput).content === 'object'
  );
}

/**
 * Formats a canonical cross-unit ResourceRef `#unit=<encodeURIComponent(unitId)>&type=sheet|doc|pdf`.
 */
export function formatUnitResourceRef(input: {
  unitId: string;
  type: UnitResourceRefType | DesignerType;
}): string {
  if (!input || typeof input.unitId !== 'string' || input.unitId.trim().length === 0) {
    throw new Error('formatUnitResourceRef requires a non-empty string unitId.');
  }
  const canonicalType = normalizeResourceRefType(input.type);
  return `#unit=${encodeURIComponent(input.unitId)}&type=${canonicalType}`;
}

/**
 * Strictly parses a canonical `#unit=<encodedUnitId>&type=sheet|doc|pdf` ResourceRef,
 * rejecting unknown context keys, duplicate keys, unencoded extra fragments, or invalid types.
 */
export function parseUnitResourceRef(ref: string): IUnitResourceRef {
  if (typeof ref !== 'string' || !ref.startsWith('#') || ref.length <= 1) {
    throw new Error(
      `Invalid unit resource ref "${String(ref)}": must begin with "#unit=...&type=sheet|doc|pdf".`
    );
  }
  const body = ref.slice(1);
  if (body.includes('#')) {
    throw new Error(`Invalid unit resource ref "${ref}": unexpected unencoded "#" in fragment.`);
  }

  const segments = body.split('&');
  const seenKeys = new Set<string>();
  let decodedUnitId: string | undefined;
  let parsedType: UnitResourceRefType | undefined;

  for (const segment of segments) {
    if (!segment) {
      throw new Error(`Invalid unit resource ref "${ref}": empty query parameter segment.`);
    }
    const eqIndex = segment.indexOf('=');
    if (eqIndex <= 0) {
      throw new Error(`Invalid unit resource ref "${ref}": malformed parameter "${segment}".`);
    }
    const rawKey = segment.slice(0, eqIndex);
    const rawVal = segment.slice(eqIndex + 1);

    if (!ALLOWED_RESOURCE_REF_KEYS.has(rawKey)) {
      throw new Error(
        `Unknown context key "${rawKey}" in unit resource ref "${ref}"; only "unit" and "type" are permitted.`
      );
    }
    if (seenKeys.has(rawKey)) {
      throw new Error(`Duplicate parameter "${rawKey}" in unit resource ref "${ref}".`);
    }
    seenKeys.add(rawKey);

    let decodedVal: string;
    try {
      decodedVal = decodeURIComponent(rawVal);
    } catch {
      throw new Error(`Malformed URI encoding for "${rawKey}" in unit resource ref "${ref}".`);
    }

    if (rawKey === 'unit') {
      if (decodedVal.trim().length === 0) {
        throw new Error(`Invalid unit resource ref "${ref}": "unit" cannot be empty.`);
      }
      decodedUnitId = decodedVal;
    } else if (rawKey === 'type') {
      if (!CANONICAL_RESOURCE_REF_TYPES.has(decodedVal as UnitResourceRefType)) {
        throw new Error(
          `Invalid unit type "${decodedVal}" in unit resource ref "${ref}"; expected "sheet", "doc", "pdf", "bases", "slides", or "boards".`
        );
      }
      parsedType = decodedVal as UnitResourceRefType;
    }
  }

  if (!decodedUnitId || !parsedType) {
    throw new Error(
      `Incomplete unit resource ref "${ref}": both "unit" and "type" parameters are required.`
    );
  }

  return {
    unitId: decodedUnitId,
    type: parsedType,
  };
}

function validateRectBounds(bounds: IEmbedRect, label = 'bounds'): IEmbedRect {
  const left = Number(bounds.left);
  const top = Number(bounds.top);
  const width = Number(bounds.width);
  const height = Number(bounds.height);
  if (
    !Number.isFinite(left) ||
    !Number.isFinite(top) ||
    !Number.isFinite(width) ||
    !Number.isFinite(height) ||
    width <= 0 ||
    height <= 0
  ) {
    throw new Error(
      `Invalid embed ${label}: left/top must be finite numbers and width/height must be > 0.`
    );
  }
  return { left, top, width, height };
}

function normalizeSurfacePlacementAndRect(
  surface: EmbedSurfaceType,
  input: {
    rect?: IEmbedRect;
    bounds?: IEmbedRect;
    placement?: IEmbedPlacement;
    pageId?: string;
    subUnitId?: string;
    blockId?: string;
    host?: Partial<IEmbedHostDescriptor>;
  }
): {
  rect?: IEmbedRect;
  placement?: IEmbedPlacement;
  host: IEmbedHostDescriptor;
} {
  const rawPlacement = (input.placement ?? input.host?.placement) as
    | Record<string, unknown>
    | undefined;
  const candidateRect = input.bounds ?? input.rect;

  if (surface === 'pdf-page') {
    const resolvedPageId = String(
      rawPlacement?.pageId ?? input.pageId ?? input.host?.pageId ?? ''
    ).trim();
    if (!resolvedPageId) {
      throw new Error('Embed on "pdf-page" surface requires a non-empty "pageId" in placement.');
    }
    const rawBox: IEmbedRect = {
      left: Number(rawPlacement?.left ?? candidateRect?.left),
      top: Number(rawPlacement?.top ?? candidateRect?.top),
      width: Number(rawPlacement?.width ?? candidateRect?.width),
      height: Number(rawPlacement?.height ?? candidateRect?.height),
    };
    const validRect = validateRectBounds(rawBox, 'pdf-page placement');
    const pdfPlacement: IPdfPageEmbedPlacement = {
      pageId: resolvedPageId,
      ...validRect,
    };
    return {
      rect: { ...validRect },
      placement: pdfPlacement,
      host: {
        unitId: '',
        surface,
        pageId: resolvedPageId,
        placement: { ...pdfPlacement },
      },
    };
  }

  let validRect: IEmbedRect | undefined;
  if (candidateRect) {
    validRect = validateRectBounds(candidateRect);
  } else if (
    rawPlacement &&
    typeof rawPlacement.left === 'number' &&
    typeof rawPlacement.top === 'number' &&
    typeof rawPlacement.width === 'number' &&
    typeof rawPlacement.height === 'number'
  ) {
    validRect = validateRectBounds({
      left: rawPlacement.left,
      top: rawPlacement.top,
      width: rawPlacement.width,
      height: rawPlacement.height,
    });
  }

  const clonedPlacement = rawPlacement ? deepCloneSnapshot(rawPlacement) : undefined;
  const subUnitId =
    (typeof rawPlacement?.subUnitId === 'string' ? rawPlacement.subUnitId : undefined) ??
    (typeof rawPlacement?.sheetId === 'string' ? rawPlacement.sheetId : undefined) ??
    input.subUnitId ??
    input.host?.subUnitId;
  const blockId =
    (typeof rawPlacement?.blockId === 'string' ? rawPlacement.blockId : undefined) ??
    input.blockId ??
    input.host?.blockId;
  const pageId =
    (typeof rawPlacement?.pageId === 'string' ? rawPlacement.pageId : undefined) ??
    (typeof rawPlacement?.slideId === 'string' ? rawPlacement.slideId : undefined) ??
    input.pageId ??
    input.host?.pageId;

  return {
    rect: validRect,
    placement: clonedPlacement,
    host: {
      unitId: '',
      surface,
      ...(subUnitId ? { subUnitId } : {}),
      ...(pageId ? { pageId } : {}),
      ...(blockId ? { blockId } : {}),
      ...(clonedPlacement ? { placement: deepCloneSnapshot(clonedPlacement) } : {}),
    },
  };
}

interface IParsedExternalRef {
  unitKey: string;
  subName: string;
  refPart: string;
}

const EXTERNAL_REF_SINGLE_REGEX =
  /^(?:'\[([^\]]+)\]([^']*)'|\[([^\]]+)\]([A-Za-z0-9_\u4e00-\u9fa5.\s-]+))!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)$/;

const INLINE_EXTERNAL_REF_GLOBAL_REGEX =
  /(?:'\[([^\]]+)\]([^']*)'|\[([^\]]+)\]([A-Za-z0-9_\u4e00-\u9fa5.]+))!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)/g;

const FORMULA_ERROR_TOKENS = new Set([
  '#REF!',
  '#DIV/0!',
  '#VALUE!',
  '#NAME?',
  '#N/A',
  '#NUM!',
  '#SPILL!',
]);

function parseExternalReferenceToken(raw: string): IParsedExternalRef | null {
  const trimmed = raw.trim();
  const match = EXTERNAL_REF_SINGLE_REGEX.exec(trimmed);
  if (!match) return null;
  const unitKey = (match[1] ?? match[3] ?? '').trim();
  const subName = (match[2] ?? match[4] ?? '').trim();
  const refPart = (match[5] ?? '').replace(/\$/g, '').toUpperCase();
  if (!unitKey || !refPart) return null;
  return { unitKey, subName, refPart };
}

function extractReferencedUnitKeys(exprOrTarget?: string): string[] {
  if (!exprOrTarget) return [];
  const keys = new Set<string>();
  const regex = new RegExp(INLINE_EXTERNAL_REF_GLOBAL_REGEX.source, 'g');
  let m: RegExpExecArray | null;
  while ((m = regex.exec(exprOrTarget)) !== null) {
    const u = (m[1] ?? m[3] ?? '').trim();
    if (u) keys.add(u);
  }
  return Array.from(keys);
}

function inferUnitDisplayName(unitType: DesignerType, snapshot: unknown): string | undefined {
  if (!snapshot || typeof snapshot !== 'object') return undefined;
  if (unitType === 'excel') {
    return (snapshot as Partial<IWorkbookData>).name;
  }
  if (unitType === 'word') {
    return (snapshot as Partial<IDocumentData>).title;
  }
  if (unitType === 'pdf') {
    return (snapshot as Partial<IPdfUnitData>).name;
  }
  if (unitType === 'bases') {
    return (snapshot as Partial<IBaseUnitData>).name;
  }
  if (unitType === 'slides') {
    return (snapshot as Partial<ISlideUnitData>).name;
  }
  if (unitType === 'boards') {
    return (snapshot as Partial<IBoardUnitData>).name;
  }
  return undefined;
}

function resolveBaseTableAndView(
  base: IBaseUnitData,
  subSpec?: string
): { table: IBaseTable | undefined; viewId?: string } {
  const tables = base.tables ?? {};
  if (!subSpec || !subSpec.trim()) {
    const tid = base.activeTableId || base.tableOrder?.[0] || Object.keys(tables)[0];
    const tbl = tid ? tables[tid] : undefined;
    return { table: tbl, viewId: tbl?.activeViewId || base.activeViewId };
  }
  const [tableToken, viewToken] = subSpec.split('::').map((s) => s.trim());
  const tbl =
    tables[tableToken] ??
    Object.values(tables).find((t) => t?.id === tableToken || t?.name === tableToken);
  if (!tbl) return { table: undefined };
  let resolvedViewId = tbl.activeViewId;
  if (viewToken) {
    const matchedView =
      tbl.views?.[viewToken] ??
      Object.values(tbl.views ?? {}).find((v) => v?.id === viewToken || v?.name === viewToken);
    if (matchedView) resolvedViewId = matchedView.id;
  }
  return { table: tbl, viewId: resolvedViewId };
}

function findWorksheetInWorkbook(
  workbook: Partial<IWorkbookData>,
  subName: string
): Partial<IWorksheetData> | null {
  const sheets = workbook.sheets ?? {};
  if (!subName) {
    const firstKey = workbook.sheetOrder?.[0] ?? Object.keys(sheets)[0];
    return firstKey ? (sheets[firstKey] ?? null) : null;
  }
  if (sheets[subName]) return sheets[subName];
  for (const [key, sheet] of Object.entries(sheets)) {
    if (sheet?.id === subName || sheet?.name === subName || key === subName) {
      return sheet;
    }
  }
  return null;
}

function ensureEvaluatedSheetCellData(
  sheet: Partial<IWorksheetData>
): Record<number, Record<number, ICellData>> {
  const cloned = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
    number,
    Record<number, ICellData>
  >;
  let hasUncachedFormula = false;
  for (const rowObj of Object.values(cloned)) {
    for (const cell of Object.values(rowObj ?? {})) {
      if (cell?.f && (cell.v === undefined || cell.v === null || cell.v === '')) {
        hasUncachedFormula = true;
        break;
      }
    }
    if (hasUncachedFormula) break;
  }
  if (hasUncachedFormula) {
    evaluateBasicSheetFormulas(cloned, undefined, sheet.mergeData);
  }
  return cloned;
}

export function createEmbedRegistry(): IEmbedRegistry {
  const units = new Map<string, IRegisteredEmbedUnit & { alias?: string }>();
  const embeds = new Map<
    string,
    {
      record: IEmbedRecord;
      transientLocalNavigation?: string;
      inlineListener?: (event: IEmbedUpdateEvent) => void;
    }
  >();
  const hostListeners = new Map<string, Set<(event: IEmbedUpdateEvent) => void>>();
  const globalListeners = new Set<(event: IEmbedUpdateEvent) => void>();
  let nextEmbedSeq = 1;

  function resolveUnitByKey(
    unitIdOrName: string
  ): (IRegisteredEmbedUnit & { alias?: string }) | undefined {
    const direct = units.get(unitIdOrName);
    if (direct) return direct;
    for (const u of units.values()) {
      if (u.alias === unitIdOrName || u.name === unitIdOrName) {
        return u;
      }
    }
    return undefined;
  }

  function canonicalizeUnitId(rawUnitId: string): string {
    const trimmed = rawUnitId.trim();
    const resolved = resolveUnitByKey(trimmed);
    return resolved ? resolved.unitId : trimmed;
  }

  function assertNoSelfOrCyclicEmbed(hostUnitId: string, targetUnitId: string): void {
    const canonHost = canonicalizeUnitId(hostUnitId);
    const canonTarget = canonicalizeUnitId(targetUnitId);
    if (canonHost === canonTarget) {
      throw new Error(
        `Self-embedding is forbidden: unit "${canonTarget}" cannot embed itself.`
      );
    }

    // Traverse active embed graph starting from canonTarget to ensure canonHost is unreachable
    const visited = new Set<string>([canonTarget]);
    const queue: string[] = [canonTarget];
    while (queue.length > 0) {
      const current = queue.shift()!;
      for (const entry of embeds.values()) {
        const edgeHost = canonicalizeUnitId(entry.record.hostUnitId);
        if (edgeHost !== current) continue;
        const edgeTarget = canonicalizeUnitId(entry.record.targetUnitId);
        if (edgeTarget === canonHost) {
          throw new Error(
            `Cyclic embedding detected: embedding "${targetUnitId}" inside "${hostUnitId}" creates a cycle.`
          );
        }
        if (!visited.has(edgeTarget)) {
          visited.add(edgeTarget);
          queue.push(edgeTarget);
        }
      }
    }
  }

  function assertSingleActiveEmbedForChild(targetUnitId: string, ignoreEmbedId?: string): void {
    const canonTarget = canonicalizeUnitId(targetUnitId);
    for (const entry of embeds.values()) {
      if (ignoreEmbedId && entry.record.id === ignoreEmbedId) continue;
      if (canonicalizeUnitId(entry.record.targetUnitId) === canonTarget) {
        throw new Error(
          `Single-active-embed invariant violated: child unit "${canonTarget}" is already actively embedded by "${entry.record.id}" in host "${entry.record.hostUnitId}".`
        );
      }
    }
  }

  function resolveExternalRangeValues(
    ref: IParsedExternalRef
  ): { ok: true; values: unknown[][]; flatValues: unknown[] } | { ok: false; error: string } {
    const unit = resolveUnitByKey(ref.unitKey);
    if (!unit) {
      return { ok: false, error: '#REF!' };
    }

    const parsedRange = ref.refPart.includes(':')
      ? parseA1Range(ref.refPart)
      : (() => {
          const single = a1ToCellCoords(ref.refPart);
          return single
            ? {
                startRow: single.row,
                endRow: single.row,
                startColumn: single.col,
                endColumn: single.col,
              }
            : null;
        })();

    if (!parsedRange) {
      return { ok: false, error: '#REF!' };
    }

    if (unit.unitType === 'excel') {
      const wb = unit.snapshot as Partial<IWorkbookData>;
      const sheet = findWorksheetInWorkbook(wb, ref.subName);
      if (!sheet) {
        return { ok: false, error: '#REF!' };
      }
      const cellData = ensureEvaluatedSheetCellData(sheet);
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const rawVal = cellData[r]?.[c]?.v ?? null;
          rowVals.push(rawVal);
          flat.push(rawVal);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'word') {
      const doc = unit.snapshot as Partial<IDocumentData>;
      const tables = listDocTables(doc);
      const matched =
        tables.find((t, idx) => t.tableId === ref.subName || `Table${idx + 1}` === ref.subName) ??
        (!ref.subName ? tables[0] : undefined);
      if (!matched) {
        return { ok: false, error: '#REF!' };
      }
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const cellTxt = matched.rows[r]?.cellTexts?.[c] ?? null;
          const num = cellTxt !== null && cellTxt.trim() !== '' ? Number(cellTxt) : NaN;
          const val = Number.isFinite(num) ? num : cellTxt;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'pdf') {
      const pdf = unit.snapshot as IPdfUnitData;
      let matchedTable: IPdfTableElement | undefined;
      for (const pageEls of Object.values(pdf.editState?.elementsByPage ?? {})) {
        for (const el of Object.values(pageEls ?? {})) {
          if (
            el.type === 'table' &&
            (!ref.subName || el.id === ref.subName || el.name === ref.subName)
          ) {
            matchedTable = el as IPdfTableElement;
            break;
          }
        }
        if (matchedTable) break;
      }
      if (!matchedTable) {
        return { ok: false, error: '#REF!' };
      }
      const rows = matchedTable.rows ?? [];
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const rawStr = rows[r]?.[c] ?? null;
          const num = rawStr !== null && String(rawStr).trim() !== '' ? Number(rawStr) : NaN;
          const val = Number.isFinite(num) ? num : rawStr;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'bases') {
      const base = unit.snapshot as IBaseUnitData;
      const { table, viewId } = resolveBaseTableAndView(base, ref.subName);
      if (!table) {
        return { ok: false, error: '#REF!' };
      }
      const queryRes = queryBaseTableView(base, table.id, viewId);
      const matrix: unknown[][] = [
        queryRes.visibleFields.map((f) => f.name),
        ...queryRes.rows.map((row) =>
          queryRes.visibleFields.map((f) => {
            const v = row.values[f.id];
            if (typeof v === 'number' || typeof v === 'boolean') return v;
            const disp = row.displayValues[f.id] ?? '';
            const num = disp.trim() !== '' ? Number(disp.replace(/[¥$€,\s]/g, '')) : NaN;
            return Number.isFinite(num) ? num : disp;
          })
        ),
      ];
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const val = matrix[r]?.[c] ?? null;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'slides') {
      const deck = unit.snapshot as ISlideUnitData;
      let matrix: unknown[][] | null = null;
      for (const sid of deck.slideOrder ?? Object.keys(deck.slides ?? {})) {
        const slide = deck.slides?.[sid];
        if (!slide) continue;
        for (const el of Object.values(slide.elements ?? {})) {
          const matchesSub =
            !ref.subName || el.id === ref.subName || el.name === ref.subName || sid === ref.subName;
          if (!matchesSub) continue;
          if (el.type === 'table') {
            const tbl = el as ISlideTableElement;
            matrix = (tbl.cells ?? []).map((row) =>
              row.map((c) => {
                const n = c.text.trim() !== '' ? Number(c.text) : NaN;
                return Number.isFinite(n) ? n : c.text;
              })
            );
            break;
          }
          if (el.type === 'sheetEmbed') {
            const emb = el as ISlideSheetEmbedElement;
            matrix = [emb.headers, ...emb.rows];
            break;
          }
        }
        if (matrix) break;
      }
      if (!matrix) return { ok: false, error: '#REF!' };
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const val = matrix[r]?.[c] ?? null;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'boards') {
      const board = unit.snapshot as IBoardUnitData;
      let matchedTable: IBoardTableElement | undefined;
      for (const el of Object.values(board.elements ?? {})) {
        if (
          el?.type === 'table' &&
          (!ref.subName || el.id === ref.subName || el.title === ref.subName)
        ) {
          matchedTable = el as IBoardTableElement;
          break;
        }
      }
      if (!matchedTable) return { ok: false, error: '#REF!' };
      const matrix = [matchedTable.headers ?? [], ...(matchedTable.rows ?? [])];
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const rawStr = matrix[r]?.[c] ?? null;
          const n = rawStr !== null && String(rawStr).trim() !== '' ? Number(rawStr) : NaN;
          const val = Number.isFinite(n) ? n : rawStr;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    return { ok: false, error: '#REF!' };
  }

  function evaluateBodyExpression(body: string): number | string | boolean {
    const trimmed = body.trim();
    if (!trimmed) return '';
    if (FORMULA_ERROR_TOKENS.has(trimmed.toUpperCase())) {
      return trimmed.toUpperCase();
    }

    // Check top-level function call: FN(...)
    const fnMatch = /^([A-Za-z_][A-Za-z0-9_]*)\(([\s\S]*)\)$/.exec(trimmed);
    if (fnMatch) {
      const openIdx = trimmed.indexOf('(');
      let depth = 0;
      let wrapsEntire = true;
      for (let i = openIdx; i < trimmed.length; i++) {
        if (trimmed[i] === '(') depth++;
        else if (trimmed[i] === ')') {
          depth--;
          if (depth === 0 && i < trimmed.length - 1) {
            wrapsEntire = false;
            break;
          }
        }
      }

      if (wrapsEntire) {
        const fnName = fnMatch[1].toUpperCase();
        const rawArgs = splitFormulaTopArgs(fnMatch[2]);

        const collectArgItems = (): { error?: string; items: unknown[] } => {
          const items: unknown[] = [];
          for (const arg of rawArgs) {
            const extRef = parseExternalReferenceToken(arg);
            if (extRef) {
              const resolved = resolveExternalRangeValues(extRef);
              if (!resolved.ok) return { error: resolved.error, items: [] };
              for (const v of resolved.flatValues) {
                if (typeof v === 'string' && FORMULA_ERROR_TOKENS.has(v.toUpperCase())) {
                  return { error: v.toUpperCase(), items: [] };
                }
                items.push(v);
              }
            } else {
              const evaluated = evaluateBodyExpression(arg);
              if (
                typeof evaluated === 'string' &&
                FORMULA_ERROR_TOKENS.has(evaluated.toUpperCase())
              ) {
                return { error: evaluated.toUpperCase(), items: [] };
              }
              items.push(evaluated);
            }
          }
          return { items };
        };

        if (
          fnName === 'SUM' ||
          fnName === 'AVG' ||
          fnName === 'AVERAGE' ||
          fnName === 'MIN' ||
          fnName === 'MAX' ||
          fnName === 'COUNT' ||
          fnName === 'COUNTA'
        ) {
          const collected = collectArgItems();
          if (collected.error) return collected.error;

          if (fnName === 'COUNTA') {
            return collected.items.filter((v) => v !== null && v !== undefined && v !== '').length;
          }

          const nums: number[] = [];
          for (const v of collected.items) {
            if (typeof v === 'number' && Number.isFinite(v)) {
              nums.push(v);
            } else if (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v))) {
              nums.push(Number(v));
            }
          }

          if (fnName === 'COUNT') return nums.length;
          if (fnName === 'SUM') return nums.reduce((acc, n) => acc + n, 0);
          if (fnName === 'AVG' || fnName === 'AVERAGE') {
            if (nums.length === 0) return '#DIV/0!';
            return nums.reduce((acc, n) => acc + n, 0) / nums.length;
          }
          if (fnName === 'MIN') return nums.length === 0 ? 0 : Math.min(...nums);
          if (fnName === 'MAX') return nums.length === 0 ? 0 : Math.max(...nums);
        }

        if (fnName === 'ROUND' && rawArgs.length >= 1) {
          const val = evaluateBodyExpression(rawArgs[0]);
          if (typeof val === 'string' && FORMULA_ERROR_TOKENS.has(val)) return val;
          const digits = rawArgs[1] ? Number(evaluateBodyExpression(rawArgs[1])) : 0;
          const num = Number(val);
          if (!Number.isFinite(num) || !Number.isFinite(digits)) return '#VALUE!';
          const factor = 10 ** digits;
          return Math.round(num * factor) / factor;
        }

        if (fnName === 'ABS' && rawArgs.length === 1) {
          const val = evaluateBodyExpression(rawArgs[0]);
          if (typeof val === 'string' && FORMULA_ERROR_TOKENS.has(val)) return val;
          const num = Number(val);
          return Number.isFinite(num) ? Math.abs(num) : '#VALUE!';
        }
      }
    }

    // Direct single external reference: '[BudgetBook]Sheet1'!C4
    const singleRef = parseExternalReferenceToken(trimmed);
    if (singleRef && !singleRef.refPart.includes(':')) {
      const resolved = resolveExternalRangeValues(singleRef);
      if (!resolved.ok) return resolved.error;
      const val = resolved.flatValues[0];
      if (val === null || val === undefined) return 0;
      if (typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string') {
        return val;
      }
      return String(val);
    }

    // Composite arithmetic containing nested function calls or inline external cell refs
    let working = trimmed;
    const innerFnRegex = /([A-Za-z_][A-Za-z0-9_]*)\(([^()]*)\)/;
    let guard = 0;
    while (innerFnRegex.test(working) && guard++ < 32) {
      working = working.replace(innerFnRegex, (full) => {
        const subVal = evaluateBodyExpression(full);
        return String(subVal);
      });
      for (const errToken of FORMULA_ERROR_TOKENS) {
        if (working.includes(errToken)) return errToken;
      }
    }

    let refError: string | null = null;
    working = working.replace(
      new RegExp(INLINE_EXTERNAL_REF_GLOBAL_REGEX.source, 'g'),
      (fullMatch) => {
        const parsed = parseExternalReferenceToken(fullMatch);
        if (!parsed) {
          refError = '#REF!';
          return '0';
        }
        const resolved = resolveExternalRangeValues(parsed);
        if (!resolved.ok) {
          refError = resolved.error;
          return '0';
        }
        const first = resolved.flatValues[0];
        if (typeof first === 'string' && FORMULA_ERROR_TOKENS.has(first.toUpperCase())) {
          refError = first.toUpperCase();
          return '0';
        }
        const num = first === null || first === undefined || first === '' ? 0 : Number(first);
        if (!Number.isFinite(num)) {
          refError = '#VALUE!';
          return '0';
        }
        return String(num);
      }
    );

    if (refError) return refError;

    for (const errToken of FORMULA_ERROR_TOKENS) {
      if (working.toUpperCase().includes(errToken)) return errToken;
    }

    if (/\/\s*0(?![.\d])/.test(working)) {
      return '#DIV/0!';
    }

    const arith = evaluateSafeArithmetic(working);
    if (arith !== null) {
      return Number.isFinite(arith) ? arith : '#DIV/0!';
    }

    if (
      (working.startsWith('"') && working.endsWith('"')) ||
      (working.startsWith("'") && working.endsWith("'"))
    ) {
      return working.slice(1, -1);
    }

    const directNum = Number(working);
    if (working !== '' && Number.isFinite(directNum)) {
      return directNum;
    }
    if (working.toUpperCase() === 'TRUE') return true;
    if (working.toUpperCase() === 'FALSE') return false;

    return '#VALUE!';
  }

  function evaluateCrossUnitFormula(expression: string): number | string | boolean {
    const raw = expression.trim();
    const body = raw.startsWith('=') ? raw.slice(1).trim() : raw;
    return evaluateBodyExpression(body);
  }

  function computeEmbedPreview(spec: {
    targetUnitId: string;
    targetUnitType: DesignerType;
    displayTarget?: EmbedDisplayTarget;
    formula?: string;
  }): IEmbedResolvedPreview {
    const displayTargetStr = formatDisplayTargetForPreview(spec.displayTarget);
    const preview: IEmbedResolvedPreview = {
      targetUnitId: spec.targetUnitId,
      targetUnitType: spec.targetUnitType,
      displayTarget: displayTargetStr,
    };

    if (spec.formula) {
      preview.value = evaluateCrossUnitFormula(spec.formula);
    } else if (displayTargetStr?.trim().startsWith('=')) {
      preview.value = evaluateCrossUnitFormula(displayTargetStr);
    }

    const targetUnit = resolveUnitByKey(spec.targetUnitId);
    if (!targetUnit) {
      return preview;
    }

    if (targetUnit.unitType === 'excel') {
      let subSheet = '';
      let rangePart = 'A1:D5';
      if (displayTargetStr && !displayTargetStr.trim().startsWith('=')) {
        if (displayTargetStr.includes('!')) {
          const [sName, rPart] = displayTargetStr.split('!');
          subSheet = sName.replace(/^'|'$/g, '');
          rangePart = rPart || 'A1:D5';
        } else if (parseA1Range(displayTargetStr) || a1ToCellCoords(displayTargetStr)) {
          rangePart = displayTargetStr;
        } else {
          subSheet = displayTargetStr;
        }
      }
      const res = resolveExternalRangeValues({
        unitKey: targetUnit.unitId,
        subName: subSheet,
        refPart: rangePart.replace(/\$/g, '').toUpperCase(),
      });
      if (res.ok) {
        preview.grid = res.values;
        if (preview.value === undefined && res.flatValues.length === 1) {
          preview.value = res.flatValues[0];
        }
      }
    } else if (targetUnit.unitType === 'word') {
      const paras = extractDocParagraphs(targetUnit.snapshot as Partial<IDocumentData>);
      preview.excerpt = paras.join('\n').slice(0, 240);
    } else if (targetUnit.unitType === 'pdf') {
      const pdf = targetUnit.snapshot as IPdfUnitData;
      let count = 0;
      for (const pageMap of Object.values(pdf.editState?.elementsByPage ?? {})) {
        count += Object.keys(pageMap ?? {}).length;
      }
      preview.elementCount = count;
    } else if (targetUnit.unitType === 'bases') {
      const base = targetUnit.snapshot as IBaseUnitData;
      let subSpec = '';
      let rangeOverride: string | undefined;
      if (displayTargetStr && !displayTargetStr.trim().startsWith('=')) {
        if (displayTargetStr.includes('!')) {
          const [tblPart, rPart] = displayTargetStr.split('!');
          subSpec = tblPart.replace(/^'|'$/g, '');
          rangeOverride = rPart;
        } else {
          subSpec = displayTargetStr;
        }
      }
      const { table, viewId } = resolveBaseTableAndView(base, subSpec);
      if (table) {
        if (rangeOverride) {
          const res = resolveExternalRangeValues({
            unitKey: targetUnit.unitId,
            subName: subSpec,
            refPart: rangeOverride.replace(/\$/g, '').toUpperCase(),
          });
          if (res.ok) {
            preview.grid = res.values;
            if (preview.value === undefined && res.flatValues.length === 1) {
              preview.value = res.flatValues[0];
            }
          }
        } else {
          const q = queryBaseTableView(base, table.id, viewId);
          preview.grid = [
            q.visibleFields.map((f) => f.name),
            ...q.rows.slice(0, 20).map((row) =>
              q.visibleFields.map((f) => row.values[f.id] ?? row.displayValues[f.id] ?? null)
            ),
          ];
          preview.elementCount = q.filteredRecordCount;
          preview.excerpt = `${q.table.name} (${q.view.name}): ${q.filteredRecordCount} records`;
        }
      }
    } else if (targetUnit.unitType === 'slides') {
      const deck = targetUnit.snapshot as ISlideUnitData;
      const slideOrder = deck.slideOrder ?? Object.keys(deck.slides ?? {});
      preview.elementCount = slideOrder.length;
      const targetSlideId =
        displayTargetStr && deck.slides?.[displayTargetStr]
          ? displayTargetStr
          : slideOrder[0];
      const slide = targetSlideId ? deck.slides?.[targetSlideId] : undefined;
      const titles = slideOrder
        .map((sid) => deck.slides?.[sid]?.title)
        .filter(Boolean)
        .join(' | ');
      preview.excerpt = (slide?.title ? `[${slide.title}] ${titles}` : titles).slice(0, 240);
    } else if (targetUnit.unitType === 'boards') {
      const board = targetUnit.snapshot as IBoardUnitData;
      const elList = Object.values(board.elements ?? {}).filter((el) => el && !el.hidden);
      preview.elementCount = elList.length;
      const labels = elList
        .map((el) => {
          const rec = el as unknown as Record<string, unknown>;
          return typeof rec.text === 'string'
            ? rec.text
            : typeof rec.title === 'string'
              ? rec.title
              : '';
        })
        .filter(Boolean)
        .slice(0, 8)
        .join(' / ');
      preview.excerpt = labels.slice(0, 240);
    }

    return preview;
  }

  function emitUpdateEventForEntry(entry: {
    record: IEmbedRecord;
    inlineListener?: (event: IEmbedUpdateEvent) => void;
  }): void {
    const rec = entry.record;
    const event: IEmbedUpdateEvent = {
      embedId: rec.id,
      hostUnitId: rec.hostUnitId,
      targetUnitId: rec.targetUnitId,
      surface: rec.surface,
      refreshCount: rec.refreshCount,
      updatedAt: rec.updatedAt,
      resolvedPreview: deepCloneSnapshot(rec.resolvedPreview),
    };

    entry.inlineListener?.(event);
    const hSet = hostListeners.get(rec.hostUnitId);
    if (hSet) {
      for (const fn of hSet) {
        fn(event);
      }
    }
    for (const fn of globalListeners) {
      fn(event);
    }
  }

  function notifyEmbedsForTargetUnit(updatedUnit: IRegisteredEmbedUnit & { alias?: string }) {
    const matchKeys = new Set(
      [updatedUnit.unitId, updatedUnit.alias, updatedUnit.name].filter(Boolean) as string[]
    );

    for (const entry of embeds.values()) {
      const rec = entry.record;
      const formulaRefs = [
        ...extractReferencedUnitKeys(rec.formula),
        ...extractReferencedUnitKeys(formatDisplayTargetForPreview(rec.displayTarget)),
      ];
      const dependsOnUpdated =
        matchKeys.has(rec.targetUnitId) || formulaRefs.some((k) => matchKeys.has(k));

      if (!dependsOnUpdated) continue;

      rec.refreshCount += 1;
      rec.updatedAt = new Date().toISOString();
      rec.resolvedPreview = computeEmbedPreview(rec);
      emitUpdateEventForEntry(entry);
    }
  }

  return {
    registerUnit(unitId, unitType, snapshot, options) {
      const cloned = deepCloneSnapshot(snapshot);
      const entry: IRegisteredEmbedUnit & { alias?: string } = {
        unitId,
        unitType,
        name: options?.alias ?? inferUnitDisplayName(unitType, cloned),
        alias: options?.alias,
        revision: 1,
        snapshot: cloned,
      };
      units.set(unitId, entry);
      notifyEmbedsForTargetUnit(entry);
      return deepCloneSnapshot(entry);
    },

    updateUnitSnapshot(unitId, nextSnapshot) {
      const existing = resolveUnitByKey(unitId);
      if (!existing) {
        throw new Error(`Unit "${unitId}" is not registered in EmbedRegistry.`);
      }
      existing.snapshot = deepCloneSnapshot(nextSnapshot);
      existing.revision += 1;
      existing.name =
        existing.alias ?? inferUnitDisplayName(existing.unitType, existing.snapshot) ?? existing.name;
      notifyEmbedsForTargetUnit(existing);
      return deepCloneSnapshot(existing);
    },

    getUnit(unitIdOrName) {
      const found = resolveUnitByKey(unitIdOrName);
      return found ? deepCloneSnapshot(found) : undefined;
    },

    listUnits() {
      return Array.from(units.values()).map((u) => deepCloneSnapshot(u));
    },

    createEmbed(rawOptions) {
      if (isCanonicalCreateEmbedInput(rawOptions)) {
        const hostUnitId = (rawOptions.host?.unitId ?? '').trim();
        if (!hostUnitId) {
          throw new Error('createEmbed requires a non-empty host.unitId.');
        }
        const surface = rawOptions.host?.surface as EmbedSurfaceType;
        if (!surface) {
          throw new Error('createEmbed requires a valid host.surface.');
        }
        const contentUnitType = resolveAnyUnitTypeToDesignerType(rawOptions.content.unitType);
        const parsedRef = parseResourceRef(rawOptions.content.ref);
        const refDesignerType = resolveAnyUnitTypeToDesignerType(parsedRef.type);
        if (contentUnitType !== refDesignerType) {
          throw new Error(
            `Mismatched content.unitType (${contentUnitType}) and content.ref type (${refDesignerType}).`
          );
        }

        const ctx = rawOptions.host.context ?? {};
        const explicitId = rawOptions.embedId ?? rawOptions.id;
        assertNoSelfOrCyclicEmbed(hostUnitId, parsedRef.unitId);
        assertSingleActiveEmbedForChild(parsedRef.unitId, explicitId);

        const rawPlacementFromCtx =
          (ctx.placement as IEmbedPlacement | undefined) ??
          (Object.keys(ctx).length > 0 ? (deepCloneSnapshot(ctx) as IEmbedPlacement) : undefined);

        const normalizedLayout = normalizeSurfacePlacementAndRect(surface, {
          placement: rawPlacementFromCtx,
          subUnitId: typeof ctx.subUnitId === 'string' ? ctx.subUnitId : undefined,
          pageId: typeof ctx.pageId === 'string' ? ctx.pageId : undefined,
          blockId: typeof ctx.blockId === 'string' ? ctx.blockId : undefined,
        });
        const hostDescriptor: IEmbedHostDescriptor = {
          ...normalizedLayout.host,
          unitId: hostUnitId,
        };
        const canonicalRef = formatUnitResourceRef({
          unitId: parsedRef.unitId,
          type: contentUnitType,
        });
        const id = explicitId ?? `embed-${hostUnitId}-${nextEmbedSeq++}`;
        const now = new Date().toISOString();
        const record: IEmbedRecord = {
          id,
          resourceRef: canonicalRef,
          hostUnitId,
          surface,
          host: hostDescriptor,
          targetUnitId: parsedRef.unitId,
          targetUnitType: contentUnitType,
          displayTarget: rawOptions.displayTarget
            ? deepCloneSnapshot(rawOptions.displayTarget)
            : undefined,
          formula: rawOptions.formula,
          rect: normalizedLayout.rect ? { ...normalizedLayout.rect } : undefined,
          placement: normalizedLayout.placement
            ? deepCloneSnapshot(normalizedLayout.placement)
            : undefined,
          refreshCount: 0,
          updatedAt: now,
          resolvedPreview: computeEmbedPreview({
            targetUnitId: parsedRef.unitId,
            targetUnitType: contentUnitType,
            displayTarget: rawOptions.displayTarget,
            formula: rawOptions.formula,
          }),
        };

        embeds.set(id, {
          record,
          transientLocalNavigation: rawOptions.localNavigation,
          inlineListener: rawOptions.onUpdate,
        });
        return deepCloneSnapshot(record);
      }

      const options = rawOptions;
      const hostUnitId = (options.hostUnitId ?? options.host?.unitId ?? '').trim();
      if (!hostUnitId) {
        throw new Error('createEmbed requires a non-empty hostUnitId.');
      }
      const surface = options.surface ?? options.host?.surface;
      if (!surface) {
        throw new Error('createEmbed requires a valid surface.');
      }

      let resolvedTargetUnitId = options.targetUnitId?.trim() ?? '';
      let resolvedDesignerType: DesignerType | undefined;

      if (options.resourceRef) {
        const parsedRef = parseUnitResourceRef(options.resourceRef);
        if (resolvedTargetUnitId && resolvedTargetUnitId !== parsedRef.unitId) {
          throw new Error(
            `Mismatched targetUnitId "${resolvedTargetUnitId}" and resourceRef unit "${parsedRef.unitId}".`
          );
        }
        resolvedTargetUnitId = parsedRef.unitId;
        resolvedDesignerType = resourceRefTypeToDesignerType(parsedRef.type);
      }

      if (options.targetUnitType !== undefined) {
        const mappedFromOption = resolveAnyUnitTypeToDesignerType(options.targetUnitType);
        if (resolvedDesignerType && resolvedDesignerType !== mappedFromOption) {
          throw new Error(
            `Mismatched targetUnitType "${String(options.targetUnitType)}" and resourceRef type.`
          );
        }
        resolvedDesignerType = mappedFromOption;
      }

      if (!resolvedTargetUnitId) {
        throw new Error('createEmbed requires either resourceRef or targetUnitId.');
      }

      if (!resolvedDesignerType) {
        const regUnit = resolveUnitByKey(resolvedTargetUnitId);
        if (!regUnit) {
          throw new Error('createEmbed requires targetUnitType when target unit is not yet registered.');
        }
        resolvedDesignerType = regUnit.unitType;
      }

      const explicitId = options.embedId ?? options.id;
      // Enforce graph acyclicity (self/cycle embedding guard) & single-active-embed invariant
      assertNoSelfOrCyclicEmbed(hostUnitId, resolvedTargetUnitId);
      assertSingleActiveEmbedForChild(resolvedTargetUnitId, explicitId);

      const normalizedLayout = normalizeSurfacePlacementAndRect(surface, options);
      const hostDescriptor: IEmbedHostDescriptor = {
        ...normalizedLayout.host,
        unitId: hostUnitId,
      };
      const canonicalRef = formatUnitResourceRef({
        unitId: resolvedTargetUnitId,
        type: resolvedDesignerType,
      });

      const id = explicitId ?? `embed-${hostUnitId}-${nextEmbedSeq++}`;
      const now = new Date().toISOString();
      const record: IEmbedRecord = {
        id,
        resourceRef: canonicalRef,
        hostUnitId,
        surface,
        host: hostDescriptor,
        targetUnitId: resolvedTargetUnitId,
        targetUnitType: resolvedDesignerType,
        displayTarget: options.displayTarget
          ? deepCloneSnapshot(options.displayTarget)
          : undefined,
        formula: options.formula,
        rect: normalizedLayout.rect ? { ...normalizedLayout.rect } : undefined,
        placement: normalizedLayout.placement
          ? deepCloneSnapshot(normalizedLayout.placement)
          : undefined,
        refreshCount: 0,
        updatedAt: now,
        resolvedPreview: computeEmbedPreview({
          targetUnitId: resolvedTargetUnitId,
          targetUnitType: resolvedDesignerType,
          displayTarget: options.displayTarget,
          formula: options.formula,
        }),
      };

      embeds.set(id, {
        record,
        transientLocalNavigation: options.localNavigation,
        inlineListener: options.onUpdate,
      });
      return deepCloneSnapshot(record);
    },

    getEmbed(embedId) {
      const found = embeds.get(embedId);
      return found ? deepCloneSnapshot(found.record) : undefined;
    },

    listEmbeds(hostUnitId) {
      const all = Array.from(embeds.values()).map((e) => e.record);
      const filtered = hostUnitId ? all.filter((r) => r.hostUnitId === hostUnitId) : all;
      return filtered.map((r) => deepCloneSnapshot(r));
    },

    removeEmbed(embedId) {
      return embeds.delete(embedId);
    },

    updateEmbedDisplayTarget(embedId, displayTarget) {
      const entry = embeds.get(embedId);
      if (!entry) {
        throw new Error(`Embed "${embedId}" does not exist or has already been removed.`);
      }
      entry.record.displayTarget =
        displayTarget !== undefined ? deepCloneSnapshot(displayTarget) : undefined;
      entry.record.refreshCount += 1;
      entry.record.updatedAt = new Date().toISOString();
      entry.record.resolvedPreview = computeEmbedPreview(entry.record);
      emitUpdateEventForEntry(entry);
      return deepCloneSnapshot(entry.record);
    },

    updateEmbedBounds(embedId, bounds) {
      const entry = embeds.get(embedId);
      if (!entry) {
        throw new Error(`Embed "${embedId}" does not exist or has already been removed.`);
      }
      const validRect = validateRectBounds(bounds, 'bounds');
      entry.record.rect = { ...validRect };
      if (entry.record.placement && typeof entry.record.placement === 'object') {
        entry.record.placement = {
          ...entry.record.placement,
          ...validRect,
        };
      } else if (entry.record.surface === 'pdf-page' && entry.record.host.pageId) {
        entry.record.placement = {
          pageId: entry.record.host.pageId,
          ...validRect,
        };
      }
      if (entry.record.placement) {
        entry.record.host = {
          ...entry.record.host,
          placement: deepCloneSnapshot(entry.record.placement),
        };
      }
      entry.record.updatedAt = new Date().toISOString();
      return deepCloneSnapshot(entry.record);
    },

    updateEmbedPlacement(embedId, placement) {
      const entry = embeds.get(embedId);
      if (!entry) {
        throw new Error(`Embed "${embedId}" does not exist or has already been removed.`);
      }
      const normalized = normalizeSurfacePlacementAndRect(entry.record.surface, {
        placement,
        rect: entry.record.rect,
        pageId: entry.record.host.pageId,
        subUnitId: entry.record.host.subUnitId,
        blockId: entry.record.host.blockId,
      });
      if (normalized.rect) {
        entry.record.rect = { ...normalized.rect };
      }
      entry.record.placement = normalized.placement
        ? deepCloneSnapshot(normalized.placement)
        : undefined;
      entry.record.host = {
        ...normalized.host,
        unitId: entry.record.hostUnitId,
      };
      entry.record.updatedAt = new Date().toISOString();
      return deepCloneSnapshot(entry.record);
    },

    getEmbedLocalNavigation(embedId) {
      return embeds.get(embedId)?.transientLocalNavigation;
    },

    setEmbedLocalNavigation(embedId, localTarget) {
      const entry = embeds.get(embedId);
      if (!entry) {
        throw new Error(`Embed "${embedId}" does not exist or has already been removed.`);
      }
      entry.transientLocalNavigation = localTarget;
    },

    subscribeHost(hostUnitId, listener) {
      const set = hostListeners.get(hostUnitId) ?? new Set();
      set.add(listener);
      hostListeners.set(hostUnitId, set);
      return () => {
        set.delete(listener);
        if (set.size === 0) {
          hostListeners.delete(hostUnitId);
        }
      };
    },

    onEmbedUpdate(listener) {
      globalListeners.add(listener);
      return () => {
        globalListeners.delete(listener);
      };
    },

    evaluateCrossUnitFormula,
  };
}

let sharedEmbedRegistryInstance: IEmbedRegistry | null = null;

export function getSharedEmbedRegistry(): IEmbedRegistry {
  if (!sharedEmbedRegistryInstance) {
    sharedEmbedRegistryInstance = createEmbedRegistry();
  }
  return sharedEmbedRegistryInstance;
}

export function resetSharedEmbedRegistry(): IEmbedRegistry {
  sharedEmbedRegistryInstance = createEmbedRegistry();
  return sharedEmbedRegistryInstance;
}

async function resolveOrLoadUnitInRegistry(
  registry: IEmbedRegistry,
  unitLoader: EmbedUnitLoader | undefined,
  unitId: string,
  targetUnitType: DesignerType,
  resourceRef: string
): Promise<IRegisteredEmbedUnit> {
  const existing = registry.getUnit(unitId);
  if (existing) {
    return existing;
  }
  if (!unitLoader) {
    throw new Error(
      `Embedded unit "${unitId}" (${resourceRef}) is not registered and no unitLoader was provided.`
    );
  }
  const refType = normalizeResourceRefType(targetUnitType);
  const loaded = await unitLoader({
    unitId,
    type: refType,
    targetUnitType,
    resourceRef,
  });
  if (loaded === undefined || loaded === null) {
    throw new Error(`unitLoader returned empty result for "${unitId}" (${resourceRef}).`);
  }

  if (typeof loaded === 'object' && 'snapshot' in (loaded as Record<string, unknown>)) {
    const payload = loaded as ILoadedEmbedUnitPayload;
    const finalType = payload.type
      ? resourceRefTypeToDesignerType(normalizeResourceRefType(payload.type))
      : targetUnitType;
    return registry.registerUnit(unitId, finalType, payload.snapshot, {
      alias: payload.alias,
    });
  }

  return registry.registerUnit(unitId, targetUnitType, loaded);
}

/**
 * Official Clean-Room `FEmbed` Facade wrapping a live embed record in an `IEmbedRegistry`.
 */
export class FEmbed<_TChild = unknown> {
  readonly id: string;
  private _lastRecord: IEmbedRecord;

  constructor(
    private readonly _registry: IEmbedRegistry,
    initialRecord: IEmbedRecord,
    private readonly _unitLoader?: EmbedUnitLoader
  ) {
    this.id = initialRecord.id;
    this._lastRecord = deepCloneSnapshot(initialRecord);
  }

  private _syncRecord(requireActive = false): IEmbedRecord {
    const live = this._registry.getEmbed(this.id);
    if (live) {
      this._lastRecord = live;
      return live;
    }
    if (requireActive) {
      throw new Error(`FEmbed "${this.id}" has already been removed.`);
    }
    return deepCloneSnapshot(this._lastRecord);
  }

  getId(): string {
    return this.id;
  }

  getHostUnitId(): string {
    return this._syncRecord().hostUnitId;
  }

  getHostType(): UniverInstanceType {
    const rec = this._syncRecord();
    const hostUnit = this._registry.getUnit(rec.hostUnitId);
    const designerType = hostUnit?.unitType ?? surfaceToDefaultHostDesignerType(rec.surface);
    return designerTypeToUniverInstanceType(designerType);
  }

  getHostAnchorId(): string {
    const rec = this._syncRecord();
    const pl = rec.placement as Record<string, unknown> | undefined;
    return String(
      rec.host.blockId ??
        (typeof pl?.elementId === 'string' ? pl.elementId : undefined) ??
        rec.host.subUnitId ??
        rec.host.pageId ??
        this.id
    );
  }

  getEntry(): EmbedHostEntry {
    return surfaceToEmbedHostEntry(this._syncRecord().surface);
  }

  getChildUnitId(): string | undefined {
    const uid = this._syncRecord().targetUnitId;
    return uid || undefined;
  }

  getChildType(): UniverInstanceType | undefined {
    const rec = this._syncRecord();
    return rec.targetUnitType ? designerTypeToUniverInstanceType(rec.targetUnitType) : undefined;
  }

  getDescriptor(): IEmbedDescriptorSnapshot {
    const active = !this.isRemoved();
    const rec = this._syncRecord();
    return {
      embedId: rec.id,
      hostUnitId: rec.hostUnitId,
      hostType: this.getHostType(),
      entry: this.getEntry(),
      anchorId: this.getHostAnchorId(),
      content: {
        unitType: designerTypeToUniverInstanceType(rec.targetUnitType),
        ref: rec.resourceRef,
        childUnitId: rec.targetUnitId,
      },
      ...(rec.displayTarget !== undefined
        ? { displayTarget: deepCloneSnapshot(rec.displayTarget) }
        : {}),
      context: active
        ? {
            resolved: true,
            surface: rec.surface,
            ...(rec.host.subUnitId ? { subUnitId: rec.host.subUnitId } : {}),
            ...(rec.host.pageId ? { pageId: rec.host.pageId } : {}),
            ...(rec.host.blockId ? { blockId: rec.host.blockId } : {}),
            ...(rec.rect ? { bounds: { ...rec.rect } } : {}),
            ...(rec.placement ? { placement: deepCloneSnapshot(rec.placement) } : {}),
          }
        : {
            resolved: false,
            surface: rec.surface,
          },
    };
  }

  get host(): IEmbedHostDescriptor {
    return deepCloneSnapshot(this._syncRecord().host);
  }

  get resourceRef(): string {
    return this._syncRecord().resourceRef;
  }

  isRemoved(): boolean {
    return this._registry.getEmbed(this.id) === undefined;
  }

  getTargetUnitId(): string {
    return this._syncRecord().targetUnitId;
  }

  getTargetUnitType(): DesignerType {
    return this._syncRecord().targetUnitType;
  }

  getDisplayTarget(): EmbedDisplayTarget | undefined {
    const dt = this._syncRecord().displayTarget;
    return dt !== undefined ? deepCloneSnapshot(dt) : undefined;
  }

  setDisplayTarget(target?: EmbedDisplayTarget): boolean {
    if (this.isRemoved()) return false;
    this._lastRecord = this._registry.updateEmbedDisplayTarget(this.id, target);
    return true;
  }

  /**
   * Returns transient local child navigation state (kept strictly separate from persisted `displayTarget`).
   */
  getLocalNavigation(): string | undefined {
    return this._registry.getEmbedLocalNavigation(this.id);
  }

  /**
   * Updates transient local child navigation without mutating persisted `displayTarget` or `toJSON()`.
   */
  setLocalNavigation(target: string | undefined): this {
    this._registry.setEmbedLocalNavigation(this.id, target);
    return this;
  }

  navigateLocal(target: string | undefined): this {
    return this.setLocalNavigation(target);
  }

  getBounds(): IEmbedRect | null {
    if (this.isRemoved()) return null;
    const rec = this._syncRecord();
    return rec.rect ? { ...rec.rect } : null;
  }

  setBounds(bounds: IEmbedRect): boolean {
    if (this.isRemoved()) return false;
    this._lastRecord = this._registry.updateEmbedBounds(this.id, bounds);
    return true;
  }

  getPlacement(): IEmbedPlacement | null {
    if (this.isRemoved()) return null;
    const rec = this._syncRecord();
    return rec.placement ? deepCloneSnapshot(rec.placement) : null;
  }

  setPlacement(placement: IEmbedPlacement): boolean {
    if (this.isRemoved()) return false;
    this._lastRecord = this._registry.updateEmbedPlacement(this.id, placement);
    return true;
  }

  getPreview(): IEmbedResolvedPreview {
    return deepCloneSnapshot(this._syncRecord().resolvedPreview);
  }

  getFormula(): string | undefined {
    return this._syncRecord().formula;
  }

  getFormulaResult(): unknown {
    const rec = this._syncRecord();
    if (rec.formula && rec.formula.trim()) {
      return this._registry.evaluateCrossUnitFormula(rec.formula);
    }
    return rec.resolvedPreview.value;
  }

  getRegistry(): IEmbedRegistry {
    return this._registry;
  }

  async loadAsync(): Promise<IRegisteredEmbedUnit> {
    const rec = this._syncRecord(true);
    return resolveOrLoadUnitInRegistry(
      this._registry,
      this._unitLoader,
      rec.targetUnitId,
      rec.targetUnitType,
      rec.resourceRef
    );
  }

  remove(): boolean {
    return this._registry.removeEmbed(this.id);
  }

  toJSON(): IEmbedJSON {
    const rec = this._syncRecord();
    return {
      id: rec.id,
      resourceRef: rec.resourceRef,
      hostUnitId: rec.hostUnitId,
      surface: rec.surface,
      host: deepCloneSnapshot(rec.host),
      targetUnitId: rec.targetUnitId,
      targetUnitType: rec.targetUnitType,
      ...(rec.displayTarget !== undefined
        ? { displayTarget: deepCloneSnapshot(rec.displayTarget) }
        : {}),
      ...(rec.formula !== undefined ? { formula: rec.formula } : {}),
      ...(rec.rect ? { rect: { ...rec.rect } } : {}),
      ...(rec.placement ? { placement: deepCloneSnapshot(rec.placement) } : {}),
      updatedAt: rec.updatedAt,
    };
  }
}

function inferActiveHostContextFromFacade(univerAPI: Record<string, unknown>): {
  hostUnitId?: string;
  defaultSurface?: EmbedSurfaceType;
  defaultPageId?: string;
} {
  const getActivePdf = univerAPI.getActivePdf as
    | (() => { getId?: () => string; getActivePage?: () => { getId?: () => string } | null } | null)
    | undefined;
  const activePdf = typeof getActivePdf === 'function' ? getActivePdf.call(univerAPI) : null;
  if (activePdf && typeof activePdf.getId === 'function') {
    const pageId = activePdf.getActivePage?.()?.getId?.();
    return {
      hostUnitId: activePdf.getId(),
      defaultSurface: 'pdf-page',
      defaultPageId: pageId,
    };
  }

  const getActiveEnterpriseDoc = univerAPI.getActiveEnterpriseDoc as
    | (() => { getId?: () => string } | null)
    | undefined;
  const getActiveDocument = univerAPI.getActiveDocument as
    | (() => { getId?: () => string } | null)
    | undefined;
  const activeDoc =
    (typeof getActiveEnterpriseDoc === 'function'
      ? getActiveEnterpriseDoc.call(univerAPI)
      : null) ??
    (typeof getActiveDocument === 'function' ? getActiveDocument.call(univerAPI) : null);
  if (activeDoc && typeof activeDoc.getId === 'function') {
    return {
      hostUnitId: activeDoc.getId(),
      defaultSurface: 'doc-block',
    };
  }

  const getActiveEnterpriseWorkbook = univerAPI.getActiveEnterpriseWorkbook as
    | (() => { getId?: () => string } | null)
    | undefined;
  const getActiveWorkbook = univerAPI.getActiveWorkbook as
    | (() => { getId?: () => string } | null)
    | undefined;
  const activeWb =
    (typeof getActiveEnterpriseWorkbook === 'function'
      ? getActiveEnterpriseWorkbook.call(univerAPI)
      : null) ??
    (typeof getActiveWorkbook === 'function' ? getActiveWorkbook.call(univerAPI) : null);
  if (activeWb && typeof activeWb.getId === 'function') {
    return {
      hostUnitId: activeWb.getId(),
      defaultSurface: 'sheet-float',
    };
  }

  const getActiveSlideDeck = univerAPI.getActiveSlideDeck as
    | (() => { getId?: () => string; getActiveSlide?: () => { id?: string } | undefined } | null)
    | undefined;
  const activeDeck =
    typeof getActiveSlideDeck === 'function' ? getActiveSlideDeck.call(univerAPI) : null;
  if (activeDeck && typeof activeDeck.getId === 'function') {
    return {
      hostUnitId: activeDeck.getId(),
      defaultSurface: 'slide-element',
      defaultPageId: activeDeck.getActiveSlide?.()?.id,
    };
  }

  const getActiveBoard = univerAPI.getActiveBoard as
    | (() => { getId?: () => string } | null)
    | undefined;
  const activeBoard =
    typeof getActiveBoard === 'function' ? getActiveBoard.call(univerAPI) : null;
  if (activeBoard && typeof activeBoard.getId === 'function') {
    return {
      hostUnitId: activeBoard.getId(),
      defaultSurface: 'board-element',
    };
  }

  const getActiveBase = univerAPI.getActiveBase as
    | (() => { getId?: () => string } | null)
    | undefined;
  const activeBase =
    typeof getActiveBase === 'function' ? getActiveBase.call(univerAPI) : null;
  if (activeBase && typeof activeBase.getId === 'function') {
    return {
      hostUnitId: activeBase.getId(),
      defaultSurface: 'doc-block',
    };
  }

  return {};
}

/**
 * Attaches `createEmbed`, `getEmbed`, `listEmbeds`, `removeEmbed`, `loadUnitAsync`, and `getEmbedRegistry`
 * onto any `FUniver` (or compatible host facade) instance.
 */
export function attachEmbedFacade<T extends object>(
  univerAPI: T,
  registry: IEmbedRegistry = getSharedEmbedRegistry(),
  unitLoader?: EmbedUnitLoader
): T & IFUniverEmbedMixin {
  const facadeCache = new Map<string, FEmbed>();
  const apiRecord = univerAPI as unknown as Record<string, unknown>;

  const getOrWrapFEmbed = (record: IEmbedRecord): FEmbed => {
    const cached = facadeCache.get(record.id);
    if (cached && !cached.isRemoved()) {
      return cached;
    }
    const created = new FEmbed(registry, record, unitLoader);
    facadeCache.set(record.id, created);
    return created;
  };

  const mixin: IFUniverEmbedMixin = {
    createEmbed<TChild = unknown>(
      options: ICanonicalCreateEmbedInput | IFacadeCreateEmbedOptions
    ): FEmbed<TChild> {
      if (isCanonicalCreateEmbedInput(options)) {
        const record = registry.createEmbed(options);
        const wrapped = new FEmbed<TChild>(registry, record, unitLoader);
        facadeCache.set(record.id, wrapped as FEmbed);
        return wrapped;
      }

      const inferred = inferActiveHostContextFromFacade(apiRecord);
      const hostUnitId = options.hostUnitId ?? options.host?.unitId ?? inferred.hostUnitId;
      if (!hostUnitId) {
        throw new Error(
          'createEmbed could not infer an active hostUnitId; provide hostUnitId explicitly.'
        );
      }
      const surface = options.surface ?? options.host?.surface ?? inferred.defaultSurface;
      if (!surface) {
        throw new Error(
          'createEmbed requires an EmbedSurfaceType ("doc-block" | "sheet-float" | "sheet-tab" | "base-table" | "slide-page" | "pdf-page" | "slide-element" | "board-element").'
        );
      }
      const record = registry.createEmbed({
        ...options,
        hostUnitId,
        surface,
        pageId: options.pageId ?? inferred.defaultPageId,
      });
      const wrapped = new FEmbed<TChild>(registry, record, unitLoader);
      facadeCache.set(record.id, wrapped as FEmbed);
      return wrapped;
    },

    getEmbed(
      embedIdOrQuery: string | { hostUnitId: string; embedId: string }
    ): FEmbed | undefined {
      const embedId =
        typeof embedIdOrQuery === 'string' ? embedIdOrQuery : embedIdOrQuery.embedId;
      const expectedHostId =
        typeof embedIdOrQuery === 'object' && embedIdOrQuery
          ? embedIdOrQuery.hostUnitId
          : undefined;
      const record = registry.getEmbed(embedId);
      if (!record || (expectedHostId && record.hostUnitId !== expectedHostId)) {
        if (!record) facadeCache.delete(embedId);
        return undefined;
      }
      return getOrWrapFEmbed(record);
    },

    listEmbeds(hostUnitIdOrFilter?: string | { hostUnitId?: string }): FEmbed[] {
      const hostUnitId =
        typeof hostUnitIdOrFilter === 'string'
          ? hostUnitIdOrFilter
          : hostUnitIdOrFilter?.hostUnitId;
      return registry.listEmbeds(hostUnitId).map((rec) => getOrWrapFEmbed(rec));
    },

    removeEmbed(
      embedIdOrQuery: string | { hostUnitId: string; embedId: string }
    ): boolean {
      const embedId =
        typeof embedIdOrQuery === 'string' ? embedIdOrQuery : embedIdOrQuery.embedId;
      if (typeof embedIdOrQuery === 'object' && embedIdOrQuery?.hostUnitId) {
        const existing = registry.getEmbed(embedId);
        if (!existing || existing.hostUnitId !== embedIdOrQuery.hostUnitId) {
          return false;
        }
      }
      facadeCache.delete(embedId);
      return registry.removeEmbed(embedId);
    },

    async loadUnitAsync(
      refOrUnitId: string,
      expectedTypeOrOptions?:
        | UnitResourceRefType
        | DesignerType
        | { unitType?: UniverInstanceType | UnitResourceRefType | DesignerType | string }
    ): Promise<IRegisteredEmbedUnit> {
      const expectedRaw =
        expectedTypeOrOptions && typeof expectedTypeOrOptions === 'object'
          ? expectedTypeOrOptions.unitType
          : expectedTypeOrOptions;

      if (refOrUnitId.startsWith('#resource=')) {
        const parsedRes = parseResourceRef(refOrUnitId);
        const designerType = resolveAnyUnitTypeToDesignerType(parsedRes.type);
        if (expectedRaw !== undefined) {
          const expectedDesigner = resolveAnyUnitTypeToDesignerType(expectedRaw);
          if (expectedDesigner !== designerType) {
            throw new Error(
              `Expected unit type "${expectedDesigner}" does not match resource ref type "${designerType}".`
            );
          }
        }
        return resolveOrLoadUnitInRegistry(
          registry,
          unitLoader,
          parsedRes.unitId,
          designerType,
          refOrUnitId
        );
      }

      if (refOrUnitId.startsWith('#')) {
        const parsed = parseUnitResourceRef(refOrUnitId);
        const designerType = resourceRefTypeToDesignerType(parsed.type);
        if (expectedRaw !== undefined) {
          const expectedDesigner = resolveAnyUnitTypeToDesignerType(expectedRaw);
          if (expectedDesigner !== designerType) {
            throw new Error(
              `Expected unit type "${expectedDesigner}" does not match resource ref type "${parsed.type}".`
            );
          }
        }
        const canonicalRef = formatUnitResourceRef(parsed);
        return resolveOrLoadUnitInRegistry(
          registry,
          unitLoader,
          parsed.unitId,
          designerType,
          canonicalRef
        );
      }

      const existing = registry.getUnit(refOrUnitId);
      if (existing) {
        return existing;
      }
      const designerType =
        expectedRaw !== undefined ? resolveAnyUnitTypeToDesignerType(expectedRaw) : 'excel';
      const canonicalRef = formatUnitResourceRef({
        unitId: refOrUnitId,
        type: designerType,
      });
      return resolveOrLoadUnitInRegistry(
        registry,
        unitLoader,
        refOrUnitId,
        designerType,
        canonicalRef
      );
    },

    getEmbedRegistry(): IEmbedRegistry {
      return registry;
    },

    compareUnits(unitType, beforeSnapshot, afterSnapshot) {
      return FUnitComparison.create(unitType, beforeSnapshot, afterSnapshot);
    },

    compareUnitData(input: IUnitComparisonInput): IUnitComparisonQueryResult {
      return FUnitComparison.fromInput(input).query();
    },

    prepareUnitComparison(
      inputOrUnitType: IUnitComparisonInput | DesignerType,
      beforeSnapshot?: unknown,
      afterSnapshot?: unknown
    ): FUnitComparison {
      if (typeof inputOrUnitType === 'object' && inputOrUnitType !== null) {
        return FUnitComparison.fromInput(inputOrUnitType);
      }
      return new FUnitComparison(prepareUnitComparison(inputOrUnitType, beforeSnapshot, afterSnapshot));
    },
  };

  const existingEnum = (apiRecord.Enum ?? {}) as Record<string, unknown>;
  if (!existingEnum.FEmbedHostSurface) {
    apiRecord.Enum = Object.assign(existingEnum, {
      FEmbedHostSurface,
    });
  }

  Object.assign(apiRecord, mixin);
  return univerAPI as T & IFUniverEmbedMixin;
}

declare module '@univerjs/core/facade' {
  interface FUniver extends IFUniverEmbedMixin {}
}
