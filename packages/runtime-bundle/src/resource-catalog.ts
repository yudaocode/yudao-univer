import { createIdentifier, Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import {
  BOARD_RESOURCE_STENCIL_PACKS,
  type IBoardResourceStencilItem,
  type IBoardResourceStencilPack,
} from '@yudaocode/univer-boards';

export interface IStaticResourceRef {
  packId: string;
  itemId: string;
  color?: string;
  size?: number;
  params: Record<string, string>;
}

export interface IFormatStaticResourceRefInput {
  packId: string;
  itemId: string;
  color?: string;
  size?: number;
  params?: Record<string, string | number | undefined>;
}

export interface IStaticResourceItem {
  id: string;
  packId: string;
  uri: string;
  name: string;
  titleZh: string;
  keywords: string[];
  defaultWidth: number;
  defaultHeight: number;
  svg: string;
}

export interface IStaticResourceItemInput {
  id: string;
  name: string;
  titleZh?: string;
  keywords?: string[];
  defaultWidth?: number;
  defaultHeight?: number;
  svg: string;
}

export interface IStaticResourcePack {
  id: string;
  title: string;
  description: string;
  items: IStaticResourceItem[];
}

export interface IStaticResourcePackInput {
  id: string;
  title: string;
  description?: string;
  items: IStaticResourceItemInput[];
}

export interface IStaticResourceSearchOptions {
  packId?: string;
  limit?: number;
}

export interface IStaticResourceResolveOptions {
  color?: string;
  size?: number;
}

export interface IStaticResourceCatalogOptions {
  includeBuiltinPacks?: boolean;
}

export interface IStaticResourceCatalog {
  registerPack(pack: IStaticResourcePackInput): IStaticResourcePack;
  unregisterPack(packId: string): boolean;
  getPack(packId: string): IStaticResourcePack | undefined;
  listPacks(): IStaticResourcePack[];
  getResource(uriOrPackId: string, itemId?: string): IStaticResourceItem | undefined;
  searchResources(query?: string, options?: IStaticResourceSearchOptions): IStaticResourceItem[];
  resolveSvg(uri: string, overrides?: IStaticResourceResolveOptions): string;
  resolveDataUri(uri: string, overrides?: IStaticResourceResolveOptions): string;
}

const IDENTIFIER_SEGMENT_RE = /^[A-Za-z0-9._-]+$/;

function assertValidResourceSegment(segment: string, label: string, fullUri: string): string {
  const trimmed = segment.trim();
  if (
    !trimmed ||
    trimmed === '.' ||
    trimmed === '..' ||
    trimmed.includes('..') ||
    !IDENTIFIER_SEGMENT_RE.test(trimmed)
  ) {
    throw new Error(`Invalid ${label} "${segment}" in static resource URI "${fullUri}".`);
  }
  return trimmed;
}

function encodeUtf8BytesToBase64(svg: string): string {
  const bytes = new TextEncoder().encode(svg);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

/**
 * Checks whether a value looks like a `#resource=<packId>/<itemId>` URI.
 */
export function isStaticResourceRef(value: unknown): value is string {
  return typeof value === 'string' && value.trim().startsWith('#resource=');
}

/**
 * Formats a canonical static resource URI `#resource=<packId>/<itemId>[?color=...&size=...]`.
 */
export function formatStaticResourceRef(spec: IFormatStaticResourceRefInput): string {
  if (!spec || typeof spec !== 'object') {
    throw new Error('formatStaticResourceRef requires a valid spec object.');
  }
  const packId = assertValidResourceSegment(String(spec.packId ?? ''), 'packId', '');
  const itemId = assertValidResourceSegment(String(spec.itemId ?? ''), 'itemId', '');

  const queryPairs: Array<[string, string]> = [];
  const mergedParams: Record<string, string | number | undefined> = {
    ...(spec.params ?? {}),
    ...(spec.color !== undefined ? { color: spec.color } : {}),
    ...(spec.size !== undefined ? { size: spec.size } : {}),
  };

  const orderedKeys = Object.keys(mergedParams).sort((a, b) => {
    if (a === 'color') return -1;
    if (b === 'color') return 1;
    if (a === 'size') return -1;
    if (b === 'size') return 1;
    return a.localeCompare(b);
  });

  for (const key of orderedKeys) {
    const val = mergedParams[key];
    if (val === undefined || val === null || String(val).trim() === '') continue;
    queryPairs.push([encodeURIComponent(key), encodeURIComponent(String(val).trim())]);
  }

  const base = `#resource=${packId}/${itemId}`;
  if (queryPairs.length === 0) return base;
  return `${base}?${queryPairs.map(([k, v]) => `${k}=${v}`).join('&')}`;
}

/**
 * Strictly parses `#resource=<packId>/<itemId>[?color=...&size=...]` static resource URIs.
 */
export function parseStaticResourceRef(uri: string): IStaticResourceRef {
  if (typeof uri !== 'string') {
    throw new Error(`Invalid static resource URI "${String(uri)}": expected string.`);
  }
  const trimmed = uri.trim();
  if (!trimmed.startsWith('#resource=')) {
    throw new Error(
      `Invalid static resource URI "${uri}": must start with "#resource=<packId>/<itemId>".`
    );
  }

  const remainder = trimmed.slice('#resource='.length);
  if (remainder.includes('#')) {
    throw new Error(`Invalid static resource URI "${uri}": unexpected extra "#" fragment.`);
  }

  const qIdx = remainder.indexOf('?');
  const pathPart = qIdx >= 0 ? remainder.slice(0, qIdx) : remainder;
  const queryPart = qIdx >= 0 ? remainder.slice(qIdx + 1) : '';

  const slashParts = pathPart.split('/');
  if (slashParts.length !== 2) {
    throw new Error(
      `Invalid static resource URI "${uri}": expected exactly "<packId>/<itemId>".`
    );
  }

  let rawPack = slashParts[0];
  let rawItem = slashParts[1];
  try {
    rawPack = decodeURIComponent(rawPack);
    rawItem = decodeURIComponent(rawItem);
  } catch {
    throw new Error(`Malformed URI encoding in static resource path "${uri}".`);
  }

  const packId = assertValidResourceSegment(rawPack, 'packId', uri);
  const itemId = assertValidResourceSegment(rawItem, 'itemId', uri);

  const params: Record<string, string> = {};
  if (qIdx >= 0) {
    if (!queryPart) {
      throw new Error(`Invalid static resource URI "${uri}": trailing "?" without query parameters.`);
    }
    for (const seg of queryPart.split('&')) {
      if (!seg) {
        throw new Error(`Invalid static resource URI "${uri}": empty query parameter segment.`);
      }
      const eq = seg.indexOf('=');
      if (eq <= 0) {
        throw new Error(`Invalid static resource URI "${uri}": malformed query parameter "${seg}".`);
      }
      let k: string;
      let v: string;
      try {
        k = decodeURIComponent(seg.slice(0, eq)).trim();
        v = decodeURIComponent(seg.slice(eq + 1)).trim();
      } catch {
        throw new Error(`Malformed query parameter encoding in static resource URI "${uri}".`);
      }
      if (!k) {
        throw new Error(`Invalid static resource URI "${uri}": empty parameter key.`);
      }
      if (k in params) {
        throw new Error(`Duplicate query parameter "${k}" in static resource URI "${uri}".`);
      }
      params[k] = v;
    }
  }

  let size: number | undefined;
  if (params.size !== undefined) {
    const parsedSize = Number(params.size);
    if (!Number.isFinite(parsedSize) || parsedSize <= 0) {
      throw new Error(
        `Invalid size parameter "${params.size}" in static resource URI "${uri}"; expected positive number.`
      );
    }
    size = parsedSize;
  }

  const color = params.color && params.color.length > 0 ? params.color : undefined;

  return {
    packId,
    itemId,
    ...(color !== undefined ? { color } : {}),
    ...(size !== undefined ? { size } : {}),
    params,
  };
}

function cloneItem(item: IStaticResourceItem): IStaticResourceItem {
  return {
    ...item,
    keywords: [...item.keywords],
  };
}

function clonePack(pack: IStaticResourcePack): IStaticResourcePack {
  return {
    id: pack.id,
    title: pack.title,
    description: pack.description,
    items: pack.items.map(cloneItem),
  };
}

function convertBuiltinBoardPack(pack: IBoardResourceStencilPack): IStaticResourcePack {
  return {
    id: pack.id,
    title: pack.title,
    description: pack.description,
    items: pack.items.map((it: IBoardResourceStencilItem) => ({
      id: it.id,
      packId: pack.id,
      uri: formatStaticResourceRef({ packId: pack.id, itemId: it.id }),
      name: it.name,
      titleZh: it.titleZh,
      keywords: [...it.keywords],
      defaultWidth: it.defaultWidth,
      defaultHeight: it.defaultHeight,
      svg: it.svg,
    })),
  };
}

function applySvgOverrides(
  rawSvg: string,
  defaultWidth: number,
  defaultHeight: number,
  options: { color?: string; size?: number }
): string {
  let out = rawSvg.trim();

  if (options.size !== undefined && Number.isFinite(options.size) && options.size > 0) {
    const targetMax = options.size;
    const ratio = defaultWidth > 0 && defaultHeight > 0 ? defaultWidth / defaultHeight : 1;
    const nextWidth =
      ratio >= 1 ? Math.round(targetMax * 100) / 100 : Math.round(targetMax * ratio * 100) / 100;
    const nextHeight =
      ratio >= 1 ? Math.round((targetMax / ratio) * 100) / 100 : Math.round(targetMax * 100) / 100;

    if (/\bwidth="[^"]*"/.test(out)) {
      out = out.replace(/(<svg\b[^>]*?\bwidth=")[^"]*(")/, `$1${nextWidth}$2`);
    } else {
      out = out.replace(/<svg\b/, `<svg width="${nextWidth}"`);
    }

    if (/\bheight="[^"]*"/.test(out)) {
      out = out.replace(/(<svg\b[^>]*?\bheight=")[^"]*(")/, `$1${nextHeight}$2`);
    } else {
      out = out.replace(/<svg\b/, `<svg height="${nextHeight}"`);
    }
  }

  if (options.color && options.color.trim()) {
    const safeColor = options.color
      .trim()
      .replace(/["<>]/g, '');
    if (safeColor) {
      // Replace currentColor tokens and stroke colors while preserving white/light neutral surfaces
      out = out.replace(/currentColor/g, safeColor);
      out = out.replace(
        /\bstroke="(?!none\b|#ffffff\b|#fff\b|white\b)([^"]+)"/gi,
        `stroke="${safeColor}"`
      );
      // Also attach root color style attribute if not present so currentColor children inherit cleanly
      if (!/<svg\b[^>]*?\bdata-resource-color=/.test(out)) {
        out = out.replace(/<svg\b/, `<svg data-resource-color="${safeColor}"`);
      }
    }
  }

  return out;
}

/**
 * Creates a cross-engine Static Resource Catalog pre-loaded with built-in vector stencil packs
 * (`cloud-arch`, `flowchart-bpmn`, `ui-wireframe`, `status-badges`) and extensible with custom packs.
 */
export function createStaticResourceCatalog(
  options: IStaticResourceCatalogOptions = {}
): IStaticResourceCatalog {
  const packs = new Map<string, IStaticResourcePack>();

  if (options.includeBuiltinPacks !== false) {
    for (const builtinPack of BOARD_RESOURCE_STENCIL_PACKS) {
      const normalized = convertBuiltinBoardPack(builtinPack);
      packs.set(normalized.id, normalized);
    }
  }

  return {
    registerPack(input: IStaticResourcePackInput): IStaticResourcePack {
      const packId = assertValidResourceSegment(String(input.id ?? ''), 'packId', input.id);
      if (!input.title || !input.title.trim()) {
        throw new Error(`Static resource pack "${packId}" requires a non-empty title.`);
      }
      if (!Array.isArray(input.items)) {
        throw new Error(`Static resource pack "${packId}" requires an items array.`);
      }

      const seenItemIds = new Set<string>();
      const normalizedItems: IStaticResourceItem[] = input.items.map((raw) => {
        const itemId = assertValidResourceSegment(String(raw.id ?? ''), 'itemId', `${packId}/${raw.id}`);
        if (seenItemIds.has(itemId)) {
          throw new Error(`Duplicate resource item "${itemId}" in pack "${packId}".`);
        }
        seenItemIds.add(itemId);
        if (typeof raw.svg !== 'string' || !raw.svg.trim().includes('<svg')) {
          throw new Error(`Resource "${packId}/${itemId}" requires valid inline <svg> markup.`);
        }
        const name = (raw.name ?? itemId).trim() || itemId;
        return {
          id: itemId,
          packId,
          uri: formatStaticResourceRef({ packId, itemId }),
          name,
          titleZh: (raw.titleZh ?? name).trim() || name,
          keywords: Array.isArray(raw.keywords) ? raw.keywords.map((k) => String(k)) : [],
          defaultWidth:
            typeof raw.defaultWidth === 'number' && raw.defaultWidth > 0 ? raw.defaultWidth : 96,
          defaultHeight:
            typeof raw.defaultHeight === 'number' && raw.defaultHeight > 0 ? raw.defaultHeight : 96,
          svg: raw.svg.trim(),
        };
      });

      const stored: IStaticResourcePack = {
        id: packId,
        title: input.title.trim(),
        description: (input.description ?? '').trim(),
        items: normalizedItems,
      };
      packs.set(packId, stored);
      return clonePack(stored);
    },

    unregisterPack(packId: string): boolean {
      return packs.delete(packId);
    },

    getPack(packId: string): IStaticResourcePack | undefined {
      const found = packs.get(packId);
      return found ? clonePack(found) : undefined;
    },

    listPacks(): IStaticResourcePack[] {
      return Array.from(packs.values()).map(clonePack);
    },

    getResource(uriOrPackId: string, maybeItemId?: string): IStaticResourceItem | undefined {
      let packId: string;
      let itemId: string;
      if (maybeItemId !== undefined) {
        packId = uriOrPackId.trim();
        itemId = maybeItemId.trim();
      } else if (uriOrPackId.trim().startsWith('#resource=')) {
        const parsed = parseStaticResourceRef(uriOrPackId);
        packId = parsed.packId;
        itemId = parsed.itemId;
      } else if (uriOrPackId.includes('/')) {
        const [p, i] = uriOrPackId.split('/');
        packId = p.trim();
        itemId = i.trim();
      } else {
        return undefined;
      }

      const pack = packs.get(packId);
      const item = pack?.items.find((entry) => entry.id === itemId);
      return item ? cloneItem(item) : undefined;
    },

    searchResources(
      query?: string,
      searchOptions?: IStaticResourceSearchOptions
    ): IStaticResourceItem[] {
      const normalizedQuery = (query ?? '').trim().toLowerCase();
      const targetPackId = searchOptions?.packId?.trim();
      const limit =
        typeof searchOptions?.limit === 'number' && searchOptions.limit > 0
          ? Math.floor(searchOptions.limit)
          : Infinity;

      const results: IStaticResourceItem[] = [];
      for (const pack of packs.values()) {
        if (targetPackId && pack.id !== targetPackId) continue;
        for (const item of pack.items) {
          if (!normalizedQuery) {
            results.push(cloneItem(item));
          } else {
            const haystack = [
              item.id,
              item.packId,
              item.name,
              item.titleZh,
              ...item.keywords,
            ]
              .join(' ')
              .toLowerCase();
            if (haystack.includes(normalizedQuery)) {
              results.push(cloneItem(item));
            }
          }
          if (results.length >= limit) {
            return results;
          }
        }
      }
      return results;
    },

    resolveSvg(uri: string, overrides?: IStaticResourceResolveOptions): string {
      const parsed = parseStaticResourceRef(uri);
      const pack = packs.get(parsed.packId);
      const item = pack?.items.find((entry) => entry.id === parsed.itemId);
      if (!item) {
        throw new Error(
          `Static resource "${parsed.packId}/${parsed.itemId}" is not registered in catalog.`
        );
      }
      return applySvgOverrides(item.svg, item.defaultWidth, item.defaultHeight, {
        color: overrides?.color ?? parsed.color,
        size: overrides?.size ?? parsed.size,
      });
    },

    resolveDataUri(uri: string, overrides?: IStaticResourceResolveOptions): string {
      const svgMarkup = this.resolveSvg(uri, overrides);
      return `data:image/svg+xml;base64,${encodeUtf8BytesToBase64(svgMarkup)}`;
    },
  };
}

let sharedStaticResourceCatalog: IStaticResourceCatalog | null = null;

export function getSharedStaticResourceCatalog(): IStaticResourceCatalog {
  if (!sharedStaticResourceCatalog) {
    sharedStaticResourceCatalog = createStaticResourceCatalog();
  }
  return sharedStaticResourceCatalog;
}

export function resetSharedStaticResourceCatalog(): IStaticResourceCatalog {
  sharedStaticResourceCatalog = createStaticResourceCatalog();
  return sharedStaticResourceCatalog;
}

// ============================================================================
// Cross-Document Data Resource References (`resources` Parity)
// ============================================================================

export const RESOURCE_REF_FILE_KIND = {
  SHEET: 'sheet',
  DOC: 'doc',
  SLIDE: 'slide',
  BASE: 'base',
  BOARD: 'board',
  PDF: 'pdf',
} as const;

export type ResourceRefUnitType =
  (typeof RESOURCE_REF_FILE_KIND)[keyof typeof RESOURCE_REF_FILE_KIND];

export type ResourceRefErrorCode =
  | 'INVALID_FORMAT'
  | 'EMPTY_UNIT_ID'
  | 'INVALID_UNIT_TYPE'
  | 'INVALID_PART'
  | 'MALFORMED_ENCODING';

export class ResourceRefError extends Error {
  readonly code: ResourceRefErrorCode;

  constructor(code: ResourceRefErrorCode, message: string) {
    super(message);
    this.name = 'ResourceRefError';
    this.code = code;
  }
}

export interface IResourceRefRangePart {
  kind: 'range';
  sheetId?: string;
  sheetName?: string;
  range: string;
  ref?: string;
}

export interface IResourceRefTablePart {
  kind: 'table';
  tableId: string;
  viewId?: string;
  fieldIds?: string[];
}

export type ResourceRefPart = IResourceRefRangePart | IResourceRefTablePart;

export interface ResourceRefFile {
  unitId: string;
  type: ResourceRefUnitType;
}

export interface IResourceRef {
  unitId: string;
  type: ResourceRefUnitType;
  part?: ResourceRefPart;
}

export type ResourceRefInput =
  | string
  | IResourceRef
  | {
      unitId?: string;
      unit?:
        | string
        | {
            unitId?: string;
            selector?: string;
            type?: ResourceRefUnitType | string;
          };
      type?: ResourceRefUnitType | string;
      part?: ResourceRefPart;
    };

function normalizeDataResourceUnitType(raw: unknown): ResourceRefUnitType {
  const s = String(raw ?? '').trim().toLowerCase();
  if (s === 'sheet' || s === 'sheets' || s === 'excel') return RESOURCE_REF_FILE_KIND.SHEET;
  if (s === 'doc' || s === 'docs' || s === 'word') return RESOURCE_REF_FILE_KIND.DOC;
  if (s === 'slide' || s === 'slides') return RESOURCE_REF_FILE_KIND.SLIDE;
  if (s === 'base' || s === 'bases') return RESOURCE_REF_FILE_KIND.BASE;
  if (s === 'board' || s === 'boards') return RESOURCE_REF_FILE_KIND.BOARD;
  if (s === 'pdf' || s === 'pdfs') return RESOURCE_REF_FILE_KIND.PDF;
  throw new ResourceRefError(
    'INVALID_UNIT_TYPE',
    `Unsupported resource reference unit type "${String(raw)}".`
  );
}

export function isResourceRefRangePart(part: unknown): part is IResourceRefRangePart {
  return Boolean(
    part &&
      typeof part === 'object' &&
      (part as IResourceRefRangePart).kind === 'range' &&
      typeof (part as IResourceRefRangePart).range === 'string' &&
      (part as IResourceRefRangePart).range.trim().length > 0
  );
}

export function isResourceRefTablePart(part: unknown): part is IResourceRefTablePart {
  return Boolean(
    part &&
      typeof part === 'object' &&
      (part as IResourceRefTablePart).kind === 'table' &&
      typeof (part as IResourceRefTablePart).tableId === 'string' &&
      (part as IResourceRefTablePart).tableId.trim().length > 0
  );
}

function normalizePart(part: ResourceRefPart | undefined): ResourceRefPart | undefined {
  if (!part) return undefined;
  if (isResourceRefRangePart(part)) {
    const cleanRange = part.range.trim();
    const sheetName = part.sheetName?.trim() || undefined;
    const sheetId = part.sheetId?.trim() || undefined;
    const computedRef =
      part.ref?.trim() ||
      (sheetName
        ? /[\s!]/.test(sheetName)
          ? `'${sheetName.replace(/'/g, "''")}'!${cleanRange}`
          : `${sheetName}!${cleanRange}`
        : cleanRange);
    return {
      kind: 'range',
      ...(sheetId ? { sheetId } : {}),
      ...(sheetName ? { sheetName } : {}),
      range: cleanRange,
      ref: computedRef,
    };
  }
  if (isResourceRefTablePart(part)) {
    return {
      kind: 'table',
      tableId: part.tableId.trim(),
      ...(part.viewId?.trim() ? { viewId: part.viewId.trim() } : {}),
      ...(Array.isArray(part.fieldIds) && part.fieldIds.length > 0
        ? { fieldIds: part.fieldIds.map((f) => String(f).trim()).filter(Boolean) }
        : {}),
    };
  }
  throw new ResourceRefError(
    'INVALID_PART',
    `Invalid resource reference part "${JSON.stringify(part)}".`
  );
}

/**
 * Parses `#resource=<type>/<encodedUnitId>[?part=...]` OR `#unit=<encodedUnitId>&type=<type>[&...]`
 * cross-document data resource references into a normalized `IResourceRef`.
 */
export function parseResourceRef(raw: string): IResourceRef {
  if (typeof raw !== 'string') {
    throw new ResourceRefError(
      'INVALID_FORMAT',
      `Resource reference must be a string, received "${typeof raw}".`
    );
  }
  const trimmed = raw.trim();
  if (!trimmed.startsWith('#') || trimmed.length <= 1) {
    throw new ResourceRefError(
      'INVALID_FORMAT',
      `Invalid resource reference "${raw}": must start with "#resource=" or "#unit=".`
    );
  }

  const decodeSeg = (v: string, label: string): string => {
    try {
      return decodeURIComponent(v);
    } catch {
      throw new ResourceRefError(
        'MALFORMED_ENCODING',
        `Malformed URI encoding for "${label}" in resource reference "${raw}".`
      );
    }
  };

  if (trimmed.startsWith('#resource=')) {
    const body = trimmed.slice('#resource='.length);
    if (!body || body.includes('#')) {
      throw new ResourceRefError(
        'INVALID_FORMAT',
        `Invalid resource reference "${raw}".`
      );
    }
    const qIdx = body.indexOf('?');
    const head = qIdx >= 0 ? body.slice(0, qIdx) : body;
    const queryStr = qIdx >= 0 ? body.slice(qIdx + 1) : '';

    let unitId = '';
    let unitType: ResourceRefUnitType;

    if (head.includes('/')) {
      const slashIdx = head.indexOf('/');
      const rawType = decodeSeg(head.slice(0, slashIdx), 'type');
      const rawUnitId = decodeSeg(head.slice(slashIdx + 1), 'unitId');
      unitType = normalizeDataResourceUnitType(rawType);
      unitId = rawUnitId.trim();
    } else {
      throw new ResourceRefError(
        'INVALID_FORMAT',
        `Invalid "#resource=" path in "${raw}"; expected "#resource=<type>/<unitId>".`
      );
    }

    if (!unitId) {
      throw new ResourceRefError(
        'EMPTY_UNIT_ID',
        `Resource reference "${raw}" has an empty unitId.`
      );
    }

    const params: Record<string, string> = {};
    if (queryStr) {
      for (const seg of queryStr.split('&')) {
        if (!seg) continue;
        const eq = seg.indexOf('=');
        if (eq <= 0) {
          throw new ResourceRefError(
            'INVALID_FORMAT',
            `Malformed query segment "${seg}" in "${raw}".`
          );
        }
        const k = decodeSeg(seg.slice(0, eq), 'key');
        const v = decodeSeg(seg.slice(eq + 1), k);
        params[k] = v;
      }
    }

    const part = extractResourcePartFromParams(params, raw);
    return {
      unitId,
      type: unitType,
      ...(part ? { part } : {}),
    };
  }

  // `#unit=<encodedUnitId>&type=<type>[&...]`
  const body = trimmed.slice(1);
  if (body.includes('#')) {
    throw new ResourceRefError(
      'INVALID_FORMAT',
      `Unexpected extra "#" fragment in resource reference "${raw}".`
    );
  }
  const params: Record<string, string> = {};
  for (const seg of body.split('&')) {
    if (!seg) {
      throw new ResourceRefError('INVALID_FORMAT', `Empty segment in "${raw}".`);
    }
    const eq = seg.indexOf('=');
    if (eq <= 0) {
      throw new ResourceRefError('INVALID_FORMAT', `Malformed segment "${seg}" in "${raw}".`);
    }
    const k = decodeSeg(seg.slice(0, eq), 'key');
    const v = decodeSeg(seg.slice(eq + 1), k);
    if (k in params) {
      throw new ResourceRefError('INVALID_FORMAT', `Duplicate parameter "${k}" in "${raw}".`);
    }
    params[k] = v;
  }

  const unitId = (params.unit ?? params.unitId ?? '').trim();
  if (!unitId) {
    throw new ResourceRefError('EMPTY_UNIT_ID', `Missing "unit" in resource reference "${raw}".`);
  }
  if (!params.type) {
    throw new ResourceRefError('INVALID_UNIT_TYPE', `Missing "type" in resource reference "${raw}".`);
  }
  const unitType = normalizeDataResourceUnitType(params.type);
  const part = extractResourcePartFromParams(params, raw);
  return {
    unitId,
    type: unitType,
    ...(part ? { part } : {}),
  };
}

function extractResourcePartFromParams(
  params: Record<string, string>,
  rawRef: string
): ResourceRefPart | undefined {
  const partKind = params.part;
  if (partKind === 'range' || (!partKind && params.range)) {
    if (!params.range || !params.range.trim()) {
      throw new ResourceRefError(
        'INVALID_PART',
        `Range resource reference "${rawRef}" requires a non-empty "range" parameter.`
      );
    }
    return normalizePart({
      kind: 'range',
      sheetId: params.sheetId,
      sheetName: params.sheetName,
      range: params.range,
      ref: params.ref,
    });
  }
  if (partKind === 'table' || (!partKind && params.tableId)) {
    if (!params.tableId || !params.tableId.trim()) {
      throw new ResourceRefError(
        'INVALID_PART',
        `Table resource reference "${rawRef}" requires a non-empty "tableId" parameter.`
      );
    }
    return normalizePart({
      kind: 'table',
      tableId: params.tableId,
      viewId: params.viewId,
      fieldIds: params.fieldIds ? params.fieldIds.split(',').filter(Boolean) : undefined,
    });
  }
  if (partKind) {
    throw new ResourceRefError(
      'INVALID_PART',
      `Unsupported resource part kind "${partKind}" in "${rawRef}".`
    );
  }
  return undefined;
}

export function normalizeResourceRefInput(input: ResourceRefInput): IResourceRef {
  if (typeof input === 'string') {
    return parseResourceRef(input);
  }
  if (!input || typeof input !== 'object') {
    throw new ResourceRefError('INVALID_FORMAT', 'Resource reference input must be a string or object.');
  }
  const anyIn = input as Record<string, unknown>;
  let rawUnitId = typeof anyIn.unitId === 'string' ? anyIn.unitId : '';
  let rawType = anyIn.type;

  if (typeof anyIn.unit === 'string') {
    rawUnitId = rawUnitId || anyIn.unit;
  } else if (anyIn.unit && typeof anyIn.unit === 'object') {
    const uObj = anyIn.unit as Record<string, unknown>;
    rawUnitId =
      rawUnitId ||
      (typeof uObj.unitId === 'string' ? uObj.unitId : '') ||
      (typeof uObj.selector === 'string' ? uObj.selector : '');
    rawType = rawType ?? uObj.type;
  }

  const cleanUnitId = rawUnitId.trim();
  if (!cleanUnitId) {
    throw new ResourceRefError('EMPTY_UNIT_ID', 'Resource reference requires a non-empty unitId.');
  }
  const type = normalizeDataResourceUnitType(rawType);
  const part = normalizePart(anyIn.part as ResourceRefPart | undefined);
  return {
    unitId: cleanUnitId,
    type,
    ...(part ? { part } : {}),
  };
}

/**
 * Formats a normalized `#resource=<type>/<encodedUnitId>[?part=...]` cross-document resource reference.
 */
export function formatResourceRef(input: ResourceRefInput): string {
  const normalized = normalizeResourceRefInput(input);
  const base = `#resource=${normalized.type}/${encodeURIComponent(normalized.unitId)}`;
  if (!normalized.part) {
    return base;
  }
  const query: Array<[string, string]> = [];
  if (isResourceRefRangePart(normalized.part)) {
    query.push(['part', 'range']);
    if (normalized.part.sheetId) query.push(['sheetId', normalized.part.sheetId]);
    if (normalized.part.sheetName) query.push(['sheetName', normalized.part.sheetName]);
    query.push(['range', normalized.part.range]);
    if (normalized.part.ref) query.push(['ref', normalized.part.ref]);
  } else if (isResourceRefTablePart(normalized.part)) {
    query.push(['part', 'table']);
    query.push(['tableId', normalized.part.tableId]);
    if (normalized.part.viewId) query.push(['viewId', normalized.part.viewId]);
    if (normalized.part.fieldIds?.length) {
      query.push(['fieldIds', normalized.part.fieldIds.join(',')]);
    }
  }
  return `${base}?${query
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
    .join('&')}`;
}

export function getResourceRefUnitKey(input: ResourceRefInput): string {
  const normalized = normalizeResourceRefInput(input);
  return `${normalized.type}:${normalized.unitId}`;
}

// ============================================================================
// Referenced Chart Data Source & Embed Unit Viewer Helpers
// ============================================================================

export const RESOURCE_REF_CHART_DATA_SOURCE_KIND = 'resource-ref' as const;

export const ChartDataSourceRuntimeStatus = {
  IDLE: 'idle',
  LOADING: 'loading',
  READY: 'ready',
  ERROR: 'error',
  UNAVAILABLE: 'unavailable',
} as const;

export type ChartDataSourceRuntimeStatusValue =
  (typeof ChartDataSourceRuntimeStatus)[keyof typeof ChartDataSourceRuntimeStatus];

export interface IResourceRefChartDataSourceInput {
  unit: {
    selector: string;
    type?: ResourceRefUnitType | string;
  };
  part: ResourceRefPart;
}

export interface IResourceRefChartDataSourceReference {
  kind: typeof RESOURCE_REF_CHART_DATA_SOURCE_KIND;
  ref: string;
  unitKey: string;
  parsed: IResourceRef;
}

export const ResourceRefChartDataSourceAdapter = {
  toReference(input: IResourceRefChartDataSourceInput): IResourceRefChartDataSourceReference {
    const normalized = normalizeResourceRefInput({
      unit: {
        selector: input.unit.selector,
        type: input.unit.type ?? RESOURCE_REF_FILE_KIND.SHEET,
      },
      part: input.part,
    });
    const ref = formatResourceRef(normalized);
    return {
      kind: RESOURCE_REF_CHART_DATA_SOURCE_KIND,
      ref,
      unitKey: getResourceRefUnitKey(normalized),
      parsed: normalized,
    };
  },

  fromReference(
    refOrObj: string | IResourceRefChartDataSourceReference
  ): IResourceRefChartDataSourceInput {
    const parsed =
      typeof refOrObj === 'string' ? parseResourceRef(refOrObj) : refOrObj.parsed;
    if (!parsed.part) {
      throw new ResourceRefError(
        'INVALID_PART',
        'Chart data source reference requires a range or table part.'
      );
    }
    return {
      unit: { selector: parsed.unitId, type: parsed.type },
      part: parsed.part,
    };
  },
};

export function isReferencedChartDataSource(
  value: unknown
): value is IResourceRefChartDataSourceReference {
  return Boolean(
    value &&
      typeof value === 'object' &&
      (value as IResourceRefChartDataSourceReference).kind === RESOURCE_REF_CHART_DATA_SOURCE_KIND &&
      typeof (value as IResourceRefChartDataSourceReference).ref === 'string'
  );
}

export class ChartDataSourceRuntimeService {
  private readonly _sources = new Map<
    string,
    {
      reference: IResourceRefChartDataSourceReference;
      status: ChartDataSourceRuntimeStatusValue;
      values?: unknown[][];
    }
  >();

  registerSource(
    input: IResourceRefChartDataSourceInput | IResourceRefChartDataSourceReference,
    values?: unknown[][]
  ): IResourceRefChartDataSourceReference {
    const reference = isReferencedChartDataSource(input)
      ? input
      : ResourceRefChartDataSourceAdapter.toReference(input);
    this._sources.set(reference.ref, {
      reference,
      status: ChartDataSourceRuntimeStatus.READY,
      values,
    });
    return reference;
  }

  getSourceState(ref: string): {
    status: ChartDataSourceRuntimeStatusValue;
    reference?: IResourceRefChartDataSourceReference;
    values?: unknown[][];
  } {
    const entry = this._sources.get(ref);
    if (!entry) {
      return { status: ChartDataSourceRuntimeStatus.UNAVAILABLE };
    }
    return {
      status: entry.status,
      reference: entry.reference,
      values: entry.values,
    };
  }
}

export const IStaticResourceCatalogService = createIdentifier<IStaticResourceCatalog>(
  'yudao.runtime.static-resource-catalog'
);

export const IChartDataSourceRuntimeService = createIdentifier<ChartDataSourceRuntimeService>(
  'yudao.runtime.chart-datasource-service'
);

export class UniverResourcesPlugin extends Plugin {
  static override pluginName = 'UNIVER_RESOURCES_PLUGIN';
  static override type = UniverInstanceType.UNIVER_UNKNOWN;

  private readonly _catalog: IStaticResourceCatalog;

  constructor(
    config: IStaticResourceCatalogOptions = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
    this._catalog = createStaticResourceCatalog(config);
  }

  override onStarting(): void {
    if (!this._injector.has(IStaticResourceCatalogService)) {
      this._injector.add([IStaticResourceCatalogService, { useValue: this._catalog }]);
    }
  }

  getCatalog(): IStaticResourceCatalog {
    return this._catalog;
  }
}

export class UniverChartEmbedPlugin extends Plugin {
  static override pluginName = 'UNIVER_CHART_EMBED_PLUGIN';
  static override type = UniverInstanceType.UNIVER_UNKNOWN;

  private readonly _runtimeService = new ChartDataSourceRuntimeService();

  constructor(
    _config: Record<string, unknown> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    if (!this._injector.has(IChartDataSourceRuntimeService)) {
      this._injector.add([IChartDataSourceRuntimeService, { useValue: this._runtimeService }]);
    }
  }

  getRuntimeService(): ChartDataSourceRuntimeService {
    return this._runtimeService;
  }
}

export const ReferencedUnitSelectionKind = {
  RANGE: 'range',
  TABLE: 'table',
  UNIT: 'unit',
} as const;

export const ReferencedUnitViewerStatus = {
  IDLE: 'idle',
  LOADING: 'loading',
  READY: 'ready',
  ERROR: 'error',
} as const;

export interface IReferencedDataSelectorProps {
  value: IResourceRef | null;
  onChange: (value: IResourceRef | null) => void;
  className?: string;
  mobile?: boolean;
}

export interface IReferencedUnitViewerProps {
  resourceRef: string | IResourceRef;
  className?: string;
  onSelect?: (selection: IResourceRef) => void;
}

export function ReferencedUnitViewer(props: IReferencedUnitViewerProps) {
  const resolved = normalizeResourceRefInput(props.resourceRef);
  return {
    componentName: 'ReferencedUnitViewer',
    unitKey: getResourceRefUnitKey(resolved),
    resourceRef: formatResourceRef(resolved),
    parsed: resolved,
    className: props.className,
    selectPart(part: ResourceRefPart) {
      const next: IResourceRef = { ...resolved, part: normalizePart(part) };
      props.onSelect?.(next);
      return next;
    },
  };
}

export function ReferencedDataSelector(props: IReferencedDataSelectorProps) {
  return {
    componentName: 'ReferencedDataSelector',
    value: props.value,
    formattedRef: props.value ? formatResourceRef(props.value) : null,
    className: props.className,
    mobile: Boolean(props.mobile),
    select(input: ResourceRefInput | null) {
      if (input === null) {
        props.onChange(null);
        return null;
      }
      const next = normalizeResourceRefInput(input);
      props.onChange(next);
      return next;
    },
  };
}
