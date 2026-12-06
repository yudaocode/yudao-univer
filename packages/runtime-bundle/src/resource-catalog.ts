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
