import {
  createIdentifier,
  Disposable,
  type IDisposable,
  Inject,
  Injector,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import { ComponentManager } from '@univerjs/ui';
import React, { useEffect, useMemo, useState } from 'react';
import { flushSync } from 'react-dom';
import { createRoot, type Root } from 'react-dom/client';
import { BehaviorSubject, map, type Observable } from 'rxjs';
import {
  formatStaticResourceRef,
  getSharedStaticResourceCatalog,
  type IResourceReference,
  type IStaticResourceCatalog,
  IStaticResourceCatalogService,
  type IStaticResourceItem,
  sanitizeResourceSvg,
} from './resource-catalog';

export const RESOURCES_UI_PLUGIN_CONFIG_KEY = 'resources-ui.config' as const;
export const RESOURCES_UI_PLUGIN_NAME = 'UNIVER_RESOURCES_UI_PLUGIN' as const;
export const configSymbol = Symbol(RESOURCES_UI_PLUGIN_CONFIG_KEY);

export interface IResourcePickerConfig {
  rowHeight: number;
  columnMinWidth: number;
  overscan: number;
  previewConcurrency: number;
}

export const DEFAULT_RESOURCE_PICKER_CONFIG: Readonly<IResourcePickerConfig> = Object.freeze({
  rowHeight: 112,
  columnMinWidth: 96,
  overscan: 3,
  previewConcurrency: 6,
});

export interface IUniverResourcesUIConfig {
  picker?: Partial<IResourcePickerConfig>;
  previewCacheMaxSize?: number;
  locale?: 'zh-CN' | 'en-US';
  catalog?: IStaticResourceCatalog;
}

export const defaultPluginConfig: IUniverResourcesUIConfig = {};

export const RESOURCE_REFERENCE_MIME_TYPE = 'application/x-univer-resource-reference' as const;
export const RESOURCE_PICKER_COMPONENT = 'resources-ui.picker' as const;

export type ResourcePickerLocale = 'zh-CN' | 'en-US';

const RESOURCE_PICKER_STRINGS: Readonly<
  Record<
    ResourcePickerLocale,
    {
      modalTitle: string;
      registryLabel: string;
      allRegistries: string;
      allGroups: string;
      allTags: string;
      searchPlaceholder: string;
      colorLabel: string;
      colorLockedHint: string;
      resetColor: string;
      emptyState: string;
      insertConfirm: string;
      cancelLabel: string;
      itemCountSuffix: string;
    }
  >
> = {
  'zh-CN': {
    modalTitle: '矢量图形与图标资源库',
    registryLabel: '资源库',
    allRegistries: '全部资源库',
    allGroups: '全部分组',
    allTags: '全部标签',
    searchPlaceholder: '搜索流程图、架构图、UI 矢量图标...',
    colorLabel: '主题着色',
    colorLockedHint: '当前资源为固定配色',
    resetColor: '默认色',
    emptyState: '未找到匹配的矢量资源',
    insertConfirm: '插入所选资源',
    cancelLabel: '取消',
    itemCountSuffix: '项矢量资源',
  },
  'en-US': {
    modalTitle: 'Vector Stencil & Icon Library',
    registryLabel: 'Registry',
    allRegistries: 'All Registries',
    allGroups: 'All Groups',
    allTags: 'All Tags',
    searchPlaceholder: 'Search flowchart, architecture, UI vector icons...',
    colorLabel: 'Tint Color',
    colorLockedHint: 'Fixed palette resource',
    resetColor: 'Default',
    emptyState: 'No matching vector resources found',
    insertConfirm: 'Insert Resource',
    cancelLabel: 'Cancel',
    itemCountSuffix: 'vector items',
  },
};

const PRESET_TINT_SWATCHES = [
  '#2563EB',
  '#059669',
  '#D97706',
  '#DC2626',
  '#7C3AED',
  '#0891B2',
  '#0F172A',
] as const;

function encodeSvgUtf8DataUri(svgMarkup: string): string {
  const bytes = new TextEncoder().encode(svgMarkup);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return `data:image/svg+xml;base64,${btoa(binary)}`;
}

function applyColorTintToSanitizedSvg(svgMarkup: string, color?: string, colorEditable = true): string {
  if (!colorEditable || !color || !color.trim()) {
    return svgMarkup;
  }
  const safeColor = color.trim().replace(/["<>]/g, '');
  if (!safeColor) {
    return svgMarkup;
  }
  let tinted = svgMarkup.replace(/currentColor/g, safeColor);
  tinted = tinted.replace(
    /\bstroke="(?!none\b|#ffffff\b|#fff\b|white\b)([^"]+)"/gi,
    `stroke="${safeColor}"`
  );
  if (!/<svg\b[^>]*?\bdata-resource-color=/.test(tinted)) {
    tinted = tinted.replace(/<svg\b/, `<svg data-resource-color="${safeColor}"`);
  }
  return tinted;
}

function createPreviewImageElement(source: string): HTMLImageElement {
  if (typeof Image === 'function') {
    const img = new Image();
    img.src = source;
    return img;
  }
  if (typeof document !== 'undefined' && typeof document.createElement === 'function') {
    const img = document.createElement('img');
    img.src = source;
    return img;
  }
  return { src: source } as unknown as HTMLImageElement;
}

function computePreviewCacheKey(reference: IResourceReference | string, explicitColor?: string): string {
  if (typeof reference === 'string') {
    return `${reference.trim()}::${(explicitColor ?? '').trim().toLowerCase()}`;
  }
  const baseKey =
    reference.uri?.trim() || `${reference.packId ?? 'default'}/${reference.itemId ?? 'unknown'}`;
  const colorToken = (explicitColor ?? reference.color ?? '').trim().toLowerCase();
  return `${baseKey}::${colorToken}`;
}

// ============================================================================
// `ResourcePreviewCacheService` (`Univer 1.6.3 resources-ui`)
// ============================================================================

export interface IResourcePreviewCacheEntry {
  image: HTMLImageElement;
  source: string;
  svg?: string;
  dataUrl: string;
  color?: string;
}

export interface IResourcePreviewCacheService extends IDisposable {
  readonly size: number;
  get(reference: IResourceReference | string, color?: string): IResourcePreviewCacheEntry | undefined;
  set(
    reference: IResourceReference | string,
    source: string,
    image?: HTMLImageElement,
    svg?: string,
    color?: string
  ): IResourcePreviewCacheEntry;
  resolvePreview(
    item: IStaticResourceItem | IResourceReference,
    color?: string
  ): IResourcePreviewCacheEntry;
  clear(): void;
}

export const IResourcePreviewCacheService = createIdentifier<IResourcePreviewCacheService>(
  'resources-ui.resource-preview-cache.service'
);

export class ResourcePreviewCacheService implements IResourcePreviewCacheService {
  private readonly _maxSize: number;
  private readonly _entries = new Map<string, IResourcePreviewCacheEntry>();

  constructor(maxSize = 256) {
    this._maxSize = Number.isFinite(maxSize) && maxSize > 0 ? Math.max(1, Math.floor(maxSize)) : 256;
  }

  get size(): number {
    return this._entries.size;
  }

  get(
    reference: IResourceReference | string,
    color?: string
  ): IResourcePreviewCacheEntry | undefined {
    const key = computePreviewCacheKey(reference, color);
    const hit = this._entries.get(key);
    if (!hit) {
      return undefined;
    }
    // Promote entry to most-recently-used position
    this._entries.delete(key);
    this._entries.set(key, hit);
    return hit;
  }

  set(
    reference: IResourceReference | string,
    source: string,
    image?: HTMLImageElement,
    svg?: string,
    color?: string
  ): IResourcePreviewCacheEntry {
    const key = computePreviewCacheKey(reference, color);
    if (this._entries.has(key)) {
      this._entries.delete(key);
    }
    const resolvedColor =
      color ?? (typeof reference === 'object' && reference ? reference.color : undefined);
    const entry: IResourcePreviewCacheEntry = {
      image: image ?? createPreviewImageElement(source),
      source,
      dataUrl: source,
      ...(svg !== undefined ? { svg } : {}),
      ...(resolvedColor ? { color: resolvedColor } : {}),
    };
    this._entries.set(key, entry);

    while (this._entries.size > this._maxSize) {
      const oldestKey = this._entries.keys().next().value;
      if (oldestKey === undefined) break;
      this._entries.delete(oldestKey);
    }
    return entry;
  }

  resolvePreview(
    item: IStaticResourceItem | IResourceReference,
    color?: string
  ): IResourcePreviewCacheEntry {
    const isStaticItem = 'defaultWidth' in item;
    const packId = item.packId;
    const itemId = isStaticItem ? item.id : item.itemId;
    const colorEditable = item.colorEditable !== false;
    const effectiveColor = colorEditable ? (color ?? (!isStaticItem ? item.color : undefined)) : undefined;
    const refUri = formatStaticResourceRef({
      packId,
      itemId,
      ...(effectiveColor ? { color: effectiveColor } : {}),
    });

    const refObj: IResourceReference = {
      packId,
      itemId,
      uri: refUri,
      ...(effectiveColor ? { color: effectiveColor } : {}),
      colorEditable,
    };

    const cached = this.get(refObj, effectiveColor);
    if (cached) {
      return cached;
    }

    const rawSvg =
      item.svg ??
      getSharedStaticResourceCatalog().getResource(packId, itemId)?.svg ??
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"></svg>';
    const sanitized = sanitizeResourceSvg(rawSvg);
    const safeSvg = sanitized.ok
      ? sanitized.svg
      : '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"></svg>';
    const tintedSvg = applyColorTintToSanitizedSvg(safeSvg, effectiveColor, colorEditable);
    const dataUri = encodeSvgUtf8DataUri(tintedSvg);
    return this.set(refObj, dataUri, createPreviewImageElement(dataUri), tintedSvg, effectiveColor);
  }

  clear(): void {
    this._entries.clear();
  }

  dispose(): void {
    this.clear();
  }
}

// ============================================================================
// `ResourcePickerService` (`Univer 1.6.3 resources-ui`)
// ============================================================================

export interface IResourcePickerDragEndEvent {
  reference: IResourceReference;
  clientX: number;
  clientY: number;
  cancelled: boolean;
}

export interface IResourcePickerOpenOptions {
  supportedPayloadTypes?: ReadonlySet<string> | readonly string[];
  initialQuery?: string;
  initialRegistryId?: string;
  initialGroupId?: string;
  initialTag?: string;
  initialColor?: string;
  locale?: ResourcePickerLocale;
  onSelect?: (reference: IResourceReference) => void;
  onCancel?: () => void;
  onDragEnd?: (event: IResourcePickerDragEndEvent) => void;
}

export interface IResourcePickerSession extends IDisposable {
  readonly id: string;
  readonly supportedPayloadTypes: ReadonlySet<string>;
  readonly query: string;
  readonly registryId: string;
  readonly groupId: string;
  readonly tag: string;
  readonly color: string;
  readonly locale: ResourcePickerLocale;
  readonly selectedReference: IResourceReference | null;
  onSelect(reference: IResourceReference): void;
  onCancel(): void;
  onDragEnd(event: IResourcePickerDragEndEvent): void;
  setQuery(query: string): void;
  setRegistry(registryId: string): void;
  setGroup(groupId: string): void;
  setTag(tag: string): void;
  setColor(color: string): void;
  select(reference: IResourceReference, closeOnSelect?: boolean): void;
  close(): void;
}

export interface IResourcePickerService extends IDisposable {
  readonly activeSession$: Observable<IResourcePickerSession | null>;
  readonly isOpen$: Observable<boolean>;
  getActiveSession(): IResourcePickerSession | null;
  open(options?: IResourcePickerOpenOptions): IResourcePickerSession;
  setQuery(query: string): void;
  setRegistry(registryId: string): void;
  setGroup(groupId: string): void;
  setTag(tag: string): void;
  setColor(color: string): void;
  select(reference: IResourceReference, closeOnSelect?: boolean): void;
  close(): void;
}

export const IResourcePickerService = createIdentifier<IResourcePickerService>(
  'resources-ui.resource-picker.service'
);

function normalizePayloadTypeSet(
  input?: ReadonlySet<string> | readonly string[]
): ReadonlySet<string> {
  if (!input) {
    return new Set(['image/svg+xml', RESOURCE_REFERENCE_MIME_TYPE]);
  }
  if (input instanceof Set) {
    return new Set(input);
  }
  return new Set(Array.from(input));
}

export class ResourcePickerService extends Disposable implements IResourcePickerService {
  private readonly _activeSession$ = new BehaviorSubject<IResourcePickerSession | null>(null);
  private _sessionSequence = 0;

  readonly activeSession$: Observable<IResourcePickerSession | null> =
    this._activeSession$.asObservable();
  readonly isOpen$: Observable<boolean> = this._activeSession$.pipe(map((s) => s !== null));

  getActiveSession(): IResourcePickerSession | null {
    return this._activeSession$.getValue();
  }

  private _updateActiveSessionField(patch: Partial<{
    query: string;
    registryId: string;
    groupId: string;
    tag: string;
    color: string;
    selectedReference: IResourceReference | null;
  }>): void {
    const cur = this._activeSession$.getValue();
    if (!cur) return;
    const updated: IResourcePickerSession = {
      ...cur,
      ...patch,
    };
    this._activeSession$.next(updated);
  }

  open(options: IResourcePickerOpenOptions = {}): IResourcePickerSession {
    this._sessionSequence += 1;
    const sessionId = `resource-picker-session-${this._sessionSequence}`;
    const supportedPayloadTypes = normalizePayloadTypeSet(options.supportedPayloadTypes);

    const closeSession = () => {
      const current = this._activeSession$.getValue();
      if (current && current.id === sessionId) {
        this._activeSession$.next(null);
      }
    };

    const session: IResourcePickerSession = {
      id: sessionId,
      supportedPayloadTypes,
      query: options.initialQuery ?? '',
      registryId: options.initialRegistryId ?? 'all',
      groupId: options.initialGroupId ?? 'all',
      tag: options.initialTag ?? 'all',
      color: options.initialColor ?? '',
      locale: options.locale ?? 'zh-CN',
      selectedReference: null,
      onSelect: (reference: IResourceReference) => {
        options.onSelect?.(reference);
      },
      onCancel: () => {
        options.onCancel?.();
      },
      onDragEnd: (event: IResourcePickerDragEndEvent) => {
        options.onDragEnd?.(event);
      },
      setQuery: (query: string) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ query });
        }
      },
      setRegistry: (registryId: string) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ registryId, groupId: 'all', tag: 'all' });
        }
      },
      setGroup: (groupId: string) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ groupId, tag: 'all' });
        }
      },
      setTag: (tag: string) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ tag });
        }
      },
      setColor: (color: string) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ color });
        }
      },
      select: (reference: IResourceReference, closeOnSelect = true) => {
        if (this._activeSession$.getValue()?.id === sessionId) {
          this._updateActiveSessionField({ selectedReference: reference });
          options.onSelect?.(reference);
          if (closeOnSelect) {
            closeSession();
          }
        }
      },
      close: closeSession,
      dispose: closeSession,
    };

    this._activeSession$.next(session);
    return session;
  }

  setQuery(query: string): void {
    this._updateActiveSessionField({ query });
  }

  setRegistry(registryId: string): void {
    this._updateActiveSessionField({ registryId, groupId: 'all', tag: 'all' });
  }

  setGroup(groupId: string): void {
    this._updateActiveSessionField({ groupId, tag: 'all' });
  }

  setTag(tag: string): void {
    this._updateActiveSessionField({ tag });
  }

  setColor(color: string): void {
    this._updateActiveSessionField({ color });
  }

  select(reference: IResourceReference, closeOnSelect = true): void {
    const cur = this._activeSession$.getValue();
    if (!cur) return;
    cur.select(reference, closeOnSelect);
  }

  close(): void {
    this._activeSession$.next(null);
  }

  override dispose(): void {
    this._activeSession$.next(null);
    this._activeSession$.complete();
    super.dispose();
  }
}

let sharedPreviewCacheService: ResourcePreviewCacheService | null = null;
let sharedPickerService: ResourcePickerService | null = null;

export function getSharedResourcePreviewCacheService(): ResourcePreviewCacheService {
  if (!sharedPreviewCacheService) {
    sharedPreviewCacheService = new ResourcePreviewCacheService();
  }
  return sharedPreviewCacheService;
}

export function getSharedResourcePickerService(): ResourcePickerService {
  if (!sharedPickerService) {
    sharedPickerService = new ResourcePickerService();
  }
  return sharedPickerService;
}

// ============================================================================
// Crisp Inline `<svg>` UI Icons (Zero Raw Emojis)
// ============================================================================

const SearchVectorIcon: React.FC = () => (
  <svg
    width="15"
    height="15"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="2"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <circle cx="11" cy="11" r="7" />
    <line x1="20" y1="20" x2="16.2" y2="16.2" />
  </svg>
);

const ShapesHeaderVectorIcon: React.FC = () => (
  <svg
    width="18"
    height="18"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.9"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <polygon points="12 2 19 9 12 16 5 9 12 2" />
    <rect x="3" y="14" width="7" height="7" rx="1.5" />
    <circle cx="17.5" cy="17.5" r="3.5" />
  </svg>
);

const PaletteVectorIcon: React.FC = () => (
  <svg
    width="14"
    height="14"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="2"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <circle cx="12" cy="12" r="9" />
    <circle cx="8.5" cy="10.5" r="1.2" fill="currentColor" />
    <circle cx="12" cy="7.5" r="1.2" fill="currentColor" />
    <circle cx="15.5" cy="10.5" r="1.2" fill="currentColor" />
  </svg>
);

const CloseVectorIcon: React.FC = () => (
  <svg
    width="16"
    height="16"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="2"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <line x1="18" y1="6" x2="6" y2="18" />
    <line x1="6" y1="6" x2="18" y2="18" />
  </svg>
);

const CheckVectorIcon: React.FC = () => (
  <svg
    width="14"
    height="14"
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="2.2"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    <polyline points="20 6 9 17 4 12" />
  </svg>
);

// ============================================================================
// Build `IResourceReference` Helper
// ============================================================================

export function buildResourceReferenceFromItem(
  item: IStaticResourceItem,
  previewCache: IResourcePreviewCacheService,
  color?: string
): IResourceReference {
  const editable = item.colorEditable !== false;
  const activeColor = editable && color && color.trim() ? color.trim() : undefined;
  const preview = previewCache.resolvePreview(item, activeColor);
  const uri = formatStaticResourceRef({
    packId: item.packId,
    itemId: item.id,
    ...(activeColor ? { color: activeColor } : {}),
  });
  return {
    ...(item.registryId ? { registryId: item.registryId } : {}),
    packId: item.packId,
    itemId: item.id,
    uri,
    payloadType: 'image/svg+xml',
    name: item.name,
    titleZh: item.titleZh,
    ...(activeColor ? { color: activeColor } : {}),
    width: item.defaultWidth,
    height: item.defaultHeight,
    colorEditable: editable,
    tags: item.tags ? [...item.tags] : [...item.keywords],
    svg: preview.svg,
    dataUri: preview.source,
  };
}

// ============================================================================
// Interactive `ResourcePicker` Component (`Univer 1.6.3 resources-ui`)
// ============================================================================

export interface IResourcePickerProps {
  open?: boolean;
  locale?: ResourcePickerLocale;
  catalog?: IStaticResourceCatalog;
  pickerService?: IResourcePickerService;
  previewCache?: IResourcePreviewCacheService;
  config?: Partial<IResourcePickerConfig>;
  initialRegistryId?: string;
  initialGroupId?: string;
  initialTag?: string;
  initialQuery?: string;
  initialColor?: string;
  initialSelectedUri?: string;
  onSelect?: (reference: IResourceReference) => void;
  onCancel?: () => void;
  onDragEnd?: (event: IResourcePickerDragEndEvent) => void;
  className?: string;
}

export function ResourcePicker(props: IResourcePickerProps): React.JSX.Element | null;
export function ResourcePicker(): React.JSX.Element | null;
export function ResourcePicker(rawProps?: IResourcePickerProps): React.JSX.Element | null {
  const props: IResourcePickerProps = rawProps ?? {};
  const catalog = props.catalog ?? getSharedStaticResourceCatalog();
  const previewCache = props.previewCache ?? getSharedResourcePreviewCacheService();
  const pickerConfig = useMemo<IResourcePickerConfig>(
    () => ({
      ...DEFAULT_RESOURCE_PICKER_CONFIG,
      ...(props.config ?? {}),
    }),
    [props.config]
  );

  const [serviceSession, setServiceSession] = useState<IResourcePickerSession | null>(() =>
    props.pickerService ? props.pickerService.getActiveSession() : null
  );

  useEffect(() => {
    if (!props.pickerService) {
      setServiceSession(null);
      return undefined;
    }
    setServiceSession(props.pickerService.getActiveSession());
    const sub = props.pickerService.activeSession$.subscribe((next) => {
      setServiceSession(next);
    });
    return () => sub.unsubscribe();
  }, [props.pickerService]);

  const isVisible =
    props.open !== undefined
      ? props.open
      : props.pickerService
        ? serviceSession !== null
        : true;

  const [locale, setLocale] = useState<ResourcePickerLocale>(
    props.locale ?? serviceSession?.locale ?? 'zh-CN'
  );
  const [registryId, setRegistryId] = useState<string>(
    props.initialRegistryId ?? serviceSession?.registryId ?? 'all'
  );
  const [groupId, setGroupId] = useState<string>(
    props.initialGroupId ?? serviceSession?.groupId ?? 'all'
  );
  const [activeTag, setActiveTag] = useState<string>(
    props.initialTag ?? serviceSession?.tag ?? 'all'
  );
  const [query, setQuery] = useState<string>(
    props.initialQuery ?? serviceSession?.query ?? ''
  );
  const [tintColor, setTintColor] = useState<string>(
    props.initialColor ?? serviceSession?.color ?? ''
  );
  const [selectedKey, setSelectedKey] = useState<string>(props.initialSelectedUri ?? '');

  useEffect(() => {
    if (props.locale) setLocale(props.locale);
  }, [props.locale]);

  useEffect(() => {
    if (props.initialRegistryId !== undefined) setRegistryId(props.initialRegistryId);
  }, [props.initialRegistryId]);

  useEffect(() => {
    if (props.initialGroupId !== undefined) setGroupId(props.initialGroupId);
  }, [props.initialGroupId]);

  useEffect(() => {
    if (props.initialTag !== undefined) setActiveTag(props.initialTag);
  }, [props.initialTag]);

  useEffect(() => {
    if (props.initialQuery !== undefined) setQuery(props.initialQuery);
  }, [props.initialQuery]);

  useEffect(() => {
    if (props.initialColor !== undefined) setTintColor(props.initialColor);
  }, [props.initialColor]);

  useEffect(() => {
    if (props.initialSelectedUri !== undefined) setSelectedKey(props.initialSelectedUri);
  }, [props.initialSelectedUri]);

  useEffect(() => {
    if (!serviceSession) return;
    setQuery(serviceSession.query);
    setRegistryId(serviceSession.registryId);
    setGroupId(serviceSession.groupId);
    setActiveTag(serviceSession.tag);
    setTintColor(serviceSession.color);
    setLocale(props.locale ?? serviceSession.locale);
  }, [serviceSession, props.locale]);

  const allPacks = useMemo(() => catalog.listPacks(), [catalog]);

  const registries = useMemo(() => {
    const ids = new Set<string>();
    for (const pack of allPacks) {
      ids.add(pack.registryId ?? 'builtin-stencils');
      for (const it of pack.items) {
        if (it.registryId) ids.add(it.registryId);
      }
    }
    return Array.from(ids);
  }, [allPacks]);

  const visiblePacks = useMemo(
    () =>
      allPacks.filter((p) => {
        if (registryId === 'all') return true;
        const pReg = p.registryId ?? 'builtin-stencils';
        return pReg === registryId || p.items.some((it) => it.registryId === registryId);
      }),
    [allPacks, registryId]
  );

  const availableTags = useMemo(() => {
    const tagSet = new Set<string>();
    for (const pack of visiblePacks) {
      if (groupId !== 'all' && pack.id !== groupId) continue;
      for (const it of pack.items) {
        const itemTags = it.tags && it.tags.length > 0 ? it.tags : it.keywords.slice(0, 3);
        for (const tg of itemTags) {
          if (tg && tg.trim()) tagSet.add(tg.trim());
        }
      }
    }
    return Array.from(tagSet).slice(0, 14);
  }, [visiblePacks, groupId]);

  const filteredItems = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list: IStaticResourceItem[] = [];
    for (const pack of visiblePacks) {
      if (groupId !== 'all' && pack.id !== groupId) continue;
      for (const item of pack.items) {
        if (registryId !== 'all') {
          const itemReg = item.registryId ?? pack.registryId ?? 'builtin-stencils';
          if (itemReg !== registryId) continue;
        }
        if (activeTag !== 'all') {
          const tags = item.tags && item.tags.length > 0 ? item.tags : item.keywords;
          if (!tags.some((t) => t.toLowerCase() === activeTag.toLowerCase())) {
            continue;
          }
        }
        if (q) {
          const haystack = [
            item.id,
            item.packId,
            item.name,
            item.titleZh,
            ...item.keywords,
            ...(item.tags ?? []),
          ]
            .join(' ')
            .toLowerCase();
          if (!haystack.includes(q)) continue;
        }
        list.push(item);
      }
    }
    return list;
  }, [visiblePacks, groupId, registryId, activeTag, query]);

  const activeItem = useMemo(() => {
    if (filteredItems.length === 0) return null;
    if (selectedKey) {
      const exact = filteredItems.find(
        (it) => it.uri === selectedKey || `${it.packId}/${it.id}` === selectedKey
      );
      if (exact) return exact;
    }
    return filteredItems[0];
  }, [filteredItems, selectedKey]);

  if (!isVisible) {
    return null;
  }

  const t = RESOURCE_PICKER_STRINGS[locale];

  const handleQueryChange = (nextQuery: string) => {
    setQuery(nextQuery);
    serviceSession?.setQuery(nextQuery);
  };

  const handleRegistryChange = (nextReg: string) => {
    setRegistryId(nextReg);
    setGroupId('all');
    setActiveTag('all');
    serviceSession?.setRegistry(nextReg);
  };

  const handleGroupChange = (nextGroup: string) => {
    setGroupId(nextGroup);
    setActiveTag('all');
    serviceSession?.setGroup(nextGroup);
  };

  const handleTagChange = (nextTag: string) => {
    setActiveTag(nextTag);
    serviceSession?.setTag(nextTag);
  };

  const handleColorChange = (nextColor: string) => {
    setTintColor(nextColor);
    serviceSession?.setColor(nextColor);
  };

  const commitItemSelection = (item: IStaticResourceItem) => {
    const reference = buildResourceReferenceFromItem(item, previewCache, tintColor);
    props.onSelect?.(reference);
    if (serviceSession) {
      serviceSession.select(reference, true);
    }
  };

  const handleCancel = () => {
    props.onCancel?.();
    if (serviceSession) {
      serviceSession.onCancel();
      serviceSession.close();
    }
  };

  return (
    <div
      data-testid="resource-picker-modal"
      data-univer-component={RESOURCE_PICKER_COMPONENT}
      data-locale={locale}
      className={props.className}
      role="dialog"
      aria-label={t.modalTitle}
      style={{
        display: 'flex',
        flexDirection: 'column',
        width: 760,
        maxWidth: '100%',
        maxHeight: 560,
        borderRadius: 12,
        border: '1px solid #cbd5e1',
        background: '#ffffff',
        boxShadow: '0 20px 45px rgba(15, 23, 42, 0.16)',
        color: '#0f172a',
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif',
        overflow: 'hidden',
      }}
    >
      {/* Header Bar */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          padding: '12px 16px',
          borderBottom: '1px solid #e2e8f0',
          background: '#f8fafc',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontWeight: 600, fontSize: 15 }}>
          <span style={{ color: '#2563eb', display: 'inline-flex', alignItems: 'center' }}>
            <ShapesHeaderVectorIcon />
          </span>
          <span>{t.modalTitle}</span>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <select
            data-testid="resource-picker-registry-select"
            aria-label={t.registryLabel}
            value={registryId}
            onChange={(e) => handleRegistryChange(e.target.value)}
            style={{
              fontSize: 12,
              padding: '4px 8px',
              borderRadius: 6,
              border: '1px solid #cbd5e1',
              background: '#ffffff',
              color: '#334155',
            }}
          >
            <option value="all">{t.allRegistries}</option>
            {registries.map((reg) => (
              <option key={reg} value={reg}>
                {reg}
              </option>
            ))}
          </select>

          <button
            type="button"
            data-testid="resource-picker-locale-toggle"
            onClick={() => setLocale((prev) => (prev === 'zh-CN' ? 'en-US' : 'zh-CN'))}
            style={{
              fontSize: 11,
              padding: '4px 8px',
              borderRadius: 6,
              border: '1px solid #cbd5e1',
              background: '#ffffff',
              color: '#475569',
              cursor: 'pointer',
            }}
          >
            {locale === 'zh-CN' ? 'EN' : '中文'}
          </button>

          <button
            type="button"
            data-testid="resource-picker-close"
            aria-label={t.cancelLabel}
            onClick={handleCancel}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              width: 28,
              height: 28,
              borderRadius: 6,
              border: 'none',
              background: 'transparent',
              color: '#64748b',
              cursor: 'pointer',
            }}
          >
            <CloseVectorIcon />
          </button>
        </div>
      </div>

      {/* Search & Live Color Tint Toolbar */}
      <div
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 12,
          padding: '10px 16px',
          borderBottom: '1px solid #e2e8f0',
        }}
      >
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 8,
            flex: '1 1 260px',
            padding: '6px 10px',
            borderRadius: 8,
            border: '1px solid #cbd5e1',
            background: '#f8fafc',
          }}
        >
          <span style={{ color: '#64748b', display: 'inline-flex' }}>
            <SearchVectorIcon />
          </span>
          <input
            type="search"
            data-testid="resource-picker-search"
            value={query}
            placeholder={t.searchPlaceholder}
            onChange={(e) => handleQueryChange(e.target.value)}
            style={{
              flex: 1,
              border: 'none',
              outline: 'none',
              background: 'transparent',
              fontSize: 13,
              color: '#0f172a',
            }}
          />
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
          <span
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 4,
              fontSize: 12,
              color: '#475569',
            }}
          >
            <PaletteVectorIcon />
            <span>{t.colorLabel}</span>
          </span>

          {PRESET_TINT_SWATCHES.map((swatch) => {
            const isActiveSwatch = tintColor.toLowerCase() === swatch.toLowerCase();
            return (
              <button
                key={swatch}
                type="button"
                data-testid="resource-picker-color-swatch"
                data-color={swatch}
                disabled={activeItem ? activeItem.colorEditable === false : false}
                onClick={() => handleColorChange(swatch)}
                style={{
                  width: 18,
                  height: 18,
                  borderRadius: 999,
                  border: isActiveSwatch ? '2px solid #0f172a' : '1px solid #cbd5e1',
                  background: swatch,
                  cursor:
                    activeItem && activeItem.colorEditable === false ? 'not-allowed' : 'pointer',
                  opacity: activeItem && activeItem.colorEditable === false ? 0.4 : 1,
                  padding: 0,
                }}
              />
            );
          })}

          <input
            type="color"
            data-testid="resource-picker-color"
            aria-label={t.colorLabel}
            disabled={activeItem ? activeItem.colorEditable === false : false}
            value={tintColor && /^#[0-9a-fA-F]{6}$/.test(tintColor) ? tintColor : '#2563eb'}
            onChange={(e) => handleColorChange(e.target.value)}
            style={{
              width: 24,
              height: 22,
              padding: 0,
              border: '1px solid #cbd5e1',
              borderRadius: 4,
              background: 'transparent',
              cursor: activeItem && activeItem.colorEditable === false ? 'not-allowed' : 'pointer',
            }}
          />

          {tintColor ? (
            <button
              type="button"
              data-testid="resource-picker-color-reset"
              onClick={() => handleColorChange('')}
              style={{
                fontSize: 11,
                padding: '2px 6px',
                borderRadius: 4,
                border: '1px solid #cbd5e1',
                background: '#ffffff',
                color: '#475569',
                cursor: 'pointer',
              }}
            >
              {t.resetColor}
            </button>
          ) : null}
        </div>
      </div>

      {/* Main Split Body: Group Sidebar + Tag Pills & Preview Grid */}
      <div style={{ display: 'flex', flex: 1, minHeight: 300, overflow: 'hidden' }}>
        {/* Left Group Sidebar */}
        <div
          data-testid="resource-picker-groups"
          style={{
            width: 176,
            borderRight: '1px solid #e2e8f0',
            background: '#f8fafc',
            padding: '10px 8px',
            overflowY: 'auto',
            display: 'flex',
            flexDirection: 'column',
            gap: 4,
          }}
        >
          <button
            type="button"
            data-testid="resource-picker-group-tab"
            data-group-id="all"
            onClick={() => handleGroupChange('all')}
            style={{
              textAlign: 'left',
              padding: '7px 10px',
              borderRadius: 6,
              border: 'none',
              fontSize: 12.5,
              fontWeight: groupId === 'all' ? 600 : 400,
              background: groupId === 'all' ? '#eff6ff' : 'transparent',
              color: groupId === 'all' ? '#1d4ed8' : '#334155',
              cursor: 'pointer',
            }}
          >
            {t.allGroups}
          </button>

          {visiblePacks.map((pack) => {
            const active = groupId === pack.id;
            const label =
              locale === 'zh-CN' ? (pack.titleZh ?? pack.title) : pack.title;
            return (
              <button
                key={pack.id}
                type="button"
                data-testid="resource-picker-group-tab"
                data-group-id={pack.id}
                onClick={() => handleGroupChange(pack.id)}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  textAlign: 'left',
                  padding: '7px 10px',
                  borderRadius: 6,
                  border: 'none',
                  fontSize: 12.5,
                  fontWeight: active ? 600 : 400,
                  background: active ? '#eff6ff' : 'transparent',
                  color: active ? '#1d4ed8' : '#334155',
                  cursor: 'pointer',
                }}
              >
                <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                  {label}
                </span>
                <span style={{ fontSize: 11, color: '#64748b' }}>{pack.items.length}</span>
              </button>
            );
          })}
        </div>

        {/* Right Tag Filter Pills + Vector Grid */}
        <div
          style={{
            flex: 1,
            display: 'flex',
            flexDirection: 'column',
            overflow: 'hidden',
          }}
        >
          {availableTags.length > 0 ? (
            <div
              data-testid="resource-picker-tags"
              style={{
                display: 'flex',
                flexWrap: 'wrap',
                gap: 6,
                padding: '8px 14px',
                borderBottom: '1px solid #f1f5f9',
              }}
            >
              <button
                type="button"
                data-testid="resource-picker-tag-pill"
                data-tag="all"
                onClick={() => handleTagChange('all')}
                style={{
                  fontSize: 11.5,
                  padding: '3px 9px',
                  borderRadius: 999,
                  border: activeTag === 'all' ? '1px solid #2563eb' : '1px solid #cbd5e1',
                  background: activeTag === 'all' ? '#eff6ff' : '#ffffff',
                  color: activeTag === 'all' ? '#1d4ed8' : '#475569',
                  cursor: 'pointer',
                }}
              >
                {t.allTags}
              </button>
              {availableTags.map((tg) => {
                const isSelectedTag = activeTag.toLowerCase() === tg.toLowerCase();
                return (
                  <button
                    key={tg}
                    type="button"
                    data-testid="resource-picker-tag-pill"
                    data-tag={tg}
                    onClick={() => handleTagChange(tg)}
                    style={{
                      fontSize: 11.5,
                      padding: '3px 9px',
                      borderRadius: 999,
                      border: isSelectedTag ? '1px solid #2563eb' : '1px solid #cbd5e1',
                      background: isSelectedTag ? '#eff6ff' : '#ffffff',
                      color: isSelectedTag ? '#1d4ed8' : '#475569',
                      cursor: 'pointer',
                    }}
                  >
                    {tg}
                  </button>
                );
              })}
            </div>
          ) : null}

          <div
            data-testid="resource-picker-grid"
            style={{
              flex: 1,
              overflowY: 'auto',
              padding: 14,
              display: 'grid',
              gridTemplateColumns: `repeat(auto-fill, minmax(${pickerConfig.columnMinWidth}px, 1fr))`,
              gridAutoRows: `${pickerConfig.rowHeight}px`,
              gap: 10,
            }}
          >
            {filteredItems.length === 0 ? (
              <div
                data-testid="resource-picker-empty"
                style={{
                  gridColumn: '1 / -1',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  height: 180,
                  color: '#64748b',
                  fontSize: 13,
                }}
              >
                {t.emptyState}
              </div>
            ) : (
              filteredItems.map((item) => {
                const isSelected = activeItem?.packId === item.packId && activeItem?.id === item.id;
                const reference = buildResourceReferenceFromItem(item, previewCache, tintColor);
                const displayLabel = locale === 'zh-CN' ? item.titleZh || item.name : item.name;

                return (
                  <div
                    key={`${item.packId}/${item.id}`}
                    data-testid="resource-picker-item"
                    data-resource-uri={reference.uri}
                    data-resource-pack={item.packId}
                    data-resource-id={item.id}
                    data-selected={isSelected ? 'true' : 'false'}
                    role="button"
                    tabIndex={0}
                    draggable
                    onClick={() => setSelectedKey(`${item.packId}/${item.id}`)}
                    onDoubleClick={() => commitItemSelection(item)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        e.preventDefault();
                        commitItemSelection(item);
                      }
                    }}
                    onDragStart={(e) => {
                      setSelectedKey(`${item.packId}/${item.id}`);
                      const serialized = JSON.stringify(reference);
                      e.dataTransfer?.setData(RESOURCE_REFERENCE_MIME_TYPE, serialized);
                      e.dataTransfer?.setData('text/plain', reference.uri);
                    }}
                    onDragEnd={(e) => {
                      const dropEffect = e.dataTransfer?.dropEffect;
                      const evt: IResourcePickerDragEndEvent = {
                        reference,
                        clientX: e.clientX ?? 0,
                        clientY: e.clientY ?? 0,
                        cancelled: dropEffect === 'none',
                      };
                      props.onDragEnd?.(evt);
                      serviceSession?.onDragEnd(evt);
                    }}
                    style={{
                      display: 'flex',
                      flexDirection: 'column',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      padding: '10px 8px',
                      borderRadius: 8,
                      border: isSelected ? '2px solid #2563eb' : '1px solid #e2e8f0',
                      background: isSelected ? '#eff6ff' : '#ffffff',
                      cursor: 'grab',
                      userSelect: 'none',
                    }}
                  >
                    <div
                      data-testid="resource-picker-item-preview"
                      style={{
                        width: 52,
                        height: 52,
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        overflow: 'hidden',
                      }}
                      dangerouslySetInnerHTML={{
                        __html: reference.svg ?? '',
                      }}
                    />
                    <span
                      style={{
                        width: '100%',
                        textAlign: 'center',
                        fontSize: 11.5,
                        color: isSelected ? '#1d4ed8' : '#334155',
                        fontWeight: isSelected ? 600 : 400,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {displayLabel}
                    </span>
                  </div>
                );
              })
            )}
          </div>
        </div>
      </div>

      {/* Footer Bar */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          padding: '10px 16px',
          borderTop: '1px solid #e2e8f0',
          background: '#f8fafc',
        }}
      >
        <div style={{ fontSize: 12, color: '#64748b' }}>
          <span>
            {filteredItems.length} {t.itemCountSuffix}
          </span>
          {activeItem && activeItem.colorEditable === false ? (
            <span style={{ marginLeft: 10, color: '#94a3b8' }}>({t.colorLockedHint})</span>
          ) : null}
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <button
            type="button"
            data-testid="resource-picker-cancel"
            onClick={handleCancel}
            style={{
              fontSize: 12.5,
              padding: '6px 14px',
              borderRadius: 6,
              border: '1px solid #cbd5e1',
              background: '#ffffff',
              color: '#334155',
              cursor: 'pointer',
            }}
          >
            {t.cancelLabel}
          </button>

          <button
            type="button"
            data-testid="resource-picker-confirm"
            disabled={!activeItem}
            onClick={() => {
              if (activeItem) {
                commitItemSelection(activeItem);
              }
            }}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 6,
              fontSize: 12.5,
              fontWeight: 600,
              padding: '6px 14px',
              borderRadius: 6,
              border: 'none',
              background: activeItem ? '#2563eb' : '#94a3b8',
              color: '#ffffff',
              cursor: activeItem ? 'pointer' : 'not-allowed',
            }}
          >
            <CheckVectorIcon />
            <span>{t.insertConfirm}</span>
          </button>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// Imperative DOM & Headless Helper: `mountResourcePickerModal(options)`
// ============================================================================

export interface IMountResourcePickerModalOptions extends Omit<IResourcePickerProps, 'open'> {
  container?: HTMLElement;
}

export interface IResourcePickerModalState {
  open: boolean;
  locale: ResourcePickerLocale;
  registryId: string;
  groupId: string;
  tag: string;
  query: string;
  color: string;
  selectedUri: string;
  filteredCount: number;
}

export interface IResourcePickerModalHandle {
  readonly promise: Promise<IResourceReference | null>;
  getState(): IResourcePickerModalState;
  getElement(): React.ReactElement;
  setLocale(locale: ResourcePickerLocale): void;
  setRegistry(registryId: string): void;
  setGroup(groupId: string): void;
  setTag(tag: string): void;
  setQuery(query: string): void;
  setColor(color: string): void;
  selectItem(uriOrPackAndId: string): void;
  confirm(): IResourceReference | null;
  cancel(): void;
  dispose(): void;
}

export function mountResourcePickerModal(
  options: IMountResourcePickerModalOptions = {}
): IResourcePickerModalHandle {
  const catalog = options.catalog ?? getSharedStaticResourceCatalog();
  const previewCache = options.previewCache ?? getSharedResourcePreviewCacheService();

  let open = true;
  let locale: ResourcePickerLocale = options.locale ?? 'zh-CN';
  let registryId = options.initialRegistryId ?? 'all';
  let groupId = options.initialGroupId ?? 'all';
  let tag = options.initialTag ?? 'all';
  let query = options.initialQuery ?? '';
  let color = options.initialColor ?? '';
  let selectedUri = options.initialSelectedUri ?? '';
  let disposed = false;

  let resolvePromise!: (val: IResourceReference | null) => void;
  const promise = new Promise<IResourceReference | null>((resolve) => {
    resolvePromise = resolve;
  });

  let hostNode: HTMLElement | null = null;
  let reactRoot: Root | null = null;

  if (
    typeof document !== 'undefined' &&
    (options.container ?? document.body) &&
    typeof (options.container ?? document.body).appendChild === 'function'
  ) {
    const parent = options.container ?? document.body;
    const created = document.createElement('div');
    created.setAttribute('data-univer-resource-picker-host', 'true');
    parent.appendChild(created);
    hostNode = created;
    if (typeof Element !== 'undefined' && created instanceof Element) {
      reactRoot = createRoot(created);
    }
  }

  const computeFilteredItems = (): IStaticResourceItem[] => {
    const q = query.trim().toLowerCase();
    const out: IStaticResourceItem[] = [];
    for (const pack of catalog.listPacks()) {
      const packReg = pack.registryId ?? 'builtin-stencils';
      if (
        registryId !== 'all' &&
        packReg !== registryId &&
        !pack.items.some((i) => i.registryId === registryId)
      ) {
        continue;
      }
      if (groupId !== 'all' && pack.id !== groupId) continue;
      for (const item of pack.items) {
        if (registryId !== 'all' && (item.registryId ?? packReg) !== registryId) continue;
        if (tag !== 'all') {
          const tags = item.tags && item.tags.length > 0 ? item.tags : item.keywords;
          if (!tags.some((t) => t.toLowerCase() === tag.toLowerCase())) continue;
        }
        if (q) {
          const haystack = [
            item.id,
            item.packId,
            item.name,
            item.titleZh,
            ...item.keywords,
            ...(item.tags ?? []),
          ]
            .join(' ')
            .toLowerCase();
          if (!haystack.includes(q)) continue;
        }
        out.push(item);
      }
    }
    return out;
  };

  const buildElement = (): React.ReactElement => (
    <ResourcePicker
      {...options}
      open={open}
      catalog={catalog}
      previewCache={previewCache}
      locale={locale}
      initialRegistryId={registryId}
      initialGroupId={groupId}
      initialTag={tag}
      initialQuery={query}
      initialColor={color}
      initialSelectedUri={selectedUri}
      onSelect={(ref) => {
        open = false;
        options.onSelect?.(ref);
        resolvePromise(ref);
        handle.dispose();
      }}
      onCancel={() => {
        open = false;
        options.onCancel?.();
        resolvePromise(null);
        handle.dispose();
      }}
    />
  );

  const rerender = () => {
    if (disposed || !reactRoot) return;
    const el = buildElement();
    try {
      flushSync(() => {
        reactRoot?.render(el);
      });
    } catch {
      reactRoot.render(el);
    }
  };

  const handle: IResourcePickerModalHandle = {
    promise,

    getState() {
      const items = computeFilteredItems();
      return {
        open,
        locale,
        registryId,
        groupId,
        tag,
        query,
        color,
        selectedUri: selectedUri || items[0]?.uri || '',
        filteredCount: items.length,
      };
    },

    getElement: () => buildElement(),

    setLocale(nextLocale) {
      locale = nextLocale;
      rerender();
    },

    setRegistry(nextRegistryId) {
      registryId = nextRegistryId;
      groupId = 'all';
      tag = 'all';
      rerender();
    },

    setGroup(nextGroupId) {
      groupId = nextGroupId;
      tag = 'all';
      rerender();
    },

    setTag(nextTag) {
      tag = nextTag;
      rerender();
    },

    setQuery(nextQuery) {
      query = nextQuery;
      rerender();
    },

    setColor(nextColor) {
      color = nextColor;
      rerender();
    },

    selectItem(uriOrPackAndId) {
      selectedUri = uriOrPackAndId;
      rerender();
    },

    confirm() {
      const items = computeFilteredItems();
      const target =
        (selectedUri
          ? items.find(
              (it) => it.uri === selectedUri || `${it.packId}/${it.id}` === selectedUri
            )
          : undefined) ?? items[0];
      if (!target) {
        return null;
      }
      const ref = buildResourceReferenceFromItem(target, previewCache, color);
      open = false;
      options.onSelect?.(ref);
      resolvePromise(ref);
      handle.dispose();
      return ref;
    },

    cancel() {
      open = false;
      options.onCancel?.();
      resolvePromise(null);
      handle.dispose();
    },

    dispose() {
      if (disposed) return;
      disposed = true;
      open = false;
      if (reactRoot) {
        try {
          reactRoot.unmount();
        } catch {
          // Ignore unmount error
        }
        reactRoot = null;
      }
      if (hostNode && typeof hostNode.remove === 'function') {
        hostNode.remove();
      }
      hostNode = null;
    },
  };

  rerender();
  return handle;
}

// ============================================================================
// `UniverResourcesUIPlugin` (`Univer 1.6.3 resources-ui`)
// ============================================================================

export class UniverResourcesUIPlugin extends Plugin {
  static override pluginName = RESOURCES_UI_PLUGIN_NAME;
  static override type = UniverInstanceType.UNIVER_UNKNOWN;

  private readonly _config: IUniverResourcesUIConfig;
  private _componentDisposable: IDisposable | null = null;

  constructor(
    config: Partial<IUniverResourcesUIConfig> = defaultPluginConfig,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
    this._config = { ...defaultPluginConfig, ...config };
  }

  override onStarting(): void {
    if (!this._injector.has(IStaticResourceCatalogService)) {
      this._injector.add([
        IStaticResourceCatalogService,
        { useValue: this._config.catalog ?? getSharedStaticResourceCatalog() },
      ]);
    }
    if (!this._injector.has(IResourcePreviewCacheService)) {
      this._injector.add([
        IResourcePreviewCacheService,
        {
          useValue: new ResourcePreviewCacheService(this._config.previewCacheMaxSize ?? 256),
        },
      ]);
    }
    if (!this._injector.has(IResourcePickerService)) {
      this._injector.add([IResourcePickerService, { useClass: ResourcePickerService }]);
    }
    if (!this._injector.has(ComponentManager)) {
      try {
        this._injector.add([ComponentManager]);
      } catch {
        // Ignore if host locks injector before UI registration
      }
    }
    if (this._injector.has(ComponentManager)) {
      try {
        const componentManager = this._injector.get(ComponentManager);
        this._componentDisposable = componentManager.register(
          RESOURCE_PICKER_COMPONENT,
          ResourcePicker as unknown as React.ComponentType
        );
      } catch {
        // Optional UI ComponentManager registration guard
      }
    }
  }

  override dispose(): void {
    this._componentDisposable?.dispose();
    this._componentDisposable = null;
    if (this._injector.has(IResourcePreviewCacheService)) {
      try {
        this._injector.get(IResourcePreviewCacheService).dispose();
      } catch {
        // Ignore during teardown
      }
    }
    if (this._injector.has(IResourcePickerService)) {
      try {
        this._injector.get(IResourcePickerService).dispose();
      } catch {
        // Ignore during teardown
      }
    }
    super.dispose();
  }
}
