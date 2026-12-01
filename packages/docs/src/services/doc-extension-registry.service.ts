import { createIdentifier, Disposable, type IDisposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type {
  IDocContextMenuContext,
  IDocContextMenuItem,
  IDocShortcutItem,
} from '../types/doc-sdt';

export interface IDocShortcutKeyboardEventLike {
  key: string;
  code?: string;
  ctrlKey?: boolean;
  metaKey?: boolean;
  shiftKey?: boolean;
  altKey?: boolean;
  target?: unknown;
  preventDefault?: () => void;
  stopPropagation?: () => void;
}

export interface IDocExtensionRegistryService {
  readonly changes$: Observable<number>;
  registerContextMenuList(items: IDocContextMenuItem[]): IDisposable;
  registerShortcutList(shortcuts: IDocShortcutItem[]): IDisposable;
  getContextMenuList(ctx?: IDocContextMenuContext): IDocContextMenuItem[];
  getShortcutList(ctx?: IDocContextMenuContext): IDocShortcutItem[];
  setDocApiResolver(resolver: (unitId: string) => unknown): void;
  resolveDocApi(unitId: string, fallback?: unknown): unknown;
  clearAll(): void;
  matchAndExecuteShortcut(
    ev: IDocShortcutKeyboardEventLike,
    docApi: unknown,
    ctx: IDocContextMenuContext,
    isInsideEditor?: boolean
  ): boolean;
}

export const IDocExtensionRegistryService = createIdentifier<IDocExtensionRegistryService>(
  'yudao.univer-docs.extension-registry.service'
);

function filterMenuItemsByContext(
  items: IDocContextMenuItem[],
  ctx?: IDocContextMenuContext
): IDocContextMenuItem[] {
  if (!ctx) {
    return items.map((item) => ({
      ...item,
      ...(item.childMenus ? { childMenus: filterMenuItemsByContext(item.childMenus) } : {}),
    }));
  }
  const result: IDocContextMenuItem[] = [];
  for (const item of items) {
    if (item.when && !item.when(ctx)) {
      continue;
    }
    if (item.childMenus) {
      const children = filterMenuItemsByContext(item.childMenus, ctx);
      if (children.length === 0 && !item.callback && !item.isDivider) {
        continue;
      }
      result.push({ ...item, childMenus: children });
    } else {
      result.push({ ...item });
    }
  }
  return result;
}

function normalizeShortcutKey(rawKey: string, code?: string): string {
  const trimmed = (rawKey || '').trim().toLowerCase();
  if (trimmed) return trimmed;
  if (code) {
    if (code.startsWith('Key') && code.length === 4) {
      return code.slice(3).toLowerCase();
    }
    if (code.startsWith('Digit') && code.length === 6) {
      return code.slice(5);
    }
    return code.toLowerCase();
  }
  return '';
}

export function doesDocShortcutMatchEvent(
  shortcut: IDocShortcutItem,
  ev: IDocShortcutKeyboardEventLike
): boolean {
  const expectedKey = normalizeShortcutKey(shortcut.key);
  if (!expectedKey) return false;

  const evKey = normalizeShortcutKey(ev.key, ev.code);
  const codeFallback = ev.code ? normalizeShortcutKey('', ev.code) : '';
  if (evKey !== expectedKey && codeFallback !== expectedKey) {
    return false;
  }

  const ctrl = Boolean(ev.ctrlKey);
  const meta = Boolean(ev.metaKey);
  const shift = Boolean(ev.shiftKey);
  const alt = Boolean(ev.altKey);

  if (shortcut.mod) {
    if (!ctrl && !meta) return false;
  } else {
    if (Boolean(shortcut.ctrl) !== ctrl) return false;
    if (Boolean(shortcut.meta) !== meta) return false;
  }

  if (Boolean(shortcut.shift) !== shift) return false;
  if (Boolean(shortcut.alt) !== alt) return false;

  return true;
}

export class DocExtensionRegistryService extends Disposable implements IDocExtensionRegistryService {
  private readonly _changes$ = new BehaviorSubject<number>(0);
  private _nextBatchId = 1;
  private readonly _contextMenuBatches = new Map<number, IDocContextMenuItem[]>();
  private readonly _shortcutBatches = new Map<number, IDocShortcutItem[]>();
  private _docApiResolver: ((unitId: string) => unknown) | null = null;

  readonly changes$ = this._changes$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._contextMenuBatches.clear();
        this._shortcutBatches.clear();
        this._docApiResolver = null;
        this._changes$.complete();
      },
    });
  }

  setDocApiResolver(resolver: (unitId: string) => unknown): void {
    this._docApiResolver = resolver;
  }

  resolveDocApi(unitId: string, fallback?: unknown): unknown {
    if (this._docApiResolver) {
      try {
        const resolved = this._docApiResolver(unitId);
        if (resolved != null) return resolved;
      } catch {
        // Fallback when unit not found
      }
    }
    return fallback;
  }

  private _bump(): void {
    this._changes$.next(this._changes$.getValue() + 1);
  }

  registerContextMenuList(items: IDocContextMenuItem[]): IDisposable {
    const batchId = this._nextBatchId++;
    const cloned = items.map((item) => ({ ...item }));
    this._contextMenuBatches.set(batchId, cloned);
    this._bump();
    return {
      dispose: () => {
        if (this._contextMenuBatches.delete(batchId)) {
          this._bump();
        }
      },
    };
  }

  registerShortcutList(shortcuts: IDocShortcutItem[]): IDisposable {
    const batchId = this._nextBatchId++;
    const cloned = shortcuts.map((s) => ({ ...s }));
    this._shortcutBatches.set(batchId, cloned);
    this._bump();
    return {
      dispose: () => {
        if (this._shortcutBatches.delete(batchId)) {
          this._bump();
        }
      },
    };
  }

  getContextMenuList(ctx?: IDocContextMenuContext): IDocContextMenuItem[] {
    const mergedByKey = new Map<string, IDocContextMenuItem>();
    const orderedKeys: string[] = [];
    let dividerSeq = 0;
    for (const batch of this._contextMenuBatches.values()) {
      for (const item of batch) {
        const key = item.key || (item.isDivider ? `__divider_${++dividerSeq}` : `menu_${++dividerSeq}`);
        if (!mergedByKey.has(key)) {
          orderedKeys.push(key);
        }
        mergedByKey.set(key, { ...item, key });
      }
    }
    const rawList = orderedKeys.map((k) => mergedByKey.get(k)!);
    return filterMenuItemsByContext(rawList, ctx);
  }

  getShortcutList(ctx?: IDocContextMenuContext): IDocShortcutItem[] {
    const all: IDocShortcutItem[] = [];
    for (const batch of this._shortcutBatches.values()) {
      for (const item of batch) {
        if (ctx && item.when && !item.when(ctx)) {
          continue;
        }
        all.push({ ...item });
      }
    }
    return all;
  }

  clearAll(): void {
    this._contextMenuBatches.clear();
    this._shortcutBatches.clear();
    this._bump();
  }

  matchAndExecuteShortcut(
    ev: IDocShortcutKeyboardEventLike,
    docApi: unknown,
    ctx: IDocContextMenuContext,
    isInsideEditor = true
  ): boolean {
    const all = this.getShortcutList();
    // Iterate in reverse registration order so newer overrides win
    for (let i = all.length - 1; i >= 0; i--) {
      const shortcut = all[i]!;
      if (!shortcut.isGlobal && !isInsideEditor) {
        continue;
      }
      if (!doesDocShortcutMatchEvent(shortcut, ev)) {
        continue;
      }
      if (shortcut.when && !shortcut.when(ctx)) {
        continue;
      }
      ev.preventDefault?.();
      ev.stopPropagation?.();
      shortcut.callback(docApi, ctx);
      return true;
    }
    return false;
  }
}
