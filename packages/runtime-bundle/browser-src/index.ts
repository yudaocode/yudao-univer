/**
 * Lightweight zero-dependency CDN bootstrap & manifest-verified dynamic loader (`browser/index.js`).
 * Statically imports ZERO Univer / React / PDF.js modules so initial page load is ~3 KB.
 */

declare const __YUDAO_RUNTIME_VERSION__: string;

const RUNTIME_VERSION: string =
  typeof __YUDAO_RUNTIME_VERSION__ !== 'undefined' ? __YUDAO_RUNTIME_VERSION__ : '1.6.206';

export const RUNTIME = Object.freeze({
  univer: '1.6.2',
  version: RUNTIME_VERSION,
  api: 1,
  entry: 'index',
});

export type BrowserEntryName =
  | 'sheets'
  | 'sheets-workbench'
  | 'docs'
  | 'docs-workbench'
  | 'pdf'
  | 'pdf-workbench';

export interface IBrowserManifestEntry {
  api: number;
  entry: string;
  style: string;
  io: Record<string, boolean>;
  description?: string;
}

export interface IBrowserManifest {
  name: string;
  version: string;
  univer: string;
  loader: string;
  entries: Record<BrowserEntryName, IBrowserManifestEntry>;
  assets: {
    pdfjs: {
      version: string;
      worker: string;
      cMapUrl: string;
      cMapPacked: boolean;
      standardFontDataUrl: string;
    };
  };
  files: Record<string, { size: number; integrity: string }>;
}

const DEFAULT_BASE_URL = new URL('./', import.meta.url).href;
const manifestCache = new Map<string, Promise<IBrowserManifest>>();
const styleCache = new Map<string, Promise<HTMLLinkElement>>();

export function normalizeBaseUrl(baseUrl?: string): string {
  if (!baseUrl) return DEFAULT_BASE_URL;
  const resolved = new URL(baseUrl, typeof location !== 'undefined' ? location.href : DEFAULT_BASE_URL).href;
  return resolved.endsWith('/') ? resolved : `${resolved}/`;
}

export function fetchBrowserManifest(baseUrl?: string): Promise<IBrowserManifest> {
  const base = normalizeBaseUrl(baseUrl);
  const cached = manifestCache.get(base);
  if (cached) return cached;
  const task = fetch(`${base}manifest.json`, { cache: 'no-cache', mode: 'cors' })
    .then(async (res) => {
      if (!res.ok) {
        throw new Error(`加载 manifest.json 失败 (HTTP ${res.status}): ${base}manifest.json`);
      }
      return (await res.json()) as IBrowserManifest;
    })
    .catch((err) => {
      manifestCache.delete(base);
      throw err;
    });
  manifestCache.set(base, task);
  return task;
}

export function ensureStylesheetLoaded(
  href: string,
  integrity?: string
): Promise<HTMLLinkElement> {
  const cached = styleCache.get(href);
  if (cached) return cached;

  const task = new Promise<HTMLLinkElement>((resolve, reject) => {
    if (typeof document === 'undefined') {
      resolve({} as HTMLLinkElement);
      return;
    }
    const existing = Array.from(document.querySelectorAll('link[rel="stylesheet"]')).find(
      (el) => (el as HTMLLinkElement).href === href
    ) as HTMLLinkElement | undefined;
    if (existing) {
      resolve(existing);
      return;
    }
    const link = document.createElement('link');
    link.rel = 'stylesheet';
    link.href = href;
    link.crossOrigin = 'anonymous';
    if (integrity) {
      link.integrity = integrity;
    }
    link.onload = () => resolve(link);
    link.onerror = () => {
      styleCache.delete(href);
      link.remove();
      reject(new Error(`样式文件加载或 SRI 完整性校验失败: ${href}`));
    };
    document.head.appendChild(link);
  });

  styleCache.set(href, task);
  return task;
}

export interface ILoadBrowserEntryOptions {
  baseUrl?: string;
  expectedApi?: number;
  verifyIntegrity?: boolean;
}

export async function loadBrowserEntry<T = any>(
  entryName: BrowserEntryName,
  options: ILoadBrowserEntryOptions = {}
): Promise<T & { RUNTIME: { univer: string; version: string; api: number; entry: string }; manifest: IBrowserManifest }> {
  const base = normalizeBaseUrl(options.baseUrl);
  const manifest = await fetchBrowserManifest(base);
  const entryMeta = manifest.entries[entryName];
  if (!entryMeta) {
    throw new Error(`清单 ${base}manifest.json 中不存在入口 "${entryName}"`);
  }
  if (options.expectedApi !== undefined && entryMeta.api !== options.expectedApi) {
    throw new Error(
      `入口 "${entryName}" 的接口版本不匹配：期望 api=${options.expectedApi}，清单实际 api=${entryMeta.api}`
    );
  }

  const useSri = options.verifyIntegrity !== false;
  if (entryMeta.style) {
    const styleInfo = manifest.files[entryMeta.style];
    await ensureStylesheetLoaded(
      `${base}${entryMeta.style}`,
      useSri ? styleInfo?.integrity : undefined
    );
  }

  const entryUrl = `${base}${entryMeta.entry}`;
  const mod = await import(entryUrl);
  if (
    !mod?.RUNTIME ||
    mod.RUNTIME.version !== manifest.version ||
    mod.RUNTIME.entry !== entryName ||
    mod.RUNTIME.api !== entryMeta.api
  ) {
    throw new Error(
      `入口模块 ${entryUrl} 的 RUNTIME 元数据与清单不一致：${JSON.stringify(mod?.RUNTIME)}`
    );
  }

  return Object.assign({}, mod, { manifest });
}

export interface IMountBrowserDesignerOptions {
  type: 'excel' | 'word' | 'pdf';
  /**
   * - `'workbench'`: Full designer with left dataset/control sidebar & right property inspector
   * - `'edit'`: Classic editor toolbar & canvas without enterprise sidebars (for PDF maps to `'workbench'`)
   * - `'view'`: Strict read-only viewer
   */
  mode?: 'workbench' | 'edit' | 'view';
  baseUrl?: string;
  verifyIntegrity?: boolean;
  snapshot?: any;
  pdf?: Uint8Array | ArrayBuffer | Blob | string;
  cellMetaLayout?: 'nested' | 'flat';
  placeholderSyntax?: 'dollar' | 'hash';
  implicitExpand?: 'none' | 'v';
  [key: string]: any;
}

export function resolveEntryForMount(
  type: 'excel' | 'word' | 'pdf',
  mode: 'workbench' | 'edit' | 'view' = 'workbench'
): BrowserEntryName {
  if (type === 'excel') {
    return mode === 'workbench' ? 'sheets-workbench' : 'sheets';
  }
  if (type === 'word') {
    return mode === 'workbench' ? 'docs-workbench' : 'docs';
  }
  return mode === 'view' ? 'pdf' : 'pdf-workbench';
}

export async function mountBrowserDesigner(
  container: HTMLElement,
  options: IMountBrowserDesignerOptions
) {
  const mode = options.mode ?? 'workbench';
  const entryName = resolveEntryForMount(options.type, mode);
  const mod: any = await loadBrowserEntry(entryName, {
    baseUrl: options.baseUrl,
    verifyIntegrity: options.verifyIntegrity,
  });

  if (entryName === 'sheets-workbench' || entryName === 'docs-workbench') {
    return mod.mountWorkbench(container, options.snapshot ?? null, options);
  }
  if (entryName === 'sheets') {
    return mod.mountWorkbook(container, options.snapshot ?? null, { ...options, mode });
  }
  if (entryName === 'docs') {
    return mod.mountDocument(container, options.snapshot ?? null, { ...options, mode });
  }
  return mod.mountPdf(container, { ...options, mode: mode === 'view' ? 'view' : 'workbench' });
}

export function createBrowserLoader(baseUrl?: string) {
  const base = normalizeBaseUrl(baseUrl);
  return {
    baseUrl: base,
    getManifest: () => fetchBrowserManifest(base),
    loadEntry: <T = any>(entryName: BrowserEntryName, opts?: Omit<ILoadBrowserEntryOptions, 'baseUrl'>) =>
      loadBrowserEntry<T>(entryName, { ...opts, baseUrl: base }),
    mountDesigner: (container: HTMLElement, opts: Omit<IMountBrowserDesignerOptions, 'baseUrl'>) =>
      mountBrowserDesigner(container, { ...opts, baseUrl: base }),
  };
}
