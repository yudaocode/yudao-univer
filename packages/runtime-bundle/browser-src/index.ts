/**
 * Lightweight zero-dependency CDN bootstrap & manifest-verified dynamic loader (`browser/index.js`).
 * Statically imports ZERO Univer / React / PDF.js modules so initial page load stays ~5 KB.
 */

declare const __YUDAO_RUNTIME_VERSION__: string;

const RUNTIME_VERSION: string =
  typeof __YUDAO_RUNTIME_VERSION__ !== 'undefined' ? __YUDAO_RUNTIME_VERSION__ : '1.6.219';

export const DEFAULT_BROWSER_PACKAGE_NAME = '@yudaocode/univer-runtime-bundle';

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
  | 'pdf-workbench'
  | 'bases'
  | 'bases-workbench'
  | 'slides'
  | 'slides-workbench'
  | 'boards'
  | 'boards-workbench';

export type BrowserStyleReleasePolicy = 'workbench' | 'all' | 'never';

export interface IBrowserXlsxFidelitySummary {
  supportedChartTypes: string[];
  supportedPrintFields: string[];
  supportedFormulaFeatures: string[];
  supportedColorModes: string[];
  knownLimitations?: string[];
}

export interface IBrowserManifestEntry {
  api: number;
  entry: string;
  style: string;
  io: Record<string, boolean>;
  /** Synchronous JS chunk relative paths statically imported by `entry`, pre-verified with SRI before `import()` */
  syncFiles?: string[];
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
  xlsxFidelity?: IBrowserXlsxFidelitySummary;
  files: Record<string, { size: number; integrity: string }>;
}

export interface IValidateBrowserManifestOptions {
  expectedVersion?: string;
  expectedName?: string;
}

const WORKBENCH_ENTRIES = new Set<BrowserEntryName>([
  'sheets-workbench',
  'docs-workbench',
  'pdf-workbench',
  'bases-workbench',
  'slides-workbench',
  'boards-workbench',
]);

const DEFAULT_BASE_URL = new URL('./', import.meta.url).href;
const manifestCache = new Map<string, Promise<IBrowserManifest>>();
const styleCache = new Map<string, Promise<HTMLLinkElement>>();
const styleRefState = new Map<string, { refCount: number; link?: HTMLLinkElement }>();
const moduleCache = new Map<string, Promise<any>>();
const modulePreloadCache = new Map<string, Promise<void>>();
const moduleRetryCounter = new Map<string, number>();

export function isWorkbenchEntry(entryName: BrowserEntryName): boolean {
  return WORKBENCH_ENTRIES.has(entryName);
}

export function shouldReleaseEntryStyle(
  entryName: BrowserEntryName,
  policy: BrowserStyleReleasePolicy = 'workbench'
): boolean {
  if (policy === 'all') return true;
  if (policy === 'never') return false;
  return isWorkbenchEntry(entryName);
}

export function normalizeBaseUrl(baseUrl?: string): string {
  if (!baseUrl) return DEFAULT_BASE_URL;
  const resolved = new URL(
    baseUrl,
    typeof location !== 'undefined' ? location.href : DEFAULT_BASE_URL
  ).href;
  return resolved.endsWith('/') ? resolved : `${resolved}/`;
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  for (let i = 0; i < bytes.byteLength; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

/**
 * Verifies raw `manifest.json` text or bytes against a pinned W3C SRI digest (`sha256-...`, `sha384-...`, or `sha512-...`).
 * Throws an `Error` with `code = 'MANIFEST_INTEGRITY_MISMATCH'` when tampered or mismatched.
 */
export async function verifyManifestIntegrity(
  rawManifest: string | Uint8Array | ArrayBuffer,
  expectedIntegrity: string
): Promise<void> {
  const trimmed = String(expectedIntegrity || '').trim();
  if (!trimmed) {
    const err = new Error('清单完整性校验失败：expectedManifestIntegrity 不能为空') as Error & {
      code: string;
    };
    err.code = 'MANIFEST_INTEGRITY_MISMATCH';
    throw err;
  }
  const bytes =
    typeof rawManifest === 'string'
      ? new TextEncoder().encode(rawManifest)
      : rawManifest instanceof Uint8Array
        ? rawManifest
        : new Uint8Array(rawManifest);

  const tokens = trimmed.split(/\s+/).filter(Boolean);
  const algoMap: Record<string, string> = {
    sha256: 'SHA-256',
    sha384: 'SHA-384',
    sha512: 'SHA-512',
  };

  const subtle = globalThis.crypto?.subtle;
  if (!subtle) {
    const err = new Error('当前运行环境不支持 WebCrypto subtle.digest，无法校验清单完整性摘要') as Error & {
      code: string;
    };
    err.code = 'MANIFEST_INTEGRITY_MISMATCH';
    throw err;
  }

  let supportedTokenChecked = false;
  for (const token of tokens) {
    const match = /^(sha256|sha384|sha512)-([A-Za-z0-9+/=_-]+)$/.exec(token);
    if (!match) continue;
    supportedTokenChecked = true;
    const [, prefix, expectedB64] = match;
    const digestBuf = await subtle.digest(algoMap[prefix], bytes as BufferSource);
    const actualB64 = bytesToBase64(new Uint8Array(digestBuf));
    const normExpected = expectedB64.replace(/-/g, '+').replace(/_/g, '/').replace(/=+$/, '');
    const normActual = actualB64.replace(/=+$/, '');
    if (normActual === normExpected) {
      return;
    }
  }

  const err = new Error(
    supportedTokenChecked
      ? `清单 manifest.json 完整性摘要不匹配：期望 ${trimmed}`
      : `不支持的清单完整性摘要算法：${trimmed}`
  ) as Error & { code: string };
  err.code = 'MANIFEST_INTEGRITY_MISMATCH';
  throw err;
}

export function validateBrowserManifest(
  manifest: unknown,
  expectedVersionOrOptions?: string | IValidateBrowserManifestOptions,
  maybeExpectedName?: string
): IBrowserManifest {
  if (!manifest || typeof manifest !== 'object' || Array.isArray(manifest)) {
    throw new Error('清单 manifest 无效：必须是非空对象');
  }
  const expectedVersion =
    typeof expectedVersionOrOptions === 'string'
      ? expectedVersionOrOptions
      : expectedVersionOrOptions?.expectedVersion;
  const expectedName =
    typeof expectedVersionOrOptions === 'object' && expectedVersionOrOptions !== null
      ? expectedVersionOrOptions.expectedName ?? maybeExpectedName
      : maybeExpectedName;

  const m = manifest as Partial<IBrowserManifest>;
  if (
    typeof m.version !== 'string' ||
    !m.version ||
    !m.entries ||
    typeof m.entries !== 'object' ||
    Array.isArray(m.entries) ||
    !m.files ||
    typeof m.files !== 'object' ||
    Array.isArray(m.files)
  ) {
    throw new Error('清单 manifest 结构不完整：缺少 version、entries 或 files');
  }
  const requiredName = expectedName ?? DEFAULT_BROWSER_PACKAGE_NAME;
  if (typeof m.name !== 'string' || !m.name.trim()) {
    throw new Error('清单 manifest 结构不完整：缺少 name');
  }
  if (m.name !== requiredName) {
    throw new Error(`清单 manifest 包名不匹配：期望 name=${requiredName}，实际 name=${m.name}`);
  }
  if (expectedVersion !== undefined && m.version !== expectedVersion) {
    throw new Error(
      `清单 manifest 版本不匹配：期望 version=${expectedVersion}，实际 version=${m.version}`
    );
  }
  if (m.version !== RUNTIME.version) {
    throw new Error(
      `清单 manifest 版本 (${m.version}) 与当前加载器 RUNTIME.version (${RUNTIME.version}) 不一致`
    );
  }
  return m as IBrowserManifest;
}

function resolveManifestEntry(
  manifest: IBrowserManifest,
  entryName: BrowserEntryName,
  base: string,
  expectedApi?: number
): IBrowserManifestEntry {
  const entryMeta = manifest.entries?.[entryName];
  if (
    !entryMeta ||
    typeof entryMeta.entry !== 'string' ||
    !entryMeta.entry ||
    typeof entryMeta.api !== 'number'
  ) {
    throw new Error(`清单 ${base}manifest.json 中不存在入口 "${entryName}"`);
  }
  if (expectedApi !== undefined && entryMeta.api !== expectedApi) {
    throw new Error(
      `入口 "${entryName}" 的接口版本不匹配：期望 api=${expectedApi}，清单实际 api=${entryMeta.api}`
    );
  }
  return entryMeta;
}

function resolveManifestFileIntegrity(
  manifest: IBrowserManifest,
  relPath: string,
  verifyIntegrity?: boolean
): string | undefined {
  if (verifyIntegrity === false) {
    return undefined;
  }
  const integrity = manifest.files?.[relPath]?.integrity;
  if (typeof integrity !== 'string' || !integrity.trim()) {
    throw new Error(`清单 manifest 缺少文件 "${relPath}" 的完整性摘要 (integrity)`);
  }
  return integrity;
}

export interface IFetchBrowserManifestOptions {
  expectedVersion?: string;
  expectedName?: string;
  expectedManifestIntegrity?: string;
}

export function fetchBrowserManifest(
  baseUrl?: string,
  expectedVersionOrOptions?: string | IFetchBrowserManifestOptions
): Promise<IBrowserManifest> {
  const base = normalizeBaseUrl(baseUrl);
  const opts: IFetchBrowserManifestOptions =
    typeof expectedVersionOrOptions === 'string'
      ? { expectedVersion: expectedVersionOrOptions }
      : expectedVersionOrOptions ?? {};
  const cacheKey = `${base}::${opts.expectedManifestIntegrity ?? ''}`;

  let task = manifestCache.get(cacheKey);
  if (!task) {
    task = fetch(`${base}manifest.json`, { cache: 'no-cache', mode: 'cors' })
      .then(async (res) => {
        if (!res.ok) {
          throw new Error(`加载 manifest.json 失败 (HTTP ${res.status}): ${base}manifest.json`);
        }
        const rawText = await res.text();
        if (opts.expectedManifestIntegrity) {
          await verifyManifestIntegrity(rawText, opts.expectedManifestIntegrity);
        }
        return validateBrowserManifest(JSON.parse(rawText), {
          expectedName: opts.expectedName,
        });
      })
      .catch((err) => {
        manifestCache.delete(cacheKey);
        throw err;
      });
    manifestCache.set(cacheKey, task);
  }
  return opts.expectedVersion !== undefined || opts.expectedName !== undefined
    ? task.then((m) =>
        validateBrowserManifest(m, {
          expectedVersion: opts.expectedVersion,
          expectedName: opts.expectedName,
        })
      )
    : task;
}

export async function resolveBrowserManifest(
  baseUrl?: string,
  providedManifest?: IBrowserManifest | Promise<IBrowserManifest>,
  expectedVersionOrOptions?: string | IFetchBrowserManifestOptions
): Promise<IBrowserManifest> {
  const opts: IFetchBrowserManifestOptions =
    typeof expectedVersionOrOptions === 'string'
      ? { expectedVersion: expectedVersionOrOptions }
      : expectedVersionOrOptions ?? {};
  if (providedManifest !== undefined) {
    const resolved = await providedManifest;
    return validateBrowserManifest(resolved, {
      expectedVersion: opts.expectedVersion,
      expectedName: opts.expectedName,
    });
  }
  return fetchBrowserManifest(baseUrl, opts);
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

export async function acquireStylesheet(
  href: string,
  integrity?: string
): Promise<(removeWhenUnused?: boolean) => void> {
  let state = styleRefState.get(href);
  if (!state) {
    state = { refCount: 0 };
    styleRefState.set(href, state);
  }
  state.refCount += 1;

  try {
    const link = await ensureStylesheetLoaded(href, integrity);
    state.link = link;
  } catch (err) {
    state.refCount = Math.max(0, state.refCount - 1);
    if (state.refCount === 0) {
      styleRefState.delete(href);
    }
    throw err;
  }

  let released = false;
  return (removeWhenUnused = true) => {
    if (released) return;
    released = true;
    const current = styleRefState.get(href);
    if (!current) return;
    current.refCount = Math.max(0, current.refCount - 1);
    if (current.refCount === 0 && removeWhenUnused) {
      styleCache.delete(href);
      current.link?.remove?.();
      if (typeof document !== 'undefined') {
        for (const el of Array.from(document.querySelectorAll('link[rel="stylesheet"]'))) {
          if ((el as HTMLLinkElement).href === href) {
            el.remove();
          }
        }
      }
      styleRefState.delete(href);
    }
  };
}

export function getStylesheetRefCount(href: string): number {
  return styleRefState.get(href)?.refCount ?? 0;
}

export function ensureModulePreloaded(
  href: string,
  integrity?: string,
  chunkLabel?: string
): Promise<void> {
  if (typeof document === 'undefined') {
    return Promise.resolve();
  }
  const cacheKey = `${href}::${integrity ?? ''}`;
  const cached = modulePreloadCache.get(cacheKey);
  if (cached) return cached;

  const targetDesc = chunkLabel ? `同步依赖分块 "${chunkLabel}"` : '入口脚本';

  const task = new Promise<void>((resolve, reject) => {
    const probe = document.createElement('link');
    const supportsModulePreload =
      typeof probe.relList?.supports === 'function'
        ? probe.relList.supports('modulepreload')
        : true;

    if (!supportsModulePreload) {
      fetch(href, {
        mode: 'cors',
        credentials: 'omit',
        ...(integrity ? { integrity } : {}),
      })
        .then((res) => {
          if (!res.ok) {
            throw new Error(`HTTP ${res.status}`);
          }
          resolve();
        })
        .catch((err) => {
          modulePreloadCache.delete(cacheKey);
          reject(
            new Error(
              `${targetDesc}加载或 SRI 完整性校验失败: ${href} (${err?.message || String(err)})`
            )
          );
        });
      return;
    }

    probe.rel = 'modulepreload';
    probe.href = href;
    probe.crossOrigin = 'anonymous';
    if (integrity) {
      probe.integrity = integrity;
    }
    probe.onload = () => resolve();
    probe.onerror = () => {
      modulePreloadCache.delete(cacheKey);
      probe.remove();
      reject(new Error(`${targetDesc}加载或 SRI 完整性校验失败: ${href}`));
    };
    document.head.appendChild(probe);
  });

  modulePreloadCache.set(cacheKey, task);
  return task;
}

export interface ILoadBrowserEntryOptions {
  baseUrl?: string;
  /** Optional pre-fetched manifest to reuse directly without a second `manifest.json` request */
  manifest?: IBrowserManifest | Promise<IBrowserManifest>;
  expectedVersion?: string;
  expectedName?: string;
  expectedManifestIntegrity?: string;
  expectedApi?: number;
  verifyIntegrity?: boolean;
  /** Set `false` when caller manages stylesheet lifecycle separately via `acquireEntryStyle`. Default: `true` */
  loadStyle?: boolean;
}

export async function loadBrowserEntry<T = any>(
  entryName: BrowserEntryName,
  options: ILoadBrowserEntryOptions = {}
): Promise<
  T & {
    RUNTIME: { univer: string; version: string; api: number; entry: string };
    manifest: IBrowserManifest;
  }
> {
  const base = normalizeBaseUrl(options.baseUrl);
  const manifest = await resolveBrowserManifest(base, options.manifest, {
    expectedVersion: options.expectedVersion,
    expectedName: options.expectedName,
    expectedManifestIntegrity: options.expectedManifestIntegrity,
  });
  const entryMeta = resolveManifestEntry(manifest, entryName, base, options.expectedApi);
  const useSri = options.verifyIntegrity !== false;
  const entryIntegrity = resolveManifestFileIntegrity(
    manifest,
    entryMeta.entry,
    options.verifyIntegrity
  );

  // Resolve synchronous dependency chunk integrities upfront (fails closed before touching network/DOM)
  const syncChunks: Array<{ rel: string; url: string; integrity?: string }> = [];
  if (Array.isArray(entryMeta.syncFiles)) {
    for (const relChunk of entryMeta.syncFiles) {
      if (!relChunk || relChunk === entryMeta.entry || relChunk === entryMeta.style) continue;
      const chunkIntegrity = resolveManifestFileIntegrity(
        manifest,
        relChunk,
        options.verifyIntegrity
      );
      syncChunks.push({
        rel: relChunk,
        url: `${base}${relChunk}`,
        integrity: chunkIntegrity,
      });
    }
  }

  if (options.loadStyle !== false && entryMeta.style) {
    const styleIntegrity = resolveManifestFileIntegrity(
      manifest,
      entryMeta.style,
      options.verifyIntegrity
    );
    await ensureStylesheetLoaded(`${base}${entryMeta.style}`, styleIntegrity);
  }

  const canonicalEntryUrl = `${base}${entryMeta.entry}`;
  const moduleKey = `${canonicalEntryUrl}::${entryIntegrity ?? ''}`;

  let loadTask = moduleCache.get(moduleKey);
  if (!loadTask) {
    const retryCount = moduleRetryCounter.get(canonicalEntryUrl) ?? 0;
    const importUrl =
      retryCount > 0
        ? `${canonicalEntryUrl}${canonicalEntryUrl.includes('?') ? '&' : '?'}__retry=${retryCount}`
        : canonicalEntryUrl;

    loadTask = (async () => {
      if (useSri) {
        for (const chunk of syncChunks) {
          if (chunk.integrity) {
            await ensureModulePreloaded(chunk.url, chunk.integrity, chunk.rel);
          }
        }
        if (entryIntegrity) {
          await ensureModulePreloaded(importUrl, entryIntegrity);
        }
      }
      const mod = await import(importUrl);
      if (
        !mod?.RUNTIME ||
        mod.RUNTIME.version !== manifest.version ||
        mod.RUNTIME.entry !== entryName ||
        mod.RUNTIME.api !== entryMeta.api
      ) {
        throw new Error(
          `入口模块 ${canonicalEntryUrl} 的 RUNTIME 元数据与清单不一致：${JSON.stringify(mod?.RUNTIME)}`
        );
      }
      return mod;
    })().catch((err) => {
      moduleCache.delete(moduleKey);
      modulePreloadCache.delete(`${importUrl}::${entryIntegrity ?? ''}`);
      for (const chunk of syncChunks) {
        modulePreloadCache.delete(`${chunk.url}::${chunk.integrity ?? ''}`);
      }
      if (typeof document !== 'undefined') {
        const urlsToClean = new Set([importUrl, ...syncChunks.map((c) => c.url)]);
        for (const el of Array.from(document.querySelectorAll('link[rel="modulepreload"]'))) {
          if (urlsToClean.has((el as HTMLLinkElement).href)) {
            el.remove();
          }
        }
      }
      moduleRetryCounter.set(canonicalEntryUrl, retryCount + 1);
      throw err;
    });

    moduleCache.set(moduleKey, loadTask);
  }

  const mod = await loadTask;
  return Object.assign({}, mod, { manifest });
}

function createAbortError(): Error {
  if (typeof DOMException !== 'undefined') {
    return new DOMException('The mount operation was aborted.', 'AbortError');
  }
  const err = new Error('The mount operation was aborted.');
  err.name = 'AbortError';
  return err;
}

function wrapHandleDisposeWithStyleRelease<THandle extends { dispose?: () => unknown }>(
  handle: THandle,
  releaseStyle: (removeWhenUnused?: boolean) => void,
  removeWhenUnused: boolean
): THandle {
  if (!handle || typeof handle !== 'object') {
    releaseStyle(removeWhenUnused);
    return handle;
  }
  const origDispose = typeof handle.dispose === 'function' ? handle.dispose.bind(handle) : null;
  let disposed = false;

  handle.dispose = (() => {
    if (disposed) return;
    disposed = true;
    if (!origDispose) {
      releaseStyle(removeWhenUnused);
      return;
    }
    let result: unknown;
    try {
      result = origDispose();
    } catch (err) {
      releaseStyle(removeWhenUnused);
      throw err;
    }
    if (result && typeof (result as PromiseLike<unknown>).then === 'function') {
      return Promise.resolve(result).finally(() => {
        releaseStyle(removeWhenUnused);
      });
    }
    releaseStyle(removeWhenUnused);
    return result;
  }) as THandle['dispose'];

  return handle;
}

export interface IMountBrowserEntryOptions {
  baseUrl?: string;
  /** Optional pre-fetched manifest to reuse directly without a second `manifest.json` request */
  manifest?: IBrowserManifest | Promise<IBrowserManifest>;
  expectedVersion?: string;
  expectedName?: string;
  expectedManifestIntegrity?: string;
  expectedApi?: number;
  verifyIntegrity?: boolean;
  styleReleasePolicy?: BrowserStyleReleasePolicy;
  signal?: AbortSignal;
  snapshot?: any;
  pdf?: Uint8Array | ArrayBuffer | Blob | string;
  mode?: 'workbench' | 'edit' | 'view';
  [key: string]: any;
}

export async function mountBrowserEntry<THandle = any>(
  entryName: BrowserEntryName,
  container: HTMLElement,
  options: IMountBrowserEntryOptions = {}
): Promise<THandle> {
  if (options.signal?.aborted) {
    throw createAbortError();
  }

  const base = normalizeBaseUrl(options.baseUrl);
  const manifest = await resolveBrowserManifest(base, options.manifest, {
    expectedVersion: options.expectedVersion,
    expectedName: options.expectedName,
    expectedManifestIntegrity: options.expectedManifestIntegrity,
  });
  const entryMeta = resolveManifestEntry(manifest, entryName, base, options.expectedApi);
  resolveManifestFileIntegrity(manifest, entryMeta.entry, options.verifyIntegrity);
  const policy = options.styleReleasePolicy ?? 'workbench';
  const removeOnZero = shouldReleaseEntryStyle(entryName, policy);

  let releaseStyle: (removeWhenUnused?: boolean) => void = () => {};
  if (entryMeta.style) {
    const styleIntegrity = resolveManifestFileIntegrity(
      manifest,
      entryMeta.style,
      options.verifyIntegrity
    );
    releaseStyle = await acquireStylesheet(`${base}${entryMeta.style}`, styleIntegrity);
  }

  try {
    if (options.signal?.aborted) {
      throw createAbortError();
    }

    const mod: any = await loadBrowserEntry(entryName, {
      baseUrl: base,
      manifest,
      expectedVersion: options.expectedVersion,
      expectedName: options.expectedName,
      expectedManifestIntegrity: options.expectedManifestIntegrity,
      expectedApi: options.expectedApi,
      verifyIntegrity: options.verifyIntegrity,
      loadStyle: false,
    });

    if (options.signal?.aborted) {
      throw createAbortError();
    }

    const forwardedOptions = { ...options, manifest };
    let rawHandle: any;
    if (
      entryName === 'sheets-workbench' ||
      entryName === 'docs-workbench' ||
      entryName === 'bases-workbench' ||
      entryName === 'slides-workbench' ||
      entryName === 'boards-workbench'
    ) {
      rawHandle = await mod.mountWorkbench(container, options.snapshot ?? null, forwardedOptions);
    } else if (entryName === 'sheets') {
      const mode = options.mode === 'edit' ? 'edit' : 'view';
      rawHandle = await mod.mountWorkbook(container, options.snapshot ?? null, {
        ...forwardedOptions,
        mode,
      });
    } else if (entryName === 'docs') {
      const mode = options.mode === 'edit' ? 'edit' : 'view';
      rawHandle = await mod.mountDocument(container, options.snapshot ?? null, {
        ...forwardedOptions,
        mode,
      });
    } else if (entryName === 'bases') {
      const mode = options.mode === 'edit' ? 'edit' : 'view';
      rawHandle = await mod.mountBase(container, options.snapshot ?? null, {
        ...forwardedOptions,
        mode,
      });
    } else if (entryName === 'slides') {
      const mode = options.mode === 'edit' ? 'edit' : 'view';
      rawHandle = await mod.mountSlides(container, options.snapshot ?? null, {
        ...forwardedOptions,
        mode,
      });
    } else if (entryName === 'boards') {
      const mode = options.mode === 'edit' ? 'edit' : 'view';
      rawHandle = await mod.mountBoard(container, options.snapshot ?? null, {
        ...forwardedOptions,
        mode,
      });
    } else if (entryName === 'pdf') {
      rawHandle = await mod.mountPdf(container, { ...forwardedOptions, mode: 'view' });
    } else {
      const mode = options.mode === 'view' ? 'view' : 'workbench';
      rawHandle = await mod.mountPdf(container, { ...forwardedOptions, mode });
    }

    const wrapped = wrapHandleDisposeWithStyleRelease(rawHandle, releaseStyle, removeOnZero);

    if (options.signal?.aborted) {
      await wrapped?.dispose?.();
      throw createAbortError();
    }

    return wrapped as THandle;
  } catch (err) {
    releaseStyle(removeOnZero);
    throw err;
  }
}

export interface IMountBrowserDesignerOptions extends IMountBrowserEntryOptions {
  type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards';
  /**
   * - `'workbench'`: Full designer with left dataset/control sidebar & right property inspector
   * - `'edit'`: Classic editor toolbar & canvas without enterprise sidebars (for PDF maps to `'workbench'`)
   * - `'view'`: Strict read-only viewer
   */
  mode?: 'workbench' | 'edit' | 'view';
  cellMetaLayout?: 'nested' | 'flat';
  placeholderSyntax?: 'dollar' | 'hash';
  implicitExpand?: 'none' | 'v';
}

export function resolveEntryForMount(
  type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards',
  mode: 'workbench' | 'edit' | 'view' = 'workbench'
): BrowserEntryName {
  if (type === 'excel') {
    return mode === 'workbench' ? 'sheets-workbench' : 'sheets';
  }
  if (type === 'word') {
    return mode === 'workbench' ? 'docs-workbench' : 'docs';
  }
  if (type === 'bases') {
    return mode === 'workbench' ? 'bases-workbench' : 'bases';
  }
  if (type === 'slides') {
    return mode === 'workbench' ? 'slides-workbench' : 'slides';
  }
  if (type === 'boards') {
    return mode === 'workbench' ? 'boards-workbench' : 'boards';
  }
  return mode === 'view' ? 'pdf' : 'pdf-workbench';
}

export async function mountBrowserDesigner<THandle = any>(
  container: HTMLElement,
  options: IMountBrowserDesignerOptions
): Promise<THandle> {
  const mode = options.mode ?? 'workbench';
  const entryName = resolveEntryForMount(options.type, mode);
  return mountBrowserEntry<THandle>(entryName, container, { ...options, mode });
}

export interface IBrowserLoaderOptions {
  /** Optional pre-fetched manifest (object or Promise) reused across all loader operations without fetching `manifest.json` again */
  manifest?: IBrowserManifest | Promise<IBrowserManifest>;
  expectedVersion?: string;
  /** Optional expected package name in `manifest.name` (defaults to `'@yudaocode/univer-runtime-bundle'`) */
  expectedName?: string;
  /** Optional pinned W3C SRI digest (`sha384-...`) verified against raw `manifest.json` bytes before parsing */
  expectedManifestIntegrity?: string;
  verifyIntegrity?: boolean;
  styleReleasePolicy?: BrowserStyleReleasePolicy;
  expectedApis?: Partial<Record<BrowserEntryName, number>>;
}

export interface IBrowserLoader {
  readonly baseUrl: string;
  getManifest(): Promise<IBrowserManifest>;
  loadEntry<T = any>(
    entryName: BrowserEntryName,
    opts?: Omit<ILoadBrowserEntryOptions, 'baseUrl'>
  ): Promise<
    T & {
      RUNTIME: { univer: string; version: string; api: number; entry: string };
      manifest: IBrowserManifest;
    }
  >;
  acquireEntryStyle(
    entryName: BrowserEntryName,
    opts?: {
      manifest?: IBrowserManifest | Promise<IBrowserManifest>;
      expectedVersion?: string;
      expectedName?: string;
      expectedManifestIntegrity?: string;
      expectedApi?: number;
      verifyIntegrity?: boolean;
      styleReleasePolicy?: BrowserStyleReleasePolicy;
    }
  ): Promise<() => void>;
  getStyleRefCount(entryName: BrowserEntryName): Promise<number>;
  mountEntry<THandle = any>(
    entryName: BrowserEntryName,
    container: HTMLElement,
    opts?: IMountBrowserEntryOptions
  ): Promise<THandle>;
  mountDesigner<THandle = any>(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions
  ): Promise<THandle>;
}

export function createBrowserLoader(
  baseUrl?: string,
  loaderOptions: IBrowserLoaderOptions = {}
): IBrowserLoader {
  const base = normalizeBaseUrl(baseUrl);
  const defaultManifest = loaderOptions.manifest;
  const defaultExpectedVersion = loaderOptions.expectedVersion;
  const defaultExpectedName = loaderOptions.expectedName;
  const defaultExpectedManifestIntegrity = loaderOptions.expectedManifestIntegrity;
  const defaultVerify = loaderOptions.verifyIntegrity;
  const defaultPolicy = loaderOptions.styleReleasePolicy ?? 'workbench';
  const expectedApis = loaderOptions.expectedApis ?? {};

  return {
    baseUrl: base,
    getManifest: () =>
      resolveBrowserManifest(base, defaultManifest, {
        expectedVersion: defaultExpectedVersion,
        expectedName: defaultExpectedName,
        expectedManifestIntegrity: defaultExpectedManifestIntegrity,
      }),
    loadEntry: <T = any>(
      entryName: BrowserEntryName,
      opts?: Omit<ILoadBrowserEntryOptions, 'baseUrl'>
    ) =>
      loadBrowserEntry<T>(entryName, {
        manifest: defaultManifest,
        expectedVersion: defaultExpectedVersion,
        expectedName: defaultExpectedName,
        expectedManifestIntegrity: defaultExpectedManifestIntegrity,
        verifyIntegrity: defaultVerify,
        expectedApi: expectedApis[entryName],
        ...opts,
        baseUrl: base,
      }),
    acquireEntryStyle: async (
      entryName: BrowserEntryName,
      opts?: {
        manifest?: IBrowserManifest | Promise<IBrowserManifest>;
        expectedVersion?: string;
        expectedName?: string;
        expectedManifestIntegrity?: string;
        expectedApi?: number;
        verifyIntegrity?: boolean;
        styleReleasePolicy?: BrowserStyleReleasePolicy;
      }
    ) => {
      const manifest = await resolveBrowserManifest(base, opts?.manifest ?? defaultManifest, {
        expectedVersion: opts?.expectedVersion ?? defaultExpectedVersion,
        expectedName: opts?.expectedName ?? defaultExpectedName,
        expectedManifestIntegrity:
          opts?.expectedManifestIntegrity ?? defaultExpectedManifestIntegrity,
      });
      const entryMeta = resolveManifestEntry(
        manifest,
        entryName,
        base,
        opts?.expectedApi ?? expectedApis[entryName]
      );
      if (!entryMeta.style) {
        return () => {};
      }
      const policy = opts?.styleReleasePolicy ?? defaultPolicy;
      const removeOnZero = shouldReleaseEntryStyle(entryName, policy);
      const styleIntegrity = resolveManifestFileIntegrity(
        manifest,
        entryMeta.style,
        opts?.verifyIntegrity ?? defaultVerify
      );
      const release = await acquireStylesheet(`${base}${entryMeta.style}`, styleIntegrity);
      return () => release(removeOnZero);
    },
    getStyleRefCount: async (entryName: BrowserEntryName) => {
      const manifest = await resolveBrowserManifest(base, defaultManifest, {
        expectedVersion: defaultExpectedVersion,
        expectedName: defaultExpectedName,
        expectedManifestIntegrity: defaultExpectedManifestIntegrity,
      });
      const entryMeta = manifest.entries[entryName];
      if (!entryMeta?.style) return 0;
      return getStylesheetRefCount(`${base}${entryMeta.style}`);
    },
    mountEntry: <THandle = any>(
      entryName: BrowserEntryName,
      container: HTMLElement,
      opts?: IMountBrowserEntryOptions
    ) =>
      mountBrowserEntry<THandle>(entryName, container, {
        manifest: defaultManifest,
        expectedVersion: defaultExpectedVersion,
        expectedName: defaultExpectedName,
        expectedManifestIntegrity: defaultExpectedManifestIntegrity,
        verifyIntegrity: defaultVerify,
        styleReleasePolicy: defaultPolicy,
        expectedApi: expectedApis[entryName],
        ...opts,
        baseUrl: base,
      }),
    mountDesigner: <THandle = any>(
      container: HTMLElement,
      opts: IMountBrowserDesignerOptions
    ) =>
      mountBrowserDesigner<THandle>(container, {
        manifest: defaultManifest,
        expectedVersion: defaultExpectedVersion,
        expectedName: defaultExpectedName,
        expectedManifestIntegrity: defaultExpectedManifestIntegrity,
        verifyIntegrity: defaultVerify,
        styleReleasePolicy: defaultPolicy,
        expectedApi: expectedApis[resolveEntryForMount(opts.type, opts.mode ?? 'workbench')],
        ...opts,
        baseUrl: base,
      }),
  };
}
