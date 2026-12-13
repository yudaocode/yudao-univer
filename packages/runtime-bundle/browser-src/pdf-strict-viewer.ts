import { ICommandService, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFArray, PDFDict, PDFDocument, PDFName } from 'pdf-lib';
import {
  applyPdfPrintBoxesAndPdfX,
  autoFixPdfAccessibilityUnit,
  buildOverlayImportCandidateSnapshot,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  convertPdfBytesToDocxBytes,
  convertPdfBytesToPptxBytes,
  convertPdfBytesToXlsxBytes,
  convertPdfUnitToCsv,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  createDefaultPdfUnitData,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  createPdfPortfolioBytes,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  exportPdfBytes,
  extractPdfPortfolioEntries,
  inspectPdfAccessibility,
  inspectPdfExportCapabilities,
  inspectPdfPreflight,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfjsAssetsConfig,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  type IPdfUnitData,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  PdfIoTargetError,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
  ReplacePdfSnapshotCommand,
  sanitizePdfBytes,
  sanitizePdfUnit,
  splitPdfBytesByRanges,
  splitPdfUnitByRanges,
  UNIVER_PDF_SCHEMA,
  UniverPdfsPlugin,
} from '@yudaocode/univer-pdfs';
import '@yudaocode/univer-pdfs/facade';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  configureBrowserPdfjs,
  createTrackedCMapReaderFactory,
  getBrowserPdfjsDocumentParams,
  type ICMapFailureRecord,
} from './pdfjs-assets';
import {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  cloneSnapshot,
  createDirtyBaselineScope,
  createIdempotentDispose,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
  throwIfBrowserAborted,
} from './shared-hooks';

export class BrowserPdfRuntimeError extends Error {
  readonly code: string;
  readonly details?: unknown;

  constructor(code: string, message: string, details?: unknown) {
    super(message);
    this.name = 'BrowserPdfRuntimeError';
    this.code = code;
    if (details !== undefined) {
      this.details = details;
    }
  }
}

export interface IPdfValidationProblem {
  code: string;
  message: string;
  pageId?: string;
  elementId?: string;
}

export type PdfSnapshotValidator = (
  snapshot: IPdfUnitData,
  context: { phase: 'view' | 'export' | 'inspect'; target: 'browser' | 'server' }
) => IPdfValidationProblem[];

export interface IBrowserPdfHostIo {
  importPdf?: (
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { signal?: AbortSignal }
  ) => Promise<unknown>;
  exportPdf?: (params: {
    snapshot: IPdfUnitData | null;
    data?: Record<string, unknown>;
    signal?: AbortSignal;
  }) => Promise<Uint8Array | ArrayBuffer | Blob>;
  browserFormats?: { import?: string[]; export?: string[] } | boolean;
  serverFormats?: { import?: string[]; export?: string[] };
}

const PDF_DATA_URI_PREFIX = 'data:application/pdf;base64,';
const DEFAULT_MAX_PDF_BYTES = 20 * 1024 * 1024;
const ACTIVE_ANNOT_SUBTYPES = new Set([
  'Link',
  'Widget',
  'Screen',
  'Movie',
  'Sound',
  'RichMedia',
  'FileAttachment',
  '3D',
]);

let pdfjsPromise: Promise<typeof import('pdfjs-dist')> | null = null;

export function ensureBundledPdfjs(
  assetOverrides?: Partial<IPdfjsAssetsConfig>
): Promise<typeof import('pdfjs-dist')> {
  if (!pdfjsPromise) {
    pdfjsPromise = import('pdfjs-dist')
      .then((pdfjs) => {
        configureBrowserPdfjs(pdfjs, assetOverrides);
        return pdfjs;
      })
      .catch((err) => {
        pdfjsPromise = null;
        throw new BrowserPdfRuntimeError('PDFJS_LOAD_FAILED', `PDF 渲染引擎加载失败：${err?.message || String(err)}`);
      });
  } else if (assetOverrides) {
    void pdfjsPromise.then((pdfjs) => configureBrowserPdfjs(pdfjs, assetOverrides));
  }
  return pdfjsPromise;
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

export function dataUriToBytes(dataUri: string): Uint8Array {
  const comma = dataUri.indexOf(',');
  const binary = atob(comma >= 0 ? dataUri.slice(comma + 1) : dataUri);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export async function toUint8Bytes(input: unknown, label = 'PDF'): Promise<Uint8Array> {
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  if (typeof Blob !== 'undefined' && input instanceof Blob) {
    return new Uint8Array(await input.arrayBuffer());
  }
  throw new BrowserPdfRuntimeError('INVALID_INPUT', `${label} 必须是 File、Blob、ArrayBuffer 或 Uint8Array`);
}

export function hasPdfMagicHeader(bytes: Uint8Array): boolean {
  const limit = Math.min(bytes.length - 5, 1024);
  for (let i = 0; i <= limit; i++) {
    if (
      bytes[i] === 0x25 &&
      bytes[i + 1] === 0x50 &&
      bytes[i + 2] === 0x44 &&
      bytes[i + 3] === 0x46 &&
      bytes[i + 4] === 0x2d
    ) {
      return true;
    }
  }
  return false;
}

export async function ensurePdfBinary(output: unknown, label = '服务端导出'): Promise<Uint8Array> {
  if (output == null || (typeof output !== 'object' && typeof output !== 'string')) {
    throw new BrowserPdfRuntimeError('SERVER_RESULT_INVALID', `${label}没有返回有效 PDF 二进制`);
  }
  if (typeof output === 'string') {
    throw new BrowserPdfRuntimeError(
      'SERVER_RESULT_INVALID',
      `${label}返回了文本而非 PDF 二进制：${output.slice(0, 200)}`
    );
  }
  const bytes = await toUint8Bytes(output, `${label}结果`);
  if (!hasPdfMagicHeader(bytes)) {
    let preview = '';
    try {
      preview = new TextDecoder().decode(bytes.subarray(0, 200)).replace(/\s+/g, ' ').trim();
    } catch {
      preview = '';
    }
    throw new BrowserPdfRuntimeError(
      'SERVER_RESULT_NOT_PDF',
      `${label}返回的不是有效 PDF 文件：${preview || `${bytes.length} 字节`}`
    );
  }
  return bytes;
}

export async function pdfSourceToBytes(input: unknown, label = '传入的 PDF'): Promise<Uint8Array> {
  if (typeof input !== 'string') {
    return ensurePdfBinary(input, label);
  }
  const trimmed = input.trim();
  const base64 = trimmed.startsWith(PDF_DATA_URI_PREFIX)
    ? trimmed.slice(PDF_DATA_URI_PREFIX.length)
    : trimmed;
  let bytes: Uint8Array;
  try {
    bytes = dataUriToBytes(base64);
  } catch {
    throw new BrowserPdfRuntimeError('INVALID_INPUT', `${label}不是合法的 Base64 字符串`);
  }
  if (!hasPdfMagicHeader(bytes)) {
    throw new BrowserPdfRuntimeError('NOT_PDF', `${label}解码后不是合法的 PDF 文件`);
  }
  return bytes;
}

export function assertValidPdfSnapshot(snapshot: unknown, label = 'PDF 模板快照'): asserts snapshot is IPdfUnitData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserPdfRuntimeError('SNAPSHOT_INVALID', `${label}不是有效对象（若为 JSON 字符串请先解析）`);
  }
  const s = snapshot as Partial<IPdfUnitData>;
  if (s.schema !== UNIVER_PDF_SCHEMA) {
    throw new BrowserPdfRuntimeError(
      'SNAPSHOT_INVALID',
      `${label}的 schema 为 ${JSON.stringify(s.schema)}，应为 ${UNIVER_PDF_SCHEMA}`
    );
  }
  const doc = s.document;
  if (!doc || !Array.isArray(doc.pageOrder) || doc.pageOrder.length === 0 || !doc.pages || !doc.pageSize) {
    throw new BrowserPdfRuntimeError('SNAPSHOT_INVALID', `${label}缺少有效的 document 页面结构`);
  }
  const missing = doc.pageOrder.filter((id) => !doc.pages[id]);
  if (missing.length > 0) {
    throw new BrowserPdfRuntimeError('SNAPSHOT_INVALID', `${label}引用了不存在的页面：${missing.join('、')}`);
  }
  if (!s.editState || typeof s.editState.elementsByPage !== 'object') {
    throw new BrowserPdfRuntimeError('SNAPSHOT_INVALID', `${label}缺少 editState.elementsByPage`);
  }
}

function stripPdfActiveContent(doc: PDFDocument): string[] {
  const removed: string[] = [];
  const catalog = doc.catalog;
  for (const key of ['OpenAction', 'AA', 'URI']) {
    if (catalog.has(PDFName.of(key))) {
      catalog.delete(PDFName.of(key));
      removed.push(key === 'OpenAction' ? '打开文档动作' : key === 'AA' ? '附加动作' : '文档链接基址');
    }
  }
  const names = catalog.lookupMaybe(PDFName.of('Names'), PDFDict);
  if (names) {
    if (names.has(PDFName.of('JavaScript'))) {
      names.delete(PDFName.of('JavaScript'));
      removed.push('内嵌 JavaScript 脚本');
    }
    if (names.has(PDFName.of('EmbeddedFiles'))) {
      names.delete(PDFName.of('EmbeddedFiles'));
      removed.push('内嵌附件');
    }
  }
  let actions = 0;
  let annots = 0;
  for (const page of doc.getPages()) {
    const node = page.node;
    if (node.has(PDFName.of('AA'))) {
      node.delete(PDFName.of('AA'));
      actions++;
    }
    const list = node.lookupMaybe(PDFName.of('Annots'), PDFArray);
    if (!list) continue;
    const kept = [];
    for (let i = 0; i < list.size(); i++) {
      const ref = list.get(i);
      const annot = list.lookupMaybe(i, PDFDict);
      if (!annot) continue;
      const subtype = annot.lookupMaybe(PDFName.of('Subtype'), PDFName);
      if (subtype && ACTIVE_ANNOT_SUBTYPES.has(subtype.decodeText())) {
        annots++;
        continue;
      }
      for (const k of ['A', 'AA']) {
        if (annot.has(PDFName.of(k))) {
          annot.delete(PDFName.of(k));
          actions++;
        }
      }
      kept.push(ref);
    }
    if (kept.length !== list.size()) {
      if (kept.length > 0) node.set(PDFName.of('Annots'), doc.context.obj(kept));
      else node.delete(PDFName.of('Annots'));
    }
  }
  if (annots > 0) removed.push(`交互批注/链接 ${annots} 处`);
  if (actions > 0) removed.push(`页面附加动作 ${actions} 处`);
  return removed;
}

export async function decodePdfBaseOverlay(
  input: unknown,
  fileName?: string,
  options?: {
    maxBytes?: number;
    stripActiveContent?: boolean;
    flattenAcroForm?: boolean;
    rejectRotatedOrCroppedPages?: boolean;
  }
): Promise<{
  snapshot: IPdfUnitData;
  outcome: {
    mode: 'overlay';
    sourceDocumentRef: {
      id: string;
      fileName: string;
      mimeType: 'application/pdf';
      dataUri: string;
      pageCount: number;
    };
    pageSizes: Array<{ width: number; height: number; preset: 'CUSTOM' }>;
  };
  warnings: string[];
}> {
  const bytes = await toUint8Bytes(input);
  const name = fileName || (input as { name?: string })?.name || 'imported.pdf';
  const maxBytes = options?.maxBytes ?? DEFAULT_MAX_PDF_BYTES;
  if (bytes.length === 0) {
    throw new BrowserPdfRuntimeError('PDF_EMPTY', `${name} 是空文件`);
  }
  if (bytes.length > maxBytes) {
    throw new BrowserPdfRuntimeError(
      'PDF_TOO_LARGE',
      `${name} 大小为 ${(bytes.length / 1048576).toFixed(1)} MB，超过浏览器导入上限 ${(maxBytes / 1048576).toFixed(0)} MB`
    );
  }
  if (!hasPdfMagicHeader(bytes)) {
    throw new BrowserPdfRuntimeError('NOT_PDF', `${name} 不是合法的 PDF 文件`);
  }
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(bytes, { updateMetadata: false });
  } catch (err: any) {
    if (/encrypt/i.test(err?.message || '')) {
      throw new BrowserPdfRuntimeError('PDF_ENCRYPTED', `${name} 已加密，请先解除密码保护后再导入`);
    }
    throw new BrowserPdfRuntimeError('PDF_BROKEN', `${name} 无法解析：${err?.message || String(err)}`);
  }
  const pages = doc.getPages();
  if (pages.length === 0) {
    throw new BrowserPdfRuntimeError('PDF_EMPTY', `${name} 不包含任何页面`);
  }
  const pageProblems: string[] = [];
  const pageSizes = pages.map((page, idx) => {
    const media = page.getMediaBox();
    const crop = page.getCropBox();
    const rot = ((page.getRotation().angle % 360) + 360) % 360;
    if (options?.rejectRotatedOrCroppedPages) {
      if (rot !== 0) pageProblems.push(`第 ${idx + 1} 页包含旋转 ${rot}°`);
      if (Math.abs(media.x) > 0.01 || Math.abs(media.y) > 0.01) {
        pageProblems.push(`第 ${idx + 1} 页页面框原点非 (0, 0)`);
      }
      if (
        Math.abs(media.x - crop.x) >= 0.01 ||
        Math.abs(media.y - crop.y) >= 0.01 ||
        Math.abs(media.width - crop.width) >= 0.01 ||
        Math.abs(media.height - crop.height) >= 0.01
      ) {
        pageProblems.push(`第 ${idx + 1} 页裁剪框与页面框不一致`);
      }
    }
    return {
      width: Math.round(media.width * 100) / 100,
      height: Math.round(media.height * 100) / 100,
      preset: 'CUSTOM' as const,
    };
  });
  if (pageProblems.length > 0) {
    throw new BrowserPdfRuntimeError(
      'PDF_PAGE_UNSUPPORTED',
      `${name} 页面不可直接作为底图：${pageProblems.slice(0, 5).join('；')}`
    );
  }

  const warnings: string[] = [];
  let modified = false;
  if (options?.flattenAcroForm && doc.catalog.has(PDFName.of('AcroForm'))) {
    const form = doc.getForm();
    const count = form.getFields().length;
    if (count > 0) {
      try {
        form.flatten();
      } catch (err: any) {
        throw new BrowserPdfRuntimeError(
          'PDF_FORM_FLATTEN',
          `${name} 中的 ${count} 个表单域无法固化为底图（${err?.message || String(err)}）`
        );
      }
      warnings.push(`已将 ${count} 个表单域固化为底图`);
    }
    doc.catalog.delete(PDFName.of('AcroForm'));
    modified = true;
  }
  if (options?.stripActiveContent !== false) {
    const removed = stripPdfActiveContent(doc);
    if (removed.length > 0) {
      warnings.push(...removed.map((item) => `已清理${item}`));
      modified = true;
    }
  }
  const finalBytes = modified ? await doc.save({ updateFieldAppearances: false }) : bytes;
  const outcome = {
    mode: 'overlay' as const,
    sourceDocumentRef: {
      id: `src-${Math.random().toString(36).slice(2, 10)}`,
      fileName: name,
      mimeType: 'application/pdf' as const,
      dataUri: PDF_DATA_URI_PREFIX + bytesToBase64(finalBytes),
      pageCount: pageSizes.length,
    },
    pageSizes,
  };
  const snapshot = buildOverlayImportCandidateSnapshot(
    createDefaultPdfUnitData({ id: 'pdf-1', name }),
    outcome
  );
  return {
    snapshot,
    outcome,
    warnings,
  };
}

export {
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
};

export function mergeBrowserRenderOptions(
  render?: IPdfBrowserRenderOptions,
  cjkTextMode?: PdfCjkTextMode
): IPdfBrowserRenderOptions | undefined {
  if (!render && cjkTextMode === undefined) {
    return undefined;
  }
  const merged: IPdfBrowserRenderOptions = {
    ...(render ?? {}),
  };
  if (merged.cjkTextMode === undefined && cjkTextMode !== undefined) {
    merged.cjkTextMode = cjkTextMode;
  }
  if (render?.fonts) {
    merged.fonts = render.fonts.map((entry) => ({ ...entry }));
  }
  return merged;
}

export interface IEncodePdfFromSnapshotOptions {
  data?: Record<string, unknown>;
  validator?: PdfSnapshotValidator;
  cjkTextMode?: PdfCjkTextMode;
  render?: IPdfBrowserRenderOptions;
  stripSampleDataWhenNoData?: boolean;
  phase?: 'view' | 'export';
}

export async function encodePdfFromSnapshot(
  snapshot: IPdfUnitData,
  options?: IEncodePdfFromSnapshotOptions
): Promise<Uint8Array> {
  assertValidPdfSnapshot(snapshot);
  if (options?.validator) {
    const problems = options.validator(snapshot, { phase: options.phase ?? 'export', target: 'browser' });
    if (problems.length > 0) {
      throw new BrowserPdfRuntimeError(
        'VALIDATION_FAILED',
        `模板包含当前运行契约不允许的项：\n${problems.map((p) => `· ${p.message}`).join('\n')}`,
        problems
      );
    }
  }
  const prepared = cloneSnapshot(snapshot);
  if (options?.stripSampleDataWhenNoData && options.data === undefined && prepared.metadata) {
    delete prepared.metadata.sampleData;
  }
  const mergedRender = mergeBrowserRenderOptions(options?.render, options?.cjkTextMode);
  return exportPdfBytes(prepared, options?.data, {
    ...(options?.cjkTextMode !== undefined ? { cjkTextMode: options.cjkTextMode } : {}),
    ...(mergedRender !== undefined ? { render: mergedRender } : {}),
  });
}

export const browserPdfIo = {
  encodePdf: encodePdfFromSnapshot,
  decodePdf: decodePdfBaseOverlay,
  splitPdfUnit: splitPdfUnitByRanges,
  splitPdfBytes: splitPdfBytesByRanges,
  encodePptxFromUnit: convertPdfUnitToPptxBytes,
  encodePptxFromPdfBytes: convertPdfBytesToPptxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  convertPdfBytesToXlsxBytes,
  convertPdfUnitToDocxBytes,
  convertPdfBytesToDocxBytes,
  convertPdfUnitToCsv,
  sanitizePdfBytes,
  sanitizePdfUnit,
  inspectPdfAccessibility,
  autoFixPdfAccessibilityUnit,
  createPdfPortfolioBytes,
  extractPdfPortfolioEntries,
  inspectPdfPreflight,
  applyPdfPrintBoxesAndPdfX,
  inspectPdf: (snapshot: IPdfUnitData) => inspectPdfExportCapabilities(snapshot),
  calculateTableRowCapacity: calculatePdfTableRowCapacity,
  clearFontUrlCache: clearPdfFontUrlCache,
  createCjkFontSources: createPdfCjkFontSources,
  createFidelitySamples: createPdfBrowserFidelitySamples,
  createFidelityExpectations: createPdfBrowserFidelityExpectations,
};

const PAGE_GAP_PX = 16;
const SIDE_PADDING_PX = 24;
const MAX_FIT_SCALE = 1.5;

export function createStrictPdfCanvasViewer(
  container: HTMLElement,
  pdfjsAssets?: Partial<IPdfjsAssetsConfig>
) {
  const root = document.createElement('div');
  root.className = 'yudao-pdf-strict-viewer';
  root.setAttribute('role', 'document');
  root.setAttribute('aria-readonly', 'true');
  root.tabIndex = 0;
  const pagesBox = document.createElement('div');
  pagesBox.className = 'yudao-pdf-strict-viewer__pages';
  root.appendChild(pagesBox);
  container.appendChild(root);

  let loadingTask: any = null;
  let cMapFailures: ICMapFailureRecord[] = [];
  let pages: Array<{
    el: HTMLDivElement;
    page: any;
    index: number;
    base: { width: number; height: number };
    rendered: boolean;
    task: any;
    scale: number;
  }> = [];
  let zoom = 1;
  let generation = 0;
  let disposed = false;
  let resizeTimer: ReturnType<typeof setTimeout> | null = null;

  async function renderPageItem(item: (typeof pages)[number], gen: number) {
    item.rendered = true;
    const dpr = typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1;
    const viewport = item.page.getViewport({ scale: item.scale * dpr });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);
    canvas.style.width = '100%';
    canvas.style.height = '100%';
    const ctx = canvas.getContext('2d');
    const task = item.page.render({ canvasContext: ctx, viewport });
    item.task = task;
    try {
      await task.promise;
      if (cMapFailures.length > 0) {
        const f = cMapFailures[0];
        throw new BrowserPdfRuntimeError(
          'CMAP_LOAD_FAILED',
          `PDF 中文字体 CMap 资源加载失败（${f.name}：${f.url || '未配置 cMapUrl'}，${f.reason}）`,
          { failures: cMapFailures.slice() }
        );
      }
    } catch (err: any) {
      if (err?.name === 'RenderingCancelledException') return;
      item.el.classList.add('is-error');
      item.el.textContent = `第 ${item.index + 1} 页渲染失败：${err?.message || String(err)}`;
      return;
    } finally {
      if (item.task === task) item.task = null;
    }
    if (gen !== generation || disposed) return;
    item.el.replaceChildren(canvas);
    item.el.classList.remove('is-loading');
  }

  const observer = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const found = pages.find((p) => p.el === entry.target);
        if (found && !found.rendered) {
          void renderPageItem(found, generation);
        }
      }
    },
    { root, rootMargin: '800px 0px' }
  );

  const computeFitScale = () => {
    const widest = Math.max(...pages.map((p) => p.base.width), 1);
    const available = Math.max((root.clientWidth || 760) - SIDE_PADDING_PX * 2, 160);
    return Math.min(MAX_FIT_SCALE, available / widest) * zoom;
  };

  const relayout = () => {
    if (pages.length === 0) return;
    const scale = computeFitScale();
    generation++;
    for (const item of pages) {
      if (item.task) item.task.cancel();
      item.task = null;
      item.rendered = false;
      item.scale = scale;
      item.el.style.width = `${Math.floor(item.base.width * scale)}px`;
      item.el.style.height = `${Math.floor(item.base.height * scale)}px`;
    }
    for (const item of pages) {
      observer.unobserve(item.el);
      observer.observe(item.el);
    }
  };

  const releaseDoc = async () => {
    for (const item of pages) {
      if (item.task) item.task.cancel();
      observer.unobserve(item.el);
    }
    pages = [];
    pagesBox.replaceChildren();
    const task = loadingTask;
    loadingTask = null;
    if (task && typeof task.destroy === 'function') {
      await task.destroy().catch(() => {});
    }
  };

  const resizeObserver = new ResizeObserver(() => {
    if (resizeTimer) clearTimeout(resizeTimer);
    resizeTimer = setTimeout(relayout, 120);
  });
  resizeObserver.observe(root);

  return {
    root,
    async show(bytes: Uint8Array): Promise<number> {
      const pdfjs = await ensureBundledPdfjs(pdfjsAssets);
      if (disposed) return 0;
      await releaseDoc();
      const docParams = getBrowserPdfjsDocumentParams(pdfjsAssets);
      const localCMapFailures: ICMapFailureRecord[] = [];
      cMapFailures = localCMapFailures;
      const CMapReaderFactory = createTrackedCMapReaderFactory(
        docParams.cMapUrl,
        docParams.cMapPacked,
        localCMapFailures
      );
      const task = pdfjs.getDocument({
        data: bytes.slice(),
        enableXfa: false,
        ...docParams,
        CMapReaderFactory,
      } as any);
      loadingTask = task;
      let loaded: any;
      try {
        loaded = await task.promise;
      } catch (err: any) {
        if (localCMapFailures.length > 0) {
          const f = localCMapFailures[0];
          throw new BrowserPdfRuntimeError(
            'CMAP_LOAD_FAILED',
            `PDF 中文字体 CMap 资源加载失败（${f.name}：${f.url || '未配置 cMapUrl'}，${f.reason}）`,
            { failures: localCMapFailures.slice() }
          );
        }
        throw new BrowserPdfRuntimeError('PDF_RENDER_FAILED', `PDF 无法渲染：${err?.message || String(err)}`);
      }
      if (disposed || loadingTask !== task) {
        await task.destroy?.().catch(() => {});
        return 0;
      }
      const nextPages: typeof pages = [];
      for (let i = 1; i <= loaded.numPages; i++) {
        const page = await loaded.getPage(i);
        const vp = page.getViewport({ scale: 1 });
        const el = document.createElement('div');
        el.className = 'yudao-pdf-strict-viewer__page is-loading';
        el.dataset.page = String(i);
        el.setAttribute('aria-label', `第 ${i} 页`);
        el.style.marginBottom = `${PAGE_GAP_PX}px`;
        nextPages.push({
          el,
          page,
          index: i - 1,
          base: { width: vp.width, height: vp.height },
          rendered: false,
          task: null,
          scale: 1,
        });
      }
      if (nextPages.length > 0 && typeof nextPages[0].page?.getOperatorList === 'function') {
        await nextPages[0].page.getOperatorList();
        if (localCMapFailures.length > 0) {
          const f = localCMapFailures[0];
          await task.destroy?.().catch(() => {});
          loadingTask = null;
          throw new BrowserPdfRuntimeError(
            'CMAP_LOAD_FAILED',
            `PDF 中文字体 CMap 资源加载失败（${f.name}：${f.url || '未配置 cMapUrl'}，${f.reason}）`,
            { failures: localCMapFailures.slice() }
          );
        }
      }
      if (disposed || loadingTask !== task) return 0;
      pages = nextPages;
      pagesBox.replaceChildren(...nextPages.map((p) => p.el));
      root.scrollTop = 0;
      relayout();
      return nextPages.length;
    },
    setZoom(value: number): number {
      const next = Number(value);
      if (!(next > 0)) {
        throw new BrowserPdfRuntimeError('INVALID_INPUT', '缩放比例必须大于 0');
      }
      zoom = Math.min(Math.max(next, 0.25), 4);
      relayout();
      return zoom;
    },
    getZoom: () => zoom,
    getPageCount: () => pages.length,
    async dispose(): Promise<void> {
      if (disposed) return;
      disposed = true;
      if (resizeTimer) clearTimeout(resizeTimer);
      resizeObserver.disconnect();
      observer.disconnect();
      await releaseDoc();
      root.remove();
    },
  };
}

export interface IMountStrictPdfViewOptions {
  pdf?: Uint8Array | ArrayBuffer | Blob | string;
  snapshot?: IPdfUnitData;
  data?: Record<string, unknown>;
  cjkTextMode?: PdfCjkTextMode;
  render?: IPdfBrowserRenderOptions;
  io?: IBrowserPdfHostIo;
  defaultIoTarget?: 'auto' | 'browser' | 'server';
  requireExplicitIoTarget?: boolean;
  validator?: PdfSnapshotValidator;
  stripSampleDataWhenNoData?: boolean;
  pdfjsAssets?: Partial<IPdfjsAssetsConfig>;
}

export interface IStrictPdfPreparedState {
  snapshot: IPdfUnitData | null;
  bytes: Uint8Array;
  source: 'pdf' | 'snapshot';
  cjkTextMode?: PdfCjkTextMode;
  render?: IPdfBrowserRenderOptions;
}

export async function mountStrictPdfView(
  container: HTMLElement,
  options: IMountStrictPdfViewOptions = {},
  preparedState?: IStrictPdfPreparedState
) {
  const resolveViewState = async (
    src: Pick<IMountStrictPdfViewOptions, 'pdf' | 'snapshot' | 'data' | 'cjkTextMode' | 'render'>
  ): Promise<IStrictPdfPreparedState> => {
    if (src.pdf != null) {
      const snap = src.snapshot == null ? null : cloneSnapshot(src.snapshot);
      if (snap) assertValidPdfSnapshot(snap, '附带的 PDF 快照');
      return {
        snapshot: snap,
        bytes: await pdfSourceToBytes(src.pdf),
        source: 'pdf',
        cjkTextMode: src.cjkTextMode ?? options.cjkTextMode,
        render: src.render ?? options.render,
      };
    }
    if (src.snapshot == null) {
      throw new BrowserPdfRuntimeError(
        'VIEW_SOURCE_REQUIRED',
        '只读 PDF 查看器需要传入 pdf（PDF 二进制或 Base64）或 snapshot（PDF 模板快照）'
      );
    }
    const snap = cloneSnapshot(src.snapshot);
    const effectiveCjkMode = src.cjkTextMode ?? options.cjkTextMode;
    const effectiveRender = src.render ?? options.render;
    const bytes = await encodePdfFromSnapshot(snap, {
      data: src.data,
      validator: options.validator,
      stripSampleDataWhenNoData: options.stripSampleDataWhenNoData,
      cjkTextMode: effectiveCjkMode,
      render: effectiveRender,
      phase: 'view',
    });
    return {
      snapshot: snap,
      bytes,
      source: 'snapshot',
      cjkTextMode: effectiveCjkMode,
      render: effectiveRender,
    };
  };

  const state: IStrictPdfPreparedState = preparedState
    ? {
        ...preparedState,
        cjkTextMode: preparedState.cjkTextMode ?? options.cjkTextMode,
        render: preparedState.render ?? options.render,
      }
    : await resolveViewState(options);
  const viewer = createStrictPdfCanvasViewer(container, options.pdfjsAssets);
  try {
    await viewer.show(state.bytes);
  } catch (err) {
    await viewer.dispose();
    throw err;
  }

  const rejectReadonly = (action: string): never => {
    throw new BrowserPdfRuntimeError('READONLY', `只读查看模式不允许${action}`);
  };

  const baselineScope = createDirtyBaselineScope({ readOnly: true });

  installSharedRuntimeFacade();
  const headlessUniver = new Univer();
  headlessUniver.registerPlugin(UniverPdfsPlugin, {
    defaultDisplayUnit: 'mm',
    defaultIoTarget: options.defaultIoTarget,
  });
  const headlessUniverAPI = FUniver.newAPI(headlessUniver) as any;
  const initialHeadlessData = cloneSnapshot(
    state.snapshot ?? createDefaultPdfUnitData({ id: 'pdf-view-1', name: '' })
  );
  initialHeadlessData.editState = {
    ...(initialHeadlessData.editState ?? { elementsByPage: {}, elementOrderByPage: {} }),
    interactionMode: 'pan',
  } as IPdfUnitData['editState'];
  const headlessPdf = headlessUniverAPI.createPdf(initialHeadlessData);
  headlessPdf?.setInteractionMode?.('pan');
  const headlessUnitId: string = headlessPdf?.getId?.() ?? initialHeadlessData.id;
  const syncHeadlessPdfSnapshot = (nextSnap: IPdfUnitData | null) => {
    if (!nextSnap) return;
    try {
      const synced = cloneSnapshot(nextSnap);
      synced.editState = {
        ...(synced.editState ?? { elementsByPage: {}, elementOrderByPage: {} }),
        interactionMode: 'pan',
      } as IPdfUnitData['editState'];
      headlessUniver.__getInjector().get(ICommandService).syncExecuteCommand(
        ReplacePdfSnapshotCommand.id,
        {
          unitId: headlessUnitId,
          snapshot: synced,
        }
      );
      headlessUniverAPI.getActivePdf?.()?.setInteractionMode?.('pan');
    } catch {
      // Ignore sync failure on detached/raw bytes view
    }
  };

  const handle = {
    type: 'pdf' as const,
    get mode() {
      return 'view' as const;
    },
    get univer() {
      return headlessUniver;
    },
    get univerAPI() {
      return headlessUniverAPI;
    },
    getSnapshot: () => cloneSnapshot(state.snapshot),
    getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IPdfUnitData | null> => ({
      snapshot: cloneSnapshot(state.snapshot),
      saveToken: baselineScope.captureSaveToken(),
    }),
    captureSaveToken: () => baselineScope.captureSaveToken(),
    async loadSnapshot(
      snapshot: IPdfUnitData,
      data?: Record<string, unknown>,
      loadOptions?: { cjkTextMode?: PdfCjkTextMode; render?: IPdfBrowserRenderOptions }
    ) {
      const next = await resolveViewState({
        snapshot,
        data,
        cjkTextMode: loadOptions?.cjkTextMode ?? state.cjkTextMode,
        render: loadOptions?.render ?? state.render,
      });
      await viewer.show(next.bytes);
      Object.assign(state, next);
      syncHeadlessPdfSnapshot(state.snapshot);
      return cloneSnapshot(state.snapshot);
    },
    async loadPdf(pdf: Uint8Array | ArrayBuffer | Blob | string, snapshot?: IPdfUnitData) {
      const next = await resolveViewState({
        pdf,
        snapshot,
        cjkTextMode: state.cjkTextMode,
        render: state.render,
      });
      await viewer.show(next.bytes);
      Object.assign(state, next);
      syncHeadlessPdfSnapshot(state.snapshot);
      return viewer.getPageCount();
    },
    inspect() {
      if (!state.snapshot) return null;
      const base = inspectPdfExportCapabilities(state.snapshot);
      const problems = options.validator
        ? options.validator(state.snapshot, { phase: 'inspect', target: 'browser' })
        : [];
      return { ...base, problems };
    },
    async setMode(nextMode: string) {
      if (nextMode === 'view') return;
      throw new BrowserPdfRuntimeError(
        'MODE_NOT_IN_ENTRY',
        'pdf 只读查看入口不支持切换到编辑模式；如需可切换设计器请加载 pdf-workbench 入口'
      );
    },
    async exportFile(
      exportOptions: {
        target?: 'auto' | 'browser' | 'server';
        data?: Record<string, unknown>;
        cjkTextMode?: PdfCjkTextMode;
        render?: IPdfBrowserRenderOptions;
        signal?: AbortSignal;
      } = {}
    ) {
      throwIfBrowserAborted(exportOptions.signal);
      const rawTarget =
        exportOptions.target ??
        (options.requireExplicitIoTarget ? undefined : options.defaultIoTarget ?? 'browser');
      const target =
        rawTarget === 'auto'
          ? options.io?.exportPdf
            ? 'server'
            : 'browser'
          : rawTarget;
      if (target !== 'browser' && target !== 'server') {
        throw new BrowserPdfRuntimeError('TARGET_REQUIRED', '导出必须显式指定 target 为 browser 或 server');
      }
      if (target === 'browser') {
        const hasRenderOverride =
          exportOptions.data !== undefined ||
          exportOptions.render !== undefined ||
          exportOptions.cjkTextMode !== undefined;
        if (!state.snapshot) {
          if (state.source === 'pdf' && !hasRenderOverride) {
            return state.bytes.slice();
          }
          throw new BrowserPdfRuntimeError('NO_SNAPSHOT', '当前仅加载了服务端 PDF 字节，无模板快照可供浏览器重生成');
        }
        if (state.source === 'snapshot' && !hasRenderOverride) {
          return state.bytes.slice();
        }
        const generated = await encodePdfFromSnapshot(state.snapshot, {
          data: exportOptions.data,
          validator: options.validator,
          stripSampleDataWhenNoData: options.stripSampleDataWhenNoData,
          cjkTextMode: exportOptions.cjkTextMode ?? state.cjkTextMode ?? options.cjkTextMode,
          render: exportOptions.render ?? state.render ?? options.render,
          phase: 'export',
        });
        throwIfBrowserAborted(exportOptions.signal);
        return generated;
      }
      if (!options.io?.exportPdf) {
        throw new PdfIoTargetError('宿主未配置服务端导出钩子 io.exportPdf，拒绝静默回退到浏览器导出');
      }
      const serverRes = await options.io.exportPdf({
        snapshot: cloneSnapshot(state.snapshot),
        data: exportOptions.data,
        signal: exportOptions.signal,
      });
      throwIfBrowserAborted(exportOptions.signal);
      return ensurePdfBinary(serverRes);
    },
    importFile: async () => rejectReadonly('导入'),
    save: async () => rejectReadonly('保存'),
    isDirty: () => baselineScope.isDirty(),
    markSaved: (token?: BrowserSaveToken, saveOptions?: IMarkSavedOptions) =>
      baselineScope.markSaved(token, saveOptions),
    onDirtyChange: (listener: (dirty: boolean) => void) => baselineScope.onDirtyChange(listener),
    setZoom: (value: number) => viewer.setZoom(value),
    getZoom: () => viewer.getZoom(),
    getPageCount: () => viewer.getPageCount(),
    dispose: createIdempotentDispose(async () => {
      await viewer.dispose();
      try {
        headlessUniver.dispose();
      } catch {
        // Ignore idempotent Univer disposal errors
      }
    }),
  };

  Object.defineProperty(handle, '_prepared', {
    value: (): IStrictPdfPreparedState => ({
      snapshot: cloneSnapshot(state.snapshot),
      bytes: state.bytes,
      source: state.source,
      cjkTextMode: state.cjkTextMode,
      render: state.render,
    }),
  });

  return handle;
}
