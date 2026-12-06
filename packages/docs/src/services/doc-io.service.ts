import {
  createIdentifier,
  Disposable,
  type DocumentDataModel,
  type IDisposable,
  type IDocumentData,
  IUniverInstanceService,
  Optional,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  exportDocToOdtBytes,
  exportDocToRtf,
  importHtmlToDocData,
  importLegacyDocBytes,
  importOdtBytes,
} from '../exporter/doc-legacy-compat';
import {
  exportDocToMarkdown,
  importMarkdownToDocData,
} from '../exporter/doc-markdown';
import {
  exportDocToPdfBytes,
  type IDocPdfExportOptions,
} from '../exporter/doc-pdf-exporter';
import {
  exportDocHtmlString,
  exportDocxBytes,
  parseDocxBytesWithReport,
} from '../exporter/docx-exporter';
import type {
  IDocBeforeSaveEvent,
  IDocImportWarning,
  IDocSavedEvent,
} from '../types/doc-sdt';
import { buildStructuredDocData, fillDatasetIntoDocSnapshot } from '../utils/doc-sdt-utils';

export type DocExportFormat =
  | 'docx'
  | 'html'
  | 'pdf'
  | 'json'
  | 'rtf'
  | 'odt'
  | 'doc'
  | 'md'
  | 'txt';

export const DOC_IO_CAPABILITY_FORMATS = [
  'docx',
  'doc',
  'rtf',
  'odt',
  'md',
  'html',
  'pdf',
  'txt',
  'json',
] as const;

export type DocIoCapabilityFormat = (typeof DOC_IO_CAPABILITY_FORMATS)[number];

/**
 * Per-operation IO execution target:
 * - `'auto'` (default): uses `'server'` when a server adapter hook supports the format, otherwise `'browser'`
 * - `'browser'`: forces local browser engine (zero upload; never silently falls back to server on error)
 * - `'server'`: forces backend adapter hook (throws `DocIoTargetError` if not configured; never silently falls back to browser)
 */
export type DocIoTarget = 'auto' | 'browser' | 'server';

export class DocIoTargetError extends Error {
  readonly code = 'SERVER_ADAPTER_NOT_CONFIGURED' as const;
  readonly target = 'server' as const;
  readonly suggestedFallback = 'browser' as const;

  constructor(message: string) {
    super(message);
    this.name = 'DocIoTargetError';
  }
}

export interface IDocIoFormatCapabilityEntry {
  browser: boolean;
  server: boolean;
  defaultTarget: 'browser' | 'server';
}

export interface IDocIoCapabilities {
  browser: {
    importDocx: true;
    exportDocx: true;
    importOdt: true;
    exportOdt: true;
    exportHtml: true;
    exportPdf: true;
    importMarkdown: true;
    exportMarkdown: true;
  };
  server: {
    adapterName: string;
    importDoc: boolean;
    exportDoc: boolean;
    onSave: boolean;
  };
  defaultIoTarget: DocIoTarget;
  recommendedDefaultTarget: 'server' | 'browser';
  formats: {
    import: Record<string, IDocIoFormatCapabilityEntry>;
    export: Record<string, IDocIoFormatCapabilityEntry>;
  };
}

export interface IDocImportOutcomeReport {
  snapshot: Partial<IDocumentData>;
  documentData: Partial<IDocumentData>;
  warnings: IDocImportWarning[];
  executedBy: 'browser' | 'server';
  fileName: string;
}

export interface IDocImportOptions {
  unitId?: string;
  target?: DocIoTarget;
  signal?: AbortSignal;
  password?: string;
}

export interface IDocImportContext {
  unitId?: string;
  signal?: AbortSignal;
  password?: string;
  defaultImport: (file: File) => Promise<Partial<IDocumentData>>;
}

export interface IDocExportOptions {
  unitId: string;
  snapshot: IDocumentData;
  format?: DocExportFormat;
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  password?: string;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

export interface IDocExportFromUnitOptions {
  unitId?: string;
  snapshot?: IDocumentData;
  format?: DocExportFormat;
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  password?: string;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

export interface IDocExportContext {
  unitId: string;
  snapshot: IDocumentData;
  format: DocExportFormat;
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  signal?: AbortSignal;
  defaultExport: () => Promise<Uint8Array>;
}

export interface IDocSaveContext {
  unitId: string;
  snapshot: IDocumentData;
}

export interface IDocAdapterImportEnvelope {
  snapshot?: Partial<IDocumentData>;
  documentData?: Partial<IDocumentData>;
  warnings?: Array<IDocImportWarning | string>;
}

export type DocAdapterImportResult = Partial<IDocumentData> | IDocAdapterImportEnvelope;

/**
 * Pluggable Import / Export / Save IO adapter for `@yudaocode/univer-docs`.
 * Built-in pure frontend engine supports `.docx` (with `<w:sdt>` Structured Document Tags),
 * `.html`, `.md`, `.pdf`, and `.json` out of the box; host apps can override any hook to delegate to backend APIs.
 */
export interface IDocIoAdapter {
  name?: string;
  defaultIoTarget?: DocIoTarget;
  browserFormats?: { import?: string[]; export?: string[] } | boolean;
  serverFormats?: { import?: string[]; export?: string[] };
  importDoc?: (file: File, context: IDocImportContext) => Promise<DocAdapterImportResult>;
  exportDoc?: (context: IDocExportContext) => Promise<Uint8Array | ArrayBuffer | Blob>;
  onSave?: (context: IDocSaveContext) => Promise<void> | void;
}

export interface IDocIoService {
  readonly adapter$: Observable<IDocIoAdapter>;
  readonly saved$: Observable<IDocSavedEvent>;
  getAdapter(): IDocIoAdapter;
  setAdapter(adapter: IDocIoAdapter): void;
  getDefaultIoTarget(): DocIoTarget;
  setDefaultIoTarget(target: DocIoTarget): void;
  getIoCapabilities(): IDocIoCapabilities;
  onBeforeSave(
    cb: (ev: IDocBeforeSaveEvent) => void | boolean | Promise<void | boolean>,
    unitId?: string
  ): IDisposable;
  onSaved(cb: (ev: IDocSavedEvent) => void, unitId?: string): IDisposable;
  importDoc(
    file: File,
    unitId?: string,
    options?: Omit<IDocImportOptions, 'unitId'>
  ): Promise<Partial<IDocumentData>>;
  importDocWithReport(file: File, options?: IDocImportOptions): Promise<IDocImportOutcomeReport>;
  exportDoc(params: IDocExportOptions): Promise<Uint8Array>;
  exportDocFromUnit(
    unitIdOrParams?: string | IDocExportFromUnitOptions,
    options?: Omit<IDocExportFromUnitOptions, 'unitId'>
  ): Promise<Uint8Array>;
  saveToHost(context: IDocSaveContext): Promise<boolean>;
}

export const IDocIoService = createIdentifier<IDocIoService>('yudao.univer-docs.io.service');

export function createDocAbortError(signal?: AbortSignal): Error {
  const reason = signal?.reason;
  if (reason instanceof Error && reason.name === 'AbortError') {
    return reason;
  }
  if (typeof DOMException !== 'undefined') {
    return new DOMException('The operation was aborted.', 'AbortError');
  }
  const err = new Error('The operation was aborted.');
  err.name = 'AbortError';
  return err;
}

function throwIfDocIoAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw createDocAbortError(signal);
  }
}

async function runWithAbortSignal<T>(
  executor: () => Promise<T>,
  signal?: AbortSignal
): Promise<T> {
  throwIfDocIoAborted(signal);
  if (!signal) {
    return executor();
  }
  let onAbort: (() => void) | undefined;
  const abortPromise = new Promise<never>((_, reject) => {
    onAbort = () => reject(createDocAbortError(signal));
    if (signal.aborted) {
      onAbort();
      return;
    }
    signal.addEventListener('abort', onAbort, { once: true });
  });
  try {
    const result = await Promise.race([executor(), abortPromise]);
    throwIfDocIoAborted(signal);
    return result;
  } finally {
    if (onAbort) {
      signal.removeEventListener('abort', onAbort);
    }
  }
}

async function normalizeToUint8Array(raw: Uint8Array | ArrayBuffer | Blob): Promise<Uint8Array> {
  if (raw instanceof Uint8Array) return raw;
  if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
  return new Uint8Array(await raw.arrayBuffer());
}

const DEFAULT_BROWSER_IMPORT_SET = new Set<string>([
  'docx',
  'doc',
  'rtf',
  'odt',
  'md',
  'html',
  'txt',
  'json',
]);

const DEFAULT_BROWSER_EXPORT_SET = new Set<string>([
  'docx',
  'doc',
  'rtf',
  'odt',
  'md',
  'html',
  'pdf',
  'txt',
  'json',
]);

function normalizeFormatKey(raw: string): string {
  const lower = raw.trim().toLowerCase().replace(/^\./, '');
  if (lower === 'markdown') return 'md';
  if (lower === 'htm') return 'html';
  return lower;
}

function inferFormatFromFileName(fileName: string): string {
  const m = fileName.trim().toLowerCase().match(/\.([^.]+)$/);
  if (!m) return 'txt';
  return normalizeFormatKey(m[1]);
}

function normalizeImportWarnings(rawWarnings: unknown): IDocImportWarning[] {
  if (!Array.isArray(rawWarnings)) return [];
  return rawWarnings
    .map((item): IDocImportWarning | null => {
      if (typeof item === 'string') {
        const trimmed = item.trim();
        return trimmed ? { code: 'SERVER_IMPORT_WARNING', message: trimmed } : null;
      }
      if (item && typeof item === 'object' && typeof (item as IDocImportWarning).message === 'string') {
        const w = item as IDocImportWarning;
        return {
          code: w.code || 'SERVER_IMPORT_WARNING',
          message: w.message,
          ...(typeof w.count === 'number' ? { count: w.count } : {}),
        };
      }
      return null;
    })
    .filter((w): w is IDocImportWarning => w !== null);
}

function unwrapAdapterImportResult(rawResult: DocAdapterImportResult): {
  documentData: Partial<IDocumentData>;
  warnings: IDocImportWarning[];
} {
  if (
    rawResult &&
    typeof rawResult === 'object' &&
    !('body' in rawResult && (rawResult as Partial<IDocumentData>).body !== undefined) &&
    ('snapshot' in rawResult || 'documentData' in rawResult)
  ) {
    const env = rawResult as IDocAdapterImportEnvelope;
    const doc = (env.snapshot ?? env.documentData ?? {}) as Partial<IDocumentData>;
    const envWarnings = normalizeImportWarnings(env.warnings);
    const attachedWarnings = normalizeImportWarnings((doc as any)?.__importWarnings);
    return {
      documentData: doc,
      warnings: envWarnings.length > 0 ? envWarnings : attachedWarnings,
    };
  }
  const doc = (rawResult ?? {}) as Partial<IDocumentData>;
  const warnings = normalizeImportWarnings(
    (rawResult as any)?.warnings ?? (rawResult as any)?.__importWarnings
  );
  return { documentData: doc, warnings };
}

export class DocIoService extends Disposable implements IDocIoService {
  private readonly _adapter$ = new BehaviorSubject<IDocIoAdapter>({ name: 'frontend-default' });
  private readonly _saved$ = new Subject<IDocSavedEvent>();
  private _serviceDefaultIoTarget?: DocIoTarget;
  private _nextHookId = 1;
  private readonly _beforeSaveHooks = new Map<
    number,
    { unitId?: string; cb: (ev: IDocBeforeSaveEvent) => void | boolean | Promise<void | boolean> }
  >();
  private readonly _savedHooks = new Map<
    number,
    { unitId?: string; cb: (ev: IDocSavedEvent) => void }
  >();

  readonly adapter$ = this._adapter$.asObservable();
  readonly saved$ = this._saved$.asObservable();

  constructor(
    @Optional(IUniverInstanceService)
    private readonly _univerInstanceService?: IUniverInstanceService
  ) {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._beforeSaveHooks.clear();
        this._savedHooks.clear();
        this._saved$.complete();
        this._adapter$.complete();
      },
    });
  }

  onBeforeSave(
    cb: (ev: IDocBeforeSaveEvent) => void | boolean | Promise<void | boolean>,
    unitId?: string
  ): IDisposable {
    const id = this._nextHookId++;
    this._beforeSaveHooks.set(id, { unitId, cb });
    return {
      dispose: () => {
        this._beforeSaveHooks.delete(id);
      },
    };
  }

  onSaved(cb: (ev: IDocSavedEvent) => void, unitId?: string): IDisposable {
    const id = this._nextHookId++;
    this._savedHooks.set(id, { unitId, cb });
    return {
      dispose: () => {
        this._savedHooks.delete(id);
      },
    };
  }

  getAdapter(): IDocIoAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: IDocIoAdapter): void {
    this._adapter$.next({ name: adapter.name ?? 'custom-adapter', ...adapter });
  }

  getDefaultIoTarget(): DocIoTarget {
    if (this._serviceDefaultIoTarget !== undefined) {
      return this._serviceDefaultIoTarget;
    }
    return this._adapter$.getValue().defaultIoTarget ?? 'auto';
  }

  setDefaultIoTarget(target: DocIoTarget): void {
    this._serviceDefaultIoTarget = target;
    this._adapter$.next({ ...this._adapter$.getValue() });
  }

  getIoCapabilities(): IDocIoCapabilities {
    const adapter = this._adapter$.getValue();
    const defaultIoTarget = this.getDefaultIoTarget();
    const hasServerImport = Boolean(adapter.importDoc);
    const hasServerExport = Boolean(adapter.exportDoc);
    const hasServerIo = hasServerImport || hasServerExport;

    const recommendedDefaultTarget: 'server' | 'browser' =
      defaultIoTarget === 'browser'
        ? 'browser'
        : defaultIoTarget === 'server'
          ? 'server'
          : hasServerIo
            ? 'server'
            : 'browser';

    const browserFmtCfg = adapter.browserFormats;
    const browserImportOverride =
      typeof browserFmtCfg === 'object' && browserFmtCfg !== null && Array.isArray(browserFmtCfg.import)
        ? new Set(browserFmtCfg.import.map(normalizeFormatKey))
        : null;
    const browserExportOverride =
      typeof browserFmtCfg === 'object' && browserFmtCfg !== null && Array.isArray(browserFmtCfg.export)
        ? new Set(browserFmtCfg.export.map(normalizeFormatKey))
        : null;

    const serverImportOverride = Array.isArray(adapter.serverFormats?.import)
      ? new Set(adapter.serverFormats!.import!.map(normalizeFormatKey))
      : null;
    const serverExportOverride = Array.isArray(adapter.serverFormats?.export)
      ? new Set(adapter.serverFormats!.export!.map(normalizeFormatKey))
      : null;

    const computeDefaultTarget = (serverSupported: boolean): 'browser' | 'server' => {
      if (defaultIoTarget === 'server') return 'server';
      if (defaultIoTarget === 'browser') return 'browser';
      return serverSupported ? 'server' : 'browser';
    };

    const importFormats: Record<string, IDocIoFormatCapabilityEntry> = {};
    const exportFormats: Record<string, IDocIoFormatCapabilityEntry> = {};

    for (const fmt of DOC_IO_CAPABILITY_FORMATS) {
      const browserImport =
        browserFmtCfg === false
          ? false
          : browserImportOverride
            ? browserImportOverride.has(fmt)
            : DEFAULT_BROWSER_IMPORT_SET.has(fmt);
      const serverImport = !hasServerImport
        ? false
        : serverImportOverride
          ? serverImportOverride.has(fmt)
          : true;
      importFormats[fmt] = {
        browser: browserImport,
        server: serverImport,
        defaultTarget: computeDefaultTarget(serverImport),
      };

      const browserExport =
        browserFmtCfg === false
          ? false
          : browserExportOverride
            ? browserExportOverride.has(fmt)
            : DEFAULT_BROWSER_EXPORT_SET.has(fmt);
      const serverExport = !hasServerExport
        ? false
        : serverExportOverride
          ? serverExportOverride.has(fmt)
          : true;
      exportFormats[fmt] = {
        browser: browserExport,
        server: serverExport,
        defaultTarget: computeDefaultTarget(serverExport),
      };
    }

    return {
      browser: {
        importDocx: true,
        exportDocx: true,
        importOdt: true,
        exportOdt: true,
        exportHtml: true,
        exportPdf: true,
        importMarkdown: true,
        exportMarkdown: true,
      },
      server: {
        adapterName: adapter.name || 'frontend-default',
        importDoc: hasServerImport,
        exportDoc: hasServerExport,
        onSave: Boolean(adapter.onSave),
      },
      defaultIoTarget,
      recommendedDefaultTarget,
      formats: {
        import: importFormats,
        export: exportFormats,
      },
    };
  }

  private _resolveEffectiveTarget(
    operation: 'import' | 'export',
    formatKey: string,
    requested?: DocIoTarget
  ): 'browser' | 'server' {
    if (requested === 'browser') return 'browser';
    if (requested === 'server') return 'server';
    const caps = this.getIoCapabilities();
    const fmtEntry = caps.formats[operation][formatKey];
    if (fmtEntry) return fmtEntry.defaultTarget;
    if (caps.defaultIoTarget === 'server') return 'server';
    if (caps.defaultIoTarget === 'browser') return 'browser';
    const hasHook = operation === 'import' ? caps.server.importDoc : caps.server.exportDoc;
    return hasHook ? 'server' : 'browser';
  }

  async importDocWithReport(
    file: File,
    options?: IDocImportOptions
  ): Promise<IDocImportOutcomeReport> {
    const signal = options?.signal;
    throwIfDocIoAborted(signal);

    let browserWarnings: IDocImportWarning[] = [];
    const defaultImport = async (f: File): Promise<Partial<IDocumentData>> => {
      throwIfDocIoAborted(signal);
      const lower = f.name.toLowerCase();
      const fmtKey = inferFormatFromFileName(f.name);
      const caps = this.getIoCapabilities();
      if (fmtKey === 'pdf' || (fmtKey in caps.formats.import && !caps.formats.import[fmtKey].browser)) {
        throw new Error(`当前浏览器本地引擎不支持直接导入 .${fmtKey} 格式文件`);
      }
      const baseTitle = f.name.replace(/\.[^.]+$/, '') || '未命名文档';
      if (lower.endsWith('.docx')) {
        const ab = await f.arrayBuffer();
        throwIfDocIoAborted(signal);
        const report = await parseDocxBytesWithReport(new Uint8Array(ab), {
          title: baseTitle,
          password: options?.password,
        });
        throwIfDocIoAborted(signal);
        browserWarnings = report.warnings;
        return report.documentData;
      }
      if (lower.endsWith('.odt')) {
        const ab = await f.arrayBuffer();
        throwIfDocIoAborted(signal);
        const importedOdt = importOdtBytes(new Uint8Array(ab), options?.unitId);
        if (
          !importedOdt.title ||
          importedOdt.title === 'Document' ||
          importedOdt.title === 'Imported Document'
        ) {
          importedOdt.title = baseTitle;
        }
        return importedOdt;
      }
      if (
        lower.endsWith('.rtf') ||
        lower.endsWith('.doc') ||
        lower.endsWith('.xml')
      ) {
        const ab = await f.arrayBuffer();
        throwIfDocIoAborted(signal);
        return importLegacyDocBytes(new Uint8Array(ab), baseTitle);
      }
      const text = await f.text();
      throwIfDocIoAborted(signal);
      if (lower.endsWith('.json')) {
        return JSON.parse(text) as Partial<IDocumentData>;
      }
      if (lower.endsWith('.md') || lower.endsWith('.markdown')) {
        return importMarkdownToDocData(text, baseTitle);
      }
      if (lower.endsWith('.html') || lower.endsWith('.htm')) {
        return importHtmlToDocData(text, baseTitle);
      }
      const lines = text.replace(/\r\n/g, '\n').split('\n');
      return buildStructuredDocData({
        title: baseTitle,
        paragraphs: lines.map((line) => ({ segments: [line] })),
      });
    };

    const adapter = this._adapter$.getValue();
    const fmtKey = inferFormatFromFileName(file.name);
    const effective = this._resolveEffectiveTarget('import', fmtKey, options?.target);

    if (effective === 'server') {
      if (!adapter.importDoc) {
        throw new DocIoTargetError(
          '当前未配置服务端 Word 导入接口（importDoc），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      try {
        const rawOutcome = await runWithAbortSignal(
          () =>
            adapter.importDoc!(file, {
              unitId: options?.unitId,
              signal,
              password: options?.password,
              defaultImport,
            }),
          signal
        );
        const unwrapped = unwrapAdapterImportResult(rawOutcome);
        return {
          snapshot: unwrapped.documentData,
          documentData: unwrapped.documentData,
          warnings: unwrapped.warnings.length > 0 ? unwrapped.warnings : browserWarnings,
          executedBy: 'server',
          fileName: file.name,
        };
      } catch (err: any) {
        if (err?.name === 'AbortError') {
          throw err;
        }
        if (err && typeof err === 'object' && !err.suggestedFallback) {
          err.suggestedFallback = 'browser';
        }
        throw err;
      }
    }

    try {
      const documentData = await runWithAbortSignal(() => defaultImport(file), signal);
      return {
        snapshot: documentData,
        documentData,
        warnings: browserWarnings,
        executedBy: 'browser',
        fileName: file.name,
      };
    } catch (err: any) {
      if (err?.name === 'AbortError') {
        throw err;
      }
      if (err && typeof err === 'object') {
        err.suggestedFallback = 'server';
      }
      throw err;
    }
  }

  async importDoc(
    file: File,
    unitId?: string,
    options?: Omit<IDocImportOptions, 'unitId'>
  ): Promise<Partial<IDocumentData>> {
    const res = await this.importDocWithReport(file, {
      unitId,
      target: options?.target,
      signal: options?.signal,
      password: options?.password,
    });
    return res.documentData;
  }

  async exportDoc(params: IDocExportOptions): Promise<Uint8Array> {
    const signal = params.signal;
    throwIfDocIoAborted(signal);
    const format = params.format ?? 'docx';
    const defaultExport = async (): Promise<Uint8Array> => {
      throwIfDocIoAborted(signal);
      const caps = this.getIoCapabilities();
      if (format in caps.formats.export && !caps.formats.export[format].browser) {
        throw new Error(`当前浏览器本地引擎未启用 .${format} 格式导出`);
      }
      if (format === 'docx') {
        return exportDocxBytes(params.snapshot, params.data, {
          signatureImageDataUrl: params.pdfOptions?.signatureImageDataUrl,
          watermarkLayer: params.pdfOptions?.watermarkLayer,
          watermarkText: params.pdfOptions?.watermarkText,
          imageWatermarkDataUrl: params.pdfOptions?.imageWatermarkDataUrl,
          ...(params.password !== undefined ? { password: params.password } : {}),
        });
      }
      if (format === 'html') {
        const htmlPrintOpts = params.pdfOptions
          ? {
              watermarkText: params.pdfOptions.watermarkText,
              watermarkGapPt: params.pdfOptions.watermarkGapPt,
              watermarkLayer: params.pdfOptions.watermarkLayer,
              watermarkColor: params.pdfOptions.watermarkColor,
              watermarkOpacity: params.pdfOptions.watermarkOpacity,
              watermarkFontSizePt: params.pdfOptions.watermarkFontSizePt,
              watermarkRotationDeg: params.pdfOptions.watermarkRotationDeg,
              watermarkRepeat: params.pdfOptions.watermarkRepeat,
              imageWatermarkDataUrl: params.pdfOptions.imageWatermarkDataUrl,
              imageWatermarkOpacity: params.pdfOptions.imageWatermarkOpacity,
              imageWatermarkRotationDeg: params.pdfOptions.imageWatermarkRotationDeg,
              imageWatermarkRepeat: params.pdfOptions.imageWatermarkRepeat,
              imageWatermarkGapPt: params.pdfOptions.imageWatermarkGapPt,
              includeComments: params.pdfOptions.includeComments,
              redHeaderTitle: params.pdfOptions.redHeaderTitle || params.pdfOptions.redHeaderText,
              straddleSealText: params.pdfOptions.straddleSealText,
              signatureImageDataUrl: params.pdfOptions.signatureImageDataUrl,
              showLineNumbers: params.pdfOptions.showLineNumbers,
              lineNumberStart: params.pdfOptions.lineNumberStart,
              lineNumberStep: params.pdfOptions.lineNumberStep,
              lineNumberRestart: params.pdfOptions.lineNumberRestart,
              showPageFooter: params.pdfOptions.showPageFooter,
              pageNumberFormat: params.pdfOptions.pageNumberFormat,
              pageNumberType: params.pdfOptions.pageNumberType,
              pageNumberAlign: params.pdfOptions.pageNumberAlign,
              fromPageNo: params.pdfOptions.fromPageNo,
              startPageNo: params.pdfOptions.startPageNo,
              printFieldsOnly: params.pdfOptions.printFieldsOnly,
              pageBorder: params.pdfOptions.pageBorder,
              gutterPt: params.pdfOptions.gutterPt,
              gutterPosition: params.pdfOptions.gutterPosition,
              pagelessMode: params.pdfOptions.pagelessMode,
              autoHyphenation: params.pdfOptions.autoHyphenation,
            }
          : undefined;
        return new TextEncoder().encode(
          exportDocHtmlString(params.snapshot, params.data, htmlPrintOpts)
        );
      }
      if (format === 'pdf') {
        return exportDocToPdfBytes(params.snapshot, {
          ...params.pdfOptions,
          data: params.data ?? params.pdfOptions?.data,
        });
      }
      if (format === 'md') {
        return new TextEncoder().encode(exportDocToMarkdown(params.snapshot, params.data));
      }
      if (format === 'rtf' || format === 'doc') {
        const targetSnapshot = params.data
          ? fillDatasetIntoDocSnapshot(params.snapshot, params.data)
          : params.snapshot;
        return new TextEncoder().encode(exportDocToRtf(targetSnapshot));
      }
      if (format === 'odt') {
        const targetSnapshot = params.data
          ? fillDatasetIntoDocSnapshot(params.snapshot, params.data)
          : params.snapshot;
        return exportDocToOdtBytes(targetSnapshot);
      }
      if (format === 'txt') {
        const targetSnapshot = params.data
          ? fillDatasetIntoDocSnapshot(params.snapshot, params.data)
          : params.snapshot;
        const plain = (targetSnapshot.body?.dataStream ?? '')
          .replace(/\u001D\u001C/g, '\t')
          .replace(/\r/g, '\n')
          .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
          .replace(/\n+$/g, '\n');
        return new TextEncoder().encode(plain);
      }
      const targetSnapshot = params.data
        ? fillDatasetIntoDocSnapshot(params.snapshot, params.data)
        : params.snapshot;
      return new TextEncoder().encode(JSON.stringify(targetSnapshot, null, 2));
    };

    const adapter = this._adapter$.getValue();
    const effective = this._resolveEffectiveTarget('export', format, params.target);

    if (effective === 'server') {
      if (!adapter.exportDoc) {
        throw new DocIoTargetError(
          '当前未配置服务端 Word/PDF 导出接口（exportDoc），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      try {
        const raw = await runWithAbortSignal(
          () =>
            adapter.exportDoc!({
              unitId: params.unitId,
              snapshot: params.snapshot,
              format,
              data: params.data,
              pdfOptions: params.pdfOptions,
              signal,
              defaultExport,
            }),
          signal
        );
        const bytes = await normalizeToUint8Array(raw);
        throwIfDocIoAborted(signal);
        return bytes;
      } catch (err: any) {
        if (err?.name === 'AbortError') {
          throw err;
        }
        if (err && typeof err === 'object' && !err.suggestedFallback) {
          err.suggestedFallback = 'browser';
        }
        throw err;
      }
    }

    try {
      return await runWithAbortSignal(() => defaultExport(), signal);
    } catch (err: any) {
      if (err?.name === 'AbortError') {
        throw err;
      }
      if (err && typeof err === 'object') {
        err.suggestedFallback = 'server';
      }
      throw err;
    }
  }

  async exportDocFromUnit(
    unitIdOrParams?: string | IDocExportFromUnitOptions,
    options?: Omit<IDocExportFromUnitOptions, 'unitId'>
  ): Promise<Uint8Array> {
    const normalized: IDocExportFromUnitOptions =
      typeof unitIdOrParams === 'string' || unitIdOrParams === undefined
        ? { ...(options ?? {}), ...(unitIdOrParams !== undefined ? { unitId: unitIdOrParams } : {}) }
        : unitIdOrParams;

    throwIfDocIoAborted(normalized.signal);

    let resolvedSnapshot = normalized.snapshot;
    let resolvedUnitId = normalized.unitId || '';
    if (!resolvedSnapshot && this._univerInstanceService) {
      const docModel = normalized.unitId
        ? this._univerInstanceService.getUnit<DocumentDataModel>(
            normalized.unitId,
            UniverInstanceType.UNIVER_DOC
          )
        : this._univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(
            UniverInstanceType.UNIVER_DOC
          );
      if (docModel) {
        resolvedUnitId = docModel.getUnitId();
        resolvedSnapshot = docModel.getSnapshot();
      }
    }
    if (!resolvedSnapshot) {
      throw new Error(
        `无法导出文档：未找到文档实例${resolvedUnitId ? ` (${resolvedUnitId})` : ''}`
      );
    }

    return this.exportDoc({
      unitId: resolvedUnitId || resolvedSnapshot.id || 'doc',
      snapshot: resolvedSnapshot,
      format: normalized.format,
      data: normalized.data,
      pdfOptions: normalized.pdfOptions,
      password: normalized.password,
      target: normalized.target,
      signal: normalized.signal,
    });
  }

  async saveToHost(context: IDocSaveContext): Promise<boolean> {
    let canceled = false;
    const beforeEv: IDocBeforeSaveEvent = {
      unitId: context.unitId,
      snapshot: context.snapshot,
      cancel: () => {
        canceled = true;
      },
      get canceled() {
        return canceled;
      },
    };

    for (const hook of this._beforeSaveHooks.values()) {
      if (hook.unitId && hook.unitId !== context.unitId) continue;
      const ret = await hook.cb(beforeEv);
      if (ret === false || canceled) {
        canceled = true;
        return false;
      }
    }

    const adapter = this._adapter$.getValue();
    const hasHookOrAdapter =
      Boolean(adapter.onSave) || this._beforeSaveHooks.size > 0 || this._savedHooks.size > 0;
    if (!hasHookOrAdapter) return false;

    if (adapter.onSave) {
      await adapter.onSave(context);
    }

    const savedEv: IDocSavedEvent = {
      unitId: context.unitId,
      snapshot: context.snapshot,
    };
    this._saved$.next(savedEv);
    for (const hook of this._savedHooks.values()) {
      if (hook.unitId && hook.unitId !== context.unitId) continue;
      hook.cb(savedEv);
    }
    return true;
  }
}
