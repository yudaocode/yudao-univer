import { CanceledError, createIdentifier, Disposable, generateRandomId, type IDisposable } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  buildPdfTemplateFromOcrFields,
  generatePdfTemplateByPrompt,
  type IPdfAiCopilotAdapter,
  type IPdfOcrFieldInput,
} from '../adapters/pdf-ai-copilot';
import {
  getRegisteredOcrAdapter,
  type IPdfOcrAdapter,
  registerOcrAdapter,
} from '../exporter/pdf-convert-and-compliance';
import { exportPdfBytes, type IPdfExportOptions } from '../exporter/pdf-exporter';
import type {
  IPdfjsAssetsConfig,
  IPdfPageSize,
  IPdfSourceDocumentRef,
  IPdfUnitData,
} from '../types/pdf-data';

export type IPdfImportOutcome =
  | {
      /** Keep/replace background base PDF for print-overlay while preserving or resizing pages */
      mode: 'overlay';
      sourceDocumentRef: IPdfSourceDocumentRef;
      pageSizes: IPdfPageSize[];
    }
  | {
      /** Replace the entire editable `IPdfUnitData` unit snapshot (e.g. parsed by backend PDF parser) */
      mode: 'snapshot';
      snapshot: IPdfUnitData;
    };

export interface IPdfImportContext {
  unitId: string;
  snapshot: IPdfUnitData;
  /** Built-in pure frontend importer fallback */
  defaultImport: (file: File) => Promise<IPdfImportOutcome>;
}

export interface IPdfExportContext {
  unitId: string;
  snapshot: IPdfUnitData;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
  /** Built-in pure frontend PDF generator (`pdf-lib` + CJK rendering + QR/Barcode) */
  defaultExport: () => Promise<Uint8Array>;
}

export interface IPdfSaveContext {
  unitId: string;
  snapshot: IPdfUnitData;
}

export interface ISilentPrintOptions {
  printerName?: string;
  copies?: number;
  duplex?: 'simplex' | 'long-edge' | 'short-edge';
  paperSize?: string;
  excludeBasePdf?: boolean;
  /** Horizontal needle/thermal printer feed offset compensation in millimeters */
  printerOffsetXMm?: number;
  /** Vertical needle/thermal printer feed offset compensation in millimeters */
  printerOffsetYMm?: number;
  data?: Record<string, unknown>;
  exportOptions?: IPdfExportOptions;
}

export interface ISilentPrintResult {
  jobId: string;
  driver: string;
  byteLength: number;
  printedAt: number;
}

export type SilentPrintDriverType = 'lodop' | 'qz-tray' | 'yudao-print-agent';

export interface IHttpSilentPrintAdapterConfig {
  endpoint: string;
  driver?: SilentPrintDriverType;
  headers?: Record<string, string>;
  fetchImpl?: typeof fetch;
}

/**
 * Pluggable Import / Export / Save / Silent-Print SPI for `@yudaocode/univer-pdfs`.
 * By default, all operations run purely in the browser. Host applications (e.g. Spring Boot / Node.js / Local Print Agent)
 * can override any hook to delegate heavy parsing, rendering, silent printing, or persistence.
 */
export interface IPdfIoAdapter {
  /** Optional human-readable adapter label (e.g. `'frontend-default'` or `'yudao-spring-boot'`) */
  name?: string;
  /** Custom PDF import hook (supports returning either an `overlay` base PDF or a parsed `snapshot`) */
  importPdf?: (file: File, context: IPdfImportContext) => Promise<IPdfImportOutcome>;
  /** Custom PDF export hook (can call backend PDF engine or wrap `context.defaultExport()`) */
  exportPdf?: (context: IPdfExportContext) => Promise<Uint8Array | ArrayBuffer | Blob>;
  /** Custom template persistence hook triggered when saving template snapshot to host system */
  onSave?: (context: IPdfSaveContext) => Promise<void> | void;
  /** Silent direct hardware print hook (e.g. Lodop / QZ-Tray / Yudao Local Print Agent) */
  onSilentPrint?: (
    pdfBytes: Uint8Array,
    options: ISilentPrintOptions,
    ctx: { unitId: string; snapshot: IPdfUnitData }
  ) => Promise<ISilentPrintResult>;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  if (typeof btoa === 'function') {
    return btoa(binary);
  }
  return Buffer.from(bytes).toString('base64');
}

/**
 * Creates a ready-to-use HTTP Silent Print Bridge adapter connecting `@yudaocode/univer-pdfs`
 * to local print daemons (`lodop`, `qz-tray`, or `yudao-print-agent`).
 */
export function createHttpSilentPrintAdapter(config: IHttpSilentPrintAdapterConfig): IPdfIoAdapter {
  const driver: SilentPrintDriverType = config.driver ?? 'yudao-print-agent';
  return {
    name: `${driver}-http-bridge`,
    onSilentPrint: async (pdfBytes, options, ctx) => {
      const fetchFn = config.fetchImpl ?? (typeof fetch === 'function' ? fetch : undefined);
      if (!fetchFn) {
        throw new Error('[UniverPdfs] Global fetch is unavailable for HTTP silent print bridge.');
      }
      const response = await fetchFn(config.endpoint, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(config.headers ?? {}),
        },
        body: JSON.stringify({
          driver,
          unitId: ctx.unitId,
          templateName: ctx.snapshot.name,
          pdfBase64: uint8ToBase64(pdfBytes),
          byteLength: pdfBytes.byteLength,
          printerName: options.printerName,
          copies: options.copies ?? 1,
          duplex: options.duplex ?? 'simplex',
          paperSize: options.paperSize,
          ...(options.printerOffsetXMm !== undefined ? { printerOffsetXMm: options.printerOffsetXMm } : {}),
          ...(options.printerOffsetYMm !== undefined ? { printerOffsetYMm: options.printerOffsetYMm } : {}),
        }),
      });

      if (!response.ok) {
        throw new Error(
          `[UniverPdfs] Silent print agent (${driver}) HTTP ${response.status}: ${response.statusText || 'Request failed'}`
        );
      }

      let payload: any = null;
      try {
        payload = await response.json();
      } catch {
        payload = null;
      }

      return {
        jobId: String(payload?.jobId || payload?.id || `print-${generateRandomId(8)}`),
        driver: String(payload?.driver || driver),
        byteLength: pdfBytes.byteLength,
        printedAt: Number(payload?.printedAt || Date.now()),
      };
    },
  };
}

export type PdfIoTarget = 'auto' | 'browser' | 'server';

export class PdfIoTargetError extends Error {
  readonly code = 'SERVER_ADAPTER_NOT_CONFIGURED' as const;
  readonly target = 'server' as const;
  readonly suggestedFallback = 'browser' as const;

  constructor(message: string) {
    super(message);
    this.name = 'PdfIoTargetError';
  }
}

export type PdfImportErrorCode =
  | 'INVALID_PDF_HEADER'
  | 'ENCRYPTED_PDF_PASSWORD_REQUIRED'
  | 'CORRUPT_PDF';

export class PdfImportError extends Error {
  readonly code: PdfImportErrorCode;
  suggestedFallback?: 'server' | 'browser';

  constructor(code: PdfImportErrorCode, message: string) {
    super(message);
    this.name = 'PdfImportError';
    this.code = code;
  }
}

/**
 * Computes a deterministic full-payload 64-bit (dual-32-bit FNV-1a) digest + byte/character length
 * so two base64 PDFs or binary buffers of identical length never collide in document caches.
 */
export function computePdfPayloadDigest(input: string | Uint8Array): string {
  if (input instanceof Uint8Array) {
    let h1 = 0x811c9dc5;
    let h2 = 0x050c5d1f;
    for (let i = 0; i < input.byteLength; i++) {
      const b = input[i];
      h1 = Math.imul(h1 ^ b, 0x01000193);
      h2 = Math.imul(h2 ^ ((b + (i & 0xff)) & 0xff), 0x01000193);
    }
    const d1 = (h1 >>> 0).toString(16).padStart(8, '0');
    const d2 = (h2 >>> 0).toString(16).padStart(8, '0');
    return `fnv64:${d1}${d2}:${input.byteLength}`;
  }

  let h1 = 0x811c9dc5;
  let h2 = 0x050c5d1f;
  const len = input.length;
  for (let i = 0; i < len; i++) {
    const c = input.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 0x01000193);
    h2 = Math.imul(h2 ^ ((c + (i & 0xffff)) & 0xffff), 0x01000193);
  }
  const comma = input.indexOf(',');
  let approxBytes = len;
  if (comma >= 0 && input.slice(0, comma).includes('base64')) {
    const b64Len = len - (comma + 1);
    const pad = input.endsWith('==') ? 2 : input.endsWith('=') ? 1 : 0;
    approxBytes = Math.max(0, Math.floor((b64Len * 3) / 4) - pad);
  }
  const d1 = (h1 >>> 0).toString(16).padStart(8, '0');
  const d2 = (h2 >>> 0).toString(16).padStart(8, '0');
  return `fnv64:${d1}${d2}:${approxBytes}:${len}`;
}

export interface IPdfIoCapabilities {
  browser: {
    importOverlayPdf: true;
    exportPdf: true;
    exportBatchPdf: true;
  };
  server: {
    adapterName: string;
    importPdf: boolean;
    exportPdf: boolean;
    onSave: boolean;
    silentPrint: boolean;
  };
  recommendedDefaultTarget: 'server' | 'browser';
}

export interface IPdfIoService {
  readonly adapter$: Observable<IPdfIoAdapter>;
  getAdapter(): IPdfIoAdapter;
  setAdapter(adapter: IPdfIoAdapter): void;
  patchAdapter(patch: Partial<IPdfIoAdapter>): void;
  getIoCapabilities(): IPdfIoCapabilities;

  getAiCopilotAdapter(): IPdfAiCopilotAdapter;
  setAiCopilotAdapter(adapter: IPdfAiCopilotAdapter): void;
  generateTemplateByAi(prompt: string): Promise<IPdfUnitData>;
  recognizeReceiptByAi(fields: IPdfOcrFieldInput[]): Promise<IPdfUnitData>;

  getOcrAdapter(): IPdfOcrAdapter | null;
  setOcrAdapter(adapter: IPdfOcrAdapter): void;

  getPdfjsAssets(): IPdfjsAssetsConfig | undefined;
  setPdfjsAssets(assets?: IPdfjsAssetsConfig): void;

  importPdf(
    file: File,
    context: {
      unitId: string;
      snapshot: IPdfUnitData;
      defaultImport?: (file: File) => Promise<IPdfImportOutcome>;
      target?: PdfIoTarget;
      password?: string;
    }
  ): Promise<IPdfImportOutcome>;

  exportPdf(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    data?: Record<string, unknown>;
    options?: IPdfExportOptions;
    target?: PdfIoTarget;
  }): Promise<Uint8Array>;

  silentPrint(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    options?: ISilentPrintOptions;
    target?: PdfIoTarget;
  }): Promise<ISilentPrintResult>;

  saveToHost(context: IPdfSaveContext): Promise<boolean>;

  readonly exported$: Observable<IPdfExportedHookParams>;
  registerBeforeExportHook(fn: (event: IBeforePdfExportHookParams) => void): IDisposable;
  runBeforeExportHooks(event: IBeforePdfExportHookParams): boolean;
  notifyExported(event: IPdfExportedHookParams): void;
  registerBeforePrintHook(fn: (event: IBeforePdfPrintHookParams) => void): IDisposable;
  runBeforePrintHooks(event: IBeforePdfPrintHookParams): boolean;
}

export interface IBeforePdfExportHookParams {
  unitId: string;
  snapshot: IPdfUnitData;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
  cancel?: boolean;
}

export interface IPdfExportedHookParams {
  unitId: string;
  bytes: Uint8Array;
  byteLength: number;
  options?: IPdfExportOptions;
}

export interface IBeforePdfPrintHookParams {
  unitId: string;
  snapshot: IPdfUnitData;
  mode: 'browser' | 'silent';
  options?: ISilentPrintOptions | IPdfExportOptions;
  cancel?: boolean;
}

export const IPdfIoService = createIdentifier<IPdfIoService>('yudao.univer-pdfs.io.service');

async function normalizeBinaryToUint8Array(output: Uint8Array | ArrayBuffer | Blob): Promise<Uint8Array> {
  if (output instanceof Uint8Array) {
    return output;
  }
  if (output instanceof ArrayBuffer) {
    return new Uint8Array(output);
  }
  if (typeof Blob !== 'undefined' && output instanceof Blob) {
    const ab = await output.arrayBuffer();
    return new Uint8Array(ab);
  }
  throw new Error('[UniverPdfs] exportPdf adapter must return Uint8Array, ArrayBuffer, or Blob.');
}

function decodeBase64Strict(b64Input: string): Uint8Array {
  const cleaned = b64Input.replace(/\s+/g, '');
  if (!cleaned) return new Uint8Array(0);
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(cleaned, 'base64'));
  }
  const bin = atob(cleaned);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function hasPdfMagicHeader(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 8) return false;
  const scanLimit = Math.min(1024, bytes.byteLength - 5);
  for (let i = 0; i <= scanLimit; i++) {
    if (
      bytes[i] === 0x25 && // %
      bytes[i + 1] === 0x50 && // P
      bytes[i + 2] === 0x44 && // D
      bytes[i + 3] === 0x46 && // F
      bytes[i + 4] === 0x2d // -
    ) {
      return true;
    }
  }
  return false;
}

export interface IPdfImportSourceOptions {
  fileName?: string;
  password?: string;
}

export type IPdfImportSourceResult = IPdfImportOutcome & {
  mode: 'overlay';
  bytes: Uint8Array;
};

/**
 * Validates and imports a PDF source (`File`, `Blob`, `ArrayBuffer`, `Uint8Array`, or Base64 / Data URI string).
 * Strictly verifies the `%PDF-` magic header and `PDFDocument.load` structure (with optional `password`),
 * throwing a typed `PdfImportError` (`'INVALID_PDF_HEADER' | 'ENCRYPTED_PDF_PASSWORD_REQUIRED' | 'CORRUPT_PDF'`)
 * instead of silently falling back to a blank A4 document on corrupt or encrypted inputs.
 */
export async function importPdfSource(
  source: File | Blob | ArrayBuffer | Uint8Array | string,
  options?: IPdfImportSourceOptions
): Promise<IPdfImportSourceResult> {
  let bytes: Uint8Array;
  let fileName = options?.fileName || 'imported.pdf';

  if (source instanceof Uint8Array) {
    bytes = source;
  } else if (source instanceof ArrayBuffer) {
    bytes = new Uint8Array(source);
  } else if (typeof source === 'string') {
    const trimmed = source.trim();
    if (trimmed.startsWith('data:')) {
      const commaIdx = trimmed.indexOf(',');
      if (commaIdx < 0) {
        throw new PdfImportError('INVALID_PDF_HEADER', 'Invalid PDF data URI.');
      }
      try {
        bytes = decodeBase64Strict(trimmed.slice(commaIdx + 1));
      } catch {
        throw new PdfImportError('INVALID_PDF_HEADER', 'Malformed base64 payload in PDF data URI.');
      }
    } else if (trimmed.startsWith('%PDF-')) {
      bytes = new TextEncoder().encode(trimmed);
    } else {
      try {
        bytes = decodeBase64Strict(trimmed);
      } catch {
        throw new PdfImportError('INVALID_PDF_HEADER', 'Invalid PDF base64 input.');
      }
    }
  } else if (source && typeof (source as Blob).arrayBuffer === 'function') {
    if ('name' in source && typeof (source as File).name === 'string' && (source as File).name) {
      fileName = options?.fileName || (source as File).name;
    }
    const ab = await (source as Blob).arrayBuffer();
    bytes = new Uint8Array(ab);
  } else {
    throw new PdfImportError('INVALID_PDF_HEADER', 'Unsupported PDF input source.');
  }

  if (!hasPdfMagicHeader(bytes)) {
    throw new PdfImportError(
      'INVALID_PDF_HEADER',
      'Invalid PDF binary: missing %PDF- header signature.'
    );
  }

  const { PDFDocument } = await import('pdf-lib');
  let pageSizes: IPdfPageSize[] = [];

  try {
    const doc = await PDFDocument.load(bytes);
    if (doc.isEncrypted && !options?.password) {
      throw new PdfImportError(
        'ENCRYPTED_PDF_PASSWORD_REQUIRED',
        'Encrypted PDF document requires a password.'
      );
    }
    const pages = doc.getPages();
    if (pages.length === 0) {
      throw new PdfImportError('CORRUPT_PDF', 'PDF document contains zero pages.');
    }
    pageSizes = pages.map((p) => {
      const { width, height } = p.getSize();
      return { width, height, preset: 'CUSTOM' };
    });
  } catch (err: any) {
    if (err instanceof PdfImportError) {
      throw err;
    }
    const errName = String(err?.name || '');
    const errMsg = String(err?.message || err || '');
    const isEncryptedErr = errName === 'EncryptedPDFError' || /encrypt/i.test(errMsg);

    if (isEncryptedErr) {
      if (!options?.password) {
        throw new PdfImportError(
          'ENCRYPTED_PDF_PASSWORD_REQUIRED',
          'Encrypted PDF document requires a password.'
        );
      }

      // Attempt password verification & page dimension inspection via pdfjs-dist when available
      let verifiedByPdfjs = false;
      try {
        let pdfjsLib: any = (globalThis as Record<string, any>)?.pdfjsLib;
        if (!pdfjsLib) {
          // @ts-ignore Optional browser peer dependency resolved at runtime
          pdfjsLib = await import('pdfjs-dist').catch(() => null);
        }
        if (pdfjsLib && typeof pdfjsLib.getDocument === 'function') {
          const globalAssets = (globalThis as Record<string, any>)?.__YUDAO_UNIVER_PDFJS_ASSETS__;
          const task = pdfjsLib.getDocument({
            data: bytes.slice(),
            password: options.password,
            disableWorker: true,
            isEvalSupported: false,
            ...(globalAssets?.cMapUrl
              ? { cMapUrl: globalAssets.cMapUrl, cMapPacked: globalAssets.cMapPacked ?? true }
              : {}),
            ...(globalAssets?.standardFontDataUrl
              ? { standardFontDataUrl: globalAssets.standardFontDataUrl }
              : {}),
          });
          const pdfDoc = await task.promise;
          try {
            const sizes: IPdfPageSize[] = [];
            for (let i = 1; i <= pdfDoc.numPages; i++) {
              const pg = await pdfDoc.getPage(i);
              const vp = pg.getViewport({ scale: 1 });
              sizes.push({
                width: Math.round(vp.width * 100) / 100,
                height: Math.round(vp.height * 100) / 100,
                preset: 'CUSTOM',
              });
            }
            pageSizes = sizes;
            verifiedByPdfjs = true;
          } finally {
            await pdfDoc.destroy?.();
          }
        }
      } catch (pwErr: any) {
        if (pwErr?.name === 'PasswordException' || /password/i.test(String(pwErr?.message || ''))) {
          throw new PdfImportError(
            'ENCRYPTED_PDF_PASSWORD_REQUIRED',
            'Incorrect password for encrypted PDF document.'
          );
        }
      }

      if (!verifiedByPdfjs) {
        try {
          const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
          const pages = doc.getPages();
          if (pages.length === 0) {
            throw new PdfImportError('CORRUPT_PDF', 'PDF document contains zero pages.');
          }
          pageSizes = pages.map((p) => {
            const { width, height } = p.getSize();
            return { width, height, preset: 'CUSTOM' };
          });
        } catch (fallbackErr: any) {
          if (fallbackErr instanceof PdfImportError) throw fallbackErr;
          throw new PdfImportError(
            'CORRUPT_PDF',
            `Corrupt encrypted PDF structure: ${fallbackErr?.message || String(fallbackErr)}`
          );
        }
      }
    } else {
      throw new PdfImportError('CORRUPT_PDF', `Corrupt PDF binary: ${errMsg}`);
    }
  }

  const b64 = uint8ToBase64(bytes);
  const dataUri = `data:application/pdf;base64,${b64}`;

  return {
    mode: 'overlay',
    bytes,
    sourceDocumentRef: {
      id: `src-${generateRandomId(6)}`,
      fileName,
      mimeType: 'application/pdf',
      dataUri,
      pageCount: pageSizes.length,
    },
    pageSizes,
  };
}

async function fallbackReadFileAsOverlay(file: File, password?: string): Promise<IPdfImportOutcome> {
  return importPdfSource(file, { fileName: file.name || 'imported.pdf', password });
}

export class PdfIoService extends Disposable implements IPdfIoService {
  private readonly _adapter$ = new BehaviorSubject<IPdfIoAdapter>({ name: 'frontend-default' });
  readonly adapter$ = this._adapter$.asObservable();
  private readonly _exported$ = new Subject<IPdfExportedHookParams>();
  readonly exported$ = this._exported$.asObservable();
  private readonly _beforeExportHooks = new Set<(event: IBeforePdfExportHookParams) => void>();
  private readonly _beforePrintHooks = new Set<(event: IBeforePdfPrintHookParams) => void>();
  private _aiCopilotAdapter: IPdfAiCopilotAdapter = { name: 'builtin-mm-layout-engine' };
  private _ocrAdapter: IPdfOcrAdapter | null = null;
  private _pdfjsAssets?: IPdfjsAssetsConfig;

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._adapter$.complete();
        this._exported$.complete();
        this._beforeExportHooks.clear();
        this._beforePrintHooks.clear();
      },
    });
  }

  registerBeforeExportHook(fn: (event: IBeforePdfExportHookParams) => void): IDisposable {
    this._beforeExportHooks.add(fn);
    return {
      dispose: () => {
        this._beforeExportHooks.delete(fn);
      },
    };
  }

  runBeforeExportHooks(event: IBeforePdfExportHookParams): boolean {
    for (const fn of this._beforeExportHooks) {
      fn(event);
    }
    return Boolean(event.cancel);
  }

  notifyExported(event: IPdfExportedHookParams): void {
    this._exported$.next(event);
  }

  registerBeforePrintHook(fn: (event: IBeforePdfPrintHookParams) => void): IDisposable {
    this._beforePrintHooks.add(fn);
    return {
      dispose: () => {
        this._beforePrintHooks.delete(fn);
      },
    };
  }

  runBeforePrintHooks(event: IBeforePdfPrintHookParams): boolean {
    for (const fn of this._beforePrintHooks) {
      fn(event);
    }
    return Boolean(event.cancel);
  }

  getAdapter(): IPdfIoAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: IPdfIoAdapter): void {
    this._adapter$.next({
      name: adapter.name ?? 'custom-adapter',
      ...adapter,
    });
  }

  patchAdapter(patch: Partial<IPdfIoAdapter>): void {
    this._adapter$.next({
      ...this._adapter$.getValue(),
      ...patch,
    });
  }

  getAiCopilotAdapter(): IPdfAiCopilotAdapter {
    return this._aiCopilotAdapter;
  }

  setAiCopilotAdapter(adapter: IPdfAiCopilotAdapter): void {
    this._aiCopilotAdapter = {
      name: adapter.name ?? 'custom-ai-copilot',
      ...adapter,
    };
  }

  async generateTemplateByAi(prompt: string): Promise<IPdfUnitData> {
    if (this._aiCopilotAdapter.generateTemplateFromPrompt) {
      return this._aiCopilotAdapter.generateTemplateFromPrompt(prompt);
    }
    return generatePdfTemplateByPrompt(prompt);
  }

  async recognizeReceiptByAi(fields: IPdfOcrFieldInput[]): Promise<IPdfUnitData> {
    if (this._aiCopilotAdapter.recognizeReceiptLayout) {
      return this._aiCopilotAdapter.recognizeReceiptLayout(fields);
    }
    return buildPdfTemplateFromOcrFields(fields);
  }

  getOcrAdapter(): IPdfOcrAdapter | null {
    return this._ocrAdapter ?? getRegisteredOcrAdapter();
  }

  setOcrAdapter(adapter: IPdfOcrAdapter): void {
    this._ocrAdapter = adapter;
    registerOcrAdapter(adapter);
  }

  getPdfjsAssets(): IPdfjsAssetsConfig | undefined {
    return this._pdfjsAssets ? { ...this._pdfjsAssets } : undefined;
  }

  setPdfjsAssets(assets?: IPdfjsAssetsConfig): void {
    this._pdfjsAssets = assets ? { ...assets } : undefined;
  }

  getIoCapabilities(): IPdfIoCapabilities {
    const adapter = this._adapter$.getValue();
    const hasServerIo = Boolean(adapter.importPdf || adapter.exportPdf);
    return {
      browser: {
        importOverlayPdf: true,
        exportPdf: true,
        exportBatchPdf: true,
      },
      server: {
        adapterName: adapter.name || 'frontend-default',
        importPdf: Boolean(adapter.importPdf),
        exportPdf: Boolean(adapter.exportPdf),
        onSave: Boolean(adapter.onSave),
        silentPrint: Boolean(adapter.onSilentPrint),
      },
      recommendedDefaultTarget: hasServerIo ? 'server' : 'browser',
    };
  }

  async importPdf(
    file: File,
    context: {
      unitId: string;
      snapshot: IPdfUnitData;
      defaultImport?: (file: File) => Promise<IPdfImportOutcome>;
      target?: PdfIoTarget;
      password?: string;
    }
  ): Promise<IPdfImportOutcome> {
    const defaultImport =
      context.defaultImport ?? ((f: File) => fallbackReadFileAsOverlay(f, context.password));
    const adapter = this._adapter$.getValue();
    const requested = context.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.importPdf ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.importPdf) {
        throw new PdfIoTargetError(
          '当前未配置服务端 PDF 导入接口（importPdf），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      return adapter.importPdf(file, {
        unitId: context.unitId,
        snapshot: context.snapshot,
        defaultImport,
      });
    }

    try {
      return await defaultImport(file);
    } catch (err: any) {
      if (err && typeof err === 'object') {
        err.suggestedFallback = 'server';
      }
      throw err;
    }
  }

  async exportPdf(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    data?: Record<string, unknown>;
    options?: IPdfExportOptions;
    target?: PdfIoTarget;
  }): Promise<Uint8Array> {
    const beforeEvent: IBeforePdfExportHookParams = {
      unitId: params.unitId,
      snapshot: params.snapshot,
      data: params.data,
      options: params.options,
      cancel: false,
    };
    if (this.runBeforeExportHooks(beforeEvent)) {
      throw new CanceledError();
    }

    const defaultExport = () => exportPdfBytes(params.snapshot, params.data, params.options);
    const adapter = this._adapter$.getValue();
    const requested = params.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.exportPdf ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.exportPdf) {
        throw new PdfIoTargetError(
          '当前未配置服务端 PDF 导出接口（exportPdf），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      const raw = await adapter.exportPdf({
        unitId: params.unitId,
        snapshot: params.snapshot,
        data: params.data,
        options: params.options,
        defaultExport,
      });
      const bytes = await normalizeBinaryToUint8Array(raw);
      this.notifyExported({
        unitId: params.unitId,
        bytes,
        byteLength: bytes.byteLength,
        options: params.options,
      });
      return bytes;
    }

    try {
      const bytes = await defaultExport();
      this.notifyExported({
        unitId: params.unitId,
        bytes,
        byteLength: bytes.byteLength,
        options: params.options,
      });
      return bytes;
    } catch (err: any) {
      if (err && typeof err === 'object') {
        err.suggestedFallback = 'server';
      }
      throw err;
    }
  }

  async silentPrint(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    options?: ISilentPrintOptions;
    target?: PdfIoTarget;
  }): Promise<ISilentPrintResult> {
    if (
      this.runBeforePrintHooks({
        unitId: params.unitId,
        snapshot: params.snapshot,
        mode: 'silent',
        options: params.options,
        cancel: false,
      })
    ) {
      throw new CanceledError();
    }

    const adapter = this._adapter$.getValue();
    if (!adapter.onSilentPrint) {
      throw new PdfIoTargetError(
        '当前未配置静默直打桥接器（onSilentPrint），未自动降级至浏览器弹窗打印；请先接入 Lodop / QZ-Tray / 本地打印助手适配器'
      );
    }

    const opts = params.options ?? {};
    const effectiveSnapshot: IPdfUnitData =
      opts.excludeBasePdf !== undefined
        ? {
            ...params.snapshot,
            metadata: {
              ...(params.snapshot.metadata ?? {}),
              excludeBasePdfOnExport: opts.excludeBasePdf,
            },
          }
        : params.snapshot;

    const mergedExportOptions: IPdfExportOptions | undefined =
      opts.exportOptions || opts.printerOffsetXMm !== undefined || opts.printerOffsetYMm !== undefined
        ? {
            ...(opts.exportOptions ?? {}),
            ...(opts.printerOffsetXMm !== undefined ? { printerOffsetXMm: opts.printerOffsetXMm } : {}),
            ...(opts.printerOffsetYMm !== undefined ? { printerOffsetYMm: opts.printerOffsetYMm } : {}),
          }
        : undefined;

    const pdfBytes = await this.exportPdf({
      unitId: params.unitId,
      snapshot: effectiveSnapshot,
      data: opts.data,
      options: mergedExportOptions,
      target: params.target,
    });

    return adapter.onSilentPrint(pdfBytes, opts, {
      unitId: params.unitId,
      snapshot: effectiveSnapshot,
    });
  }

  async saveToHost(context: IPdfSaveContext): Promise<boolean> {
    const adapter = this._adapter$.getValue();
    if (!adapter.onSave) {
      return false;
    }
    await adapter.onSave(context);
    return true;
  }
}
