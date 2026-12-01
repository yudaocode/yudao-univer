import { createIdentifier, Disposable, generateRandomId } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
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
import type { IPdfPageSize, IPdfSourceDocumentRef, IPdfUnitData } from '../types/pdf-data';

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
 * Pluggable Import / Export / Save / Silent-Print SPI for `@yudao/univer-pdfs`.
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
 * Creates a ready-to-use HTTP Silent Print Bridge adapter connecting `@yudao/univer-pdfs`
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

  importPdf(
    file: File,
    context: {
      unitId: string;
      snapshot: IPdfUnitData;
      defaultImport?: (file: File) => Promise<IPdfImportOutcome>;
      target?: PdfIoTarget;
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

async function fallbackReadFileAsOverlay(file: File): Promise<IPdfImportOutcome> {
  const ab = await file.arrayBuffer();
  const bytes = new Uint8Array(ab);
  const b64 = uint8ToBase64(bytes);
  const dataUri = `data:${file.type || 'application/pdf'};base64,${b64}`;

  let pageSizes: IPdfPageSize[] = [{ width: 595.28, height: 841.89, preset: 'A4' }];
  try {
    const { PDFDocument } = await import('pdf-lib');
    const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const pages = doc.getPages();
    if (pages.length > 0) {
      pageSizes = pages.map((p) => {
        const { width, height } = p.getSize();
        return { width, height, preset: 'CUSTOM' };
      });
    }
  } catch {
    // Keep default A4 page size when encrypted/unparseable
  }

  return {
    mode: 'overlay',
    sourceDocumentRef: {
      id: `src-${generateRandomId(6)}`,
      fileName: file.name || 'imported.pdf',
      mimeType: 'application/pdf',
      dataUri,
      pageCount: pageSizes.length,
    },
    pageSizes,
  };
}

export class PdfIoService extends Disposable implements IPdfIoService {
  private readonly _adapter$ = new BehaviorSubject<IPdfIoAdapter>({ name: 'frontend-default' });
  readonly adapter$ = this._adapter$.asObservable();
  private _aiCopilotAdapter: IPdfAiCopilotAdapter = { name: 'builtin-mm-layout-engine' };
  private _ocrAdapter: IPdfOcrAdapter | null = null;

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => this._adapter$.complete(),
    });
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
    }
  ): Promise<IPdfImportOutcome> {
    const defaultImport = context.defaultImport ?? fallbackReadFileAsOverlay;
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
      return normalizeBinaryToUint8Array(raw);
    }

    try {
      return await defaultExport();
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
