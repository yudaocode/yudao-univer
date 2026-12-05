import {
  CanceledError,
  createIdentifier,
  Disposable,
  generateRandomId,
  type IDisposable,
  IUniverInstanceService,
  Optional,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  buildPdfTemplateFromOcrFields,
  generatePdfTemplateByPrompt,
  type IPdfAiCopilotAdapter,
  type IPdfOcrFieldInput,
} from '../adapters/pdf-ai-copilot';
import { fromPdfmeTemplate } from '../adapters/pdfme-adapter';
import {
  getRegisteredOcrAdapter,
  type IPdfOcrAdapter,
  registerOcrAdapter,
} from '../exporter/pdf-convert-and-compliance';
import { exportPdfBytes, type IPdfExportOptions } from '../exporter/pdf-exporter';
import {
  inspectPdfEncryption,
  PdfSecurityError,
  verifyAndDecryptPdfBytes,
} from '../exporter/pdf-security';
import { createDefaultPdfUnitData, type PdfUnitModel } from '../models/pdf-unit-model';
import {
  type IPdfjsAssetsConfig,
  type IPdfPage,
  type IPdfPageSize,
  type IPdfSourceDocumentRef,
  type IPdfUnitData,
  UNIVER_PDF_SCHEMA,
} from '../types/pdf-data';

export interface IPdfImportWarning {
  code: string;
  message: string;
  count?: number;
}

export type PdfRawImportWarning = IPdfImportWarning | string;

export type IPdfImportOutcome =
  | {
      /** Keep/replace background base PDF for print-overlay while preserving or resizing pages */
      mode: 'overlay';
      sourceDocumentRef: IPdfSourceDocumentRef;
      pageSizes: IPdfPageSize[];
      warnings?: IPdfImportWarning[];
    }
  | {
      /** Replace the entire editable `IPdfUnitData` unit snapshot (e.g. parsed by backend PDF parser) */
      mode: 'snapshot';
      snapshot: IPdfUnitData;
      warnings?: IPdfImportWarning[];
    };

export type IPdfIoAdapterImportResult =
  | (Omit<Extract<IPdfImportOutcome, { mode: 'overlay' }>, 'warnings'> & {
      warnings?: PdfRawImportWarning[];
    })
  | (Omit<Extract<IPdfImportOutcome, { mode: 'snapshot' }>, 'warnings'> & {
      warnings?: PdfRawImportWarning[];
    })
  | {
      snapshot: IPdfUnitData;
      warnings?: PdfRawImportWarning[];
    }
  | IPdfUnitData;

export interface IPdfImportOutcomeReport {
  snapshot: IPdfUnitData;
  outcome: IPdfImportOutcome;
  warnings: IPdfImportWarning[];
  executedBy: 'browser' | 'server';
  fileName?: string;
}

export interface IPdfImportOptions {
  unitId?: string;
  snapshot?: IPdfUnitData;
  target?: PdfIoTarget;
  password?: string;
  fileName?: string;
  signal?: AbortSignal;
  defaultImport?: (file: File) => Promise<any>;
}

export interface IPdfImportWithReportContext extends IPdfImportOptions {}

export interface IPdfImportContext {
  unitId: string;
  snapshot: IPdfUnitData;
  signal?: AbortSignal;
  /** Built-in pure frontend importer fallback */
  defaultImport: (file: File) => Promise<IPdfImportOutcome>;
}

export interface IPdfExportUnifiedOptions {
  unitId?: string;
  snapshot?: IPdfUnitData;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
  target?: PdfIoTarget;
  signal?: AbortSignal;
}

export interface IPdfExportContext {
  unitId: string;
  snapshot: IPdfUnitData;
  data?: Record<string, unknown>;
  options?: IPdfExportOptions;
  signal?: AbortSignal;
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

export interface IPdfIoFormatListConfig {
  import?: string[];
  export?: string[];
}

/**
 * Pluggable Import / Export / Save / Silent-Print SPI for `@yudaocode/univer-pdfs`.
 * By default, all operations run purely in the browser. Host applications (e.g. Spring Boot / Node.js / Local Print Agent)
 * can override any hook to delegate heavy parsing, rendering, silent printing, or persistence.
 */
export interface IPdfIoAdapter {
  /** Optional human-readable adapter label (e.g. `'frontend-default'` or `'yudao-spring-boot'`) */
  name?: string;
  /** Optional default IO target preference (`'auto' | 'browser' | 'server'`) */
  defaultIoTarget?: PdfIoTarget;
  /** Optional browser-side supported formats override (`boolean` or `{ import?: string[]; export?: string[] }`) */
  browserFormats?: IPdfIoFormatListConfig | boolean;
  /** Optional server-side supported formats declaration (`{ import?: string[]; export?: string[] }`) */
  serverFormats?: IPdfIoFormatListConfig;
  /** Custom PDF import hook (supports returning an `overlay` base PDF, a `snapshot` outcome, `{ snapshot, warnings }`, or raw `IPdfUnitData`) */
  importPdf?: (file: File, context: IPdfImportContext) => Promise<IPdfIoAdapterImportResult>;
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

export interface IPdfIoFormatCapability {
  browser: boolean;
  server: boolean;
  defaultTarget: 'browser' | 'server';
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
  defaultIoTarget: PdfIoTarget;
  recommendedDefaultTarget: 'server' | 'browser';
  formats: {
    import: Record<string, IPdfIoFormatCapability>;
    export: Record<string, IPdfIoFormatCapability>;
  };
}

export interface IPdfIoService {
  readonly adapter$: Observable<IPdfIoAdapter>;
  getAdapter(): IPdfIoAdapter;
  setAdapter(adapter: IPdfIoAdapter): void;
  patchAdapter(patch: Partial<IPdfIoAdapter>): void;
  getDefaultIoTarget(): PdfIoTarget;
  setDefaultIoTarget(target: PdfIoTarget): void;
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
      signal?: AbortSignal;
    }
  ): Promise<IPdfImportOutcome>;

  importPdfWithReport(
    file: File,
    context?: IPdfImportWithReportContext
  ): Promise<IPdfImportOutcomeReport>;

  exportPdf(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    data?: Record<string, unknown>;
    options?: IPdfExportOptions;
    target?: PdfIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;

  exportPdfWithTarget(params: IPdfExportUnifiedOptions): Promise<Uint8Array>;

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
  signal?: AbortSignal;
}

export type IPdfImportSourceResult = IPdfImportOutcome & {
  mode: 'overlay';
  bytes: Uint8Array;
  warnings?: IPdfImportWarning[];
};

function countJsInActionDict(
  actionDict: any,
  doc: any,
  PDFArrayCtor: any,
  PDFDictCtor: any,
  PDFNameCtor: any,
  visited = new Set<unknown>()
): number {
  if (!actionDict || visited.has(actionDict)) return 0;
  visited.add(actionDict);

  let count = 0;
  const actionType = actionDict.get?.(PDFNameCtor.of('S'))?.toString?.() || '';
  const hasJsEntry = actionDict.get?.(PDFNameCtor.of('JS')) !== undefined;
  if (actionType === '/JavaScript' || hasJsEntry) {
    count += 1;
  }

  const nextObj = actionDict.lookup?.(PDFNameCtor.of('Next'));
  if (nextObj instanceof PDFDictCtor) {
    count += countJsInActionDict(nextObj, doc, PDFArrayCtor, PDFDictCtor, PDFNameCtor, visited);
  } else if (nextObj instanceof PDFArrayCtor) {
    for (let i = 0; i < nextObj.size(); i++) {
      const sub = nextObj.lookupMaybe(i, PDFDictCtor);
      if (sub) {
        count += countJsInActionDict(sub, doc, PDFArrayCtor, PDFDictCtor, PDFNameCtor, visited);
      }
    }
  }
  return count;
}

function inspectPdfDocumentImportWarnings(
  doc: any,
  pdfLib: { PDFArray: any; PDFDict: any; PDFName: any }
): IPdfImportWarning[] {
  const { PDFArray, PDFDict, PDFName } = pdfLib;
  const warnings: IPdfImportWarning[] = [];

  let acroFieldCount = 0;
  const acroFormDict = doc.catalog.lookupMaybe(PDFName.of('AcroForm'), PDFDict);
  if (acroFormDict) {
    try {
      acroFieldCount = doc.getForm().getFields().length;
    } catch {
      const fieldsArr = acroFormDict.lookupMaybe(PDFName.of('Fields'), PDFArray);
      if (fieldsArr) {
        acroFieldCount = fieldsArr.size();
      }
    }
  }

  let jsCount = 0;
  const namesDict = doc.catalog.lookupMaybe(PDFName.of('Names'), PDFDict);
  const jsNameTree = namesDict?.lookupMaybe(PDFName.of('JavaScript'), PDFDict);
  if (jsNameTree) {
    const namesArr = jsNameTree.lookupMaybe(PDFName.of('Names'), PDFArray);
    jsCount += namesArr ? Math.max(1, Math.floor(namesArr.size() / 2)) : 1;
  }

  const openAction = doc.catalog.lookupMaybe(PDFName.of('OpenAction'), PDFDict);
  if (openAction) {
    jsCount += countJsInActionDict(openAction, doc, PDFArray, PDFDict, PDFName);
  }

  const catalogAA = doc.catalog.lookupMaybe(PDFName.of('AA'), PDFDict);
  if (catalogAA) {
    for (const [, actionRef] of catalogAA.entries()) {
      const act = doc.context.lookupMaybe(actionRef, PDFDict);
      if (act) {
        jsCount += countJsInActionDict(act, doc, PDFArray, PDFDict, PDFName);
      }
    }
  }

  let activeAnnotationCount = 0;
  let orphanWidgetCount = 0;
  for (const page of doc.getPages()) {
    const pageAA = page.node.lookupMaybe(PDFName.of('AA'), PDFDict);
    if (pageAA) {
      for (const [, actionRef] of pageAA.entries()) {
        const act = doc.context.lookupMaybe(actionRef, PDFDict);
        if (act) {
          jsCount += countJsInActionDict(act, doc, PDFArray, PDFDict, PDFName);
        }
      }
    }
    const annots = page.node.Annots();
    if (annots instanceof PDFArray) {
      for (let i = 0; i < annots.size(); i++) {
        const annot = annots.lookupMaybe(i, PDFDict);
        if (!annot) continue;
        const subtypeObj = annot.get(PDFName.of('Subtype'));
        const subtype = subtypeObj ? subtypeObj.toString() : '';
        if (subtype === '/Widget') {
          orphanWidgetCount += 1;
        } else if (subtype !== '/Popup') {
          activeAnnotationCount += 1;
        }

        const annotAction = annot.lookupMaybe(PDFName.of('A'), PDFDict);
        if (annotAction) {
          jsCount += countJsInActionDict(annotAction, doc, PDFArray, PDFDict, PDFName);
        }
        const annotAA = annot.lookupMaybe(PDFName.of('AA'), PDFDict);
        if (annotAA) {
          for (const [, actionRef] of annotAA.entries()) {
            const act = doc.context.lookupMaybe(actionRef, PDFDict);
            if (act) {
              jsCount += countJsInActionDict(act, doc, PDFArray, PDFDict, PDFName);
            }
          }
        }
      }
    }
  }

  const totalAcroFields = acroFieldCount > 0 ? acroFieldCount : orphanWidgetCount;
  if (totalAcroFields > 0) {
    warnings.push({
      code: 'ACROFORM_FIELDS_DETECTED',
      message: `检测到 ${totalAcroFields} 个交互式 AcroForm 表单域，底图叠加模式下将按静态页面保留。`,
      count: totalAcroFields,
    });
  }
  if (jsCount > 0) {
    warnings.push({
      code: 'EMBEDDED_JAVASCRIPT_DETECTED',
      message: `检测到 ${jsCount} 处内嵌 PDF JavaScript 脚本，导入与导出时已禁用脚本执行。`,
      count: jsCount,
    });
  }
  if (activeAnnotationCount > 0) {
    warnings.push({
      code: 'ACTIVE_ANNOTATIONS_DETECTED',
      message: `检测到 ${activeAnnotationCount} 个活动批注或链接对象，底图叠加模式下将按静态外观保留。`,
      count: activeAnnotationCount,
    });
  }

  return warnings;
}

export function normalizePdfImportWarnings(
  raw?: ReadonlyArray<IPdfImportWarning | string> | null
): IPdfImportWarning[] {
  if (!Array.isArray(raw)) return [];
  const normalized: IPdfImportWarning[] = [];
  for (let i = 0; i < raw.length; i++) {
    const item = raw[i];
    if (typeof item === 'string') {
      const trimmed = item.trim();
      if (trimmed) {
        normalized.push({
          code: `IMPORT_WARNING_${i + 1}`,
          message: trimmed,
        });
      }
    } else if (item && typeof item === 'object' && typeof item.message === 'string') {
      normalized.push({
        code: item.code || `IMPORT_WARNING_${i + 1}`,
        message: item.message,
        ...(typeof item.count === 'number' ? { count: item.count } : {}),
      });
    }
  }
  return normalized;
}

export function buildOverlayImportCandidateSnapshot(
  baseSnapshot: IPdfUnitData,
  outcome: Extract<IPdfImportOutcome, { mode: 'overlay' }>
): IPdfUnitData {
  const prevSnapshot = Tools.deepClone(baseSnapshot);
  const existingOrder = prevSnapshot.document?.pageOrder ?? [];
  const pageSizes = outcome.pageSizes ?? [];
  const totalPages = Math.max(1, pageSizes.length || outcome.sourceDocumentRef.pageCount || 1);

  const nextPages: Record<string, IPdfPage> = {};
  const nextPageOrder: string[] = [];
  const nextElementsByPage = Tools.deepClone(prevSnapshot.editState?.elementsByPage ?? {});
  const nextElementOrderByPage = Tools.deepClone(prevSnapshot.editState?.elementOrderByPage ?? {});

  for (let i = 0; i < totalPages; i++) {
    const pid = existingOrder[i] || `page-${generateRandomId(6)}`;
    nextPageOrder.push(pid);
    const resolvedSize = pageSizes[i] ?? pageSizes[0] ?? prevSnapshot.document.pageSize;
    nextPages[pid] = {
      id: pid,
      title: `Page ${i + 1}`,
      sourcePageNumber: i + 1,
      pageSize: Tools.deepClone(resolvedSize),
      backgroundColor: '#ffffff',
    };
    if (!nextElementsByPage[pid]) nextElementsByPage[pid] = {};
    if (!nextElementOrderByPage[pid]) nextElementOrderByPage[pid] = [];
  }

  return {
    ...prevSnapshot,
    sourceDocumentRef: Tools.deepClone(outcome.sourceDocumentRef),
    document: {
      ...prevSnapshot.document,
      pageSize: Tools.deepClone(pageSizes[0] ?? prevSnapshot.document.pageSize),
      pages: nextPages,
      pageOrder: nextPageOrder,
    },
    editState: {
      ...prevSnapshot.editState,
      elementsByPage: nextElementsByPage,
      elementOrderByPage: nextElementOrderByPage,
    },
  };
}

function normalizeAdapterImportResult(raw: unknown): {
  outcome: IPdfImportOutcome;
  warnings: IPdfImportWarning[];
} {
  if (!raw || typeof raw !== 'object') {
    throw new Error('[UniverPdfs] Invalid importPdf result: expected an IPdfImportOutcome or IPdfUnitData object.');
  }

  const record = raw as Record<string, any>;
  if (record.mode === 'overlay') {
    const warnings = normalizePdfImportWarnings(record.warnings);
    return {
      outcome: {
        mode: 'overlay',
        sourceDocumentRef: Tools.deepClone(record.sourceDocumentRef),
        pageSizes: Tools.deepClone(record.pageSizes ?? []),
        ...(warnings.length > 0 ? { warnings } : {}),
      },
      warnings,
    };
  }

  if (record.mode === 'snapshot') {
    const warnings = normalizePdfImportWarnings(record.warnings);
    const clonedSnapshot = Tools.deepClone(record.snapshot as IPdfUnitData);
    return {
      outcome: {
        mode: 'snapshot',
        snapshot: clonedSnapshot,
        ...(warnings.length > 0 ? { warnings } : {}),
      },
      warnings,
    };
  }

  if (record.snapshot && typeof record.snapshot === 'object') {
    const warnings = normalizePdfImportWarnings(record.warnings);
    const clonedSnapshot = Tools.deepClone(record.snapshot as IPdfUnitData);
    return {
      outcome: {
        mode: 'snapshot',
        snapshot: clonedSnapshot,
        ...(warnings.length > 0 ? { warnings } : {}),
      },
      warnings,
    };
  }

  if ('schema' in record || 'document' in record) {
    const warnings = normalizePdfImportWarnings(record.warnings);
    const clonedSnapshot = Tools.deepClone(record as unknown as IPdfUnitData);
    delete (clonedSnapshot as unknown as Record<string, unknown>).warnings;
    return {
      outcome: {
        mode: 'snapshot',
        snapshot: clonedSnapshot,
        ...(warnings.length > 0 ? { warnings } : {}),
      },
      warnings,
    };
  }

  throw new Error('[UniverPdfs] Unsupported importPdf adapter return payload.');
}

function normalizeFormatKeys(formats?: string[]): string[] {
  if (!Array.isArray(formats)) return [];
  return formats
    .map((f) => String(f || '').trim().replace(/^\./, '').toLowerCase())
    .filter(Boolean);
}

function detectImportFileFormat(file: File): 'pdf' | 'json' {
  const lowerName = String(file?.name || '').toLowerCase();
  const mime = String(file?.type || '').toLowerCase();
  if (lowerName.endsWith('.json') || mime === 'application/json') {
    return 'json';
  }
  return 'pdf';
}

export function createPdfAbortError(signal?: AbortSignal): DOMException | Error {
  const reason = signal?.reason;
  if (reason && typeof reason === 'object' && (reason as { name?: unknown }).name === 'AbortError') {
    return reason as DOMException | Error;
  }
  return typeof DOMException === 'function'
    ? new DOMException('The operation was aborted.', 'AbortError')
    : Object.assign(new Error('The operation was aborted.'), { name: 'AbortError' });
}

function isAbortErrorLike(err: unknown): boolean {
  return Boolean(err && typeof err === 'object' && (err as { name?: unknown }).name === 'AbortError');
}

function throwIfSignalAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw createPdfAbortError(signal);
  }
}

async function raceWithAbortSignal<T>(promise: Promise<T>, signal?: AbortSignal): Promise<T> {
  throwIfSignalAborted(signal);
  if (!signal) {
    return promise;
  }
  let onAbort: (() => void) | null = null;
  const abortPromise = new Promise<never>((_, reject) => {
    if (signal.aborted) {
      reject(createPdfAbortError(signal));
      return;
    }
    onAbort = () => reject(createPdfAbortError(signal));
    signal.addEventListener('abort', onAbort, { once: true });
  });
  void promise.catch(() => {});
  try {
    const result = await Promise.race([promise, abortPromise]);
    throwIfSignalAborted(signal);
    return result;
  } finally {
    if (onAbort) {
      signal.removeEventListener('abort', onAbort);
    }
  }
}

function attachSuggestedFallbackAndThrow(
  err: unknown,
  fallback: 'browser' | 'server',
  signal?: AbortSignal
): never {
  if (signal?.aborted || isAbortErrorLike(err)) {
    throw isAbortErrorLike(err) ? err : createPdfAbortError(signal);
  }
  if (err && typeof err === 'object') {
    if (!(err as Record<string, unknown>).suggestedFallback) {
      try {
        (err as Record<string, unknown>).suggestedFallback = fallback;
      } catch {
        // Ignore non-extensible error instances
      }
    }
    throw err;
  }
  const wrapped: Error & { suggestedFallback?: 'browser' | 'server' } = new Error(String(err));
  wrapped.suggestedFallback = fallback;
  throw wrapped;
}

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
  throwIfSignalAborted(options?.signal);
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
    const ab = await raceWithAbortSignal((source as Blob).arrayBuffer(), options?.signal);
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

  throwIfSignalAborted(options?.signal);
  const { PDFArray, PDFDict, PDFDocument, PDFName } = await import('pdf-lib');
  throwIfSignalAborted(options?.signal);
  let pageSizes: IPdfPageSize[] = [];
  let warnings: IPdfImportWarning[] = [];

  // Decrypt Standard RC4 encrypted PDFs cleanly before PDFDocument.load & canvas dataUri emission
  const encInspection = inspectPdfEncryption(bytes);
  if (encInspection.encrypted) {
    try {
      bytes = await verifyAndDecryptPdfBytes(bytes, options?.password);
    } catch (secErr: any) {
      if (secErr instanceof PdfSecurityError) {
        if (secErr.code === 'PDF_PASSWORD_REQUIRED' || secErr.code === 'PDF_INVALID_PASSWORD') {
          throw new PdfImportError('ENCRYPTED_PDF_PASSWORD_REQUIRED', secErr.message);
        }
      }
      // Fall through to pdfjs-dist / PDFDocument.load fallback for AES or non-standard handlers
    }
  }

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
    warnings = inspectPdfDocumentImportWarnings(doc, { PDFArray, PDFDict, PDFName });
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
          warnings = inspectPdfDocumentImportWarnings(doc, { PDFArray, PDFDict, PDFName });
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

  throwIfSignalAborted(options?.signal);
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
    warnings,
  };
}

async function fallbackReadFileAsOutcome(
  file: File,
  baseSnapshot: IPdfUnitData,
  password?: string,
  signal?: AbortSignal,
  explicitFileName?: string
): Promise<IPdfImportOutcome> {
  throwIfSignalAborted(signal);
  if (detectImportFileFormat(file) === 'json') {
    const rawText =
      typeof file.text === 'function'
        ? await raceWithAbortSignal(file.text(), signal)
        : new TextDecoder().decode(await raceWithAbortSignal(file.arrayBuffer(), signal));
    throwIfSignalAborted(signal);
    let parsed: any;
    try {
      parsed = JSON.parse(rawText);
    } catch (err: any) {
      throw new PdfImportError(
        'INVALID_PDF_HEADER',
        `JSON 模板解析失败: ${err?.message || String(err)}`
      );
    }

    if (parsed?.schema === UNIVER_PDF_SCHEMA || (parsed?.document && parsed?.editState)) {
      return {
        mode: 'snapshot',
        snapshot: createDefaultPdfUnitData({
          ...parsed,
          id: parsed.id || baseSnapshot.id,
        }),
      };
    }

    if (parsed?.schemas && Array.isArray(parsed.schemas)) {
      return {
        mode: 'snapshot',
        snapshot: fromPdfmeTemplate(parsed, {
          id: baseSnapshot.id,
          name: (explicitFileName || file.name || baseSnapshot.name || 'Imported Template').replace(
            /\.json$/i,
            ''
          ),
        }),
      };
    }

    throw new PdfImportError(
      'INVALID_PDF_HEADER',
      '未识别的 JSON 模板格式：请提供标准 IPdfUnitData 或 pdfme Template JSON。'
    );
  }

  const imported = await importPdfSource(file, {
    fileName: explicitFileName || file.name || 'imported.pdf',
    password,
    signal,
  });
  return {
    mode: 'overlay',
    sourceDocumentRef: imported.sourceDocumentRef,
    pageSizes: imported.pageSizes,
    ...(imported.warnings?.length ? { warnings: imported.warnings } : {}),
  };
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
  private _serviceDefaultIoTarget?: PdfIoTarget;

  constructor(
    @Optional(IUniverInstanceService)
    private readonly _univerInstanceService?: IUniverInstanceService
  ) {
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
    if (adapter.defaultIoTarget !== undefined) {
      this._serviceDefaultIoTarget = undefined;
    }
    this._adapter$.next({
      name: adapter.name ?? 'custom-adapter',
      ...adapter,
    });
  }

  patchAdapter(patch: Partial<IPdfIoAdapter>): void {
    if (patch.defaultIoTarget !== undefined) {
      this._serviceDefaultIoTarget = undefined;
    }
    this._adapter$.next({
      ...this._adapter$.getValue(),
      ...patch,
    });
  }

  getDefaultIoTarget(): PdfIoTarget {
    return this._serviceDefaultIoTarget ?? this._adapter$.getValue().defaultIoTarget ?? 'auto';
  }

  setDefaultIoTarget(target: PdfIoTarget): void {
    const normalized: PdfIoTarget =
      target === 'browser' || target === 'server' || target === 'auto' ? target : 'auto';
    this._serviceDefaultIoTarget = normalized;
    this._adapter$.next({
      ...this._adapter$.getValue(),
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
    const defaultIoTarget = this.getDefaultIoTarget();
    const serverImportPdf = Boolean(adapter.importPdf);
    const serverExportPdf = Boolean(adapter.exportPdf);
    const hasServerIo = serverImportPdf || serverExportPdf;

    const recommendedDefaultTarget: 'server' | 'browser' =
      defaultIoTarget === 'browser'
        ? 'browser'
        : defaultIoTarget === 'server'
          ? 'server'
          : hasServerIo
            ? 'server'
            : 'browser';

    const browserFmtCfg =
      adapter.browserFormats && typeof adapter.browserFormats === 'object'
        ? adapter.browserFormats
        : undefined;
    const browserImportList = browserFmtCfg?.import
      ? normalizeFormatKeys(browserFmtCfg.import)
      : null;
    const browserExportList = browserFmtCfg?.export
      ? normalizeFormatKeys(browserFmtCfg.export)
      : null;
    const serverImportList = adapter.serverFormats?.import
      ? normalizeFormatKeys(adapter.serverFormats.import)
      : null;
    const serverExportList = adapter.serverFormats?.export
      ? normalizeFormatKeys(adapter.serverFormats.export)
      : null;

    const importFormatKeys = new Set<string>([
      'pdf',
      'json',
      ...(browserImportList ?? []),
      ...(serverImportList ?? []),
    ]);
    const exportFormatKeys = new Set<string>([
      'pdf',
      'json',
      ...(browserExportList ?? []),
      ...(serverExportList ?? []),
    ]);

    const resolveTargetForCap = (serverSupported: boolean): 'browser' | 'server' => {
      if (defaultIoTarget === 'server') return 'server';
      if (defaultIoTarget === 'browser') return 'browser';
      return serverSupported ? 'server' : 'browser';
    };

    const importFormats: Record<string, IPdfIoFormatCapability> = {};
    for (const fmt of importFormatKeys) {
      const browserSupported =
        adapter.browserFormats === false
          ? false
          : browserImportList !== null
            ? browserImportList.includes(fmt)
            : fmt === 'pdf' || fmt === 'json';
      const serverSupported = !serverImportPdf
        ? false
        : serverImportList !== null
          ? serverImportList.includes(fmt)
          : fmt === 'pdf';
      importFormats[fmt] = {
        browser: browserSupported,
        server: serverSupported,
        defaultTarget: resolveTargetForCap(serverSupported),
      };
    }

    const exportFormats: Record<string, IPdfIoFormatCapability> = {};
    for (const fmt of exportFormatKeys) {
      const browserSupported =
        adapter.browserFormats === false
          ? false
          : browserExportList !== null
            ? browserExportList.includes(fmt)
            : fmt === 'pdf' || fmt === 'json';
      const serverSupported =
        fmt === 'pdf'
          ? serverExportPdf && (serverExportList !== null ? serverExportList.includes('pdf') : true)
          : Boolean(adapter.exportPdf || adapter.onSave) &&
            serverExportList !== null &&
            serverExportList.includes(fmt);
      exportFormats[fmt] = {
        browser: browserSupported,
        server: serverSupported,
        defaultTarget: resolveTargetForCap(serverSupported),
      };
    }

    return {
      browser: {
        importOverlayPdf: true,
        exportPdf: true,
        exportBatchPdf: true,
      },
      server: {
        adapterName: adapter.name || 'frontend-default',
        importPdf: serverImportPdf,
        exportPdf: serverExportPdf,
        onSave: Boolean(adapter.onSave),
        silentPrint: Boolean(adapter.onSilentPrint),
      },
      defaultIoTarget,
      recommendedDefaultTarget,
      formats: {
        import: importFormats,
        export: exportFormats,
      },
    };
  }

  private _resolveBaseSnapshotForImport(context?: {
    unitId?: string;
    snapshot?: IPdfUnitData;
  }): { unitId: string; baseSnapshot: IPdfUnitData } {
    if (context?.snapshot) {
      const cloned = Tools.deepClone(context.snapshot);
      return {
        unitId: context.unitId || cloned.id,
        baseSnapshot: cloned,
      };
    }

    if (this._univerInstanceService) {
      const unit = context?.unitId
        ? this._univerInstanceService.getUnit<PdfUnitModel>(
            context.unitId,
            UniverInstanceType.UNIVER_PDF
          )
        : this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(
            UniverInstanceType.UNIVER_PDF
          );
      if (unit) {
        return {
          unitId: unit.getUnitId(),
          baseSnapshot: unit.save(),
        };
      }
    }

    const fallback = createDefaultPdfUnitData(
      context?.unitId ? { id: context.unitId } : undefined
    );
    return {
      unitId: fallback.id,
      baseSnapshot: fallback,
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
      signal?: AbortSignal;
    }
  ): Promise<IPdfImportOutcome> {
    const report = await this.importPdfWithReport(file, context);
    return report.outcome;
  }

  async importPdfWithReport(
    file: File,
    context?: IPdfImportWithReportContext
  ): Promise<IPdfImportOutcomeReport> {
    const signal = context?.signal;
    throwIfSignalAborted(signal);

    const { unitId, baseSnapshot } = this._resolveBaseSnapshotForImport(context);
    const adapter = this._adapter$.getValue();
    const caps = this.getIoCapabilities();
    const fmt = detectImportFileFormat(file);
    const fmtCap = caps.formats.import[fmt] ?? caps.formats.import.pdf;

    const requested = context?.target ?? this.getDefaultIoTarget();
    const effective: 'browser' | 'server' =
      requested === 'auto' ? fmtCap.defaultTarget : requested;

    const defaultImport = async (f: File): Promise<IPdfImportOutcome> => {
      throwIfSignalAborted(signal);
      if (context?.defaultImport) {
        const customRaw = await raceWithAbortSignal(context.defaultImport(f), signal);
        return normalizeAdapterImportResult(customRaw).outcome;
      }
      return fallbackReadFileAsOutcome(f, baseSnapshot, context?.password, signal, context?.fileName);
    };

    let rawResult: unknown;
    if (effective === 'server') {
      if (!adapter.importPdf || !fmtCap.server) {
        throw new PdfIoTargetError(
          '当前未配置服务端 PDF 导入接口（importPdf），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      try {
        rawResult = await raceWithAbortSignal(
          adapter.importPdf(file, {
            unitId,
            snapshot: Tools.deepClone(baseSnapshot),
            ...(signal ? { signal } : {}),
            defaultImport,
          }),
          signal
        );
      } catch (err) {
        attachSuggestedFallbackAndThrow(err, 'browser', signal);
      }
    } else {
      if (!context?.defaultImport && !fmtCap.browser) {
        attachSuggestedFallbackAndThrow(
          new Error(`当前浏览器端未启用 .${fmt} 格式导入；请切换为「服务端处理」重试`),
          'server',
          signal
        );
      }
      try {
        rawResult = context?.defaultImport
          ? await raceWithAbortSignal(context.defaultImport(file), signal)
          : await fallbackReadFileAsOutcome(
              file,
              baseSnapshot,
              context?.password,
              signal,
              context?.fileName
            );
      } catch (err) {
        attachSuggestedFallbackAndThrow(err, 'server', signal);
      }
    }

    throwIfSignalAborted(signal);
    const { outcome, warnings } = normalizeAdapterImportResult(rawResult);
    const candidateSnapshot =
      outcome.mode === 'snapshot'
        ? Tools.deepClone(outcome.snapshot)
        : buildOverlayImportCandidateSnapshot(baseSnapshot, outcome);

    throwIfSignalAborted(signal);
    return {
      snapshot: candidateSnapshot,
      outcome,
      warnings,
      executedBy: effective,
      fileName:
        context?.fileName ||
        file?.name ||
        (outcome.mode === 'overlay'
          ? outcome.sourceDocumentRef.fileName
          : candidateSnapshot.name) ||
        undefined,
    };
  }

  async exportPdfWithTarget(params: IPdfExportUnifiedOptions): Promise<Uint8Array> {
    const signal = params.signal ?? params.options?.signal;
    throwIfSignalAborted(signal);
    const { unitId, baseSnapshot } = this._resolveBaseSnapshotForImport({
      unitId: params.unitId,
      snapshot: params.snapshot,
    });
    return this.exportPdf({
      unitId,
      snapshot: params.snapshot ?? baseSnapshot,
      data: params.data,
      options: params.options,
      target: params.target,
      signal,
    });
  }

  async exportPdf(params: {
    unitId: string;
    snapshot: IPdfUnitData;
    data?: Record<string, unknown>;
    options?: IPdfExportOptions;
    target?: PdfIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array> {
    const signal = params.signal ?? params.options?.signal;
    throwIfSignalAborted(signal);

    const effectiveOptions: IPdfExportOptions | undefined = signal
      ? { ...(params.options ?? {}), signal }
      : params.options;

    const beforeEvent: IBeforePdfExportHookParams = {
      unitId: params.unitId,
      snapshot: params.snapshot,
      data: params.data,
      options: effectiveOptions,
      cancel: false,
    };
    if (this.runBeforeExportHooks(beforeEvent)) {
      throw new CanceledError();
    }
    throwIfSignalAborted(signal);

    const defaultExport = () =>
      raceWithAbortSignal(
        exportPdfBytes(params.snapshot, params.data, effectiveOptions),
        signal
      );
    const adapter = this._adapter$.getValue();
    const caps = this.getIoCapabilities();
    const pdfExportCap = caps.formats.export.pdf;
    const requested = params.target ?? this.getDefaultIoTarget();
    const effective: 'browser' | 'server' =
      requested === 'auto' ? pdfExportCap.defaultTarget : requested;

    if (effective === 'server') {
      if (!adapter.exportPdf || !pdfExportCap.server) {
        throw new PdfIoTargetError(
          '当前未配置服务端 PDF 导出接口（exportPdf），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      let bytes: Uint8Array;
      try {
        const raw = await raceWithAbortSignal(
          adapter.exportPdf({
            unitId: params.unitId,
            snapshot: params.snapshot,
            data: params.data,
            options: effectiveOptions,
            ...(signal ? { signal } : {}),
            defaultExport,
          }),
          signal
        );
        bytes = await raceWithAbortSignal(normalizeBinaryToUint8Array(raw), signal);
      } catch (err) {
        attachSuggestedFallbackAndThrow(err, 'browser', signal);
      }
      throwIfSignalAborted(signal);
      this.notifyExported({
        unitId: params.unitId,
        bytes,
        byteLength: bytes.byteLength,
        options: params.options,
      });
      return bytes;
    }

    if (!pdfExportCap.browser) {
      attachSuggestedFallbackAndThrow(
        new Error('当前浏览器端未启用 PDF 导出；请切换为「服务端处理」重试'),
        'server',
        signal
      );
    }

    try {
      const bytes = await defaultExport();
      throwIfSignalAborted(signal);
      this.notifyExported({
        unitId: params.unitId,
        bytes,
        byteLength: bytes.byteLength,
        options: params.options,
      });
      return bytes;
    } catch (err) {
      attachSuggestedFallbackAndThrow(err, 'server', signal);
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

export async function exportPdfWithTarget(
  ioService: IPdfIoService,
  params: IPdfExportUnifiedOptions
): Promise<Uint8Array>;
export async function exportPdfWithTarget(
  snapshot: IPdfUnitData,
  options?: Omit<IPdfExportUnifiedOptions, 'snapshot'> & { ioService?: IPdfIoService }
): Promise<Uint8Array>;
export async function exportPdfWithTarget(
  params: IPdfExportUnifiedOptions & { snapshot: IPdfUnitData; ioService?: IPdfIoService }
): Promise<Uint8Array>;
export async function exportPdfWithTarget(
  arg1:
    | IPdfIoService
    | IPdfUnitData
    | (IPdfExportUnifiedOptions & { snapshot: IPdfUnitData; ioService?: IPdfIoService }),
  arg2?: IPdfExportUnifiedOptions & { ioService?: IPdfIoService }
): Promise<Uint8Array> {
  if (arg1 && typeof (arg1 as IPdfIoService).exportPdfWithTarget === 'function') {
    return (arg1 as IPdfIoService).exportPdfWithTarget(arg2 ?? {});
  }
  if (arg1 && typeof arg1 === 'object' && 'document' in arg1 && 'editState' in arg1) {
    const snap = arg1 as IPdfUnitData;
    const extIo = arg2?.ioService;
    if (extIo) {
      return extIo.exportPdfWithTarget({
        ...arg2,
        unitId: arg2?.unitId ?? snap.id,
        snapshot: snap,
      });
    }
    const localIo = new PdfIoService();
    try {
      return await localIo.exportPdfWithTarget({
        ...arg2,
        unitId: arg2?.unitId ?? snap.id,
        snapshot: snap,
      });
    } finally {
      localIo.dispose();
    }
  }
  const unified = arg1 as IPdfExportUnifiedOptions & {
    snapshot: IPdfUnitData;
    ioService?: IPdfIoService;
  };
  if (unified.ioService) {
    return unified.ioService.exportPdfWithTarget(unified);
  }
  const localIo = new PdfIoService();
  try {
    return await localIo.exportPdfWithTarget(unified);
  } finally {
    localIo.dispose();
  }
}
