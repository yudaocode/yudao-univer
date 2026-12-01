import { createIdentifier, Disposable, type IDocumentData } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import {
  exportDocToOdtBytes,
  exportDocToRtf,
  importLegacyDocBytes,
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
import type { IDocImportWarning } from '../types/doc-sdt';
import { buildStructuredDocData, fillDatasetIntoDocSnapshot } from '../utils/doc-sdt-utils';

export type DocExportFormat = 'docx' | 'html' | 'pdf' | 'json' | 'rtf' | 'odt' | 'doc' | 'md';

/**
 * Per-operation IO execution target:
 * - `'auto'` (default): uses `'server'` when a server adapter hook is registered, otherwise `'browser'`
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

export interface IDocIoCapabilities {
  browser: {
    importDocx: true;
    exportDocx: true;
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
  recommendedDefaultTarget: 'server' | 'browser';
}

export interface IDocImportOutcomeReport {
  documentData: Partial<IDocumentData>;
  warnings: IDocImportWarning[];
  executedBy: 'browser' | 'server';
}

export interface IDocImportContext {
  unitId?: string;
  defaultImport: (file: File) => Promise<Partial<IDocumentData>>;
}

export interface IDocExportContext {
  unitId: string;
  snapshot: IDocumentData;
  format: DocExportFormat;
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  defaultExport: () => Promise<Uint8Array>;
}

export interface IDocSaveContext {
  unitId: string;
  snapshot: IDocumentData;
}

/**
 * Pluggable Import / Export / Save IO adapter for `@yudao/univer-docs`.
 * Built-in pure frontend engine supports `.docx` (with `<w:sdt>` Structured Document Tags),
 * `.html`, and `.json` out of the box; host apps can override any hook to delegate to backend APIs.
 */
export interface IDocIoAdapter {
  name?: string;
  importDoc?: (file: File, context: IDocImportContext) => Promise<Partial<IDocumentData>>;
  exportDoc?: (context: IDocExportContext) => Promise<Uint8Array | ArrayBuffer | Blob>;
  onSave?: (context: IDocSaveContext) => Promise<void> | void;
}

export interface IDocIoService {
  readonly adapter$: Observable<IDocIoAdapter>;
  getAdapter(): IDocIoAdapter;
  setAdapter(adapter: IDocIoAdapter): void;
  getIoCapabilities(): IDocIoCapabilities;
  importDoc(file: File, unitId?: string, options?: { target?: DocIoTarget }): Promise<Partial<IDocumentData>>;
  importDocWithReport(
    file: File,
    options?: { unitId?: string; target?: DocIoTarget }
  ): Promise<IDocImportOutcomeReport>;
  exportDoc(params: {
    unitId: string;
    snapshot: IDocumentData;
    format?: DocExportFormat;
    data?: Record<string, unknown>;
    pdfOptions?: IDocPdfExportOptions;
    target?: DocIoTarget;
  }): Promise<Uint8Array>;
  saveToHost(context: IDocSaveContext): Promise<boolean>;
}

export const IDocIoService = createIdentifier<IDocIoService>('yudao.univer-docs.io.service');

async function normalizeToUint8Array(raw: Uint8Array | ArrayBuffer | Blob): Promise<Uint8Array> {
  if (raw instanceof Uint8Array) return raw;
  if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
  return new Uint8Array(await raw.arrayBuffer());
}

export class DocIoService extends Disposable implements IDocIoService {
  private readonly _adapter$ = new BehaviorSubject<IDocIoAdapter>({ name: 'frontend-default' });
  readonly adapter$ = this._adapter$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({ dispose: () => this._adapter$.complete() });
  }

  getAdapter(): IDocIoAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: IDocIoAdapter): void {
    this._adapter$.next({ name: adapter.name ?? 'custom-adapter', ...adapter });
  }

  getIoCapabilities(): IDocIoCapabilities {
    const adapter = this._adapter$.getValue();
    const hasServerIo = Boolean(adapter.importDoc || adapter.exportDoc);
    return {
      browser: {
        importDocx: true,
        exportDocx: true,
        exportHtml: true,
        exportPdf: true,
        importMarkdown: true,
        exportMarkdown: true,
      },
      server: {
        adapterName: adapter.name || 'frontend-default',
        importDoc: Boolean(adapter.importDoc),
        exportDoc: Boolean(adapter.exportDoc),
        onSave: Boolean(adapter.onSave),
      },
      recommendedDefaultTarget: hasServerIo ? 'server' : 'browser',
    };
  }

  async importDocWithReport(
    file: File,
    options?: { unitId?: string; target?: DocIoTarget }
  ): Promise<IDocImportOutcomeReport> {
    let browserWarnings: IDocImportWarning[] = [];
    const defaultImport = async (f: File): Promise<Partial<IDocumentData>> => {
      const lower = f.name.toLowerCase();
      const baseTitle = f.name.replace(/\.[^.]+$/, '') || '未命名文档';
      if (lower.endsWith('.docx')) {
        const ab = await f.arrayBuffer();
        const report = await parseDocxBytesWithReport(new Uint8Array(ab), baseTitle);
        browserWarnings = report.warnings;
        return report.documentData;
      }
      if (
        lower.endsWith('.rtf') ||
        lower.endsWith('.odt') ||
        lower.endsWith('.doc') ||
        lower.endsWith('.xml')
      ) {
        const ab = await f.arrayBuffer();
        return importLegacyDocBytes(new Uint8Array(ab), baseTitle);
      }
      const text = await f.text();
      if (lower.endsWith('.json')) {
        return JSON.parse(text) as Partial<IDocumentData>;
      }
      if (lower.endsWith('.md') || lower.endsWith('.markdown')) {
        return importMarkdownToDocData(text, baseTitle);
      }
      const lines = text.replace(/\r\n/g, '\n').split('\n');
      return buildStructuredDocData({
        title: baseTitle,
        paragraphs: lines.map((line) => ({ segments: [line] })),
      });
    };

    const adapter = this._adapter$.getValue();
    const requested = options?.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.importDoc ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.importDoc) {
        throw new DocIoTargetError(
          '当前未配置服务端 Word 导入接口（importDoc），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      const documentData = await adapter.importDoc(file, {
        unitId: options?.unitId,
        defaultImport,
      });
      const serverWarnings = ((documentData as any)?.__importWarnings ?? []) as IDocImportWarning[];
      return {
        documentData,
        warnings: serverWarnings.length > 0 ? serverWarnings : browserWarnings,
        executedBy: 'server',
      };
    }

    try {
      const documentData = await defaultImport(file);
      return {
        documentData,
        warnings: browserWarnings,
        executedBy: 'browser',
      };
    } catch (err: any) {
      if (err && typeof err === 'object') {
        err.suggestedFallback = 'server';
      }
      throw err;
    }
  }

  async importDoc(
    file: File,
    unitId?: string,
    options?: { target?: DocIoTarget }
  ): Promise<Partial<IDocumentData>> {
    const res = await this.importDocWithReport(file, { unitId, target: options?.target });
    return res.documentData;
  }

  async exportDoc(params: {
    unitId: string;
    snapshot: IDocumentData;
    format?: DocExportFormat;
    data?: Record<string, unknown>;
    pdfOptions?: IDocPdfExportOptions;
    target?: DocIoTarget;
  }): Promise<Uint8Array> {
    const format = params.format ?? 'docx';
    const defaultExport = async (): Promise<Uint8Array> => {
      if (format === 'docx') {
        return exportDocxBytes(params.snapshot, params.data, {
          signatureImageDataUrl: params.pdfOptions?.signatureImageDataUrl,
        });
      }
      if (format === 'html') {
        const htmlPrintOpts = params.pdfOptions
          ? {
              watermarkText: params.pdfOptions.watermarkText,
              imageWatermarkDataUrl: params.pdfOptions.imageWatermarkDataUrl,
              imageWatermarkOpacity: params.pdfOptions.imageWatermarkOpacity,
              imageWatermarkRotationDeg: params.pdfOptions.imageWatermarkRotationDeg,
              imageWatermarkRepeat: params.pdfOptions.imageWatermarkRepeat,
              imageWatermarkGapPt: params.pdfOptions.imageWatermarkGapPt,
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
      const targetSnapshot = params.data
        ? fillDatasetIntoDocSnapshot(params.snapshot, params.data)
        : params.snapshot;
      return new TextEncoder().encode(JSON.stringify(targetSnapshot, null, 2));
    };

    const adapter = this._adapter$.getValue();
    const requested = params.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.exportDoc ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.exportDoc) {
        throw new DocIoTargetError(
          '当前未配置服务端 Word/PDF 导出接口（exportDoc），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      const raw = await adapter.exportDoc({
        unitId: params.unitId,
        snapshot: params.snapshot,
        format,
        data: params.data,
        pdfOptions: params.pdfOptions,
        defaultExport,
      });
      return normalizeToUint8Array(raw);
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

  async saveToHost(context: IDocSaveContext): Promise<boolean> {
    const adapter = this._adapter$.getValue();
    if (!adapter.onSave) return false;
    await adapter.onSave(context);
    return true;
  }
}
