import {
  CellValueType,
  createIdentifier,
  Disposable,
  generateRandomId,
  type IAccessor,
  type ICellData,
  Injector,
  IUniverInstanceService,
  type IWorkbookData,
  LocaleType,
  type Nullable,
  Optional,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import { exportOdsBytes, importOdsBytes } from '../exporter/ods-codec';
import { exportWorkbookToPdfBytes } from '../exporter/sheet-pdf-exporter';
import { exportXlsbBytes, importXlsbBytes, isXlsbBytes } from '../exporter/xlsb-codec';
import {
  exportWorkbookToLegacyXlsBytes,
  importLegacyXlsToWorkbook,
} from '../exporter/xls-compat';
import {
  exportWorkbookToXmlReportTemplate,
  importXmlReportTemplateToWorkbook,
  isXmlReportTemplateContent,
} from '../exporter/xml-report-adapter';
import {
  exportSheetPrintHtml,
  exportWorksheetCsv,
  exportXlsxBytes,
  type IXlsxFidelityDeclaration,
  type IXlsxImportWarning,
  parseXlsxBytesWithReport,
  XLSX_FIDELITY_DECLARATION,
} from '../exporter/xlsx-exporter';
import { ISheetTemplateService } from './sheet-template.service';
import type {
  ISheetDictOption,
  ISheetDrillDownEvent,
  ISheetFillChangeset,
  ISheetFillSubmitPayload,
  ISheetFillSubmittedEvent,
  ISheetFloatingChart,
  ISheetImageResolvedPayload,
  ISheetImageResolver,
  ISheetLifecycleHooks,
  ISheetPrintConfig,
  ISheetResolvedChartData,
  ISheetTemplateMetadata,
  ISheetVersionSnapshot,
  SheetImplicitExpand,
} from '../types/sheet-report';
import { resolveSheetImageBytes } from '../utils/sheet-barcode-encoder';
import { compileWorkbookWithDataset, evaluateBasicSheetFormulas } from '../utils/sheet-dataset-engine';
import { getCellYudaoMeta } from '../utils/sheet-pro-analytics';
import { exportSheetToDocxBytes } from '../utils/sheet-query-and-analytics';

export type SheetExportFormat =
  | 'xlsx'
  | 'xlsb'
  | 'xls'
  | 'ods'
  | 'csv'
  | 'html'
  | 'pdf'
  | 'docx'
  | 'xml'
  | 'json';

export const SHEET_IO_FORMAT_LIST: readonly SheetExportFormat[] = [
  'xlsx',
  'xlsb',
  'xls',
  'ods',
  'csv',
  'xml',
  'json',
  'html',
  'pdf',
  'docx',
] as const;

const DEFAULT_BROWSER_IMPORT_FORMATS = new Set<string>([
  'xlsx',
  'xlsb',
  'xls',
  'ods',
  'csv',
  'xml',
  'json',
]);
const DEFAULT_BROWSER_EXPORT_FORMATS = new Set<string>([
  'xlsx',
  'xlsb',
  'xls',
  'ods',
  'csv',
  'xml',
  'json',
  'html',
  'pdf',
  'docx',
]);

/**
 * Per-operation IO execution target:
 * - `'auto'` (default): uses `'server'` when a server adapter hook supports the format, otherwise `'browser'`
 * - `'browser'`: forces local browser engine (zero upload; never silently falls back to server on error)
 * - `'server'`: forces backend adapter hook (throws `SheetIoTargetError` if not configured; never silently falls back to browser)
 */
export type SheetIoTarget = 'auto' | 'browser' | 'server';

export type SheetIoTargetErrorCode =
  | 'SERVER_ADAPTER_NOT_CONFIGURED'
  | 'TARGET_FORMAT_UNSUPPORTED'
  | 'TARGET_EXECUTION_FAILED';

export class SheetIoTargetError extends Error {
  readonly code: SheetIoTargetErrorCode;
  readonly target: 'browser' | 'server';
  readonly suggestedFallback: 'browser' | 'server';

  constructor(
    message: string,
    options?: {
      code?: SheetIoTargetErrorCode;
      target?: 'browser' | 'server';
      suggestedFallback?: 'browser' | 'server';
      cause?: unknown;
    }
  ) {
    super(message);
    this.name = 'SheetIoTargetError';
    const target = options?.target ?? 'server';
    this.code = options?.code ?? 'SERVER_ADAPTER_NOT_CONFIGURED';
    this.target = target;
    this.suggestedFallback =
      options?.suggestedFallback ?? (target === 'server' ? 'browser' : 'server');
    if (options?.cause !== undefined) {
      (this as Error & { cause?: unknown }).cause = options.cause;
    }
  }
}

export interface ISheetIoFormatTargetCapability {
  browser: boolean;
  server: boolean;
  defaultTarget: 'browser' | 'server';
}

export interface ISheetIoCapabilities {
  browser: {
    importXlsx: true;
    importXlsb: true;
    importXls: true;
    importOds: true;
    importCsv: true;
    importXml: true;
    exportXlsx: true;
    exportXlsb: true;
    exportXls: true;
    exportOds: true;
    exportCsv: true;
    exportHtml: true;
    exportPdf: true;
    exportDocx: true;
    exportXml: true;
  };
  server: {
    adapterName: string;
    importSheet: boolean;
    exportSheet: boolean;
    onSave: boolean;
  };
  defaultIoTarget: SheetIoTarget;
  recommendedDefaultTarget: 'server' | 'browser';
  formats: {
    import: Record<string, ISheetIoFormatTargetCapability>;
    export: Record<string, ISheetIoFormatTargetCapability>;
  };
  xlsxFidelity: IXlsxFidelityDeclaration;
}

export type ISheetImportWarningInput =
  | IXlsxImportWarning
  | { code?: string; message: string; count?: number }
  | string;

export interface ISheetImportWarning {
  code: string;
  message: string;
  count?: number;
}

export interface ISheetAdapterImportResult {
  snapshot?: Partial<IWorkbookData>;
  workbookData?: Partial<IWorkbookData>;
  warnings?: ISheetImportWarningInput[];
}

export interface ISheetImportOutcomeReport {
  snapshot: Partial<IWorkbookData>;
  workbookData: Partial<IWorkbookData>;
  warnings: ISheetImportWarning[];
  executedBy: 'browser' | 'server';
  fileName: string;
}

export interface ISheetImportOptions {
  unitId?: string;
  target?: SheetIoTarget;
  password?: string;
  signal?: AbortSignal;
}

export interface ISheetExportOptions {
  unitId?: string;
  snapshot?: IWorkbookData;
  format?: SheetExportFormat;
  sheetId?: string;
  data?: Record<string, unknown>;
  printConfig?: Partial<ISheetPrintConfig>;
  metadata?: ISheetTemplateMetadata;
  implicitExpand?: SheetImplicitExpand;
  password?: string;
  target?: SheetIoTarget;
  signal?: AbortSignal;
}

export interface ISheetImportContext {
  unitId?: string;
  signal?: AbortSignal;
  defaultImport: (file: File) => Promise<Partial<IWorkbookData>>;
}

export interface ISheetExportContext {
  unitId: string;
  snapshot: IWorkbookData;
  format: SheetExportFormat;
  data?: Record<string, unknown>;
  printConfig?: Partial<ISheetPrintConfig>;
  signal?: AbortSignal;
  defaultExport: () => Promise<Uint8Array>;
}

export interface ISheetSaveContext {
  unitId: string;
  snapshot: IWorkbookData;
}

/**
 * Pluggable Import / Export / Save / DrillDown / FillSubmit / ChartRender adapter for `@yudaocode/univer-sheets`.
 * Built-in pure frontend engine supports `.xlsx`, `.csv`, `.html` print, and SVG charts out of the box;
 * host apps (`yudao-ui-admin-vue3` / `yudao-ui-admin-vben`) can override any hook to connect Spring Boot & ECharts.
 */
export interface ISheetIoAdapter extends ISheetImageResolver, ISheetLifecycleHooks {
  name?: string;
  defaultIoTarget?: SheetIoTarget;
  browserFormats?: { import?: string[]; export?: string[] } | boolean;
  serverFormats?: { import?: string[]; export?: string[] };
  importSheet?: (
    file: File,
    context: ISheetImportContext
  ) => Promise<Partial<IWorkbookData> | ISheetAdapterImportResult>;
  exportSheet?: (context: ISheetExportContext) => Promise<Uint8Array | ArrayBuffer | Blob>;
  onSave?: (context: ISheetSaveContext) => Promise<void> | void;
  onDrillDown?: (event: ISheetDrillDownEvent) => void;
  onSubmitFill?: (payload: ISheetFillSubmitPayload) => Promise<void> | void;
  onCheckUnique?: (params: {
    unitId: string;
    sheetId: string;
    cellRef: string;
    fieldKey: string;
    value: unknown;
  }) => Promise<{ unique: boolean; message?: string }>;
  onBeforeSubmit?: (
    changeset: ISheetFillChangeset
  ) => Promise<boolean | { allow: boolean; message?: string }>;
  onAfterPrint?: (unitId: string) => void;
  loadDictOptions?: (dictCode: string) => Promise<ISheetDictOption[]>;
  onSaveVersion?: (version: ISheetVersionSnapshot) => Promise<void> | void;
  renderChart?: (
    container: HTMLElement,
    chart: ISheetFloatingChart,
    data: ISheetResolvedChartData
  ) => (() => void) | void;
}

export interface ISheetIoService {
  readonly adapter$: Observable<ISheetIoAdapter>;
  readonly defaultIoTarget$: Observable<SheetIoTarget>;
  readonly drillDown$: Observable<ISheetDrillDownEvent>;
  readonly fillSubmitted$: Observable<ISheetFillSubmittedEvent>;
  getAdapter(): ISheetIoAdapter;
  setAdapter(adapter: ISheetIoAdapter): void;
  getDefaultIoTarget(): SheetIoTarget;
  setDefaultIoTarget(target: SheetIoTarget): void;
  getIoCapabilities(): ISheetIoCapabilities;
  importSheet(
    file: File,
    unitId?: string,
    options?: ISheetImportOptions
  ): Promise<Partial<IWorkbookData>>;
  importSheetWithReport(
    file: File,
    options?: ISheetImportOptions
  ): Promise<ISheetImportOutcomeReport>;
  importWorkbook(
    fileOrBytes: File | Uint8Array,
    options?: ISheetImportOptions & { format?: SheetExportFormat; fileName?: string }
  ): Promise<Partial<IWorkbookData>>;
  exportWorkbook(params: {
    unitId?: string;
    snapshot: IWorkbookData;
    format?: SheetExportFormat;
    sheetId?: string;
    data?: Record<string, unknown>;
    printConfig?: Partial<ISheetPrintConfig>;
    metadata?: ISheetTemplateMetadata;
    implicitExpand?: SheetImplicitExpand;
    password?: string;
    target?: SheetIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  exportSheet(params: {
    unitId: string;
    snapshot: IWorkbookData;
    format?: SheetExportFormat;
    sheetId?: string;
    data?: Record<string, unknown>;
    printConfig?: Partial<ISheetPrintConfig>;
    metadata?: ISheetTemplateMetadata;
    implicitExpand?: SheetImplicitExpand;
    password?: string;
    target?: SheetIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  exportSheetFromUnit(
    unitOrOptions?: string | Workbook | ISheetExportOptions,
    options?: ISheetExportOptions
  ): Promise<Uint8Array>;
  saveToHost(context: ISheetSaveContext): Promise<boolean>;
  triggerDrillDown(event: ISheetDrillDownEvent): void;
  submitFillData(
    payload: ISheetFillSubmitPayload,
    context?: { unitId?: string; changeset?: ISheetFillChangeset }
  ): Promise<boolean>;
  emitFillSubmitted(event: ISheetFillSubmittedEvent): void;
  checkCellUnique(params: {
    unitId: string;
    sheetId: string;
    cellRef: string;
    fieldKey: string;
    value: unknown;
  }): Promise<{ unique: boolean; message?: string }>;
  checkBeforeSubmit(changeset: ISheetFillChangeset): Promise<{ allow: boolean; message?: string }>;
  notifyAfterPrint(unitId: string): void;
  loadDictOptions(dictCode: string, fallbackDicts?: Record<string, ISheetDictOption[]>): Promise<ISheetDictOption[]>;
}

export const ISheetIoService = createIdentifier<ISheetIoService>('yudao.univer-sheets.io.service');

function normalizeFormatToken(raw: string): string {
  const cleaned = String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/^\.+/, '');
  if (cleaned === 'htm') return 'html';
  if (cleaned.endsWith('.xml')) return 'xml';
  if (cleaned.endsWith('.json')) return 'json';
  return cleaned;
}

export function inferSheetFileFormat(fileName?: string): SheetExportFormat {
  const lower = String(fileName ?? '').trim().toLowerCase();
  if (lower.endsWith('.xlsx')) return 'xlsx';
  if (lower.endsWith('.xlsb')) return 'xlsb';
  if (lower.endsWith('.xls')) return 'xls';
  if (lower.endsWith('.ods')) return 'ods';
  if (lower.endsWith('.xml')) return 'xml';
  if (lower.endsWith('.json')) return 'json';
  if (lower.endsWith('.html') || lower.endsWith('.htm')) return 'html';
  if (lower.endsWith('.pdf')) return 'pdf';
  if (lower.endsWith('.docx')) return 'docx';
  return 'csv';
}

export function normalizeSheetImportWarnings(
  rawWarnings?: ReadonlyArray<ISheetImportWarningInput | null | undefined>
): ISheetImportWarning[] {
  if (!Array.isArray(rawWarnings) || rawWarnings.length === 0) return [];
  const out: ISheetImportWarning[] = [];
  for (const item of rawWarnings) {
    if (!item) continue;
    if (typeof item === 'string') {
      const msg = item.trim();
      if (msg) {
        out.push({ code: 'IMPORT_WARNING', message: msg });
      }
      continue;
    }
    if (typeof item === 'object') {
      const msg = String(item.message ?? '').trim();
      if (!msg) continue;
      const code =
        typeof item.code === 'string' && item.code.trim() !== ''
          ? item.code.trim()
          : 'IMPORT_WARNING';
      const count =
        typeof item.count === 'number' && Number.isFinite(item.count) ? item.count : undefined;
      out.push({
        code,
        message: msg,
        ...(count !== undefined ? { count } : {}),
      });
    }
  }
  return out;
}

function isAdapterImportResultEnvelope(raw: unknown): raw is ISheetAdapterImportResult {
  if (!raw || typeof raw !== 'object') return false;
  const rec = raw as Record<string, unknown>;
  if ('sheets' in rec || 'sheetOrder' in rec) return false;
  return 'snapshot' in rec || 'workbookData' in rec;
}

async function normalizeToUint8Array(raw: Uint8Array | ArrayBuffer | Blob): Promise<Uint8Array> {
  if (raw instanceof Uint8Array) return raw;
  if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
  return new Uint8Array(await raw.arrayBuffer());
}

function createAbortError(signal?: AbortSignal): Error {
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

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw createAbortError(signal);
  }
}

function raceWithAbort<T>(promise: Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return promise;
  if (signal.aborted) {
    return Promise.reject(createAbortError(signal));
  }
  return new Promise<T>((resolve, reject) => {
    const onAbort = () => {
      reject(createAbortError(signal));
    };
    signal.addEventListener('abort', onAbort, { once: true });
    promise.then(
      (value) => {
        signal.removeEventListener('abort', onAbort);
        if (signal.aborted) {
          reject(createAbortError(signal));
          return;
        }
        resolve(value);
      },
      (error) => {
        signal.removeEventListener('abort', onAbort);
        if (signal.aborted) {
          reject(createAbortError(signal));
          return;
        }
        reject(error);
      }
    );
  });
}

function isAbortError(err: unknown, signal?: AbortSignal): boolean {
  return Boolean(
    signal?.aborted ||
      (err && typeof err === 'object' && (err as { name?: string }).name === 'AbortError')
  );
}

export function getSheetIoCapabilities(
  adapter: ISheetIoAdapter = { name: 'frontend-default' },
  defaultIoTarget: SheetIoTarget = adapter.defaultIoTarget ?? 'auto'
): ISheetIoCapabilities {
  const hasServerImport = Boolean(adapter.importSheet);
  const hasServerExport = Boolean(adapter.exportSheet);
  const hasServerIo = hasServerImport || hasServerExport;

  const browserFmtCfg = adapter.browserFormats;
  const browserImportSet =
    browserFmtCfg === false
      ? new Set<string>()
      : typeof browserFmtCfg === 'object' && Array.isArray(browserFmtCfg.import)
        ? new Set(browserFmtCfg.import.map(normalizeFormatToken))
        : DEFAULT_BROWSER_IMPORT_FORMATS;
  const browserExportSet =
    browserFmtCfg === false
      ? new Set<string>()
      : typeof browserFmtCfg === 'object' && Array.isArray(browserFmtCfg.export)
        ? new Set(browserFmtCfg.export.map(normalizeFormatToken))
        : DEFAULT_BROWSER_EXPORT_FORMATS;

  const serverImportSet = Array.isArray(adapter.serverFormats?.import)
    ? new Set(adapter.serverFormats.import.map(normalizeFormatToken))
    : null;
  const serverExportSet = Array.isArray(adapter.serverFormats?.export)
    ? new Set(adapter.serverFormats.export.map(normalizeFormatToken))
    : null;

  const resolveOpDefaultTarget = (serverSupported: boolean): 'browser' | 'server' => {
    if (defaultIoTarget === 'server') return 'server';
    if (defaultIoTarget === 'browser') return 'browser';
    return serverSupported ? 'server' : 'browser';
  };

  const importFormats: Record<string, ISheetIoFormatTargetCapability> = {};
  const exportFormats: Record<string, ISheetIoFormatTargetCapability> = {};
  for (const fmt of SHEET_IO_FORMAT_LIST) {
    const bImp = browserImportSet.has(fmt);
    const sImp = hasServerImport && (serverImportSet ? serverImportSet.has(fmt) : true);
    importFormats[fmt] = {
      browser: bImp,
      server: sImp,
      defaultTarget: resolveOpDefaultTarget(sImp),
    };

    const bExp = browserExportSet.has(fmt);
    const sExp = hasServerExport && (serverExportSet ? serverExportSet.has(fmt) : true);
    exportFormats[fmt] = {
      browser: bExp,
      server: sExp,
      defaultTarget: resolveOpDefaultTarget(sExp),
    };
  }

  const recommendedDefaultTarget: 'server' | 'browser' =
    defaultIoTarget === 'browser'
      ? 'browser'
      : defaultIoTarget === 'server'
        ? 'server'
        : hasServerIo
          ? 'server'
          : 'browser';

  return {
    browser: {
      importXlsx: true,
      importXlsb: true,
      importXls: true,
      importOds: true,
      importCsv: true,
      importXml: true,
      exportXlsx: true,
      exportXlsb: true,
      exportXls: true,
      exportOds: true,
      exportCsv: true,
      exportHtml: true,
      exportPdf: true,
      exportDocx: true,
      exportXml: true,
    },
    server: {
      adapterName: adapter.name || 'frontend-default',
      importSheet: hasServerImport,
      exportSheet: hasServerExport,
      onSave: Boolean(adapter.onSave),
    },
    defaultIoTarget,
    recommendedDefaultTarget,
    formats: {
      import: importFormats,
      export: exportFormats,
    },
    xlsxFidelity: XLSX_FIDELITY_DECLARATION,
  };
}

export class SheetIoService extends Disposable implements ISheetIoService {
  private readonly _adapter$ = new BehaviorSubject<ISheetIoAdapter>({ name: 'frontend-default' });
  private readonly _defaultIoTarget$ = new BehaviorSubject<SheetIoTarget>('auto');
  private readonly _drillDown$ = new Subject<ISheetDrillDownEvent>();
  private readonly _fillSubmitted$ = new Subject<ISheetFillSubmittedEvent>();
  readonly adapter$ = this._adapter$.asObservable();
  readonly defaultIoTarget$ = this._defaultIoTarget$.asObservable();
  readonly drillDown$ = this._drillDown$.asObservable();
  readonly fillSubmitted$ = this._fillSubmitted$.asObservable();

  constructor(
    @Optional(IUniverInstanceService)
    private readonly _univerInstanceService?: IUniverInstanceService,
    @Optional(ISheetTemplateService)
    private readonly _templateService?: ISheetTemplateService
  ) {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._adapter$.complete();
        this._defaultIoTarget$.complete();
        this._drillDown$.complete();
        this._fillSubmitted$.complete();
      },
    });
  }

  getAdapter(): ISheetIoAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: ISheetIoAdapter): void {
    if (adapter.defaultIoTarget !== undefined) {
      this._defaultIoTarget$.next(adapter.defaultIoTarget);
    }
    this._adapter$.next({ name: adapter.name ?? 'custom-adapter', ...adapter });
  }

  getDefaultIoTarget(): SheetIoTarget {
    return this._defaultIoTarget$.getValue();
  }

  setDefaultIoTarget(target: SheetIoTarget): void {
    this._defaultIoTarget$.next(target);
  }

  getIoCapabilities(): ISheetIoCapabilities {
    return getSheetIoCapabilities(this._adapter$.getValue(), this._defaultIoTarget$.getValue());
  }

  private async _collectResolvedImages(
    snapshot: IWorkbookData,
    printConfig?: Partial<ISheetPrintConfig>,
    signal?: AbortSignal
  ): Promise<Map<string, ISheetImageResolvedPayload>> {
    throwIfAborted(signal);
    const adapter = this._adapter$.getValue();
    const urls = new Set<string>();
    if (printConfig?.backgroundImageUrl?.trim()) {
      urls.add(printConfig.backgroundImageUrl.trim());
    }
    if (printConfig?.watermarkImageUrl?.trim()) {
      urls.add(printConfig.watermarkImageUrl.trim());
    }
    for (const sheet of Object.values(snapshot.sheets ?? {})) {
      if (!sheet?.cellData) continue;
      for (const rowObj of Object.values(sheet.cellData)) {
        for (const rawCell of Object.values(rowObj ?? {})) {
          const cell = rawCell as Nullable<ICellData>;
          const meta = getCellYudaoMeta(cell);
          if (meta?.renderType === 'image' && cell?.v != null) {
            const src = String(cell.v).trim();
            if (src) urls.add(src);
          }
          if (meta?.renderType === 'qrcode' && meta.qrLogoDataUrl?.trim()) {
            urls.add(meta.qrLogoDataUrl.trim());
          }
        }
      }
    }
    const map = new Map<string, ISheetImageResolvedPayload>();
    for (const src of urls) {
      throwIfAborted(signal);
      const payload = await raceWithAbort(resolveSheetImageBytes(src, adapter), signal);
      if (payload) {
        map.set(src, payload);
      }
    }
    return map;
  }

  async importSheetWithReport(
    file: File,
    options?: ISheetImportOptions
  ): Promise<ISheetImportOutcomeReport> {
    const signal = options?.signal;
    throwIfAborted(signal);

    let browserWarnings: IXlsxImportWarning[] = [];
    const defaultImport = async (f: File): Promise<Partial<IWorkbookData>> => {
      throwIfAborted(signal);
      const lower = f.name.toLowerCase();
      const baseName = f.name.replace(/(?:\.report)?\.[^.]+$/i, '') || 'Imported Workbook';

      if (lower.endsWith('.xlsx')) {
        const ab = await raceWithAbort(f.arrayBuffer(), signal);
        const report = await raceWithAbort(
          parseXlsxBytesWithReport(new Uint8Array(ab), baseName, {
            password: options?.password,
          }),
          signal
        );
        throwIfAborted(signal);
        browserWarnings = report.warnings;
        return report.workbookData;
      }

      if (lower.endsWith('.xlsb')) {
        const ab = await raceWithAbort(f.arrayBuffer(), signal);
        throwIfAborted(signal);
        return importXlsbBytes(new Uint8Array(ab), baseName);
      }

      if (lower.endsWith('.xls')) {
        const ab = await raceWithAbort(f.arrayBuffer(), signal);
        throwIfAborted(signal);
        return importLegacyXlsToWorkbook(new Uint8Array(ab), baseName);
      }

      if (lower.endsWith('.ods')) {
        const ab = await raceWithAbort(f.arrayBuffer(), signal);
        throwIfAborted(signal);
        return importOdsBytes(new Uint8Array(ab), baseName);
      }

      const text = await raceWithAbort(f.text(), signal);
      throwIfAborted(signal);
      if (lower.endsWith('.xml') || isXmlReportTemplateContent(text)) {
        if (/<(?:ss:)?Workbook\b/i.test(text) && !isXmlReportTemplateContent(text)) {
          return importLegacyXlsToWorkbook(new TextEncoder().encode(text), baseName);
        }
        return importXmlReportTemplateToWorkbook(text, baseName).workbookData;
      }

      if (lower.endsWith('.json')) {
        return JSON.parse(text) as Partial<IWorkbookData>;
      }

      const rows = text
        .split(/\r?\n/)
        .filter((line) => line.length > 0)
        .map((line) => line.split(','));
      const cellData: Record<number, Record<number, { v: string | number; t: CellValueType }>> = {};
      rows.forEach((cols, rIdx) => {
        cellData[rIdx] = {};
        cols.forEach((rawVal, cIdx) => {
          const trimmed = rawVal.trim().replace(/^"|"$/g, '');
          const asNum = Number(trimmed);
          if (trimmed !== '' && !Number.isNaN(asNum)) {
            cellData[rIdx][cIdx] = { v: asNum, t: CellValueType.NUMBER };
          } else {
            cellData[rIdx][cIdx] = { v: trimmed, t: CellValueType.STRING };
          }
        });
      });

      return {
        id: `wb-${generateRandomId(6)}`,
        name: baseName,
        appVersion: '1.6.201',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['sheet-1'],
        sheets: {
          'sheet-1': {
            id: 'sheet-1',
            name: 'Sheet1',
            cellData,
          },
        },
      };
    };

    const adapter = this._adapter$.getValue();
    const caps = this.getIoCapabilities();
    const inferredFmt = inferSheetFileFormat(file.name);
    const fmtCap = caps.formats.import[inferredFmt];
    const requested = options?.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto'
        ? (fmtCap?.defaultTarget ?? caps.recommendedDefaultTarget)
        : requested;

    if (effective === 'server') {
      if (!adapter.importSheet) {
        throw new SheetIoTargetError(
          '当前未配置服务端 Excel 导入接口（importSheet），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」',
          {
            code: 'SERVER_ADAPTER_NOT_CONFIGURED',
            target: 'server',
            suggestedFallback: 'browser',
          }
        );
      }
      if (fmtCap && !fmtCap.server) {
        throw new SheetIoTargetError(
          `当前服务端适配器不支持导入 .${inferredFmt} 格式，未自动静默降级至浏览器端；请切换为「浏览器处理」重试`,
          {
            code: 'TARGET_FORMAT_UNSUPPORTED',
            target: 'server',
            suggestedFallback: 'browser',
          }
        );
      }
      try {
        throwIfAborted(signal);
        const rawResult = await raceWithAbort(
          adapter.importSheet(file, {
            unitId: options?.unitId,
            signal,
            defaultImport,
          }),
          signal
        );
        throwIfAborted(signal);
        let workbookData: Partial<IWorkbookData>;
        let rawServerWarnings: ISheetImportWarningInput[] | undefined;
        if (isAdapterImportResultEnvelope(rawResult)) {
          workbookData = rawResult.snapshot ?? rawResult.workbookData ?? {};
          rawServerWarnings = Array.isArray(rawResult.warnings)
            ? rawResult.warnings
            : Array.isArray((workbookData as Record<string, any>)?.__importWarnings)
              ? (workbookData as Record<string, any>).__importWarnings
              : undefined;
        } else {
          workbookData = (rawResult ?? {}) as Partial<IWorkbookData>;
          const rec = rawResult as Record<string, any> | undefined;
          rawServerWarnings = Array.isArray(rec?.warnings)
            ? rec.warnings
            : Array.isArray(rec?.__importWarnings)
              ? rec.__importWarnings
              : undefined;
        }
        const normalizedServerWarnings = normalizeSheetImportWarnings(rawServerWarnings);
        const warnings =
          normalizedServerWarnings.length > 0
            ? normalizedServerWarnings
            : normalizeSheetImportWarnings(browserWarnings);
        return {
          snapshot: workbookData,
          workbookData,
          warnings,
          executedBy: 'server',
          fileName: file.name,
        };
      } catch (err: any) {
        if (isAbortError(err, signal)) {
          throw err?.name === 'AbortError' ? err : createAbortError(signal);
        }
        if (err instanceof SheetIoTargetError) {
          throw err;
        }
        if (err && typeof err === 'object') {
          try {
            if (!err.target) err.target = 'server';
            err.suggestedFallback = 'browser';
          } catch {
            // Ignore immutable error objects
          }
          throw err;
        }
        throw new SheetIoTargetError(String(err), {
          code: 'TARGET_EXECUTION_FAILED',
          target: 'server',
          suggestedFallback: 'browser',
          cause: err,
        });
      }
    }

    if (fmtCap && !fmtCap.browser) {
      throw new SheetIoTargetError(
        `当前浏览器本地引擎不支持导入 .${inferredFmt} 格式，未自动静默转交服务端；请切换为「服务端处理」重试`,
        {
          code: 'TARGET_FORMAT_UNSUPPORTED',
          target: 'browser',
          suggestedFallback: 'server',
        }
      );
    }

    try {
      const workbookData = await raceWithAbort(defaultImport(file), signal);
      throwIfAborted(signal);
      return {
        snapshot: workbookData,
        workbookData,
        warnings: normalizeSheetImportWarnings(browserWarnings),
        executedBy: 'browser',
        fileName: file.name,
      };
    } catch (err: any) {
      if (isAbortError(err, signal)) {
        throw err?.name === 'AbortError' ? err : createAbortError(signal);
      }
      if (err instanceof SheetIoTargetError) {
        throw err;
      }
      if (err && typeof err === 'object') {
        try {
          if (!err.target) err.target = 'browser';
          err.suggestedFallback = 'server';
        } catch {
          // Ignore immutable error objects
        }
        throw err;
      }
      throw new SheetIoTargetError(String(err), {
        code: 'TARGET_EXECUTION_FAILED',
        target: 'browser',
        suggestedFallback: 'server',
        cause: err,
      });
    }
  }

  async importSheet(
    file: File,
    unitId?: string,
    options?: ISheetImportOptions
  ): Promise<Partial<IWorkbookData>> {
    const res = await this.importSheetWithReport(file, {
      unitId: options?.unitId ?? unitId,
      target: options?.target,
      password: options?.password,
      signal: options?.signal,
    });
    return res.workbookData;
  }

  async importWorkbook(
    fileOrBytes: File | Uint8Array,
    options?: ISheetImportOptions & { format?: SheetExportFormat; fileName?: string }
  ): Promise<Partial<IWorkbookData>> {
    if (fileOrBytes instanceof Uint8Array) {
      const fmt =
        options?.format ??
        (options?.fileName
          ? inferSheetFileFormat(options.fileName)
          : isXlsbBytes(fileOrBytes)
            ? 'xlsb'
            : 'xlsx');
      const fName = options?.fileName ?? `workbook.${fmt}`;
      if (typeof File !== 'undefined') {
        const fileObj = new File([fileOrBytes as BlobPart], fName);
        return this.importSheet(fileObj, options?.unitId, options);
      }
      if (fmt === 'xlsb') {
        return importXlsbBytes(fileOrBytes, fName.replace(/\.[^.]+$/, ''));
      }
      if (fmt === 'ods') {
        return importOdsBytes(fileOrBytes, fName.replace(/\.[^.]+$/, ''));
      }
      if (fmt === 'xls') {
        return importLegacyXlsToWorkbook(fileOrBytes, fName.replace(/\.[^.]+$/, ''));
      }
      const rep = await parseXlsxBytesWithReport(fileOrBytes, fName.replace(/\.[^.]+$/, ''), {
        password: options?.password,
      });
      return rep.workbookData;
    }
    return this.importSheet(fileOrBytes, options?.unitId, options);
  }

  async exportWorkbook(params: {
    unitId?: string;
    snapshot: IWorkbookData;
    format?: SheetExportFormat;
    sheetId?: string;
    data?: Record<string, unknown>;
    printConfig?: Partial<ISheetPrintConfig>;
    metadata?: ISheetTemplateMetadata;
    implicitExpand?: SheetImplicitExpand;
    password?: string;
    target?: SheetIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array> {
    return this.exportSheet({
      ...params,
      unitId: params.unitId ?? params.snapshot?.id ?? 'workbook',
    });
  }

  async exportSheet(params: {
    unitId: string;
    snapshot: IWorkbookData;
    format?: SheetExportFormat;
    sheetId?: string;
    data?: Record<string, unknown>;
    printConfig?: Partial<ISheetPrintConfig>;
    metadata?: ISheetTemplateMetadata;
    implicitExpand?: SheetImplicitExpand;
    password?: string;
    target?: SheetIoTarget;
    signal?: AbortSignal;
  }): Promise<Uint8Array> {
    const signal = params.signal;
    throwIfAborted(signal);

    const format = params.format ?? 'xlsx';
    const adapter = this._adapter$.getValue();
    const defaultExport = async (): Promise<Uint8Array> => {
      throwIfAborted(signal);
      if (format === 'xml') {
        const xmlStr = exportWorkbookToXmlReportTemplate(params.snapshot, params.metadata);
        return new TextEncoder().encode(xmlStr);
      }

      const compiledSnap = params.data
        ? compileWorkbookWithDataset(params.snapshot, params.data, {
            metadata: params.metadata,
            printConfig: params.printConfig,
            implicitExpand: params.implicitExpand,
            onBeforeCompile: adapter.onBeforeCompile,
            onAfterCompile: adapter.onAfterCompile,
            formatCellDisplay: adapter.formatCellDisplay,
          })
        : params.snapshot;
      throwIfAborted(signal);

      if (format === 'xlsx') {
        // Live template metadata (charts, outlines, shapes, pivots, sparklines) becomes native XLSX elements
        const liveMeta = params.metadata;
        const xlsxSnap =
          !params.data && liveMeta
            ? ({
                ...compiledSnap,
                __templateMetadata: {
                  ...((compiledSnap as Record<string, any>).__templateMetadata ?? {}),
                  ...(Array.isArray(liveMeta.charts) ? { charts: liveMeta.charts } : {}),
                  ...(liveMeta.chartSheets ? { chartSheets: liveMeta.chartSheets } : {}),
                  ...(Array.isArray(liveMeta.outlines) ? { outlines: liveMeta.outlines } : {}),
                  ...(Array.isArray(liveMeta.shapes) ? { shapes: liveMeta.shapes } : {}),
                  ...(Array.isArray(liveMeta.pivots) ? { pivots: liveMeta.pivots } : {}),
                  ...(liveMeta.pivotSources ? { pivotSources: liveMeta.pivotSources } : {}),
                  ...(liveMeta.sparklines ? { sparklines: liveMeta.sparklines } : {}),
                  ...(Array.isArray(liveMeta.slicers) ? { slicers: liveMeta.slicers } : {}),
                  ...(Array.isArray(liveMeta.timelines) ? { timelines: liveMeta.timelines } : {}),
                  ...(Array.isArray(liveMeta.namedFunctions)
                    ? { namedFunctions: liveMeta.namedFunctions }
                    : {}),
                  ...(Array.isArray(liveMeta.filterViews)
                    ? { filterViews: liveMeta.filterViews }
                    : {}),
                  ...(liveMeta.activeFilterViewBySheet
                    ? { activeFilterViewBySheet: liveMeta.activeFilterViewBySheet }
                    : {}),
                },
              } as IWorkbookData)
            : compiledSnap;
        const resolvedImages = await this._collectResolvedImages(xlsxSnap, params.printConfig, signal);
        throwIfAborted(signal);
        return exportXlsxBytes(xlsxSnap, undefined, {
          resolvedImages,
          printConfig: params.printConfig,
          maxRowsPerSheet: params.printConfig?.maxRowsPerSheet ?? undefined,
          password: params.password,
        });
      }
      if (format === 'xlsb') {
        return exportXlsbBytes(compiledSnap);
      }
      if (format === 'xls') {
        return exportWorkbookToLegacyXlsBytes(compiledSnap);
      }
      if (format === 'ods') {
        return exportOdsBytes(compiledSnap);
      }
      if (format === 'csv') {
        return new TextEncoder().encode(exportWorksheetCsv(compiledSnap));
      }
      if (format === 'html') {
        const resolvedImages = await this._collectResolvedImages(
          compiledSnap,
          params.printConfig,
          signal
        );
        throwIfAborted(signal);
        return new TextEncoder().encode(
          exportSheetPrintHtml(compiledSnap, {
            sheetId: params.sheetId,
            printConfig: params.printConfig,
            resolvedImages,
          })
        );
      }
      if (format === 'pdf') {
        const resolvedImages = await this._collectResolvedImages(
          compiledSnap,
          params.printConfig,
          signal
        );
        throwIfAborted(signal);
        return exportWorkbookToPdfBytes(compiledSnap, {
          sheetId: params.sheetId,
          printConfig: params.printConfig,
          resolvedImages,
        });
      }
      if (format === 'docx') {
        const targetSid =
          params.sheetId ?? compiledSnap.sheetOrder?.[0] ?? Object.keys(compiledSnap.sheets ?? {})[0];
        if (!params.data && targetSid && compiledSnap.sheets?.[targetSid]?.cellData) {
          evaluateBasicSheetFormulas(
            compiledSnap.sheets[targetSid].cellData,
            undefined,
            compiledSnap.sheets[targetSid].mergeData
          );
        }
        const resolvedImages = await this._collectResolvedImages(
          compiledSnap,
          params.printConfig,
          signal
        );
        throwIfAborted(signal);
        return exportSheetToDocxBytes(compiledSnap, params.sheetId, { resolvedImages });
      }
      return new TextEncoder().encode(JSON.stringify(compiledSnap, null, 2));
    };
    const caps = this.getIoCapabilities();
    const fmtCap = caps.formats.export[format];
    const requested = params.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto'
        ? (fmtCap?.defaultTarget ?? caps.recommendedDefaultTarget)
        : requested;

    if (effective === 'server') {
      if (!adapter.exportSheet) {
        throw new SheetIoTargetError(
          '当前未配置服务端 Excel 导出接口（exportSheet），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」',
          {
            code: 'SERVER_ADAPTER_NOT_CONFIGURED',
            target: 'server',
            suggestedFallback: 'browser',
          }
        );
      }
      if (fmtCap && !fmtCap.server) {
        throw new SheetIoTargetError(
          `当前服务端适配器不支持导出 .${format} 格式，未自动静默降级至浏览器端；请切换为「浏览器处理」重试`,
          {
            code: 'TARGET_FORMAT_UNSUPPORTED',
            target: 'server',
            suggestedFallback: 'browser',
          }
        );
      }
      try {
        throwIfAborted(signal);
        const raw = await raceWithAbort(
          adapter.exportSheet({
            unitId: params.unitId,
            snapshot: params.snapshot,
            format,
            data: params.data,
            printConfig: params.printConfig,
            signal,
            defaultExport,
          }),
          signal
        );
        throwIfAborted(signal);
        return await raceWithAbort(normalizeToUint8Array(raw), signal);
      } catch (err: any) {
        if (isAbortError(err, signal)) {
          throw err?.name === 'AbortError' ? err : createAbortError(signal);
        }
        if (err instanceof SheetIoTargetError) {
          throw err;
        }
        if (err && typeof err === 'object') {
          try {
            if (!err.target) err.target = 'server';
            err.suggestedFallback = 'browser';
          } catch {
            // Ignore immutable error objects
          }
          throw err;
        }
        throw new SheetIoTargetError(String(err), {
          code: 'TARGET_EXECUTION_FAILED',
          target: 'server',
          suggestedFallback: 'browser',
          cause: err,
        });
      }
    }

    if (fmtCap && !fmtCap.browser) {
      throw new SheetIoTargetError(
        `当前浏览器本地引擎不支持导出 .${format} 格式，未自动静默转交服务端；请切换为「服务端处理」重试`,
        {
          code: 'TARGET_FORMAT_UNSUPPORTED',
          target: 'browser',
          suggestedFallback: 'server',
        }
      );
    }

    try {
      const out = await raceWithAbort(defaultExport(), signal);
      throwIfAborted(signal);
      return out;
    } catch (err: any) {
      if (isAbortError(err, signal)) {
        throw err?.name === 'AbortError' ? err : createAbortError(signal);
      }
      if (err instanceof SheetIoTargetError) {
        throw err;
      }
      if (err && typeof err === 'object') {
        try {
          if (!err.target) err.target = 'browser';
          err.suggestedFallback = 'server';
        } catch {
          // Ignore immutable error objects
        }
        throw err;
      }
      throw new SheetIoTargetError(String(err), {
        code: 'TARGET_EXECUTION_FAILED',
        target: 'browser',
        suggestedFallback: 'server',
        cause: err,
      });
    }
  }

  async exportSheetFromUnit(
    unitOrOptions?: string | Workbook | ISheetExportOptions,
    maybeOptions?: ISheetExportOptions
  ): Promise<Uint8Array> {
    let unitId: string | undefined;
    let wbObj: Workbook | undefined;
    let opts: ISheetExportOptions;

    if (typeof unitOrOptions === 'string') {
      unitId = unitOrOptions;
      opts = maybeOptions ?? {};
    } else if (
      unitOrOptions &&
      typeof unitOrOptions === 'object' &&
      typeof (unitOrOptions as Workbook).save === 'function'
    ) {
      wbObj = unitOrOptions as Workbook;
      unitId =
        typeof (wbObj as any).getUnitId === 'function'
          ? wbObj.getUnitId()
          : typeof (wbObj as any).getId === 'function'
            ? (wbObj as any).getId()
            : undefined;
      opts = maybeOptions ?? {};
    } else {
      opts = (unitOrOptions as ISheetExportOptions | undefined) ?? maybeOptions ?? {};
      unitId = opts.unitId;
    }

    throwIfAborted(opts.signal);

    if (!wbObj && this._univerInstanceService) {
      wbObj = unitId
        ? (this._univerInstanceService.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ??
          undefined)
        : (this._univerInstanceService.getCurrentUnitOfType<Workbook>(
            UniverInstanceType.UNIVER_SHEET
          ) ?? undefined);
      if (!unitId && wbObj) {
        unitId = wbObj.getUnitId();
      }
    }

    const snapshot = opts.snapshot ?? wbObj?.save();
    if (!snapshot) {
      throw new Error('exportSheetFromUnit: unable to resolve workbook snapshot');
    }
    const effectiveUnitId = unitId || snapshot.id || 'workbook';
    const metadata =
      opts.metadata ??
      (this._templateService ? this._templateService.getTemplateMetadata(effectiveUnitId) : undefined);
    const implicitExpand =
      opts.implicitExpand ??
      (this._templateService ? this._templateService.getImplicitExpand(effectiveUnitId) : undefined);

    return this.exportSheet({
      unitId: effectiveUnitId,
      snapshot,
      format: opts.format,
      sheetId: opts.sheetId ?? wbObj?.getActiveSheet?.()?.getSheetId?.(),
      data: opts.data,
      printConfig: opts.printConfig,
      metadata,
      implicitExpand,
      password: opts.password,
      target: opts.target,
      signal: opts.signal,
    });
  }

  async saveToHost(context: ISheetSaveContext): Promise<boolean> {
    const adapter = this._adapter$.getValue();
    if (!adapter.onSave) return false;
    await adapter.onSave(context);
    return true;
  }

  triggerDrillDown(event: ISheetDrillDownEvent): void {
    this._drillDown$.next(event);
    const adapter = this._adapter$.getValue();
    if (adapter.onDrillDown) {
      adapter.onDrillDown(event);
      return;
    }
    if (event.config.mode === 'url' && event.config.target && typeof window !== 'undefined') {
      const url = event.config.target.replace(/\{value\}/g, encodeURIComponent(String(event.cellValue ?? '')));
      window.open(url, '_blank', 'noopener,noreferrer');
    }
  }

  emitFillSubmitted(event: ISheetFillSubmittedEvent): void {
    this._fillSubmitted$.next(event);
  }

  async submitFillData(
    payload: ISheetFillSubmitPayload,
    context?: { unitId?: string; changeset?: ISheetFillChangeset }
  ): Promise<boolean> {
    const adapter = this._adapter$.getValue();
    const hasHook = Boolean(adapter.onSubmitFill);
    if (adapter.onSubmitFill) {
      await adapter.onSubmitFill(payload);
    }
    this._fillSubmitted$.next({
      unitId: context?.unitId ?? '',
      payload,
      changeset: context?.changeset,
      submittedToHost: hasHook,
      submitted: hasHook,
      timestamp: Date.now(),
    });
    return hasHook;
  }

  async checkCellUnique(params: {
    unitId: string;
    sheetId: string;
    cellRef: string;
    fieldKey: string;
    value: unknown;
  }): Promise<{ unique: boolean; message?: string }> {
    const adapter = this._adapter$.getValue();
    if (!adapter.onCheckUnique) {
      return { unique: true };
    }
    return adapter.onCheckUnique(params);
  }

  async checkBeforeSubmit(
    changeset: ISheetFillChangeset
  ): Promise<{ allow: boolean; message?: string }> {
    const adapter = this._adapter$.getValue();
    if (!adapter.onBeforeSubmit) {
      return { allow: true };
    }
    const res = await adapter.onBeforeSubmit(changeset);
    if (typeof res === 'boolean') {
      return { allow: res };
    }
    return { allow: Boolean(res?.allow), message: res?.message };
  }

  notifyAfterPrint(unitId: string): void {
    const adapter = this._adapter$.getValue();
    adapter.onAfterPrint?.(unitId);
  }

  async loadDictOptions(
    dictCode: string,
    fallbackDicts?: Record<string, ISheetDictOption[]>
  ): Promise<ISheetDictOption[]> {
    const adapter = this._adapter$.getValue();
    if (adapter.loadDictOptions) {
      return adapter.loadDictOptions(dictCode);
    }
    return fallbackDicts?.[dictCode] ?? [];
  }
}

/**
 * Standalone helper to export a workbook unit via `ISheetIoService` (honoring `options.signal` AbortSignal).
 * Accepts a `Univer` instance, `Injector`/`IAccessor`, `Workbook` / `FEnterpriseWorkbook`, or `(unitId, host, options)`.
 */
export async function exportSheetFromUnit(
  hostOrUnit:
    | ISheetIoService
    | IAccessor
    | Injector
    | { __getInjector(): Injector }
    | Workbook
    | { getId(): string; save(): IWorkbookData; getInjector?(): Injector }
    | ISheetExportOptions
    | string,
  optionsOrHost?:
    | ISheetExportOptions
    | IAccessor
    | Injector
    | { __getInjector(): Injector }
    | string,
  maybeOptions?: ISheetExportOptions
): Promise<Uint8Array> {
  if (
    hostOrUnit &&
    typeof hostOrUnit === 'object' &&
    typeof (hostOrUnit as ISheetIoService).exportSheetFromUnit === 'function'
  ) {
    const svc = hostOrUnit as ISheetIoService;
    if (typeof optionsOrHost === 'string') {
      const opts = { ...(maybeOptions ?? {}), unitId: optionsOrHost };
      throwIfAborted(opts.signal);
      return svc.exportSheetFromUnit(optionsOrHost, opts);
    }
    const opts = (optionsOrHost as ISheetExportOptions | undefined) ?? {};
    throwIfAborted(opts.signal);
    return svc.exportSheetFromUnit(opts.unitId, opts);
  }
  if (typeof hostOrUnit === 'string') {
    const host = optionsOrHost as
      | IAccessor
      | Injector
      | { __getInjector(): Injector }
      | undefined;
    const opts = { ...(maybeOptions ?? {}), unitId: hostOrUnit };
    throwIfAborted(opts.signal);
    const injectorLike =
      host && typeof (host as { __getInjector?: () => Injector }).__getInjector === 'function'
        ? (host as { __getInjector: () => Injector }).__getInjector()
        : (host as IAccessor | Injector | undefined);
    if (!injectorLike || typeof injectorLike.get !== 'function') {
      throw new Error('exportSheetFromUnit: valid Univer or Injector host is required');
    }
    return injectorLike.get(ISheetIoService).exportSheetFromUnit(hostOrUnit, opts);
  }

  const opts = (optionsOrHost as ISheetExportOptions | undefined) ?? {};
  throwIfAborted(opts.signal);

  if (
    hostOrUnit &&
    typeof hostOrUnit === 'object' &&
    typeof (hostOrUnit as { __getInjector?: () => Injector }).__getInjector === 'function'
  ) {
    const inj = (hostOrUnit as { __getInjector: () => Injector }).__getInjector();
    return inj.get(ISheetIoService).exportSheetFromUnit(opts.unitId, opts);
  }

  if (
    hostOrUnit &&
    typeof hostOrUnit === 'object' &&
    typeof (hostOrUnit as IAccessor).get === 'function'
  ) {
    const acc = hostOrUnit as IAccessor;
    return acc.get(ISheetIoService).exportSheetFromUnit(opts.unitId, opts);
  }

  if (
    hostOrUnit &&
    typeof hostOrUnit === 'object' &&
    typeof (hostOrUnit as { save?: () => IWorkbookData }).save === 'function'
  ) {
    const wbLike = hostOrUnit as Record<string, any>;
    if (typeof wbLike.getInjector === 'function') {
      const inj = wbLike.getInjector() as Injector;
      return inj.get(ISheetIoService).exportSheetFromUnit(wbLike.getId?.(), opts);
    }
    const fallbackSvc = new SheetIoService();
    return fallbackSvc.exportSheetFromUnit(wbLike as Workbook, opts);
  }

  if (hostOrUnit && typeof hostOrUnit === 'object' && (hostOrUnit as ISheetExportOptions).snapshot) {
    const directOpts = hostOrUnit as ISheetExportOptions;
    throwIfAborted(directOpts.signal);
    const fallbackSvc = new SheetIoService();
    return fallbackSvc.exportSheetFromUnit(directOpts);
  }

  throw new Error('exportSheetFromUnit: unable to resolve workbook or IO service');
}
