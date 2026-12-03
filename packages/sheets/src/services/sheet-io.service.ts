import {
  CellValueType,
  createIdentifier,
  Disposable,
  generateRandomId,
  type ICellData,
  type IWorkbookData,
  LocaleType,
  type Nullable,
} from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import { exportWorkbookToPdfBytes } from '../exporter/sheet-pdf-exporter';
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
  type IXlsxImportWarning,
  parseXlsxBytesWithReport,
} from '../exporter/xlsx-exporter';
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

export type SheetExportFormat = 'xlsx' | 'xls' | 'csv' | 'html' | 'pdf' | 'docx' | 'xml' | 'json';

export const SHEET_IO_FORMAT_LIST: readonly SheetExportFormat[] = [
  'xlsx',
  'xls',
  'csv',
  'xml',
  'json',
  'html',
  'pdf',
  'docx',
] as const;

const DEFAULT_BROWSER_IMPORT_FORMATS = new Set<string>(['xlsx', 'xls', 'csv', 'xml', 'json']);
const DEFAULT_BROWSER_EXPORT_FORMATS = new Set<string>([
  'xlsx',
  'xls',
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
    importXls: true;
    importCsv: true;
    importXml: true;
    exportXlsx: true;
    exportXls: true;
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

export interface ISheetImportContext {
  unitId?: string;
  defaultImport: (file: File) => Promise<Partial<IWorkbookData>>;
}

export interface ISheetExportContext {
  unitId: string;
  snapshot: IWorkbookData;
  format: SheetExportFormat;
  data?: Record<string, unknown>;
  printConfig?: Partial<ISheetPrintConfig>;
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
  importSheet(file: File, unitId?: string, options?: { target?: SheetIoTarget }): Promise<Partial<IWorkbookData>>;
  importSheetWithReport(
    file: File,
    options?: { unitId?: string; target?: SheetIoTarget }
  ): Promise<ISheetImportOutcomeReport>;
  exportSheet(params: {
    unitId: string;
    snapshot: IWorkbookData;
    format?: SheetExportFormat;
    sheetId?: string;
    data?: Record<string, unknown>;
    printConfig?: Partial<ISheetPrintConfig>;
    metadata?: ISheetTemplateMetadata;
    implicitExpand?: SheetImplicitExpand;
    target?: SheetIoTarget;
  }): Promise<Uint8Array>;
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
  if (lower.endsWith('.xls')) return 'xls';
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

export class SheetIoService extends Disposable implements ISheetIoService {
  private readonly _adapter$ = new BehaviorSubject<ISheetIoAdapter>({ name: 'frontend-default' });
  private readonly _defaultIoTarget$ = new BehaviorSubject<SheetIoTarget>('auto');
  private readonly _drillDown$ = new Subject<ISheetDrillDownEvent>();
  private readonly _fillSubmitted$ = new Subject<ISheetFillSubmittedEvent>();
  readonly adapter$ = this._adapter$.asObservable();
  readonly defaultIoTarget$ = this._defaultIoTarget$.asObservable();
  readonly drillDown$ = this._drillDown$.asObservable();
  readonly fillSubmitted$ = this._fillSubmitted$.asObservable();

  constructor() {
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
    const adapter = this._adapter$.getValue();
    const defaultIoTarget = this._defaultIoTarget$.getValue();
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
        importXls: true,
        importCsv: true,
        importXml: true,
        exportXlsx: true,
        exportXls: true,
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
    };
  }

  private async _collectResolvedImages(
    snapshot: IWorkbookData,
    printConfig?: Partial<ISheetPrintConfig>
  ): Promise<Map<string, ISheetImageResolvedPayload>> {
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
      const payload = await resolveSheetImageBytes(src, adapter);
      if (payload) {
        map.set(src, payload);
      }
    }
    return map;
  }

  async importSheetWithReport(
    file: File,
    options?: { unitId?: string; target?: SheetIoTarget }
  ): Promise<ISheetImportOutcomeReport> {
    let browserWarnings: IXlsxImportWarning[] = [];
    const defaultImport = async (f: File): Promise<Partial<IWorkbookData>> => {
      const lower = f.name.toLowerCase();
      const baseName = f.name.replace(/(?:\.report)?\.[^.]+$/i, '') || 'Imported Workbook';

      if (lower.endsWith('.xlsx')) {
        const ab = await f.arrayBuffer();
        const report = await parseXlsxBytesWithReport(new Uint8Array(ab), baseName);
        browserWarnings = report.warnings;
        return report.workbookData;
      }

      if (lower.endsWith('.xls')) {
        const ab = await f.arrayBuffer();
        return importLegacyXlsToWorkbook(new Uint8Array(ab), baseName);
      }

      const text = await f.text();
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
        const rawResult = await adapter.importSheet(file, {
          unitId: options?.unitId,
          defaultImport,
        });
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
        if (err instanceof SheetIoTargetError) {
          throw err;
        }
        if (err && typeof err === 'object') {
          if (!err.target) err.target = 'server';
          err.suggestedFallback = 'browser';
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
      const workbookData = await defaultImport(file);
      return {
        snapshot: workbookData,
        workbookData,
        warnings: normalizeSheetImportWarnings(browserWarnings),
        executedBy: 'browser',
        fileName: file.name,
      };
    } catch (err: any) {
      if (err instanceof SheetIoTargetError) {
        throw err;
      }
      if (err && typeof err === 'object') {
        if (!err.target) err.target = 'browser';
        err.suggestedFallback = 'server';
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
    options?: { target?: SheetIoTarget }
  ): Promise<Partial<IWorkbookData>> {
    const res = await this.importSheetWithReport(file, { unitId, target: options?.target });
    return res.workbookData;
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
    target?: SheetIoTarget;
  }): Promise<Uint8Array> {
    const format = params.format ?? 'xlsx';
    const adapter = this._adapter$.getValue();
    const defaultExport = async (): Promise<Uint8Array> => {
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

      if (format === 'xlsx') {
        // Live template charts (dataset compile already embeds them) become native XLSX charts
        const liveCharts = params.metadata?.charts;
        const xlsxSnap =
          !params.data && Array.isArray(liveCharts)
            ? ({
                ...compiledSnap,
                __templateMetadata: {
                  ...((compiledSnap as Record<string, any>).__templateMetadata ?? {}),
                  charts: liveCharts,
                },
              } as IWorkbookData)
            : compiledSnap;
        const resolvedImages = await this._collectResolvedImages(xlsxSnap, params.printConfig);
        return exportXlsxBytes(xlsxSnap, undefined, {
          resolvedImages,
          printConfig: params.printConfig,
          maxRowsPerSheet: params.printConfig?.maxRowsPerSheet ?? undefined,
        });
      }
      if (format === 'xls') {
        return exportWorkbookToLegacyXlsBytes(compiledSnap);
      }
      if (format === 'csv') {
        return new TextEncoder().encode(exportWorksheetCsv(compiledSnap));
      }
      if (format === 'html') {
        const resolvedImages = await this._collectResolvedImages(compiledSnap, params.printConfig);
        return new TextEncoder().encode(
          exportSheetPrintHtml(compiledSnap, {
            sheetId: params.sheetId,
            printConfig: params.printConfig,
            resolvedImages,
          })
        );
      }
      if (format === 'pdf') {
        const resolvedImages = await this._collectResolvedImages(compiledSnap, params.printConfig);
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
        const resolvedImages = await this._collectResolvedImages(compiledSnap, params.printConfig);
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
        const raw = await adapter.exportSheet({
          unitId: params.unitId,
          snapshot: params.snapshot,
          format,
          data: params.data,
          printConfig: params.printConfig,
          defaultExport,
        });
        return await normalizeToUint8Array(raw);
      } catch (err: any) {
        if (err instanceof SheetIoTargetError) {
          throw err;
        }
        if (err && typeof err === 'object') {
          if (!err.target) err.target = 'server';
          err.suggestedFallback = 'browser';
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
      return await defaultExport();
    } catch (err: any) {
      if (err instanceof SheetIoTargetError) {
        throw err;
      }
      if (err && typeof err === 'object') {
        if (!err.target) err.target = 'browser';
        err.suggestedFallback = 'server';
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
