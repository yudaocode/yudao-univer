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

/**
 * Per-operation IO execution target:
 * - `'auto'` (default): uses `'server'` when a server adapter hook is registered, otherwise `'browser'`
 * - `'browser'`: forces local browser engine (zero upload; never silently falls back to server on error)
 * - `'server'`: forces backend adapter hook (throws `SheetIoTargetError` if not configured; never silently falls back to browser)
 */
export type SheetIoTarget = 'auto' | 'browser' | 'server';

export class SheetIoTargetError extends Error {
  readonly code = 'SERVER_ADAPTER_NOT_CONFIGURED' as const;
  readonly target = 'server' as const;
  readonly suggestedFallback = 'browser' as const;

  constructor(message: string) {
    super(message);
    this.name = 'SheetIoTargetError';
  }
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
  recommendedDefaultTarget: 'server' | 'browser';
}

export interface ISheetImportOutcomeReport {
  workbookData: Partial<IWorkbookData>;
  warnings: IXlsxImportWarning[];
  executedBy: 'browser' | 'server';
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
  importSheet?: (file: File, context: ISheetImportContext) => Promise<Partial<IWorkbookData>>;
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
  readonly drillDown$: Observable<ISheetDrillDownEvent>;
  readonly fillSubmitted$: Observable<ISheetFillSubmittedEvent>;
  getAdapter(): ISheetIoAdapter;
  setAdapter(adapter: ISheetIoAdapter): void;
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

async function normalizeToUint8Array(raw: Uint8Array | ArrayBuffer | Blob): Promise<Uint8Array> {
  if (raw instanceof Uint8Array) return raw;
  if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
  return new Uint8Array(await raw.arrayBuffer());
}

export class SheetIoService extends Disposable implements ISheetIoService {
  private readonly _adapter$ = new BehaviorSubject<ISheetIoAdapter>({ name: 'frontend-default' });
  private readonly _drillDown$ = new Subject<ISheetDrillDownEvent>();
  private readonly _fillSubmitted$ = new Subject<ISheetFillSubmittedEvent>();
  readonly adapter$ = this._adapter$.asObservable();
  readonly drillDown$ = this._drillDown$.asObservable();
  readonly fillSubmitted$ = this._fillSubmitted$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._adapter$.complete();
        this._drillDown$.complete();
        this._fillSubmitted$.complete();
      },
    });
  }

  getAdapter(): ISheetIoAdapter {
    return this._adapter$.getValue();
  }

  setAdapter(adapter: ISheetIoAdapter): void {
    this._adapter$.next({ name: adapter.name ?? 'custom-adapter', ...adapter });
  }

  getIoCapabilities(): ISheetIoCapabilities {
    const adapter = this._adapter$.getValue();
    const hasServerIo = Boolean(adapter.importSheet || adapter.exportSheet);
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
        importSheet: Boolean(adapter.importSheet),
        exportSheet: Boolean(adapter.exportSheet),
        onSave: Boolean(adapter.onSave),
      },
      recommendedDefaultTarget: hasServerIo ? 'server' : 'browser',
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
    const requested = options?.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.importSheet ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.importSheet) {
        throw new SheetIoTargetError(
          '当前未配置服务端 Excel 导入接口（importSheet），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      const workbookData = await adapter.importSheet(file, {
        unitId: options?.unitId,
        defaultImport,
      });
      const serverWarnings = ((workbookData as any)?.__importWarnings ?? []) as IXlsxImportWarning[];
      return {
        workbookData,
        warnings: serverWarnings.length > 0 ? serverWarnings : browserWarnings,
        executedBy: 'server',
      };
    }

    try {
      const workbookData = await defaultImport(file);
      return {
        workbookData,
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
    const requested = params.target ?? 'auto';
    const effective: 'browser' | 'server' =
      requested === 'auto' ? (adapter.exportSheet ? 'server' : 'browser') : requested;

    if (effective === 'server') {
      if (!adapter.exportSheet) {
        throw new SheetIoTargetError(
          '当前未配置服务端 Excel 导出接口（exportSheet），未自动降级至浏览器端；请先接入服务端适配器或改选「浏览器处理」'
        );
      }
      const raw = await adapter.exportSheet({
        unitId: params.unitId,
        snapshot: params.snapshot,
        format,
        data: params.data,
        printConfig: params.printConfig,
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
