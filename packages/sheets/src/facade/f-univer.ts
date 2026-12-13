import {
  generateRandomId,
  type ICreateUnitOptions,
  type IDisposable,
  type Injector,
  type IWorkbookData,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  ExchangeFormat,
  exportWorksheetTsv,
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
  importLegacyXlsToWorkbook,
  importTsvToWorkbook,
  type ISheetAfterCompileEvent,
  type ISheetAiCopilotAdapter,
  type ISheetBeforeCompileEvent,
  type ISheetBeforePrintOpenEvent,
  type ISheetDrillDownEvent,
  type ISheetFillChangeset,
  type ISheetFillSubmittedEvent,
  type ISheetIoAdapter,
  ISheetIoService,
  type ISheetPrintEvent,
  type ISheetProtectionConfig,
  type ISheetReportPackage,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type ISnapshotBlockJson,
  type ISnapshotBlockJsonResponse,
  type IXmlReportImportResult,
  registerChartTheme,
  transformSnapshotJsonToWorkbookData,
  transformWorkbookDataToSnapshotJson,
  triggerBrowserDownload,
} from '@yudaocode/univer-sheets';
import { registerFacadeInstanceForEvents } from './f-enum-event';
import {
  CustomDataFieldManager,
  FGenericPivotTable,
  type ICustomDataFieldInput,
  type IDataFieldDataArray,
} from './f-generic-pivot';
import { FEnterpriseWorkbook } from './f-sheet-ext';

async function resolveFileFromInput(fileOrUrl: File | string): Promise<File | undefined> {
  if (typeof fileOrUrl !== 'string') {
    return fileOrUrl;
  }
  const url = fileOrUrl.trim();
  if (!url) return undefined;
  if (typeof fetch !== 'function') return undefined;
  const resp = await fetch(url);
  if (!resp.ok) return undefined;
  const blob = await resp.blob();
  const rawName = url.split('?')[0].split('#')[0].split('/').pop() || 'imported.xlsx';
  return new File([blob], rawName, { type: blob.type || 'application/octet-stream' });
}

export interface IFUniverSheetsExtMixin {
  createEnterpriseWorkbook(
    data?: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata,
    options?: ICreateUnitOptions
  ): FEnterpriseWorkbook;
  getActiveEnterpriseWorkbook(): FEnterpriseWorkbook | null;
  getEnterpriseWorkbook(unitId: string): FEnterpriseWorkbook | null;
  asEnterpriseWorkbook(
    workbook?: { getWorkbook?: () => Workbook } | Workbook | string
  ): FEnterpriseWorkbook | null;
  setSheetIoAdapter(adapter: ISheetIoAdapter): void;
  getSheetIoAdapter(): ISheetIoAdapter;
  setSheetAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void;
  getSheetAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined;
  toggleTreeNode(rowIndex: number, sheetId?: string): boolean;
  insertFillRow(afterRowIndex?: number): boolean;
  deleteFillRow(rowIndex?: number): boolean;
  getFillChangeset(): ISheetFillChangeset | null;
  importExcelToFill(
    bytes: Uint8Array,
    options?: IImportExcelToFillOptions
  ): Promise<IImportExcelToFillResult | null>;
  setSheetProtection(config: ISheetProtectionConfig | undefined): void;
  isCellEditable(row: number, col: number): boolean;
  exportReportPackage(): string | null;
  importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage | null;
  exportXmlReportTemplate(): string | null;
  importXmlReportTemplate(xml: string, defaultName?: string): IXmlReportImportResult | null;
  onBeforeSheetCompile(callback: (event: ISheetBeforeCompileEvent) => void): IDisposable;
  onAfterSheetCompile(callback: (event: ISheetAfterCompileEvent) => void): IDisposable;
  onSheetDrillDown(callback: (event: ISheetDrillDownEvent) => void): IDisposable;
  onSheetFillSubmitted(callback: (event: ISheetFillSubmittedEvent) => void): IDisposable;
  onBeforeSheetPrintOpen(callback: (event: ISheetBeforePrintOpenEvent) => void): IDisposable;
  onSheetPrintConfirmed(callback: (event: ISheetPrintEvent) => void): IDisposable;
  onSheetPrintCanceled(callback: (event: ISheetPrintEvent) => void): IDisposable;

  // Pro Exchange, Chart Theme & Headless Generic Pivot Facade APIs
  importSheetToSnapshotAsync(file: File | string): Promise<IWorkbookData | undefined>;
  importSheetToUnitIdAsync(file: File | string): Promise<string | undefined>;
  exportSheetBySnapshotAsync(
    snapshot: IWorkbookData,
    format?: ExchangeFormat | string,
    sheetId?: string,
    exportOptions?: Record<string, unknown>
  ): Promise<File | undefined>;
  exportSheetByUnitIdAsync(
    unitId: string,
    format?: ExchangeFormat | string,
    sheetId?: string,
    exportOptions?: Record<string, unknown>
  ): Promise<File | undefined>;
  transformWorkbookDataToSnapshotJsonAsync(
    workbookData: IWorkbookData
  ): Promise<ISnapshotBlockJson>;
  transformSnapshotJsonToWorkbookDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IWorkbookData>;
  generatePivotTable(
    data: IDataFieldDataArray,
    CustomDataFieldManager?: CustomDataFieldManager | unknown
  ): FGenericPivotTable;
  newGenericPivotTable(
    data: IDataFieldDataArray,
    CustomDataFieldManager?: CustomDataFieldManager | unknown
  ): FGenericPivotTable;
  createCustomDataFieldManager(
    initialFields?: ReadonlyArray<ICustomDataFieldInput>
  ): CustomDataFieldManager;
  registerTheme(name: string, theme: Record<string, unknown>): void;
  downloadFile(file: File | Blob, filename?: string, fileExt?: string): void;
}

export class FUniverSheetsExtMixin extends FUniver implements IFUniverSheetsExtMixin {
  override _initialize(injector: Injector): void {
    registerFacadeInstanceForEvents(injector, this);
  }

  override createEnterpriseWorkbook(
    data?: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata,
    options?: ICreateUnitOptions
  ): FEnterpriseWorkbook {
    const model = this._univerInstanceService.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      data ?? {},
      options
    );
    if (metadata) {
      this._injector.get(ISheetTemplateService).setTemplateMetadata(model.getUnitId(), metadata);
    }
    return this._injector.createInstance(FEnterpriseWorkbook, model);
  }

  override getActiveEnterpriseWorkbook(): FEnterpriseWorkbook | null {
    const model = this._univerInstanceService.getCurrentUnitOfType<Workbook>(
      UniverInstanceType.UNIVER_SHEET
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseWorkbook, model);
  }

  override getEnterpriseWorkbook(unitId: string): FEnterpriseWorkbook | null {
    const model = this._univerInstanceService.getUnit<Workbook>(
      unitId,
      UniverInstanceType.UNIVER_SHEET
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseWorkbook, model);
  }

  override asEnterpriseWorkbook(
    workbook?: { getWorkbook?: () => Workbook } | Workbook | string
  ): FEnterpriseWorkbook | null {
    if (!workbook) {
      return this.getActiveEnterpriseWorkbook();
    }
    if (typeof workbook === 'string') {
      return this.getEnterpriseWorkbook(workbook);
    }
    if (workbook instanceof FEnterpriseWorkbook) {
      return workbook;
    }
    const maybeWrapped = workbook as { getWorkbook?: () => Workbook };
    if (typeof maybeWrapped.getWorkbook === 'function') {
      return this._injector.createInstance(FEnterpriseWorkbook, maybeWrapped.getWorkbook());
    }
    return this._injector.createInstance(FEnterpriseWorkbook, workbook as Workbook);
  }

  override setSheetIoAdapter(adapter: ISheetIoAdapter): void {
    this._injector.get(ISheetIoService).setAdapter(adapter);
  }

  override getSheetIoAdapter(): ISheetIoAdapter {
    return this._injector.get(ISheetIoService).getAdapter();
  }

  override setSheetAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void {
    this._injector.get(ISheetTemplateService).setAiCopilotAdapter(adapter);
  }

  override getSheetAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined {
    return this._injector.get(ISheetTemplateService).getAiCopilotAdapter();
  }

  override toggleTreeNode(rowIndex: number, sheetId?: string): boolean {
    return this.getActiveEnterpriseWorkbook()?.toggleTreeNode(rowIndex, sheetId) ?? false;
  }

  override insertFillRow(afterRowIndex?: number): boolean {
    return this.getActiveEnterpriseWorkbook()?.insertFillRow(afterRowIndex) ?? false;
  }

  override deleteFillRow(rowIndex?: number): boolean {
    return this.getActiveEnterpriseWorkbook()?.deleteFillRow(rowIndex) ?? false;
  }

  override getFillChangeset(): ISheetFillChangeset | null {
    return this.getActiveEnterpriseWorkbook()?.getFillChangeset() ?? null;
  }

  override async importExcelToFill(
    bytes: Uint8Array,
    options?: IImportExcelToFillOptions
  ): Promise<IImportExcelToFillResult | null> {
    const active = this.getActiveEnterpriseWorkbook();
    if (!active) return null;
    return active.importExcelToFill(bytes, options);
  }

  override setSheetProtection(config: ISheetProtectionConfig | undefined): void {
    this.getActiveEnterpriseWorkbook()?.setSheetProtection(config);
  }

  override isCellEditable(row: number, col: number): boolean {
    return this.getActiveEnterpriseWorkbook()?.isCellEditable(row, col) ?? true;
  }

  override exportReportPackage(): string | null {
    return this.getActiveEnterpriseWorkbook()?.exportReportPackage() ?? null;
  }

  override importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage | null {
    return this.getActiveEnterpriseWorkbook()?.importReportPackage(json) ?? null;
  }

  override exportXmlReportTemplate(): string | null {
    return this.getActiveEnterpriseWorkbook()?.exportXmlReportTemplate() ?? null;
  }

  override importXmlReportTemplate(xml: string, defaultName?: string): IXmlReportImportResult | null {
    return this.getActiveEnterpriseWorkbook()?.importXmlReportTemplate(xml, defaultName) ?? null;
  }

  override onBeforeSheetCompile(callback: (event: ISheetBeforeCompileEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).beforeCompile$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onAfterSheetCompile(callback: (event: ISheetAfterCompileEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).afterCompile$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onSheetDrillDown(callback: (event: ISheetDrillDownEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetIoService).drillDown$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onSheetFillSubmitted(callback: (event: ISheetFillSubmittedEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetIoService).fillSubmitted$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onBeforeSheetPrintOpen(callback: (event: ISheetBeforePrintOpenEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).beforePrintOpen$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onSheetPrintConfirmed(callback: (event: ISheetPrintEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).printConfirmed$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  override onSheetPrintCanceled(callback: (event: ISheetPrintEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).printCanceled$.subscribe(callback);
    return { dispose: () => sub.unsubscribe() };
  }

  // --- Pro Exchange, Chart Theme & Headless Generic Pivot Facade APIs ---

  override async importSheetToSnapshotAsync(
    file: File | string
  ): Promise<IWorkbookData | undefined> {
    const resolved = await resolveFileFromInput(file);
    if (!resolved) return undefined;
    const lowerName = (resolved.name || '').toLowerCase();
    const baseName = resolved.name ? resolved.name.replace(/\.[^.]+$/, '') : 'Imported Workbook';

    if (lowerName.endsWith('.tsv') || resolved.type.includes('tab-separated-values')) {
      const text = await resolved.text();
      return importTsvToWorkbook(text, baseName);
    }
    if (lowerName.endsWith('.xls') && !lowerName.endsWith('.xlsx')) {
      const bytes = new Uint8Array(await resolved.arrayBuffer());
      return importLegacyXlsToWorkbook(bytes, baseName);
    }
    const imported = await this._injector.get(ISheetIoService).importSheet(resolved);
    if (!imported) return undefined;
    return {
      id: imported.id || `wb_${generateRandomId(6)}`,
      name: imported.name || baseName,
      appVersion: imported.appVersion || '1.6.3',
      locale: imported.locale as any,
      styles: imported.styles ?? {},
      sheetOrder: imported.sheetOrder ?? Object.keys(imported.sheets ?? {}),
      ...imported,
      sheets: imported.sheets ?? {},
    } as IWorkbookData;
  }

  override async importSheetToUnitIdAsync(file: File | string): Promise<string | undefined> {
    const snapshot = await this.importSheetToSnapshotAsync(file);
    if (!snapshot) return undefined;
    const unitId =
      snapshot.id && !this._univerInstanceService.getUnit(snapshot.id)
        ? snapshot.id
        : `wb_${generateRandomId(6)}`;
    const model = this._univerInstanceService.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      { ...snapshot, id: unitId }
    );
    return model.getUnitId();
  }

  override async exportSheetBySnapshotAsync(
    snapshot: IWorkbookData,
    format: ExchangeFormat | string = ExchangeFormat.XLSX,
    sheetId?: string,
    _exportOptions?: Record<string, unknown>
  ): Promise<File | undefined> {
    if (!snapshot) return undefined;
    const fmt = String(format || ExchangeFormat.XLSX).toLowerCase();
    const baseName = (snapshot.name || 'workbook').replace(/\.[^.]+$/, '');

    if (fmt === 'tsv') {
      const targetSid = sheetId || snapshot.sheetOrder?.[0] || Object.keys(snapshot.sheets ?? {})[0];
      const sh = targetSid ? snapshot.sheets?.[targetSid] : undefined;
      if (!sh) return undefined;
      const tsv = exportWorksheetTsv(sh);
      return new File([tsv], `${baseName}.tsv`, {
        type: 'text/tab-separated-values;charset=utf-8',
      });
    }

    if (fmt === 'csv') {
      const bytes = await this._injector.get(ISheetIoService).exportSheet({
        unitId: snapshot.id || 'wb-export',
        snapshot,
        format: 'csv',
        sheetId,
      });
      return new File([bytes as BlobPart], `${baseName}.csv`, {
        type: 'text/csv;charset=utf-8',
      });
    }

    const bytes = await this._injector.get(ISheetIoService).exportSheet({
      unitId: snapshot.id || 'wb-export',
      snapshot,
      format: 'xlsx',
      sheetId,
    });
    return new File([bytes as BlobPart], `${baseName}.xlsx`, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  override async exportSheetByUnitIdAsync(
    unitId: string,
    format: ExchangeFormat | string = ExchangeFormat.XLSX,
    sheetId?: string,
    exportOptions?: Record<string, unknown>
  ): Promise<File | undefined> {
    const model = this._univerInstanceService.getUnit<Workbook>(
      unitId,
      UniverInstanceType.UNIVER_SHEET
    );
    if (!model) return undefined;
    return this.exportSheetBySnapshotAsync(model.save(), format, sheetId, exportOptions);
  }

  override async transformWorkbookDataToSnapshotJsonAsync(
    workbookData: IWorkbookData
  ): Promise<ISnapshotBlockJson> {
    return transformWorkbookDataToSnapshotJson(workbookData);
  }

  override async transformSnapshotJsonToWorkbookDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IWorkbookData> {
    return transformSnapshotJsonToWorkbookData(json);
  }

  override generatePivotTable(
    data: IDataFieldDataArray,
    customDataFieldManager?: CustomDataFieldManager | unknown
  ): FGenericPivotTable {
    return new FGenericPivotTable(data, customDataFieldManager);
  }

  override newGenericPivotTable(
    data: IDataFieldDataArray,
    customDataFieldManager?: CustomDataFieldManager | unknown
  ): FGenericPivotTable {
    return new FGenericPivotTable(data, customDataFieldManager);
  }

  override createCustomDataFieldManager(
    initialFields?: ReadonlyArray<ICustomDataFieldInput>
  ): CustomDataFieldManager {
    return new CustomDataFieldManager(initialFields);
  }

  override registerTheme(name: string, theme: Record<string, unknown>): void {
    registerChartTheme(name, theme);
  }

  override downloadFile(file: File | Blob, filename = 'download', fileExt?: string): void {
    triggerBrowserDownload(file, filename, fileExt);
  }
}

FUniver.extend(FUniverSheetsExtMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverSheetsExtMixin {}
}
