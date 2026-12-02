import {
  type ICreateUnitOptions,
  type IDisposable,
  type IWorkbookData,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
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
  type IXmlReportImportResult,
} from '@yudaocode/univer-sheets';
import { FEnterpriseWorkbook } from './f-sheet-ext';

export interface IFUniverSheetsExtMixin {
  createEnterpriseWorkbook(
    data?: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata,
    options?: ICreateUnitOptions
  ): FEnterpriseWorkbook;
  getActiveEnterpriseWorkbook(): FEnterpriseWorkbook | null;
  getEnterpriseWorkbook(unitId: string): FEnterpriseWorkbook | null;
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
}

export class FUniverSheetsExtMixin extends FUniver implements IFUniverSheetsExtMixin {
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
}

FUniver.extend(FUniverSheetsExtMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverSheetsExtMixin {}
}
