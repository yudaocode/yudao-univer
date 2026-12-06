import { createIdentifier, Disposable, generateRandomId } from '@univerjs/core';
import { Subject, type Observable } from 'rxjs';
import { exportBaseTableToCsv, importCsvToBaseTable } from '../exporter/csv-codec';
import {
  exportBasePrintHtml,
  exportBaseToPdfBytes,
  type IBasePdfExportOptions,
  type IBasePrintOptions,
} from '../exporter/base-print-pdf';
import { exportBaseToXlsxBytes, importXlsxBytesToBase } from '../exporter/xlsx-codec';
import { createDefaultBaseUnitData } from '../presets/base-presets';
import type { IBaseUnitData } from '../types/base-data';

export type BaseIoFormat = 'xlsx' | 'csv' | 'tsv' | 'json' | 'pdf' | 'html';

export interface IBaseIoAdapter {
  name?: string;
  importBase?: (
    source: Uint8Array | string,
    format: BaseIoFormat,
    options?: { id?: string; name?: string }
  ) => Promise<IBaseUnitData> | IBaseUnitData;
  exportBase?: (
    snapshot: IBaseUnitData,
    format: BaseIoFormat,
    options?: { tableId?: string }
  ) => Promise<Uint8Array | string> | Uint8Array | string;
  onSave?: (snapshot: IBaseUnitData) => Promise<void> | void;
}

export interface IBaseSavedEvent {
  unitId: string;
  snapshot: IBaseUnitData;
  savedAt: string;
}

export interface IBaseIoService {
  readonly saved$: Observable<IBaseSavedEvent>;
  setAdapter(adapter: IBaseIoAdapter): void;
  getAdapter(): IBaseIoAdapter;
  importBase(
    source: Uint8Array | string,
    format: BaseIoFormat,
    options?: { id?: string; name?: string }
  ): Promise<IBaseUnitData>;
  exportBase(
    snapshot: IBaseUnitData,
    format: BaseIoFormat,
    options?: { tableId?: string; viewId?: string; dashboardId?: string }
  ): Promise<Uint8Array | string>;
  exportPdf(snapshot: IBaseUnitData, options?: IBasePdfExportOptions): Promise<Uint8Array>;
  exportPrintHtml(snapshot: IBaseUnitData, options?: IBasePrintOptions): Promise<string>;
  saveBase(snapshot: IBaseUnitData): Promise<void>;
}

export const IBaseIoService = createIdentifier<IBaseIoService>('univer.bases.io.service');

export class BaseIoService extends Disposable implements IBaseIoService {
  private _adapter: IBaseIoAdapter = { name: 'builtin-pure-ts' };
  private readonly _saved$ = new Subject<IBaseSavedEvent>();
  readonly saved$: Observable<IBaseSavedEvent> = this._saved$.asObservable();

  override dispose(): void {
    super.dispose();
    this._saved$.complete();
  }

  setAdapter(adapter: IBaseIoAdapter): void {
    this._adapter = adapter;
  }

  getAdapter(): IBaseIoAdapter {
    return this._adapter;
  }

  async importBase(
    source: Uint8Array | string,
    format: BaseIoFormat,
    options?: { id?: string; name?: string }
  ): Promise<IBaseUnitData> {
    if (this._adapter.importBase) {
      return await this._adapter.importBase(source, format, options);
    }

    if (format === 'xlsx') {
      const bytes =
        typeof source === 'string' ? new TextEncoder().encode(source) : source;
      return importXlsxBytesToBase(bytes, options);
    }

    if (format === 'json') {
      const text =
        typeof source === 'string' ? source : new TextDecoder('utf-8').decode(source);
      const parsed = JSON.parse(text) as Partial<IBaseUnitData>;
      return createDefaultBaseUnitData({
        ...parsed,
        ...(options?.id ? { id: options.id } : {}),
        ...(options?.name ? { name: options.name } : {}),
      });
    }

    const text =
      typeof source === 'string' ? source : new TextDecoder('utf-8').decode(source);
    const delimiter = format === 'tsv' ? '\t' : ',';
    const table = importCsvToBaseTable(text, {
      tableName: options?.name || '导入数据表',
      delimiter,
    });
    return createDefaultBaseUnitData({
      id: options?.id || `base-${generateRandomId(6)}`,
      name: options?.name || table.name,
      activeTableId: table.id,
      activeViewId: table.activeViewId,
      tableOrder: [table.id],
      tables: { [table.id]: table },
    });
  }

  async exportBase(
    snapshot: IBaseUnitData,
    format: BaseIoFormat,
    options?: { tableId?: string; viewId?: string; dashboardId?: string }
  ): Promise<Uint8Array | string> {
    if (this._adapter.exportBase) {
      return await this._adapter.exportBase(snapshot, format, options);
    }

    if (format === 'pdf') {
      return exportBaseToPdfBytes(snapshot, options);
    }

    if (format === 'html') {
      return exportBasePrintHtml(snapshot, options);
    }

    if (format === 'xlsx') {
      return exportBaseToXlsxBytes(
        snapshot,
        options?.tableId ? { tableIds: [options.tableId] } : undefined
      );
    }

    if (format === 'json') {
      return JSON.stringify(snapshot, null, 2);
    }

    return exportBaseTableToCsv(snapshot, options?.tableId, {
      delimiter: format === 'tsv' ? '\t' : ',',
    });
  }

  async exportPdf(snapshot: IBaseUnitData, options?: IBasePdfExportOptions): Promise<Uint8Array> {
    const out = await this.exportBase(snapshot, 'pdf', options);
    return typeof out === 'string' ? new TextEncoder().encode(out) : out;
  }

  async exportPrintHtml(snapshot: IBaseUnitData, options?: IBasePrintOptions): Promise<string> {
    const out = await this.exportBase(snapshot, 'html', options);
    return typeof out === 'string' ? out : new TextDecoder('utf-8').decode(out);
  }

  async saveBase(snapshot: IBaseUnitData): Promise<void> {
    if (this._adapter.onSave) {
      await this._adapter.onSave(snapshot);
    }
    this._saved$.next({
      unitId: snapshot.id,
      snapshot,
      savedAt: new Date().toISOString(),
    });
  }
}
