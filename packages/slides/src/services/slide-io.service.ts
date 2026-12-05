import { createIdentifier, Disposable } from '@univerjs/core';
import { type Observable, Subject } from 'rxjs';
import {
  exportPptxBytes,
  importPptxBytes,
  type IPptxExportOptions,
  type IPptxImportOptions,
} from '../exporter/pptx-codec';
import {
  exportSlidesToPdfBytes,
  type ISlidePdfExportOptions,
} from '../exporter/slide-pdf-exporter';
import {
  compileSlidesWithDataset,
  type ICompileSlideTemplateOptions,
} from '../template/slide-template-engine';
import type { ISlideUnitData } from '../types/slide-data';

export interface ISlideIoAdapter {
  importPptx?: (
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions
  ) => Promise<ISlideUnitData>;
  exportPptx?: (snapshot: ISlideUnitData, options?: IPptxExportOptions) => Promise<Uint8Array>;
  exportPdf?: (snapshot: ISlideUnitData, options?: ISlidePdfExportOptions) => Promise<Uint8Array>;
  onSave?: (snapshot: ISlideUnitData) => Promise<void> | void;
}

export interface ISlideExportedEvent {
  unitId: string;
  format: 'pptx' | 'pdf';
  bytes: Uint8Array;
  byteLength: number;
}

export interface ISlideIoService {
  readonly exported$: Observable<ISlideExportedEvent>;
  setAdapter(adapter: ISlideIoAdapter): void;
  getAdapter(): ISlideIoAdapter;
  importPptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions
  ): Promise<ISlideUnitData>;
  exportPptx(snapshot: ISlideUnitData, options?: IPptxExportOptions): Promise<Uint8Array>;
  exportPdf(snapshot: ISlideUnitData, options?: ISlidePdfExportOptions): Promise<Uint8Array>;
  compileTemplate(
    snapshot: ISlideUnitData,
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions
  ): ISlideUnitData;
  saveToHost(snapshot: ISlideUnitData): Promise<void>;
}

export const ISlideIoService = createIdentifier<ISlideIoService>('yudao.slides.io-service');

export class SlideIoService extends Disposable implements ISlideIoService {
  private _adapter: ISlideIoAdapter = {};
  private readonly _exported$ = new Subject<ISlideExportedEvent>();
  readonly exported$: Observable<ISlideExportedEvent> = this._exported$.asObservable();

  override dispose(): void {
    super.dispose();
    this._exported$.complete();
  }

  setAdapter(adapter: ISlideIoAdapter): void {
    this._adapter = { ...adapter };
  }

  getAdapter(): ISlideIoAdapter {
    return this._adapter;
  }

  async importPptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions
  ): Promise<ISlideUnitData> {
    if (this._adapter.importPptx) {
      return await this._adapter.importPptx(source, options);
    }
    return await importPptxBytes(source, options);
  }

  async exportPptx(snapshot: ISlideUnitData, options?: IPptxExportOptions): Promise<Uint8Array> {
    const bytes = this._adapter.exportPptx
      ? await this._adapter.exportPptx(snapshot, options)
      : await exportPptxBytes(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'pptx',
      bytes,
      byteLength: bytes.byteLength,
    });
    return bytes;
  }

  async exportPdf(
    snapshot: ISlideUnitData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array> {
    const bytes = this._adapter.exportPdf
      ? await this._adapter.exportPdf(snapshot, options)
      : await exportSlidesToPdfBytes(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'pdf',
      bytes,
      byteLength: bytes.byteLength,
    });
    return bytes;
  }

  compileTemplate(
    snapshot: ISlideUnitData,
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions
  ): ISlideUnitData {
    return compileSlidesWithDataset(snapshot, datasets, options);
  }

  async saveToHost(snapshot: ISlideUnitData): Promise<void> {
    if (this._adapter.onSave) {
      await this._adapter.onSave(snapshot);
    }
  }
}
