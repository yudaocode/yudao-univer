import { createIdentifier, Disposable } from '@univerjs/core';
import { type Observable, Subject } from 'rxjs';
import {
  exportBoardPrintHtml,
  exportBoardToCsv,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToRasterDataUrl,
  exportBoardToSvg,
  type IExportBoardPdfOptions,
  type IExportBoardPptxOptions,
  type IExportBoardPrintHtmlOptions,
  type IExportBoardRasterOptions,
  type IExportBoardSvgOptions,
  type IImportCsvStickiesOptions,
  type IImportDocTilerOptions,
  importCsvToBoardStickies,
  importDeckOrPdfToBoardFrames,
  importPdfBytesToBoardElements,
  importPptxBytesToBoardElements,
} from '../exporter';
import {
  exportBoardToMermaid,
  type IExportBoardMermaidOptions,
  type IParseMermaidOptions,
  parseMermaidToBoardElements,
} from '../mermaid/mermaid-codec';
import type { IBoardElement, IBoardUnitData } from '../types/board-data';

export type BoardExportFormat =
  | 'svg'
  | 'pdf'
  | 'pptx'
  | 'csv'
  | 'png'
  | 'jpeg'
  | 'mermaid'
  | 'print';

export interface IBoardExportEvent {
  unitId: string;
  format: BoardExportFormat;
  byteLength: number;
}

export interface IBoardIoAdapter {
  name?: string;
  onSave?: (snapshot: IBoardUnitData) => Promise<void> | void;
}

export interface IBoardIoService {
  readonly exported$: Observable<IBoardExportEvent>;

  setAdapter(adapter: IBoardIoAdapter): void;
  getAdapter(): IBoardIoAdapter;

  exportSvg(snapshot: IBoardUnitData, options?: IExportBoardSvgOptions): string;
  exportPdf(snapshot: IBoardUnitData, options?: IExportBoardPdfOptions): Promise<Uint8Array>;
  exportPptx(snapshot: IBoardUnitData, options?: IExportBoardPptxOptions): Uint8Array;
  exportCsv(snapshot: IBoardUnitData): string;
  exportRasterDataUrl(
    snapshot: IBoardUnitData,
    format?: 'png' | 'jpeg',
    scale?: number,
    options?: IExportBoardRasterOptions
  ): Promise<string>;
  exportPrintHtml(snapshot: IBoardUnitData, options?: IExportBoardPrintHtmlOptions): string;
  exportMermaid(snapshot: IBoardUnitData, options?: IExportBoardMermaidOptions): string;
  parseMermaid(mermaidCode: string, options?: IParseMermaidOptions): IBoardElement[];
  importCsvStickies(csvText: string, options?: IImportCsvStickiesOptions): IBoardElement[];
  importPptx(pptxBytes: Uint8Array, options?: IImportDocTilerOptions): Promise<IBoardElement[]>;
  importPdf(pdfBytes: Uint8Array, options?: IImportDocTilerOptions): Promise<IBoardElement[]>;
  importDocumentFrames(
    fileBytes: Uint8Array,
    fileNameOrFormat?: string,
    options?: IImportDocTilerOptions
  ): Promise<IBoardElement[]>;
}

export const IBoardIoService = createIdentifier<IBoardIoService>('yudao.boards.io-service');

export class BoardIoService extends Disposable implements IBoardIoService {
  private _adapter: IBoardIoAdapter = { name: 'pure-ts-default' };
  private readonly _exported$ = new Subject<IBoardExportEvent>();
  readonly exported$ = this._exported$.asObservable();

  override dispose(): void {
    super.dispose();
    this._exported$.complete();
  }

  setAdapter(adapter: IBoardIoAdapter): void {
    this._adapter = adapter;
  }

  getAdapter(): IBoardIoAdapter {
    return this._adapter;
  }

  exportSvg(snapshot: IBoardUnitData, options?: IExportBoardSvgOptions): string {
    const svg = exportBoardToSvg(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'svg',
      byteLength: new TextEncoder().encode(svg).byteLength,
    });
    return svg;
  }

  async exportPdf(
    snapshot: IBoardUnitData,
    options?: IExportBoardPdfOptions
  ): Promise<Uint8Array> {
    const bytes = await exportBoardToPdfBytes(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'pdf',
      byteLength: bytes.byteLength,
    });
    return bytes;
  }

  exportPptx(snapshot: IBoardUnitData, options?: IExportBoardPptxOptions): Uint8Array {
    const bytes = exportBoardToPptxBytes(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'pptx',
      byteLength: bytes.byteLength,
    });
    return bytes;
  }

  exportCsv(snapshot: IBoardUnitData): string {
    const csv = exportBoardToCsv(snapshot);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'csv',
      byteLength: new TextEncoder().encode(csv).byteLength,
    });
    return csv;
  }

  async exportRasterDataUrl(
    snapshot: IBoardUnitData,
    format: 'png' | 'jpeg' = 'png',
    scale = 2,
    options?: IExportBoardRasterOptions
  ): Promise<string> {
    const url = await exportBoardToRasterDataUrl(snapshot, format, scale, options);
    this._exported$.next({
      unitId: snapshot.id,
      format,
      byteLength: url.length,
    });
    return url;
  }

  exportPrintHtml(snapshot: IBoardUnitData, options?: IExportBoardPrintHtmlOptions): string {
    const html = exportBoardPrintHtml(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'print',
      byteLength: new TextEncoder().encode(html).byteLength,
    });
    return html;
  }

  exportMermaid(snapshot: IBoardUnitData, options?: IExportBoardMermaidOptions): string {
    const code = exportBoardToMermaid(snapshot, options);
    this._exported$.next({
      unitId: snapshot.id,
      format: 'mermaid',
      byteLength: code.length,
    });
    return code;
  }

  parseMermaid(mermaidCode: string, options?: IParseMermaidOptions): IBoardElement[] {
    return parseMermaidToBoardElements(mermaidCode, options);
  }

  importCsvStickies(csvText: string, options?: IImportCsvStickiesOptions): IBoardElement[] {
    return importCsvToBoardStickies(csvText, options);
  }

  async importPptx(
    pptxBytes: Uint8Array,
    options?: IImportDocTilerOptions
  ): Promise<IBoardElement[]> {
    return await importPptxBytesToBoardElements(pptxBytes, options);
  }

  async importPdf(
    pdfBytes: Uint8Array,
    options?: IImportDocTilerOptions
  ): Promise<IBoardElement[]> {
    return await importPdfBytesToBoardElements(pdfBytes, options);
  }

  async importDocumentFrames(
    fileBytes: Uint8Array,
    fileNameOrFormat?: string,
    options?: IImportDocTilerOptions
  ): Promise<IBoardElement[]> {
    return await importDeckOrPdfToBoardFrames(fileBytes, fileNameOrFormat, options);
  }
}
