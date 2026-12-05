import {
  type DocumentDataModel,
  ICommandService,
  type ICreateUnitOptions,
  type IDocumentData,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  buildStructuredDocData,
  createDocAbortError,
  type DocExportFormat,
  type DocIoTarget,
  type IDocAiCopilotAdapter,
  IDocAiCopilotService,
  type IDocAiRiskFinding,
  type IDocIoAdapter,
  IDocIoService,
  type IDocPdfExportOptions,
  IDocSdtService,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
  ReplaceDocUnitSnapshotCommand,
} from '@yudaocode/univer-docs';
import { FEnterpriseDoc } from './f-doc-ext';

export interface IDocAsyncImportOptions {
  format?: DocExportFormat | 'html';
  fileName?: string;
  title?: string;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

export interface IDocAsyncExportOptions {
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

function coerceInputToFile(
  fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
  options?: IDocAsyncImportOptions
): File {
  if (typeof File !== 'undefined' && fileOrInput instanceof File && !options?.format && !options?.fileName) {
    return fileOrInput;
  }

  let ext = options?.format ? `.${options.format}` : '';
  if (!ext && options?.fileName) {
    const m = options.fileName.match(/(\.[^.]+)$/);
    if (m) ext = m[1]!.toLowerCase();
  }
  if (!ext && typeof File !== 'undefined' && fileOrInput instanceof File) {
    const m = fileOrInput.name.match(/(\.[^.]+)$/);
    if (m) ext = m[1]!.toLowerCase();
  }

  if (typeof fileOrInput === 'string') {
    const trimmed = fileOrInput.trimStart();
    if (!ext) {
      if (trimmed.startsWith('{')) ext = '.json';
      else if (/^<!doctype\s+html|^<html[\s>]|^<(?:p|h[1-6]|div|table)\b/i.test(trimmed)) ext = '.html';
      else if (trimmed.startsWith('{\\rtf')) ext = '.rtf';
      else ext = '.md';
    }
    const baseName = options?.fileName || `${options?.title || 'imported'}${ext}`;
    return new File([fileOrInput], baseName, { type: 'text/plain;charset=utf-8' });
  }

  if (fileOrInput instanceof Uint8Array || fileOrInput instanceof ArrayBuffer) {
    const bytes = fileOrInput instanceof Uint8Array ? fileOrInput : new Uint8Array(fileOrInput);
    if (!ext) {
      if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b) {
        ext = '.docx';
      } else if (bytes.length >= 5 && bytes[0] === 0x7b && bytes[1] === 0x5c && bytes[2] === 0x72) {
        ext = '.rtf';
      } else {
        ext = '.docx';
      }
    }
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const baseName = options?.fileName || `${options?.title || 'imported'}${ext}`;
    return new File([ab], baseName);
  }

  // Blob
  const baseName = options?.fileName || `${options?.title || 'imported'}${ext || '.docx'}`;
  return new File([fileOrInput], baseName, { type: fileOrInput.type || 'application/octet-stream' });
}

export interface IFUniverDocsExtMixin {
  createEnterpriseDoc(
    data?: Partial<IDocumentData>,
    metadata?: IDocTemplateMetadata,
    options?: ICreateUnitOptions
  ): FEnterpriseDoc;
  getActiveEnterpriseDoc(): FEnterpriseDoc | null;
  getEnterpriseDoc(unitId: string): FEnterpriseDoc | null;
  setDocIoAdapter(adapter: IDocIoAdapter): void;
  getDocIoAdapter(): IDocIoAdapter;
  setDocAiCopilotAdapter(adapter: IDocAiCopilotAdapter): void;
  getDocAiCopilotAdapter(): IDocAiCopilotAdapter;

  // Official Async Exchange Facade Methods (Round 3)
  importDocToSnapshotAsync(
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<IDocumentData>;
  importDocToUnitIdAsync(
    unitId: string,
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<boolean>;
  exportDocBySnapshotAsync(
    snapshot: IDocumentData,
    format?: DocExportFormat,
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array>;
  exportDocByUnitIdAsync(
    unitId: string,
    format?: DocExportFormat,
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array | null>;

  // Active document Track Changes & AI Copilot shortcuts
  setTrackChanges(enabled: boolean, author?: string): boolean;
  insertTrackedText(text: string, index?: number, author?: string): boolean;
  markTrackedDeletion(startIndex: number, endIndex: number, author?: string): boolean;
  acceptRevision(revisionId: string): boolean;
  rejectRevision(revisionId: string): boolean;
  acceptAllRevisions(): boolean;
  rejectAllRevisions(): boolean;
  getRevisions(): IDocTrackRevision[];
  auditContractRisks(): Promise<IDocAiRiskFinding[]>;
  draftClauseByAi(prompt: string): Promise<string>;
}

export class FUniverDocsExtMixin extends FUniver implements IFUniverDocsExtMixin {
  override createEnterpriseDoc(
    data?: Partial<IDocumentData>,
    metadata?: IDocTemplateMetadata,
    options?: ICreateUnitOptions
  ): FEnterpriseDoc {
    const initialData =
      data?.body != null
        ? data
        : {
            ...buildStructuredDocData({
              id: data?.id,
              title: data?.title || '未命名文档',
              paragraphs: [{ segments: [''] }],
            }),
            ...data,
          };

    const model = this._univerInstanceService.createUnit<Partial<IDocumentData>, DocumentDataModel>(
      UniverInstanceType.UNIVER_DOC,
      initialData,
      options
    );
    if (metadata) {
      this._injector.get(IDocSdtService).setTemplateMetadata(model.getUnitId(), metadata);
    }
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override getActiveEnterpriseDoc(): FEnterpriseDoc | null {
    const model = this._univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(
      UniverInstanceType.UNIVER_DOC
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override getEnterpriseDoc(unitId: string): FEnterpriseDoc | null {
    const model = this._univerInstanceService.getUnit<DocumentDataModel>(
      unitId,
      UniverInstanceType.UNIVER_DOC
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override setDocIoAdapter(adapter: IDocIoAdapter): void {
    this._injector.get(IDocIoService).setAdapter(adapter);
  }

  override getDocIoAdapter(): IDocIoAdapter {
    return this._injector.get(IDocIoService).getAdapter();
  }

  override setDocAiCopilotAdapter(adapter: IDocAiCopilotAdapter): void {
    this._injector.get(IDocAiCopilotService).setAdapter(adapter);
  }

  override getDocAiCopilotAdapter(): IDocAiCopilotAdapter {
    return this._injector.get(IDocAiCopilotService).getAdapter();
  }

  override setTrackChanges(enabled: boolean, author?: string): boolean {
    return this.getActiveEnterpriseDoc()?.setTrackChanges(enabled, author) ?? false;
  }

  override insertTrackedText(text: string, index?: number, author?: string): boolean {
    return this.getActiveEnterpriseDoc()?.insertTrackedText(text, index, author) ?? false;
  }

  override markTrackedDeletion(startIndex: number, endIndex: number, author?: string): boolean {
    return this.getActiveEnterpriseDoc()?.markTrackedDeletion(startIndex, endIndex, author) ?? false;
  }

  override acceptRevision(revisionId: string): boolean {
    return this.getActiveEnterpriseDoc()?.acceptRevision(revisionId) ?? false;
  }

  override rejectRevision(revisionId: string): boolean {
    return this.getActiveEnterpriseDoc()?.rejectRevision(revisionId) ?? false;
  }

  override acceptAllRevisions(): boolean {
    return this.getActiveEnterpriseDoc()?.acceptAllRevisions() ?? false;
  }

  override rejectAllRevisions(): boolean {
    return this.getActiveEnterpriseDoc()?.rejectAllRevisions() ?? false;
  }

  override getRevisions(): IDocTrackRevision[] {
    return this.getActiveEnterpriseDoc()?.getRevisions() ?? [];
  }

  override async auditContractRisks(): Promise<IDocAiRiskFinding[]> {
    const doc = this.getActiveEnterpriseDoc();
    if (!doc) return [];
    return doc.auditContractRisks();
  }

  override async draftClauseByAi(prompt: string): Promise<string> {
    const doc = this.getActiveEnterpriseDoc();
    if (!doc) return '';
    return doc.draftClauseByAi(prompt);
  }

  override async importDocToSnapshotAsync(
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<IDocumentData> {
    const file = coerceInputToFile(fileOrInput, options);
    const partial = await this._injector.get(IDocIoService).importDoc(file, undefined, {
      target: options?.target,
      signal: options?.signal,
    });
    if (partial.body) {
      return {
        id: partial.id || `doc_${Date.now().toString(36)}`,
        title: options?.title || partial.title || file.name.replace(/\.[^.]+$/, '') || '未命名文档',
        documentStyle: partial.documentStyle ?? {
          pageSize: { width: 595.28, height: 841.89 },
          marginTop: 56,
          marginBottom: 56,
          marginLeft: 64,
          marginRight: 64,
        },
        ...partial,
      } as IDocumentData;
    }
    return buildStructuredDocData({
      id: partial.id,
      title: options?.title || partial.title || '未命名文档',
      paragraphs: [{ segments: [''] }],
    });
  }

  override async importDocToUnitIdAsync(
    unitId: string,
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<boolean> {
    if (!unitId) return false;
    if (options?.signal?.aborted) {
      throw createDocAbortError(options.signal);
    }
    const snapshot = await this.importDocToSnapshotAsync(fileOrInput, options);
    if (options?.signal?.aborted) {
      throw createDocAbortError(options.signal);
    }
    snapshot.id = unitId;

    const existing = this._univerInstanceService.getUnit<DocumentDataModel>(
      unitId,
      UniverInstanceType.UNIVER_DOC
    );
    if (existing) {
      return this._injector.get(ICommandService).syncExecuteCommand(
        ReplaceDocUnitSnapshotCommand.id,
        {
          unitId,
          snapshot,
        }
      );
    }

    this._univerInstanceService.createUnit<Partial<IDocumentData>, DocumentDataModel>(
      UniverInstanceType.UNIVER_DOC,
      snapshot
    );
    return true;
  }

  override async exportDocBySnapshotAsync(
    snapshot: IDocumentData,
    format: DocExportFormat = 'docx',
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: snapshot.id || 'snapshot-export',
      snapshot,
      format,
      data: options?.data,
      pdfOptions: options?.pdfOptions,
      target: options?.target,
      signal: options?.signal,
    });
  }

  override async exportDocByUnitIdAsync(
    unitId: string,
    format: DocExportFormat = 'docx',
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array | null> {
    if (options?.signal?.aborted) {
      throw createDocAbortError(options.signal);
    }
    const doc = this.getEnterpriseDoc(unitId);
    if (!doc) return null;
    return this._injector.get(IDocIoService).exportDocFromUnit(unitId, {
      snapshot: doc.save(),
      format,
      data: options?.data,
      pdfOptions: options?.pdfOptions,
      target: options?.target,
      signal: options?.signal,
    });
  }
}

FUniver.extend(FUniverDocsExtMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverDocsExtMixin {}
}
