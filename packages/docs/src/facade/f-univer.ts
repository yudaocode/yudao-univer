import {
  DocumentFlavor,
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type ICreateUnitOptions,
  type IDocumentData,
  type Injector,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  buildStructuredDocData,
  createDocAbortError,
  type DocExportFormat,
  type DocIoTarget,
  ensureDocsExtCoreBootstrapped,
  EvaluateDocTableFormulasCommand,
  FillDocDatasetCommand,
  type IDocAiCopilotAdapter,
  IDocAiCopilotService,
  type IDocAiRiskFinding,
  type IDocIoAdapter,
  IDocIoService,
  type IDocPdfExportOptions,
  IDocSdtService,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
  listLiveDocShapes,
  RecalculateAllDocLiveFormulasCommand,
  RecalculateDocInlineFormulasCommand,
  ReplaceDocUnitSnapshotCommand,
  UpdateDocSdtValueCommand,
} from '@yudaocode/univer-docs';
import { FShape } from './f-doc-blocks';
import { ExchangeDocType, registerDocsFacadeInstanceForEvents } from './f-doc-enums';
import { FEnterpriseDoc } from './f-doc-ext';

export interface IExchangeDocImportOption {
  docType?: ExchangeDocType | 'traditional' | 'modern' | number;
}

export interface IExchangeOleExportOption {
  attachmentSource?: 'original' | 'snapshot';
}

export interface IDocAsyncImportOptions extends IExchangeDocImportOption {
  format?: DocExportFormat | 'html';
  fileName?: string;
  title?: string;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

export interface IDocAsyncExportOptions extends IExchangeOleExportOption {
  data?: Record<string, unknown>;
  pdfOptions?: IDocPdfExportOptions;
  target?: DocIoTarget;
  signal?: AbortSignal;
}

export interface ISnapshotBlockJson {
  snapshot: {
    id: string;
    type: UniverInstanceType;
    name: string;
    rev: number;
    meta: string;
  };
  blocks: Record<string, { id: string; data: string }>;
}

export type ISnapshotBlockJsonResponse =
  | ISnapshotBlockJson
  | {
      snapshot?: Partial<ISnapshotBlockJson['snapshot']> & Record<string, unknown>;
      blocks?: Record<string, { id?: string; data: string } | string>;
      documentData?: IDocumentData;
    };

function coerceInputToFile(
  fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
  options?: IDocAsyncImportOptions
): File {
  if (
    typeof File !== 'undefined' &&
    fileOrInput instanceof File &&
    !options?.format &&
    !options?.fileName
  ) {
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
      else if (/^<!doctype\s+html|^<html[\s>]|^<(?:p|h[1-6]|div|table)\b/i.test(trimmed))
        ext = '.html';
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
  return new File([fileOrInput], baseName, {
    type: fileOrInput.type || 'application/octet-stream',
  });
}

function applyDocTypeOptionToSnapshot(
  snapshot: IDocumentData,
  docType?: ExchangeDocType | 'traditional' | 'modern' | number
): void {
  if (docType === undefined) return;
  if (!snapshot.documentStyle) {
    snapshot.documentStyle = {};
  }
  const raw = String(docType).toLowerCase();
  if (raw === ExchangeDocType.MODERN || docType === 2) {
    snapshot.documentStyle.documentFlavor = DocumentFlavor.MODERN;
  } else if (raw === ExchangeDocType.TRADITIONAL || docType === 1) {
    snapshot.documentStyle.documentFlavor = DocumentFlavor.TRADITIONAL;
  }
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

  // Official Async Exchange & Snapshot Facade Methods
  importDocToSnapshotAsync(
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<IDocumentData>;

  importDocToUnitIdAsync(
    file: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<string | undefined>;
  importDocToUnitIdAsync(
    unitId: string,
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<boolean>;

  exportDocBySnapshotAsync(
    snapshot: IDocumentData,
    formatOrOptions?: DocExportFormat | IDocAsyncExportOptions,
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array>;
  exportDocByUnitIdAsync(
    unitId: string,
    formatOrOptions?: DocExportFormat | IDocAsyncExportOptions,
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array | null>;

  transformDocumentDataToSnapshotJsonAsync(
    documentData: IDocumentData
  ): Promise<ISnapshotBlockJson>;
  transformSnapshotJsonToDocumentDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IDocumentData>;
  downloadFile(file: File | Blob | Uint8Array, filename: string, fileExt: string): void;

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
  asEnterpriseDoc(docOrUnitId?: { getId(): string } | FEnterpriseDoc | string): FEnterpriseDoc | null;
}

const DOCS_FORMULA_SHAPE_WATCHERS = new WeakSet<Injector>();
const FORMULA_TRIGGER_COMMAND_IDS = new Set<string>([
  FillDocDatasetCommand.id,
  EvaluateDocTableFormulasCommand.id,
  RecalculateAllDocLiveFormulasCommand.id,
  RecalculateDocInlineFormulasCommand.id,
  UpdateDocSdtValueCommand.id,
]);

export class FUniverDocsExtMixin extends FUniver implements IFUniverDocsExtMixin {
  override _initialize(injector: Injector): void {
    registerDocsFacadeInstanceForEvents(injector, this);
    if (!DOCS_FORMULA_SHAPE_WATCHERS.has(injector)) {
      DOCS_FORMULA_SHAPE_WATCHERS.add(injector);
      try {
        if (injector.has(ICommandService) && injector.has(IUniverInstanceService)) {
          const cmdSvc = injector.get(ICommandService);
          const instSvc = injector.get(IUniverInstanceService);
          let reentrant = false;
          const disp = cmdSvc.onCommandExecuted((cmdInfo) => {
            if (reentrant || !FORMULA_TRIGGER_COMMAND_IDS.has(cmdInfo.id)) return;
            reentrant = true;
            try {
              const targetUnitId = (cmdInfo.params as { unitId?: string } | undefined)?.unitId;
              const docs: DocumentDataModel[] = targetUnitId
                ? ([instSvc.getUnit<DocumentDataModel>(targetUnitId, UniverInstanceType.UNIVER_DOC)].filter(
                    Boolean
                  ) as DocumentDataModel[])
                : instSvc.getAllUnitsForType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC);
              for (const docModel of docs) {
                const shapes = listLiveDocShapes(docModel.getSnapshot());
                for (const s of shapes) {
                  const fShape = new FShape(s.id, docModel, cmdSvc, injector);
                  if (fShape.isFormulaShape()) {
                    fShape._recalculateFormulaIfBound();
                  }
                }
              }
            } finally {
              reentrant = false;
            }
          });
          this.disposeWithMe(disp);
        }
      } catch {
        // Ignore in minimal headless test environments
      }
    }
  }

  private _ensureCore(): void {
    ensureDocsExtCoreBootstrapped(this._injector);
  }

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

    const model = this._univerInstanceService.createUnit<
      Partial<IDocumentData>,
      DocumentDataModel
    >(UniverInstanceType.UNIVER_DOC, initialData, options);
    if (!this._injector.has(IDocSdtService)) {
      this._ensureCore();
    }
    if (this._injector.get(IDocSdtService).getDocMode(model.getUnitId()) === 'view') {
      model.getSnapshot().disabled = true;
    }
    if (metadata) {
      this._injector.get(IDocSdtService).setTemplateMetadata(model.getUnitId(), metadata);
    }
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override getActiveEnterpriseDoc(): FEnterpriseDoc | null {
    this._ensureCore();
    const model = this._univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(
      UniverInstanceType.UNIVER_DOC
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override getEnterpriseDoc(unitId: string): FEnterpriseDoc | null {
    this._ensureCore();
    const model = this._univerInstanceService.getUnit<DocumentDataModel>(
      unitId,
      UniverInstanceType.UNIVER_DOC
    );
    if (!model) return null;
    return this._injector.createInstance(FEnterpriseDoc, model);
  }

  override asEnterpriseDoc(
    docOrUnitId?: { getId(): string } | FEnterpriseDoc | string
  ): FEnterpriseDoc | null {
    if (!docOrUnitId) {
      return this.getActiveEnterpriseDoc();
    }
    if (docOrUnitId instanceof FEnterpriseDoc) {
      return docOrUnitId;
    }
    const unitId = typeof docOrUnitId === 'string' ? docOrUnitId : docOrUnitId.getId();
    return this.getEnterpriseDoc(unitId);
  }

  override setDocIoAdapter(adapter: IDocIoAdapter): void {
    this._ensureCore();
    this._injector.get(IDocIoService).setAdapter(adapter);
  }

  override getDocIoAdapter(): IDocIoAdapter {
    this._ensureCore();
    return this._injector.get(IDocIoService).getAdapter();
  }

  override setDocAiCopilotAdapter(adapter: IDocAiCopilotAdapter): void {
    this._ensureCore();
    this._injector.get(IDocAiCopilotService).setAdapter(adapter);
  }

  override getDocAiCopilotAdapter(): IDocAiCopilotAdapter {
    this._ensureCore();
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
    this._ensureCore();
    let effectiveInput = fileOrInput;
    let effectiveOptions = options;

    if (
      typeof fileOrInput === 'string' &&
      /^https?:\/\//i.test(fileOrInput.trim()) &&
      typeof fetch === 'function'
    ) {
      const urlStr = fileOrInput.trim();
      const resp = await fetch(urlStr, { signal: options?.signal });
      if (!resp.ok) {
        throw new Error(`Failed to fetch remote document: HTTP ${resp.status}`);
      }
      const ab = await resp.arrayBuffer();
      effectiveInput = new Uint8Array(ab);
      if (!options?.fileName) {
        try {
          const parsedUrl = new URL(urlStr);
          const lastSeg = parsedUrl.pathname.split('/').pop();
          if (lastSeg) {
            effectiveOptions = { ...(options ?? {}), fileName: lastSeg };
          }
        } catch {
          // ignore URL parse error
        }
      }
    }

    const file = coerceInputToFile(effectiveInput, effectiveOptions);
    const partial = await this._injector.get(IDocIoService).importDoc(file, undefined, {
      target: effectiveOptions?.target,
      signal: effectiveOptions?.signal,
    });

    let snapshot: IDocumentData;
    if (partial.body) {
      snapshot = {
        id: partial.id || `doc_${Date.now().toString(36)}_${generateRandomId(4)}`,
        title:
          effectiveOptions?.title ||
          partial.title ||
          file.name.replace(/\.[^.]+$/, '') ||
          '未命名文档',
        documentStyle: partial.documentStyle ?? {
          pageSize: { width: 595.28, height: 841.89 },
          marginTop: 56,
          marginBottom: 56,
          marginLeft: 64,
          marginRight: 64,
        },
        ...partial,
      } as IDocumentData;
    } else {
      snapshot = buildStructuredDocData({
        id: partial.id,
        title: effectiveOptions?.title || partial.title || '未命名文档',
        paragraphs: [{ segments: [''] }],
      });
    }

    applyDocTypeOptionToSnapshot(snapshot, effectiveOptions?.docType);
    return snapshot;
  }

  override importDocToUnitIdAsync(
    file: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<string | undefined>;
  override importDocToUnitIdAsync(
    unitId: string,
    fileOrInput: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IDocAsyncImportOptions
  ): Promise<boolean>;
  override async importDocToUnitIdAsync(
    firstArg: File | Blob | Uint8Array | ArrayBuffer | string,
    secondArg?:
      | File
      | Blob
      | Uint8Array
      | ArrayBuffer
      | string
      | IDocAsyncImportOptions,
    thirdArg?: IDocAsyncImportOptions
  ): Promise<any> {
    this._ensureCore();

    const isLegacyUnitTargetCall =
      typeof firstArg === 'string' &&
      secondArg !== undefined &&
      (typeof secondArg === 'string' ||
        secondArg instanceof Uint8Array ||
        secondArg instanceof ArrayBuffer ||
        (typeof Blob !== 'undefined' && secondArg instanceof Blob));

    if (isLegacyUnitTargetCall) {
      const unitId = firstArg;
      const fileOrInput = secondArg as File | Blob | Uint8Array | ArrayBuffer | string;
      const options = thirdArg;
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

    // Official Pro signature: `importDocToUnitIdAsync(file, options?) -> Promise<string | undefined>`
    const options = (secondArg as IDocAsyncImportOptions | undefined) ?? undefined;
    if (options?.signal?.aborted) {
      throw createDocAbortError(options.signal);
    }
    const snapshot = await this.importDocToSnapshotAsync(firstArg, options);
    if (!snapshot?.body) return undefined;
    if (options?.signal?.aborted) {
      throw createDocAbortError(options.signal);
    }
    if (
      !snapshot.id ||
      this._univerInstanceService.getUnit(snapshot.id, UniverInstanceType.UNIVER_DOC)
    ) {
      snapshot.id = `doc_${generateRandomId(8)}`;
    }
    const createdModel = this._univerInstanceService.createUnit<
      Partial<IDocumentData>,
      DocumentDataModel
    >(UniverInstanceType.UNIVER_DOC, snapshot);
    return createdModel.getUnitId();
  }

  override async exportDocBySnapshotAsync(
    snapshot: IDocumentData,
    formatOrOptions: DocExportFormat | IDocAsyncExportOptions = 'docx',
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array> {
    this._ensureCore();
    const format: DocExportFormat =
      typeof formatOrOptions === 'string' ? formatOrOptions : 'docx';
    const effOptions: IDocAsyncExportOptions | undefined =
      typeof formatOrOptions === 'object' && formatOrOptions !== null
        ? formatOrOptions
        : options;

    return this._injector.get(IDocIoService).exportDoc({
      unitId: snapshot.id || 'snapshot-export',
      snapshot,
      format,
      data: effOptions?.data,
      pdfOptions: effOptions?.pdfOptions,
      target: effOptions?.target,
      signal: effOptions?.signal,
    });
  }

  override async exportDocByUnitIdAsync(
    unitId: string,
    formatOrOptions: DocExportFormat | IDocAsyncExportOptions = 'docx',
    options?: IDocAsyncExportOptions
  ): Promise<Uint8Array | null> {
    this._ensureCore();
    const format: DocExportFormat =
      typeof formatOrOptions === 'string' ? formatOrOptions : 'docx';
    const effOptions: IDocAsyncExportOptions | undefined =
      typeof formatOrOptions === 'object' && formatOrOptions !== null
        ? formatOrOptions
        : options;

    if (effOptions?.signal?.aborted) {
      throw createDocAbortError(effOptions.signal);
    }
    const doc = this.getEnterpriseDoc(unitId);
    if (!doc) return null;
    return this._injector.get(IDocIoService).exportDocFromUnit(unitId, {
      snapshot: doc.save(),
      format,
      data: effOptions?.data,
      pdfOptions: effOptions?.pdfOptions,
      target: effOptions?.target,
      signal: effOptions?.signal,
    });
  }

  override async transformDocumentDataToSnapshotJsonAsync(
    documentData: IDocumentData
  ): Promise<ISnapshotBlockJson> {
    const cloned = Tools.deepClone(documentData);
    const bodyBlockId = `blk_body_${cloned.id || 'doc'}`;
    const auxBlockId = `blk_aux_${cloned.id || 'doc'}`;
    const { body, ...restMeta } = cloned;

    return {
      snapshot: {
        id: cloned.id || `doc_${generateRandomId(6)}`,
        type: UniverInstanceType.UNIVER_DOC,
        name: cloned.title || '',
        rev: cloned.rev ?? 0,
        meta: JSON.stringify({
          bodyBlockId,
          auxBlockId,
          documentStyle: restMeta.documentStyle ?? {},
        }),
      },
      blocks: {
        [bodyBlockId]: {
          id: bodyBlockId,
          data: JSON.stringify(body ?? { dataStream: '\r\n', paragraphs: [{ startIndex: 0 }] }),
        },
        [auxBlockId]: {
          id: auxBlockId,
          data: JSON.stringify(restMeta),
        },
      },
    };
  }

  override async transformSnapshotJsonToDocumentDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IDocumentData> {
    if (!json || typeof json !== 'object') {
      throw new Error('Invalid snapshot JSON payload.');
    }
    if ('documentData' in json && json.documentData) {
      return Tools.deepClone(json.documentData);
    }

    const snapHeader = json.snapshot ?? {};
    const blocks = json.blocks ?? {};
    let parsedMeta: Record<string, any> = {};
    if (typeof snapHeader.meta === 'string' && snapHeader.meta) {
      parsedMeta = JSON.parse(snapHeader.meta);
    }

    const readBlock = (blockId: string | undefined): any => {
      if (!blockId || !blocks[blockId]) return undefined;
      const entry = blocks[blockId]!;
      const rawStr = typeof entry === 'string' ? entry : entry.data;
      return rawStr ? JSON.parse(rawStr) : undefined;
    };

    const decodedBody = readBlock(parsedMeta.bodyBlockId);
    const decodedAux = readBlock(parsedMeta.auxBlockId) ?? {};

    return {
      id: String(snapHeader.id || decodedAux.id || `doc_${generateRandomId(6)}`),
      rev: typeof snapHeader.rev === 'number' ? snapHeader.rev : decodedAux.rev,
      title: String(snapHeader.name || decodedAux.title || ''),
      documentStyle: decodedAux.documentStyle ?? parsedMeta.documentStyle ?? {},
      ...decodedAux,
      ...(decodedBody ? { body: decodedBody } : {}),
    } as IDocumentData;
  }

  override downloadFile(
    file: File | Blob | Uint8Array,
    filename: string,
    fileExt: string
  ): void {
    const cleanExt = (fileExt || '').replace(/^\.+/, '').trim();
    const baseName = (filename || 'download').trim();
    const fullName =
      cleanExt && !baseName.toLowerCase().endsWith(`.${cleanExt.toLowerCase()}`)
        ? `${baseName}.${cleanExt}`
        : baseName;

    const blob: Blob =
      file instanceof Uint8Array
        ? new Blob([
            file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength) as ArrayBuffer,
          ])
        : file;

    if (
      typeof document !== 'undefined' &&
      typeof URL !== 'undefined' &&
      typeof URL.createObjectURL === 'function'
    ) {
      const url = URL.createObjectURL(blob);
      try {
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = fullName;
        anchor.style.display = 'none';
        document.body?.appendChild(anchor);
        anchor.click();
        anchor.remove();
      } finally {
        setTimeout(() => {
          try {
            URL.revokeObjectURL(url);
          } catch {
            // ignore revoke errors
          }
        }, 500);
      }
    }
  }
}

FUniver.extend(FUniverDocsExtMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverDocsExtMixin {}
}
