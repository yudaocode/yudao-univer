import {
  type DocumentDataModel,
  type ICreateUnitOptions,
  type IDocumentData,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  buildStructuredDocData,
  type IDocAiCopilotAdapter,
  IDocAiCopilotService,
  type IDocAiRiskFinding,
  type IDocIoAdapter,
  IDocIoService,
  IDocSdtService,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
} from '@yudao/univer-docs';
import { FEnterpriseDoc } from './f-doc-ext';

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
}

FUniver.extend(FUniverDocsExtMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverDocsExtMixin {}
}
