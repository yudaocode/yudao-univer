import { CommandType, type IAccessor, type IMutation, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import type { PdfUnitModel } from '../../models/pdf-unit-model';
import type {
  IPdfAttachment,
  IPdfDocument,
  IPdfLayer,
  IPdfPage,
  IPdfPageElement,
  IPdfPageSize,
  IPdfResourceBinding,
  IPdfSecurityPermissions,
  IPdfSignatureEnvelope,
  IPdfSourceDocumentRef,
  IPdfUnitData,
  IPdfUnitMetadata,
} from '../../types/pdf-data';

function getPdfUnit(accessor: IAccessor, unitId?: string): PdfUnitModel | null {
  const instanceService = accessor.get(IUniverInstanceService);
  if (unitId) {
    return instanceService.getUnit<PdfUnitModel>(unitId, UniverInstanceType.UNIVER_PDF) ?? null;
  }
  return instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF) ?? null;
}

export interface IAddPdfElementMutationParams {
  unitId: string;
  pageId: string;
  element: IPdfPageElement;
  index?: number;
}

export const AddPdfElementMutation: IMutation<IAddPdfElementMutationParams> = {
  id: 'pdfs.mutation.add-element',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__addElement(params.pageId, params.element, params.index);
    return true;
  },
};

export interface IUpdatePdfElementsMutationParams {
  unitId: string;
  pageId: string;
  updates: Array<{ id: string; element: IPdfPageElement }>;
}

export const UpdatePdfElementsMutation: IMutation<IUpdatePdfElementsMutationParams> = {
  id: 'pdfs.mutation.update-elements',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__updateElements(params.pageId, params.updates);
    return true;
  },
};

export interface IRemovePdfElementsMutationParams {
  unitId: string;
  pageId: string;
  elementIds: string[];
}

export const RemovePdfElementsMutation: IMutation<IRemovePdfElementsMutationParams> = {
  id: 'pdfs.mutation.remove-elements',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__removeElements(params.pageId, params.elementIds);
    return true;
  },
};

export interface IReorderPdfElementOrderMutationParams {
  unitId: string;
  pageId: string;
  order: string[];
}

export const ReorderPdfElementOrderMutation: IMutation<IReorderPdfElementOrderMutationParams> = {
  id: 'pdfs.mutation.reorder-element-order',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__setElementOrder(params.pageId, params.order);
    return true;
  },
};

export interface IAddPdfPageMutationParams {
  unitId: string;
  page: IPdfPage;
  index?: number;
  elements?: Record<string, IPdfPageElement>;
  elementOrder?: string[];
}

export const AddPdfPageMutation: IMutation<IAddPdfPageMutationParams> = {
  id: 'pdfs.mutation.add-page',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__addPage(params.page, params.index, params.elements, params.elementOrder);
    return true;
  },
};

export interface IRemovePdfPageMutationParams {
  unitId: string;
  pageId: string;
}

export const RemovePdfPageMutation: IMutation<IRemovePdfPageMutationParams> = {
  id: 'pdfs.mutation.remove-page',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__removePage(params.pageId);
    return true;
  },
};

export interface IReorderPdfPagesMutationParams {
  unitId: string;
  pageOrder: string[];
}

export const ReorderPdfPagesMutation: IMutation<IReorderPdfPagesMutationParams> = {
  id: 'pdfs.mutation.reorder-pages',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__setPageOrder(params.pageOrder);
    return true;
  },
};

export interface IUpdatePdfPageMutationParams {
  unitId: string;
  pageId: string;
  page: IPdfPage;
}

export const UpdatePdfPageMutation: IMutation<IUpdatePdfPageMutationParams> = {
  id: 'pdfs.mutation.update-page',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__updatePage(params.pageId, params.page);
    return true;
  },
};

export interface IUpdatePdfUnitPropsMutationParams {
  unitId: string;
  patch: {
    name?: string;
    pageSize?: IPdfPageSize;
    sourceDocumentRef?: IPdfSourceDocumentRef | null;
    resourceBindings?: Record<string, IPdfResourceBinding>;
    metadata?: IPdfUnitMetadata;
    replaceMetadata?: boolean;
    document?: IPdfDocument;
    editState?: IPdfUnitData['editState'];
    layers?: IPdfLayer[] | null;
    attachments?: IPdfAttachment[] | null;
    securityPermissions?: IPdfSecurityPermissions | null;
    signatureEnvelope?: IPdfSignatureEnvelope | null;
    pdfACompliant?: boolean | null;
    accessibilityTagged?: boolean | null;
  };
}

export const UpdatePdfUnitPropsMutation: IMutation<IUpdatePdfUnitPropsMutationParams> = {
  id: 'pdfs.mutation.update-unit-props',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const unit = getPdfUnit(accessor, params.unitId);
    if (!unit) return false;
    unit.__updateUnitProps(params.patch);
    return true;
  },
};
