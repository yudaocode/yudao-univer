import {
  CommandType,
  generateRandomId,
  type ICommand,
  ICommandService,
  type IMutation,
  IUndoRedoService,
  Tools,
} from '@univerjs/core';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  DocEmbeddedShapeKind,
  IDocEmbeddedChart,
  IDocEmbeddedShape,
  IDocInsertBookmarkSpec,
  IDocInsertCalloutSpec,
  IDocInsertInlineFormulaSpec,
  IDocInsertLatexFormulaSpec,
  IDocInsertQuoteSpec,
  IDocLatexFormulaSpec,
  IDocRepeatingSectionSpec,
  IDocTableOfContentsSpec,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
import { renderDocChartToSvgDataUri, renderDocShapeToSvgDataUri } from '../utils/doc-charts-and-shapes';
import { layoutLatexFormulaWidget } from '../utils/doc-latex-engine';
import { insertInlineDrawingIntoSnapshot } from '../utils/doc-medical-and-blocks';
import {
  insertSdtControlIntoBody,
  readDocTemplateMetadataFromSnapshot,
  shiftTrackRevisions,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  attachDrawingMetaRangeOnBody,
  convertTextToDocTableInSnapshot,
  insertBookmarkIntoSnapshot,
  insertCalloutIntoSnapshot,
  insertInlineFormulaIntoSnapshot,
  insertQuoteIntoSnapshot,
  insertTableOfContentsIntoSnapshot,
  recalculateInlineFormulasInPlace,
  refreshTableOfContentsInSnapshot,
  removeBookmarkFromSnapshot,
  removeCalloutFromSnapshot,
  removeInlineDrawingBlockFromBody,
  removeQuoteFromSnapshot,
  setDocTableRepeatHeaderInSnapshot,
  sortDocTableByColumnInSnapshot,
  updateCalloutInSnapshot,
  updateQuoteInSnapshot,
} from '../utils/doc-v204-enhancements';
import {
  executeBodyUpdateViaRichTextMutation,
  getTargetDocModel,
  reinitializeDocHeaderFooterModels,
  resolveActiveInsertOffset,
  syncDocDrawingsToUniverServices,
  syncSnapshotAuxFields,
} from './doc-sdt.command';

export interface ISyncDocAuxStateMutationParams {
  unitId: string;
  tableSource?: Record<string, any>;
  drawings?: Record<string, any>;
  drawingsOrder?: string[];
  documentStyle?: Record<string, any>;
  headers?: Record<string, any>;
  footers?: Record<string, any>;
  notes?: Record<string, any>;
  noteSettings?: Record<string, any>;
  lists?: Record<string, any>;
  resources?: Array<{ id?: string; name: string; data: string }>;
  metadata?: IDocTemplateMetadata;
}

export const SyncDocAuxStateMutation: IMutation<ISyncDocAuxStateMutationParams> = {
  id: 'yudao-docs.mutation.sync-aux-state',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel) return false;
    const snap = docModel.getSnapshot();
    if (params.tableSource !== undefined) {
      snap.tableSource = Tools.deepClone(params.tableSource);
    }
    if (params.drawings !== undefined) {
      snap.drawings = Tools.deepClone(params.drawings);
    }
    if (params.drawingsOrder !== undefined) {
      snap.drawingsOrder = Tools.deepClone(params.drawingsOrder);
    }
    if (params.documentStyle !== undefined) {
      snap.documentStyle = Tools.deepClone(params.documentStyle);
    }
    if (params.headers !== undefined) {
      snap.headers = Tools.deepClone(params.headers);
    }
    if (params.footers !== undefined) {
      snap.footers = Tools.deepClone(params.footers);
    }
    if (params.notes !== undefined) {
      snap.notes = Tools.deepClone(params.notes);
    }
    if (params.noteSettings !== undefined) {
      snap.noteSettings = Tools.deepClone(params.noteSettings);
    }
    if (params.lists !== undefined) {
      snap.lists = Tools.deepClone(params.lists);
    }
    if (params.resources !== undefined) {
      snap.resources = Tools.deepClone(params.resources);
    }
    if (
      params.headers !== undefined ||
      params.footers !== undefined ||
      params.notes !== undefined
    ) {
      reinitializeDocHeaderFooterModels(docModel);
    }
    if (params.metadata !== undefined) {
      const nextMeta = Tools.deepClone(params.metadata);
      accessor.get(IDocSdtService).setTemplateMetadata(docModel.getUnitId(), nextMeta);
      writeDocTemplateMetadataToSnapshot(snap, nextMeta);
    }
    if (params.drawings !== undefined || params.drawingsOrder !== undefined) {
      syncDocDrawingsToUniverServices(accessor, docModel.getUnitId(), snap);
    }
    return true;
  },
};

// ============================================================================
// 1. Callout & Quote Commands
// ============================================================================

export interface IInsertDocCalloutCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertCalloutSpec;
}

export const InsertDocCalloutCommand: ICommand<IInsertDocCalloutCommandParams> = {
  id: 'yudao-docs.command.insert-callout',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const inserted = insertCalloutIntoSnapshot(workingSnap, params.spec, offset);

    const nextMeta = readDocTemplateMetadataFromSnapshot(inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IUpdateDocCalloutCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<IDocInsertCalloutSpec>;
}

export const UpdateDocCalloutCommand: ICommand<IUpdateDocCalloutCommandParams> = {
  id: 'yudao-docs.command.update-callout',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const outcome = updateCalloutInSnapshot(workingSnap, params.id, params.patch);
    if (!outcome) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(outcome.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      outcome.snapshot.body!,
      undefined,
      true
    );
  },
};

export interface IRemoveDocCalloutCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocCalloutCommand: ICommand<IRemoveDocCalloutCommandParams> = {
  id: 'yudao-docs.command.remove-callout',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const removed = removeCalloutFromSnapshot(workingSnap, params.id);
    if (!removed) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(removed));
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, removed.body!, undefined, true);
  },
};

export interface IInsertDocQuoteCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertQuoteSpec;
}

export const InsertDocQuoteCommand: ICommand<IInsertDocQuoteCommandParams> = {
  id: 'yudao-docs.command.insert-quote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const inserted = insertQuoteIntoSnapshot(workingSnap, params.spec, offset);

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(inserted.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IUpdateDocQuoteCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<IDocInsertQuoteSpec>;
}

export const UpdateDocQuoteCommand: ICommand<IUpdateDocQuoteCommandParams> = {
  id: 'yudao-docs.command.update-quote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const outcome = updateQuoteInSnapshot(workingSnap, params.id, params.patch);
    if (!outcome) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(outcome.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      outcome.snapshot.body!,
      undefined,
      true
    );
  },
};

export interface IRemoveDocQuoteCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocQuoteCommand: ICommand<IRemoveDocQuoteCommandParams> = {
  id: 'yudao-docs.command.remove-quote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const removed = removeQuoteFromSnapshot(workingSnap, params.id);
    if (!removed) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(removed));
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, removed.body!, undefined, true);
  },
};

// ============================================================================
// 2. General-Purpose LaTeX Mathematical Formula Commands
// ============================================================================

export interface IInsertDocLatexFormulaCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertLatexFormulaSpec;
}

export const InsertDocLatexFormulaCommand: ICommand<IInsertDocLatexFormulaCommandParams> = {
  id: 'yudao-docs.command.insert-latex-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.latex?.trim()) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const id = params.spec.id || `latex_${generateRandomId(6)}`;
    const rendered = layoutLatexFormulaWidget(params.spec.latex, {
      displayMode: params.spec.displayMode,
      fontSize: params.spec.fontSize,
      color: params.spec.color,
    });

    const fullSpec: IDocLatexFormulaSpec = {
      id,
      latex: params.spec.latex,
      ...(params.spec.displayMode !== undefined ? { displayMode: params.spec.displayMode } : {}),
      ...(params.spec.fontSize !== undefined ? { fontSize: params.spec.fontSize } : {}),
      ...(params.spec.color !== undefined ? { color: params.spec.color } : {}),
      widthPt: rendered.widthPt,
      heightPt: rendered.heightPt,
    };

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const inserted = insertInlineDrawingIntoSnapshot(docModel.getSnapshot(), {
      offset,
      blockId: id,
      dataUri: rendered.dataUri,
      widthPt: rendered.widthPt,
      heightPt: rendered.heightPt,
      title: rendered.plainSummary,
    });

    attachDrawingMetaRangeOnBody(
      inserted.snapshot.body!,
      id,
      inserted.insertOffset,
      'latexFormula',
      fullSpec
    );

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    if (prevMeta.revisions?.length) {
      prevMeta.revisions = shiftTrackRevisions(prevMeta.revisions, inserted.insertOffset, 0, 1);
    }
    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      latexFormulas: {
        ...(prevMeta.latexFormulas ?? {}),
        [id]: fullSpec,
      },
    };
    writeDocTemplateMetadataToSnapshot(inserted.snapshot, nextMeta);
    syncSnapshotAuxFields(docModel, inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IUpdateDocLatexFormulaCommandParams {
  unitId?: string;
  id: string;
  latex?: string;
  patch?: Partial<IDocLatexFormulaSpec>;
}

export const UpdateDocLatexFormulaCommand: ICommand<IUpdateDocLatexFormulaCommandParams> = {
  id: 'yudao-docs.command.update-latex-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const existing = prevMeta.latexFormulas?.[params.id];
    const blk = (prevBody.customBlocks ?? []).find((b) => b.blockId === params.id);
    if (!existing && !blk) return false;

    const nextLatex = params.latex ?? params.patch?.latex ?? existing?.latex ?? '';
    if (!nextLatex.trim()) return false;

    const merged: IDocLatexFormulaSpec = {
      ...(existing ?? { id: params.id, latex: nextLatex }),
      ...(params.patch ?? {}),
      id: params.id,
      latex: nextLatex,
    };

    const rendered = layoutLatexFormulaWidget(merged.latex, {
      displayMode: merged.displayMode,
      fontSize: merged.fontSize,
      color: merged.color,
    });
    merged.widthPt = rendered.widthPt;
    merged.heightPt = rendered.heightPt;

    const liveSnap = docModel.getSnapshot();
    const drw = (liveSnap.drawings as Record<string, any> | undefined)?.[params.id];
    if (drw) {
      drw.source = rendered.dataUri;
      drw.title = rendered.plainSummary;
      drw.transform = { ...(drw.transform ?? {}), width: rendered.widthPt, height: rendered.heightPt };
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        size: { width: rendered.widthPt, height: rendered.heightPt },
      };
    }

    const nextBody = Tools.deepClone(prevBody);
    if (blk) {
      attachDrawingMetaRangeOnBody(nextBody, params.id, blk.startIndex, 'latexFormula', merged);
    }

    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      latexFormulas: {
        ...(prevMeta.latexFormulas ?? {}),
        [params.id]: merged,
      },
    };
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

export interface IRemoveDocLatexFormulaCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocLatexFormulaCommand: ICommand<IRemoveDocLatexFormulaCommandParams> = {
  id: 'yudao-docs.command.remove-latex-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const nextBody = removeInlineDrawingBlockFromBody(prevBody, params.id);
    if (!nextBody) return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMap = { ...(prevMeta.latexFormulas ?? {}) };
    delete nextMap[params.id];
    sdtService.setTemplateMetadata(unitId, {
      ...prevMeta,
      latexFormulas: nextMap,
    });

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

// ============================================================================
// 3. Inline Document Data Formulas + Embedded Charts + Embedded Shapes
// ============================================================================

export interface IInsertDocInlineFormulaCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertInlineFormulaSpec;
  extraVars?: Record<string, unknown>;
}

export const InsertDocInlineFormulaCommand: ICommand<IInsertDocInlineFormulaCommandParams> = {
  id: 'yudao-docs.command.insert-inline-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.formula?.trim()) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const inserted = insertInlineFormulaIntoSnapshot(workingSnap, params.spec, offset, params.extraVars);

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(inserted.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IRecalculateDocInlineFormulasCommandParams {
  unitId?: string;
  extraVars?: Record<string, unknown>;
}

export const RecalculateDocInlineFormulasCommand: ICommand<IRecalculateDocInlineFormulasCommandParams> = {
  id: 'yudao-docs.command.recalculate-inline-formulas',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    recalculateInlineFormulasInPlace(workingSnap, params?.extraVars);
    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(workingSnap));

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      workingSnap.body!,
      undefined,
      true
    );
  },
};

export interface IInsertDocChartCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocEmbeddedChart;
}

export const InsertDocChartCommand: ICommand<IInsertDocChartCommandParams> = {
  id: 'yudao-docs.command.insert-doc-chart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const id = params.spec.id || `chart_${generateRandomId(6)}`;
    const fullSpec: IDocEmbeddedChart & { id: string } = {
      ...Tools.deepClone(params.spec),
      id,
    };
    const rendered = renderDocChartToSvgDataUri(fullSpec);
    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);

    const inserted = insertInlineDrawingIntoSnapshot(docModel.getSnapshot(), {
      offset,
      blockId: id,
      dataUri: rendered.dataUri,
      widthPt: rendered.widthPt,
      heightPt: rendered.heightPt,
      title: fullSpec.title || id,
    });
    attachDrawingMetaRangeOnBody(
      inserted.snapshot.body!,
      id,
      inserted.insertOffset,
      'docChart',
      fullSpec
    );

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      docCharts: {
        ...(prevMeta.docCharts ?? {}),
        [id]: fullSpec,
      },
    };
    writeDocTemplateMetadataToSnapshot(inserted.snapshot, nextMeta);
    syncSnapshotAuxFields(docModel, inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IUpdateDocChartCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<IDocEmbeddedChart>;
}

export const UpdateDocChartCommand: ICommand<IUpdateDocChartCommandParams> = {
  id: 'yudao-docs.command.update-doc-chart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const existing = prevMeta.docCharts?.[params.id];
    const blk = (prevBody.customBlocks ?? []).find((b) => b.blockId === params.id);
    if (!existing && !blk) return false;

    const merged: IDocEmbeddedChart & { id: string } = {
      ...(existing ?? {
        id: params.id,
        title: '图表',
        chartType: 'bar',
        categories: [],
        series: [],
      }),
      ...Tools.deepClone(params.patch),
      id: params.id,
    };
    const rendered = renderDocChartToSvgDataUri(merged);

    const drw = (docModel.getSnapshot().drawings as Record<string, any> | undefined)?.[params.id];
    if (drw) {
      drw.source = rendered.dataUri;
      drw.title = merged.title || params.id;
      drw.transform = { ...(drw.transform ?? {}), width: rendered.widthPt, height: rendered.heightPt };
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        size: { width: rendered.widthPt, height: rendered.heightPt },
      };
    }

    const nextBody = Tools.deepClone(prevBody);
    if (blk) {
      attachDrawingMetaRangeOnBody(nextBody, params.id, blk.startIndex, 'docChart', merged);
    }

    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      docCharts: {
        ...(prevMeta.docCharts ?? {}),
        [params.id]: merged,
      },
    };
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

export interface IRemoveDocChartCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocChartCommand: ICommand<IRemoveDocChartCommandParams> = {
  id: 'yudao-docs.command.remove-doc-chart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const nextBody = removeInlineDrawingBlockFromBody(prevBody, params.id);
    if (!nextBody) return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMap = { ...(prevMeta.docCharts ?? {}) };
    delete nextMap[params.id];
    sdtService.setTemplateMetadata(unitId, {
      ...prevMeta,
      docCharts: nextMap,
    });

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

export interface IInsertDocShapeCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocEmbeddedShape;
}

export const InsertDocShapeCommand: ICommand<IInsertDocShapeCommandParams> = {
  id: 'yudao-docs.command.insert-doc-shape',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const id = params.spec.id || `shape_${generateRandomId(6)}`;
    const resolvedKind: DocEmbeddedShapeKind =
      params.spec.shapeType ?? params.spec.kind ?? params.spec.shape ?? 'roundRect';
    const fullSpec: IDocEmbeddedShape & { id: string } = {
      ...Tools.deepClone(params.spec),
      id,
      shapeType: resolvedKind,
      kind: resolvedKind,
      shape: resolvedKind,
    };

    const rendered = renderDocShapeToSvgDataUri(fullSpec);
    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const inserted = insertInlineDrawingIntoSnapshot(docModel.getSnapshot(), {
      offset,
      blockId: id,
      dataUri: rendered.dataUri,
      widthPt: rendered.widthPt,
      heightPt: rendered.heightPt,
      title: fullSpec.text || resolvedKind,
    });
    attachDrawingMetaRangeOnBody(
      inserted.snapshot.body!,
      id,
      inserted.insertOffset,
      'docShape',
      fullSpec
    );

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      docShapes: {
        ...(prevMeta.docShapes ?? {}),
        [id]: fullSpec,
      },
    };
    writeDocTemplateMetadataToSnapshot(inserted.snapshot, nextMeta);
    syncSnapshotAuxFields(docModel, inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IUpdateDocShapeCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<IDocEmbeddedShape>;
}

export const UpdateDocShapeCommand: ICommand<IUpdateDocShapeCommandParams> = {
  id: 'yudao-docs.command.update-doc-shape',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const existing = prevMeta.docShapes?.[params.id];
    const blk = (prevBody.customBlocks ?? []).find((b) => b.blockId === params.id);
    if (!existing && !blk) return false;

    const resolvedKind: DocEmbeddedShapeKind =
      params.patch.shapeType ??
      params.patch.kind ??
      params.patch.shape ??
      existing?.shapeType ??
      existing?.kind ??
      existing?.shape ??
      'roundRect';

    const merged: IDocEmbeddedShape & { id: string } = {
      ...(existing ?? { id: params.id }),
      ...Tools.deepClone(params.patch),
      id: params.id,
      shapeType: resolvedKind,
      kind: resolvedKind,
      shape: resolvedKind,
    };
    const rendered = renderDocShapeToSvgDataUri(merged);

    const drw = (docModel.getSnapshot().drawings as Record<string, any> | undefined)?.[params.id];
    if (drw) {
      drw.source = rendered.dataUri;
      drw.title = merged.text || resolvedKind;
      drw.transform = { ...(drw.transform ?? {}), width: rendered.widthPt, height: rendered.heightPt };
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        size: { width: rendered.widthPt, height: rendered.heightPt },
      };
    }

    const nextBody = Tools.deepClone(prevBody);
    if (blk) {
      attachDrawingMetaRangeOnBody(nextBody, params.id, blk.startIndex, 'docShape', merged);
    }

    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      docShapes: {
        ...(prevMeta.docShapes ?? {}),
        [params.id]: merged,
      },
    };
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

export interface IRemoveDocShapeCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocShapeCommand: ICommand<IRemoveDocShapeCommandParams> = {
  id: 'yudao-docs.command.remove-doc-shape',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const nextBody = removeInlineDrawingBlockFromBody(prevBody, params.id);
    if (!nextBody) return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMap = { ...(prevMeta.docShapes ?? {}) };
    delete nextMap[params.id];
    sdtService.setTemplateMetadata(unitId, {
      ...prevMeta,
      docShapes: nextMap,
    });

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
  },
};

// ============================================================================
// 4. Enhanced Document Tables Commands (Sort, Repeat Header, Text->Table)
// ============================================================================

export interface ISortDocTableCommandParams {
  unitId?: string;
  tableIndex: number;
  columnIndex: number;
  direction?: 'asc' | 'desc';
  headerRowCount?: number;
}

export const SortDocTableCommand: ICommand<ISortDocTableCommandParams> = {
  id: 'yudao-docs.command.sort-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.columnIndex !== 'number') {
      return false;
    }
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    if (accessor.get(IDocSdtService).getDocMode(unitId) === 'view') return false;

    const sorted = sortDocTableByColumnInSnapshot(
      docModel.getSnapshot(),
      params.tableIndex,
      params.columnIndex,
      params.direction ?? 'asc',
      params.headerRowCount ?? 1
    );
    if (!sorted?.body) return false;

    syncSnapshotAuxFields(docModel, sorted);
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, sorted.body, undefined, true);
  },
};

export interface ISetDocTableRepeatHeaderCommandParams {
  unitId?: string;
  tableIndex: number;
  headerRowCount: number;
}

export const SetDocTableRepeatHeaderCommand: ICommand<ISetDocTableRepeatHeaderCommandParams> = {
  id: 'yudao-docs.command.set-table-repeat-header',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.headerRowCount !== 'number') {
      return false;
    }
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    writeDocTemplateMetadataToSnapshot(prevSnap, prevMeta);

    const updated = setDocTableRepeatHeaderInSnapshot(
      prevSnap,
      params.tableIndex,
      params.headerRowCount
    );
    if (!updated) return false;

    const nextMeta = readDocTemplateMetadataFromSnapshot(updated);
    const commandService = accessor.get(ICommandService);
    commandService.syncExecuteCommand(SyncDocAuxStateMutation.id, {
      unitId,
      tableSource: updated.tableSource,
      metadata: nextMeta,
    });

    try {
      accessor.get(IUndoRedoService).pushUndoRedo({
        unitID: unitId,
        undoMutations: [
          {
            id: SyncDocAuxStateMutation.id,
            params: {
              unitId,
              tableSource: prevSnap.tableSource,
              metadata: prevMeta,
            },
          },
        ],
        redoMutations: [
          {
            id: SyncDocAuxStateMutation.id,
            params: {
              unitId,
              tableSource: updated.tableSource,
              metadata: nextMeta,
            },
          },
        ],
      });
    } catch {
      // Optional if undo/redo service unavailable
    }

    return true;
  },
};

export interface IConvertTextToDocTableCommandParams {
  unitId?: string;
  text: string;
  delimiter?: string;
  offset?: number;
}

export const ConvertTextToDocTableCommand: ICommand<IConvertTextToDocTableCommandParams> = {
  id: 'yudao-docs.command.convert-text-to-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.text !== 'string') return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    if (accessor.get(IDocSdtService).getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const converted = convertTextToDocTableInSnapshot(
      docModel.getSnapshot(),
      params.text,
      params.delimiter,
      offset
    );
    if (!converted) return false;

    syncSnapshotAuxFields(docModel, converted.snapshot);
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      converted.snapshot.body!,
      converted.endOffset,
      true
    );
  },
};

// ============================================================================
// 5. Repeating Section SDT, Bookmarks & In-Document Table of Contents Commands
// ============================================================================

export interface IInsertDocRepeatingSectionCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocRepeatingSectionSpec;
}

export const InsertDocRepeatingSectionCommand: ICommand<IInsertDocRepeatingSectionCommandParams> = {
  id: 'yudao-docs.command.insert-repeating-section',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.alias || !params.spec.bindingPath) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const id = params.spec.id || `rep_${generateRandomId(6)}`;
    const tag = params.spec.tag || params.spec.bindingPath;
    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);

    const inserted = insertSdtControlIntoBody(
      prevBody,
      offset,
      {
        id,
        kind: 'repeatingSection',
        alias: params.spec.alias,
        tag,
        bindingPath: params.spec.bindingPath,
        templateText: params.spec.templateText,
        lock: 'sdtLocked',
      },
      params.spec.templateText
    );

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      repeatingSections: {
        ...(prevMeta.repeatingSections ?? {}),
        [id]: {
          ...Tools.deepClone(params.spec),
          id,
          tag,
        },
      },
    };
    sdtService.setTemplateMetadata(unitId, nextMeta);

    const ok = executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.body,
      inserted.endOffset,
      true
    );
    if (ok) {
      sdtService.setActiveControlId(inserted.controlId);
    }
    return ok;
  },
};

export interface IInsertDocBookmarkCommandParams {
  unitId?: string;
  spec: IDocInsertBookmarkSpec;
}

export const InsertDocBookmarkCommand: ICommand<IInsertDocBookmarkCommandParams> = {
  id: 'yudao-docs.command.insert-bookmark',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.name?.trim()) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const inserted = insertBookmarkIntoSnapshot(workingSnap, params.spec);
    if (!inserted) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(inserted.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      undefined,
      true
    );
  },
};

export interface IRemoveDocBookmarkCommandParams {
  unitId?: string;
  nameOrId: string;
}

export const RemoveDocBookmarkCommand: ICommand<IRemoveDocBookmarkCommandParams> = {
  id: 'yudao-docs.command.remove-bookmark',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.nameOrId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const removed = removeBookmarkFromSnapshot(workingSnap, params.nameOrId);
    if (!removed) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(removed));
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, removed.body!, undefined, true);
  },
};

export interface IInsertDocTableOfContentsCommandParams {
  unitId?: string;
  offset?: number;
  spec?: IDocTableOfContentsSpec;
}

export const InsertDocTableOfContentsCommand: ICommand<IInsertDocTableOfContentsCommandParams> = {
  id: 'yudao-docs.command.insert-toc',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const inserted = insertTableOfContentsIntoSnapshot(workingSnap, params?.spec, params?.offset);

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(inserted.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IRefreshDocTableOfContentsCommandParams {
  unitId?: string;
  spec?: IDocTableOfContentsSpec;
}

export const RefreshDocTableOfContentsCommand: ICommand<IRefreshDocTableOfContentsCommandParams> = {
  id: 'yudao-docs.command.refresh-toc',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const workingSnap = Tools.deepClone(docModel.getSnapshot());
    writeDocTemplateMetadataToSnapshot(workingSnap, sdtService.getTemplateMetadata(unitId));
    const refreshed = refreshTableOfContentsInSnapshot(workingSnap, params?.spec);
    if (!refreshed) return false;

    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(refreshed.snapshot));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      refreshed.snapshot.body!,
      undefined,
      true
    );
  },
};
