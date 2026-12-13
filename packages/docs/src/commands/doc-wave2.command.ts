import {
  CommandType,
  CustomRangeType,
  type DocumentDataModel,
  generateRandomId,
  type IAccessor,
  type ICommand,
  ICommandService,
  type IDocumentData,
  type IMutationInfo,
  IUndoRedoService,
  JSONX,
  RedoCommand,
  Tools,
  UndoCommand,
} from '@univerjs/core';
import { RichTextEditingMutation } from '@univerjs/docs';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  CitationStyle,
  DocCaptionCategory,
  DocCrossRefDisplayMode,
  DocFieldType,
  DocHorizontalDividerStyle,
  DocSectionBreakKind,
  IDocCitationSource,
  IDocColumnGroupOptions,
  IDocFieldContext,
  IDocFindReplaceOptions,
  IDocImageTransformSpec,
  IDocInsertTableOfAuthoritiesOptions,
  IDocLineNumberingConfig,
  IDocMarkAuthorityCitationOptions,
  IDocPageBorderAndGutterConfig,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocReviewerCopyInput,
  IDocSignatureSealInput,
  IDocSmartArtSpec,
  IDocTableOfAuthoritiesBlockConfig,
  IDocTabStop,
  IDocTemplateMetadata,
  IDocAuthorityCitation,
} from '../types/doc-sdt';
import { combineReviewedDocuments } from '../utils/doc-combine-revisions';
import {
  clearDocSignatureFromSnapshot,
  deleteColumnGroupFromSnapshot,
  findAndReplaceDocTextInSnapshot,
  insertColumnGroupInSnapshot,
  insertHorizontalDividerInSnapshot,
  insertPageBreakInSnapshot,
  insertSectionBreakInSnapshot,
  setDocLineNumberingInSnapshot,
  setDocPageBorderAndGutterInSnapshot,
  setDocPrintConfigInSnapshot,
  setParagraphBorderAndShadingInSnapshot,
  setParagraphPaginationInSnapshot,
  setParagraphTabStopsInSnapshot,
  signDocSnapshotWithDigest,
  toggleHeadingCollapseInSnapshot,
} from '../utils/doc-layout-and-typography';
import {
  deleteDocTableColumnInSnapshot,
  deleteDocTableRowInSnapshot,
  insertBibliographyIntoSnapshot,
  insertBuildingBlockIntoSnapshot,
  insertCaptionIntoSnapshot,
  insertCitationIntoSnapshot,
  insertCrossReferenceIntoSnapshot,
  insertDocFieldIntoSnapshot,
  insertDocTableColumnInSnapshot,
  insertDocTableRowInSnapshot,
  insertSmartArtIntoSnapshot,
  insertTableOfAuthoritiesIntoSnapshot,
  insertTableOfFiguresIntoSnapshot,
  markAuthorityCitationInSnapshot,
  mergeDocTableCellsInSnapshot,
  recalculateDocCaptionsAndCrossRefs,
  removeAuthorityCitationFromSnapshot,
  splitDocTableCellInSnapshot,
  updateAllDocFieldsInSnapshot,
  updateDocImageTransformInSnapshot,
  updateSmartArtInSnapshot,
  updateTableOfAuthoritiesInSnapshot,
} from '../utils/doc-smartart-and-fields';
import {
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import { removeInlineDrawingBlockFromBody } from '../utils/doc-v204-enhancements';
import {
  getTargetDocModel,
  resolveActiveInsertOffset,
} from './doc-sdt.command';
import {
  type ISyncDocAuxStateMutationParams,
  SyncDocAuxStateMutation,
} from './doc-v204.command';

function buildAuxParams(
  unitId: string,
  snap: Partial<IDocumentData>,
  metadata: IDocTemplateMetadata
): ISyncDocAuxStateMutationParams {
  return {
    unitId,
    tableSource: Tools.deepClone(snap.tableSource ?? {}),
    drawings: Tools.deepClone((snap.drawings as Record<string, any>) ?? {}),
    drawingsOrder: Tools.deepClone(snap.drawingsOrder ?? []),
    documentStyle: Tools.deepClone((snap.documentStyle as Record<string, any>) ?? {}),
    headers: Tools.deepClone(snap.headers ?? {}),
    footers: Tools.deepClone(snap.footers ?? {}),
    notes: Tools.deepClone((snap as any).notes ?? {}),
    noteSettings: Tools.deepClone((snap as any).noteSettings ?? {}),
    lists: Tools.deepClone(snap.lists ?? {}),
    resources: Tools.deepClone(snap.resources ?? []),
    metadata: Tools.deepClone(metadata),
  };
}

/**
 * Atomically applies `nextSnapshot` (`tableSource`, `drawings`, `documentStyle`, `metadata` + `body`)
 * and pushes a single unified Undo/Redo entry so both body mutations and auxiliary document tables/drawings/styles
 * revert and replay in lockstep.
 */
export function executeWave2SnapshotUpdateWithUndoRedo(
  accessor: IAccessor,
  docModel: DocumentDataModel,
  prevSnapshotClone: IDocumentData,
  prevMetaClone: IDocTemplateMetadata,
  nextSnapshot: IDocumentData,
  cursorOffset?: number
): boolean {
  const unitId = docModel.getUnitId();
  const sdtService = accessor.get(IDocSdtService);
  if (sdtService.getDocMode(unitId) === 'view') return false;

  const prevBody = prevSnapshotClone.body;
  const nextBody = nextSnapshot.body;
  if (!prevBody || !nextBody) return false;

  const commandService = accessor.get(ICommandService);
  const nextMeta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const prevAux = buildAuxParams(unitId, prevSnapshotClone, prevMetaClone);
  const nextAux = buildAuxParams(unitId, nextSnapshot, nextMeta);

  // Sync auxiliary fields first so skeleton recalculation sees updated tableSource/drawings/documentStyle
  commandService.syncExecuteCommand(SyncDocAuxStateMutation.id, nextAux);

  const bodyUnchanged = Tools.diffValue(prevBody, nextBody);
  const undoMutations: IMutationInfo[] = [{ id: SyncDocAuxStateMutation.id, params: prevAux }];
  const redoMutations: IMutationInfo[] = [{ id: SyncDocAuxStateMutation.id, params: nextAux }];

  if (!bodyUnchanged) {
    const hasLockedSdt = (docModel.getSnapshot().body?.customRanges ?? []).some(
      (r) =>
        r.rangeType === CustomRangeType.SDT &&
        r.properties?.lock &&
        r.properties.lock !== 'unlocked'
    );
    if (hasLockedSdt) {
      const livePrevBody = docModel.getSnapshot().body!;
      const unlockedBody = Tools.deepClone(livePrevBody);
      unlockedBody.customRanges = (unlockedBody.customRanges ?? []).map((r) =>
        r.rangeType === CustomRangeType.SDT
          ? { ...r, properties: { ...r.properties, lock: 'unlocked' } }
          : r
      );
      const unlockActions = JSONX.getInstance().replaceOp(['body'], livePrevBody, unlockedBody);
      if (unlockActions) {
        commandService.syncExecuteCommand(RichTextEditingMutation.id, {
          unitId,
          actions: unlockActions,
          noHistory: true,
          noNeedSetTextRange: true,
        });
      }
    }

    const currentBodyBeforeApply = docModel.getSnapshot().body!;
    const applyActions = JSONX.getInstance().replaceOp(['body'], currentBodyBeforeApply, nextBody);
    if (applyActions) {
      const clampedCursor =
        typeof cursorOffset === 'number'
          ? Math.min(Math.max(0, cursorOffset), Math.max(0, nextBody.dataStream.length - 2))
          : undefined;

      commandService.syncExecuteCommand(RichTextEditingMutation.id, {
        unitId,
        actions: applyActions,
        textRanges:
          clampedCursor !== undefined
            ? [{ startOffset: clampedCursor, endOffset: clampedCursor, collapsed: true }]
            : undefined,
        noNeedSetTextRange: clampedCursor === undefined,
        noHistory: true,
      });
    }

    const undoBodyActions = JSONX.getInstance().replaceOp(['body'], nextBody, prevBody);
    const redoBodyActions = JSONX.getInstance().replaceOp(['body'], prevBody, nextBody);
    if (undoBodyActions && redoBodyActions) {
      undoMutations.push({
        id: RichTextEditingMutation.id,
        params: {
          unitId,
          actions: undoBodyActions,
          trigger: UndoCommand.id,
          noHistory: true,
          noNeedSetTextRange: true,
        },
      });
      redoMutations.push({
        id: RichTextEditingMutation.id,
        params: {
          unitId,
          actions: redoBodyActions,
          trigger: RedoCommand.id,
          noHistory: true,
          noNeedSetTextRange: true,
        },
      });
    }
  }

  try {
    accessor.get(IUndoRedoService).pushUndoRedo({
      unitID: unitId,
      undoMutations,
      redoMutations,
    });
  } catch {
    // Headless environment without IUndoRedoService
  }

  return true;
}

function prepareWorkingSnapshot(
  accessor: IAccessor,
  unitId?: string
): {
  docModel: DocumentDataModel;
  unitId: string;
  prevSnap: IDocumentData;
  prevMeta: IDocTemplateMetadata;
  workingSnap: IDocumentData;
} | null {
  const docModel = getTargetDocModel(accessor, unitId);
  if (!docModel?.getSnapshot().body) return null;
  const resolvedUnitId = docModel.getUnitId();
  const sdtService = accessor.get(IDocSdtService);
  if (sdtService.getDocMode(resolvedUnitId) === 'view') return null;

  const prevSnap = Tools.deepClone(docModel.getSnapshot());
  const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(resolvedUnitId));
  const workingSnap = Tools.deepClone(prevSnap);
  writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);
  return { docModel, unitId: resolvedUnitId, prevSnap, prevMeta, workingSnap };
}

// ============================================================================
// Group 1: Paragraph Borders/Shading/Divider, Tab Stops, Collapsible Headings, Find/Replace
// ============================================================================

export interface ISetParagraphBorderAndShadingCommandParams {
  unitId?: string;
  paragraphIndex: number;
  spec: IDocParagraphBorderShadingSpec;
}

export const SetParagraphBorderAndShadingCommand: ICommand<ISetParagraphBorderAndShadingCommandParams> = {
  id: 'yudao-docs.command.set-paragraph-border-shading',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.paragraphIndex !== 'number' || !params.spec) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setParagraphBorderAndShadingInSnapshot(
      ctx.workingSnap,
      params.paragraphIndex,
      params.spec
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IInsertHorizontalDividerCommandParams {
  unitId?: string;
  style?: DocHorizontalDividerStyle;
  offset?: number;
}

export const InsertHorizontalDividerCommand: ICommand<IInsertHorizontalDividerCommandParams> = {
  id: 'yudao-docs.command.insert-horizontal-divider',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const inserted = insertHorizontalDividerInSnapshot(
      ctx.workingSnap,
      params?.style ?? 'single',
      offset
    );
    if (!inserted) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface ISetParagraphTabStopsCommandParams {
  unitId?: string;
  paragraphIndex: number;
  tabStops: IDocTabStop[];
}

export const SetParagraphTabStopsCommand: ICommand<ISetParagraphTabStopsCommandParams> = {
  id: 'yudao-docs.command.set-paragraph-tab-stops',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.paragraphIndex !== 'number' || !Array.isArray(params.tabStops)) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setParagraphTabStopsInSnapshot(
      ctx.workingSnap,
      params.paragraphIndex,
      params.tabStops
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IToggleHeadingCollapseCommandParams {
  unitId?: string;
  headingParagraphIndex: number;
}

export const ToggleHeadingCollapseCommand: ICommand<IToggleHeadingCollapseCommandParams> = {
  id: 'yudao-docs.command.toggle-heading-collapse',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.headingParagraphIndex !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const toggled = toggleHeadingCollapseInSnapshot(ctx.workingSnap, params.headingParagraphIndex);
    if (!toggled) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      toggled.snapshot
    );
  },
};

export interface IFindAndReplaceDocTextCommandParams {
  unitId?: string;
  query: string;
  replacement: string;
  options?: IDocFindReplaceOptions;
  onResult?: (count: number) => void;
}

export const FindAndReplaceDocTextCommand: ICommand<IFindAndReplaceDocTextCommandParams> = {
  id: 'yudao-docs.command.find-and-replace-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.query) {
      params?.onResult?.(0);
      return false;
    }
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) {
      params?.onResult?.(0);
      return false;
    }
    const replaced = findAndReplaceDocTextInSnapshot(
      ctx.workingSnap,
      params.query,
      params.replacement ?? '',
      params.options
    );
    params.onResult?.(replaced.count);
    if (replaced.count === 0) return true;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      replaced.snapshot
    );
  },
};

// ============================================================================
// Group 2: Breaks, Proportional Column Groups, Paragraph Pagination & Print Config
// ============================================================================

export interface IInsertDocPageBreakCommandParams {
  unitId?: string;
  offset?: number;
}

export const InsertDocPageBreakCommand: ICommand<IInsertDocPageBreakCommandParams> = {
  id: 'yudao-docs.command.insert-page-break',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const res = insertPageBreakInSnapshot(ctx.workingSnap, offset);
    if (!res) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      res.snapshot,
      res.endOffset
    );
  },
};

export interface IInsertDocSectionBreakCommandParams {
  unitId?: string;
  breakType?: DocSectionBreakKind;
  offset?: number;
  orientation?: 'portrait' | 'landscape';
}

export const InsertDocSectionBreakCommand: ICommand<IInsertDocSectionBreakCommandParams> = {
  id: 'yudao-docs.command.insert-section-break',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const res = insertSectionBreakInSnapshot(
      ctx.workingSnap,
      params?.breakType ?? 'nextPage',
      offset,
      params?.orientation
    );
    if (!res) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      res.snapshot,
      res.endOffset
    );
  },
};

export interface IInsertDocColumnGroupCommandParams {
  unitId?: string;
  columnCount: 2 | 3 | 4 | 5;
  options?: IDocColumnGroupOptions;
}

export const InsertDocColumnGroupCommand: ICommand<IInsertDocColumnGroupCommandParams> = {
  id: 'yudao-docs.command.insert-column-group',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.columnCount !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const res = insertColumnGroupInSnapshot(ctx.workingSnap, params.columnCount, params.options);
    if (!res) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      res.snapshot
    );
  },
};

export interface ISetParagraphPaginationCommandParams {
  unitId?: string;
  paragraphIndex: number;
  spec: IDocParagraphPaginationSpec;
}

export const SetParagraphPaginationCommand: ICommand<ISetParagraphPaginationCommandParams> = {
  id: 'yudao-docs.command.set-paragraph-pagination',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.paragraphIndex !== 'number' || !params.spec) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setParagraphPaginationInSnapshot(
      ctx.workingSnap,
      params.paragraphIndex,
      params.spec
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISetDocPrintConfigCommandParams {
  unitId?: string;
  config: Partial<IDocPrintConfig>;
}

export const SetDocPrintConfigCommand: ICommand<ISetDocPrintConfigCommandParams> = {
  id: 'yudao-docs.command.set-print-config',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.config) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setDocPrintConfigInSnapshot(ctx.workingSnap, params.config);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISetDocPageBorderAndGutterCommandParams {
  unitId?: string;
  config: IDocPageBorderAndGutterConfig;
}

export const SetDocPageBorderAndGutterCommand: ICommand<ISetDocPageBorderAndGutterCommandParams> = {
  id: 'yudao-docs.command.set-page-border-and-gutter',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.config) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setDocPageBorderAndGutterInSnapshot(ctx.workingSnap, params.config);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISignDocSnapshotCommandParams {
  unitId?: string;
  input: IDocSignatureSealInput;
}

export const SignDocSnapshotCommand: ICommand<ISignDocSnapshotCommandParams> = {
  id: 'yudao-docs.command.sign-doc-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.input?.signerName?.trim()) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = signDocSnapshotWithDigest(ctx.workingSnap, params.input);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IClearDocSignatureCommandParams {
  unitId?: string;
}

export const ClearDocSignatureCommand: ICommand<IClearDocSignatureCommandParams> = {
  id: 'yudao-docs.command.clear-doc-signature',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const nextSnap = clearDocSignatureFromSnapshot(ctx.workingSnap);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISetDocLineNumberingCommandParams {
  unitId?: string;
  config: Partial<IDocLineNumberingConfig> & { enabled: boolean };
}

export const SetDocLineNumberingCommand: ICommand<ISetDocLineNumberingCommandParams> = {
  id: 'yudao-docs.command.set-line-numbering',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.config || typeof params.config.enabled !== 'boolean') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setDocLineNumberingInSnapshot(ctx.workingSnap, params.config);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

// ============================================================================
// Group 3: Image Transform, SmartArt Diagrams & Programmatic Table Manipulation
// ============================================================================

export interface IUpdateDocImageTransformCommandParams {
  unitId?: string;
  drawingId: string;
  spec: IDocImageTransformSpec;
}

export const UpdateDocImageTransformCommand: ICommand<IUpdateDocImageTransformCommandParams> = {
  id: 'yudao-docs.command.update-image-transform',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.drawingId || !params.spec) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = updateDocImageTransformInSnapshot(
      ctx.workingSnap,
      params.drawingId,
      params.spec
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IInsertDocSmartArtCommandParams {
  unitId?: string;
  offset?: number;
  spec?: Partial<IDocSmartArtSpec>;
  idOut?: (id: string) => void;
}

export const InsertDocSmartArtCommand: ICommand<IInsertDocSmartArtCommandParams> = {
  id: 'yudao-docs.command.insert-smartart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const rawSpec = params?.spec ?? {};
    const layout = rawSpec.layout ?? 'process';
    const nodes =
      Array.isArray(rawSpec.nodes) && rawSpec.nodes.length > 0
        ? rawSpec.nodes
        : [
            { id: 'n1', label: '阶段一', subLabel: '需求梳理' },
            { id: 'n2', label: '阶段二', subLabel: '方案评审' },
            { id: 'n3', label: '阶段三', subLabel: '交付验收' },
          ];
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const id = rawSpec.id || `smartart_${generateRandomId(6)}`;
    const inserted = insertSmartArtIntoSnapshot(
      ctx.workingSnap,
      {
        ...rawSpec,
        id,
        layout,
        nodes,
      },
      offset
    );
    if (!inserted) return false;
    params?.idOut?.(id);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IUpdateDocSmartArtCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<IDocSmartArtSpec>;
}

export const UpdateDocSmartArtCommand: ICommand<IUpdateDocSmartArtCommandParams> = {
  id: 'yudao-docs.command.update-smartart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = updateSmartArtInSnapshot(ctx.workingSnap, params.id, params.patch);
    if (!updated) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      updated.snapshot
    );
  },
};

export interface IRemoveDocSmartArtCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocSmartArtCommand: ICommand<IRemoveDocSmartArtCommandParams> = {
  id: 'yudao-docs.command.remove-smartart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextBody = removeInlineDrawingBlockFromBody(ctx.workingSnap.body!, params.id);
    const prevMetaCheck = readDocTemplateMetadataFromSnapshot(ctx.workingSnap);
    if (!nextBody && !prevMetaCheck.smartArts?.[params.id]) return false;
    const nextSnap = Tools.deepClone(ctx.workingSnap);
    if (nextBody) {
      nextSnap.body = nextBody;
    }
    if (nextSnap.drawings) {
      delete (nextSnap.drawings as Record<string, any>)[params.id];
    }
    if (nextSnap.drawingsOrder) {
      nextSnap.drawingsOrder = nextSnap.drawingsOrder.filter((x) => x !== params.id);
    }
    const nextMeta = readDocTemplateMetadataFromSnapshot(nextSnap);
    if (nextMeta.smartArts) {
      delete nextMeta.smartArts[params.id];
    }
    writeDocTemplateMetadataToSnapshot(nextSnap, nextMeta);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IInsertDocTableRowCommandParams {
  unitId?: string;
  tableIndex: number;
  rowIndex: number;
  position?: 'above' | 'below';
}

export const InsertDocTableRowCommand: ICommand<IInsertDocTableRowCommandParams> = {
  id: 'yudao-docs.command.insert-table-row',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.rowIndex !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = insertDocTableRowInSnapshot(
      ctx.workingSnap,
      params.tableIndex,
      params.rowIndex,
      params.position ?? 'below'
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IDeleteDocTableRowCommandParams {
  unitId?: string;
  tableIndex: number;
  rowIndex: number;
}

export const DeleteDocTableRowCommand: ICommand<IDeleteDocTableRowCommandParams> = {
  id: 'yudao-docs.command.delete-table-row',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.rowIndex !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = deleteDocTableRowInSnapshot(ctx.workingSnap, params.tableIndex, params.rowIndex);
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IInsertDocTableColumnCommandParams {
  unitId?: string;
  tableIndex: number;
  colIndex: number;
  position?: 'left' | 'right';
}

export const InsertDocTableColumnCommand: ICommand<IInsertDocTableColumnCommandParams> = {
  id: 'yudao-docs.command.insert-table-column',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.colIndex !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = insertDocTableColumnInSnapshot(
      ctx.workingSnap,
      params.tableIndex,
      params.colIndex,
      params.position ?? 'right'
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IDeleteDocTableColumnCommandParams {
  unitId?: string;
  tableIndex: number;
  colIndex: number;
}

export const DeleteDocTableColumnCommand: ICommand<IDeleteDocTableColumnCommandParams> = {
  id: 'yudao-docs.command.delete-table-column',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.tableIndex !== 'number' || typeof params.colIndex !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = deleteDocTableColumnInSnapshot(ctx.workingSnap, params.tableIndex, params.colIndex);
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IMergeDocTableCellsCommandParams {
  unitId?: string;
  tableIndex: number;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export const MergeDocTableCellsCommand: ICommand<IMergeDocTableCellsCommandParams> = {
  id: 'yudao-docs.command.merge-table-cells',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (
      typeof params?.tableIndex !== 'number' ||
      typeof params.startRow !== 'number' ||
      typeof params.startCol !== 'number' ||
      typeof params.endRow !== 'number' ||
      typeof params.endCol !== 'number'
    ) {
      return false;
    }
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = mergeDocTableCellsInSnapshot(
      ctx.workingSnap,
      params.tableIndex,
      params.startRow,
      params.startCol,
      params.endRow,
      params.endCol
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISplitDocTableCellCommandParams {
  unitId?: string;
  tableIndex: number;
  row: number;
  col: number;
}

export const SplitDocTableCellCommand: ICommand<ISplitDocTableCellCommandParams> = {
  id: 'yudao-docs.command.split-table-cell',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (
      typeof params?.tableIndex !== 'number' ||
      typeof params.row !== 'number' ||
      typeof params.col !== 'number'
    ) {
      return false;
    }
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = splitDocTableCellInSnapshot(
      ctx.workingSnap,
      params.tableIndex,
      params.row,
      params.col
    );
    if (!nextSnap) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

// ============================================================================
// Group 4: Word Dynamic Fields, Captions, Cross-References, Citations & Building Blocks
// ============================================================================

export interface IInsertDocFieldCommandParams {
  unitId?: string;
  fieldType: DocFieldType;
  instructionArgs?: string;
  offset?: number;
  context?: IDocFieldContext;
  fieldIdOut?: (id: string) => void;
}

export const InsertDocFieldCommand: ICommand<IInsertDocFieldCommandParams> = {
  id: 'yudao-docs.command.insert-doc-field',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.fieldType) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertDocFieldIntoSnapshot(
      ctx.workingSnap,
      params.fieldType,
      params.instructionArgs,
      offset,
      params.context
    );
    if (!inserted) return false;
    params.fieldIdOut?.(inserted.field.id);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IUpdateAllDocFieldsCommandParams {
  unitId?: string;
  context?: IDocFieldContext;
}

export const UpdateAllDocFieldsCommand: ICommand<IUpdateAllDocFieldsCommandParams> = {
  id: 'yudao-docs.command.update-all-doc-fields',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const nextSnap = Tools.deepClone(ctx.workingSnap);
    updateAllDocFieldsInSnapshot(nextSnap, params?.context);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface IInsertDocCaptionCommandParams {
  unitId?: string;
  category: DocCaptionCategory;
  title: string;
  prefixLabel?: string;
  offset?: number;
  captionIdOut?: (id: string) => void;
}

export const InsertDocCaptionCommand: ICommand<IInsertDocCaptionCommandParams> = {
  id: 'yudao-docs.command.insert-doc-caption',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.category) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertCaptionIntoSnapshot(
      ctx.workingSnap,
      params.category,
      params.title ?? '',
      offset,
      params.prefixLabel
    );
    if (!inserted) return false;
    params.captionIdOut?.(inserted.caption.id);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IInsertDocCrossReferenceCommandParams {
  unitId?: string;
  targetBookmarkOrCaptionId: string;
  displayMode?: DocCrossRefDisplayMode;
  prefixText?: string;
  offset?: number;
  fieldIdOut?: (id: string) => void;
}

export const InsertDocCrossReferenceCommand: ICommand<IInsertDocCrossReferenceCommandParams> = {
  id: 'yudao-docs.command.insert-doc-cross-reference',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.targetBookmarkOrCaptionId?.trim()) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertCrossReferenceIntoSnapshot(
      ctx.workingSnap,
      params.targetBookmarkOrCaptionId,
      offset,
      {
        displayMode: params.displayMode ?? 'labelAndNumber',
        prefixText: params.prefixText,
      }
    );
    if (!inserted) return false;
    params.fieldIdOut?.(inserted.field.id);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IInsertDocCrossRefCommandParams {
  unitId?: string;
  targetCaptionId: string;
  displayMode?: DocCrossRefDisplayMode;
  prefixText?: string;
  offset?: number;
  crossRefIdOut?: (id: string) => void;
}

export const InsertDocCrossRefCommand: ICommand<IInsertDocCrossRefCommandParams> = {
  id: 'yudao-docs.command.insert-doc-cross-ref',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.targetCaptionId?.trim()) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertCrossReferenceIntoSnapshot(
      ctx.workingSnap,
      params.targetCaptionId,
      offset,
      {
        displayMode: params.displayMode ?? 'labelAndNumber',
        prefixText: params.prefixText,
      }
    );
    if (!inserted) return false;
    params.crossRefIdOut?.(inserted.field.id);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IBuildDocTableOfFiguresCommandParams {
  unitId?: string;
  offset?: number;
  category?: 'figure' | 'table' | 'equation' | 'all';
  title?: string;
  showPageNumbers?: boolean;
}

export const BuildDocTableOfFiguresCommand: ICommand<IBuildDocTableOfFiguresCommandParams> = {
  id: 'yudao-docs.command.build-table-of-figures',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const explicitOffset =
      params?.offset !== undefined
        ? resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset)
        : undefined;
    const inserted = insertTableOfFiguresIntoSnapshot(ctx.workingSnap, {
      offset: explicitOffset,
      category: params?.category ?? 'all',
      title: params?.title,
      showPageNumbers: params?.showPageNumbers,
    });
    if (!inserted) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IRefreshDocCaptionsAndCrossRefsCommandParams {
  unitId?: string;
}

export const RefreshDocCaptionsAndCrossRefsCommand: ICommand<IRefreshDocCaptionsAndCrossRefsCommandParams> = {
  id: 'yudao-docs.command.refresh-captions-and-cross-refs',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const nextSnap = Tools.deepClone(ctx.workingSnap);
    recalculateDocCaptionsAndCrossRefs(nextSnap);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ICombineDocRevisionsCommandParams {
  unitId?: string;
  baseDoc?: IDocumentData;
  reviewerCopies: IDocReviewerCopyInput[];
}

export const CombineDocRevisionsCommand: ICommand<ICombineDocRevisionsCommandParams> = {
  id: 'yudao-docs.command.combine-doc-revisions',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!Array.isArray(params?.reviewerCopies) || params.reviewerCopies.length === 0) {
      return false;
    }
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const baseSnapshot = params.baseDoc ?? ctx.workingSnap;
    const combined = combineReviewedDocuments(baseSnapshot, params.reviewerCopies);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      combined
    );
  },
};

export interface IInsertDocCitationCommandParams {
  unitId?: string;
  source: IDocCitationSource | IDocCitationSource[];
  offset?: number;
  style?: CitationStyle;
  page?: string | number;
}

export const InsertDocCitationCommand: ICommand<IInsertDocCitationCommandParams> = {
  id: 'yudao-docs.command.insert-doc-citation',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const firstSrc = Array.isArray(params?.source) ? params.source[0] : params?.source;
    if (!params || !firstSrc?.id || !firstSrc.title) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertCitationIntoSnapshot(ctx.workingSnap, params.source, offset, {
      style: params.style,
      page: params.page,
    });
    if (!inserted) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IInsertDocBibliographyCommandParams {
  unitId?: string;
  offset?: number;
  title?: string;
  style?: CitationStyle;
}

export const InsertDocBibliographyCommand: ICommand<IInsertDocBibliographyCommandParams> = {
  id: 'yudao-docs.command.insert-doc-bibliography',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const hasExistingBib = (ctx.workingSnap.body?.customRanges ?? []).some(
      (r) => (r.properties as any)?.yudaoBlockKind === 'bibliography'
    );
    const offset =
      params?.offset === undefined && hasExistingBib
        ? undefined
        : resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const inserted = insertBibliographyIntoSnapshot(
      ctx.workingSnap,
      offset,
      params?.title,
      params?.style
    );
    if (!inserted) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IInsertDocBuildingBlockCommandParams {
  unitId?: string;
  blockId: string;
  offset?: number;
}

export const InsertDocBuildingBlockCommand: ICommand<IInsertDocBuildingBlockCommandParams> = {
  id: 'yudao-docs.command.insert-building-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.blockId) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const sdtService = accessor.get(IDocSdtService);
    const blocks = sdtService.getBuildingBlocks(ctx.unitId);
    const target = blocks.find((b) => b.id === params.blockId || b.name === params.blockId);
    if (!target) return false;

    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertBuildingBlockIntoSnapshot(ctx.workingSnap, target, offset);
    if (!inserted) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface ISetDocColumnsCommandParams {
  unitId?: string;
  columnCount: 1 | 2 | 3 | 4 | 5;
  options?: IDocColumnGroupOptions;
}

export const SetDocColumnsCommand: ICommand<ISetDocColumnsCommandParams> = {
  id: 'yudao-docs.command.set-doc-columns',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.columnCount !== 'number') return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    if (params.columnCount <= 1) {
      const removed = deleteColumnGroupFromSnapshot(ctx.workingSnap);
      if (!removed.deleted) return true;
      return executeWave2SnapshotUpdateWithUndoRedo(
        accessor,
        ctx.docModel,
        ctx.prevSnap,
        ctx.prevMeta,
        removed.snapshot
      );
    }
    const clampedCount = Math.min(5, Math.max(2, Math.floor(params.columnCount))) as 2 | 3 | 4 | 5;
    const res = insertColumnGroupInSnapshot(ctx.workingSnap, clampedCount, params.options);
    if (!res) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      res.snapshot
    );
  },
};

export interface IMarkDocAuthorityCitationCommandParams {
  unitId?: string;
  options: IDocMarkAuthorityCitationOptions;
  onMarked?: (entry: IDocAuthorityCitation) => void;
}

export const MarkDocAuthorityCitationCommand: ICommand<IMarkDocAuthorityCitationCommandParams> = {
  id: 'yudao-docs.command.mark-authority-citation',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.options?.shortCitation?.trim()) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset =
      typeof params.options.offset === 'number'
        ? params.options.offset
        : resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, undefined);
    const marked = markAuthorityCitationInSnapshot(ctx.workingSnap, {
      ...params.options,
      offset,
    });
    if (!marked) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      marked.snapshot,
      marked.endOffset
    );
    if (ok) {
      params.onMarked?.(marked.entry);
    }
    return ok;
  },
};

export interface IRemoveDocAuthorityCitationCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocAuthorityCitationCommand: ICommand<IRemoveDocAuthorityCitationCommandParams> = {
  id: 'yudao-docs.command.remove-authority-citation',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const ctx = prepareWorkingSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const res = removeAuthorityCitationFromSnapshot(ctx.workingSnap, params.id);
    if (!res.removed) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      res.snapshot
    );
  },
};

export interface IInsertDocTableOfAuthoritiesCommandParams {
  unitId?: string;
  options?: IDocInsertTableOfAuthoritiesOptions;
  onInserted?: (config: IDocTableOfAuthoritiesBlockConfig) => void;
}

export const InsertDocTableOfAuthoritiesCommand: ICommand<IInsertDocTableOfAuthoritiesCommandParams> = {
  id: 'yudao-docs.command.insert-table-of-authorities',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const inserted = insertTableOfAuthoritiesIntoSnapshot(ctx.workingSnap, params?.options);
    if (!inserted) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
    if (ok) {
      params?.onInserted?.(inserted.toaConfig);
    }
    return ok;
  },
};

export interface IUpdateDocTableOfAuthoritiesCommandParams {
  unitId?: string;
}

export const UpdateDocTableOfAuthoritiesCommand: ICommand<IUpdateDocTableOfAuthoritiesCommandParams> = {
  id: 'yudao-docs.command.update-table-of-authorities',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareWorkingSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const updated = updateTableOfAuthoritiesInSnapshot(ctx.workingSnap);
    if (!updated) return false;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      updated.snapshot
    );
  },
};

export const ALL_DOC_WAVE2_COMMANDS: ICommand<any>[] = [
  SetParagraphBorderAndShadingCommand,
  InsertHorizontalDividerCommand,
  SetParagraphTabStopsCommand,
  ToggleHeadingCollapseCommand,
  FindAndReplaceDocTextCommand,
  InsertDocPageBreakCommand,
  InsertDocSectionBreakCommand,
  InsertDocColumnGroupCommand,
  SetDocColumnsCommand,
  SetParagraphPaginationCommand,
  SetDocPrintConfigCommand,
  SetDocPageBorderAndGutterCommand,
  SignDocSnapshotCommand,
  ClearDocSignatureCommand,
  SetDocLineNumberingCommand,
  UpdateDocImageTransformCommand,
  InsertDocSmartArtCommand,
  UpdateDocSmartArtCommand,
  RemoveDocSmartArtCommand,
  InsertDocTableRowCommand,
  DeleteDocTableRowCommand,
  InsertDocTableColumnCommand,
  DeleteDocTableColumnCommand,
  MergeDocTableCellsCommand,
  SplitDocTableCellCommand,
  InsertDocFieldCommand,
  UpdateAllDocFieldsCommand,
  InsertDocCaptionCommand,
  InsertDocCrossReferenceCommand,
  InsertDocCrossRefCommand,
  BuildDocTableOfFiguresCommand,
  RefreshDocCaptionsAndCrossRefsCommand,
  CombineDocRevisionsCommand,
  InsertDocCitationCommand,
  InsertDocBibliographyCommand,
  MarkDocAuthorityCitationCommand,
  RemoveDocAuthorityCitationCommand,
  InsertDocTableOfAuthoritiesCommand,
  UpdateDocTableOfAuthoritiesCommand,
  InsertDocBuildingBlockCommand,
];
