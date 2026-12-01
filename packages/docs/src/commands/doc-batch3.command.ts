import {
  CommandType,
  type DocumentDataModel,
  type IAccessor,
  type ICommand,
  type IDocumentData,
  Tools,
} from '@univerjs/core';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  DocMacroResolver,
  DocSeparatorDashStyle,
  IDocAddGraffitiStrokeSpec,
  IDocAreaRegion,
  IDocCascadeEvaluationResult,
  IDocCascadeRule,
  IDocCornerBadge,
  IDocEmbedBlock,
  IDocGraffitiStroke,
  IDocInsertAreaSpec,
  IDocInsertEmbedBlockSpec,
  IDocInsertLabelBadgeSpec,
  IDocLabelBadge,
  IDocStyledSeparatorEntry,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
import {
  deleteDocAreaFromSnapshot,
  insertDocAreaInSnapshot,
  insertDocLabelBadgeInSnapshot,
  removeDocLabelBadgeFromSnapshot,
  setDocAreaBadgeInSnapshot,
  setDocAreaPropertiesInSnapshot,
  setDocAreaValueInSnapshot,
  setDocMainBadgeInSnapshot,
} from '../utils/doc-areas-and-badges';
import {
  addDocCascadeRuleInSnapshot,
  addDocGraffitiStrokeInSnapshot,
  applyDocMacrosInSnapshot,
  clearDocGraffitiStrokesInSnapshot,
  evaluateDocCascadeRules,
  insertDocEmbedBlockInSnapshot,
  insertStyledSeparatorInSnapshot,
  removeDocCascadeRuleFromSnapshot,
  removeDocEmbedBlockFromSnapshot,
  setDocCascadeRulesInSnapshot,
} from '../utils/doc-cascade-and-particles';
import { writeDocTemplateMetadataToSnapshot } from '../utils/doc-sdt-utils';
import { getTargetDocModel, resolveActiveInsertOffset } from './doc-sdt.command';
import { executeWave2SnapshotUpdateWithUndoRedo } from './doc-wave2.command';

function prepareBatch3Snapshot(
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
// 1. Named Document Sub-Regions (`IDocAreaRegion`) + Corner & Label Badges
// ============================================================================

export interface IInsertDocAreaCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertAreaSpec;
  onResult?: (area: IDocAreaRegion) => void;
}

export const InsertDocAreaCommand: ICommand<IInsertDocAreaCommandParams> = {
  id: 'yudao-docs.command.insert-doc-area',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.name?.trim()) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertDocAreaInSnapshot(ctx.workingSnap, params.spec, offset);
    if (!inserted) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
    if (ok) params.onResult?.(inserted.area);
    return ok;
  },
};

export interface ISetDocAreaValueCommandParams {
  unitId?: string;
  areaId: string;
  newText: string;
}

export const SetDocAreaValueCommand: ICommand<ISetDocAreaValueCommandParams> = {
  id: 'yudao-docs.command.set-doc-area-value',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.areaId || typeof params.newText !== 'string') return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocAreaValueInSnapshot(ctx.workingSnap, params.areaId, params.newText);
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

export interface ISetDocAreaPropertiesCommandParams {
  unitId?: string;
  areaId: string;
  patch: Partial<Omit<IDocAreaRegion, 'id' | 'startParagraphIndex' | 'endParagraphIndex'>>;
}

export const SetDocAreaPropertiesCommand: ICommand<ISetDocAreaPropertiesCommandParams> = {
  id: 'yudao-docs.command.set-doc-area-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.areaId || !params.patch) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocAreaPropertiesInSnapshot(ctx.workingSnap, params.areaId, params.patch);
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

export interface IDeleteDocAreaCommandParams {
  unitId?: string;
  areaId: string;
  force?: boolean;
  keepContent?: boolean;
}

export const DeleteDocAreaCommand: ICommand<IDeleteDocAreaCommandParams> = {
  id: 'yudao-docs.command.delete-doc-area',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.areaId) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = deleteDocAreaFromSnapshot(ctx.workingSnap, params.areaId, {
      force: params.force,
      keepContent: params.keepContent,
    });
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

export interface ISetDocMainBadgeCommandParams {
  unitId?: string;
  badge: IDocCornerBadge | null;
}

export const SetDocMainBadgeCommand: ICommand<ISetDocMainBadgeCommandParams> = {
  id: 'yudao-docs.command.set-doc-main-badge',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareBatch3Snapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const nextSnap = setDocMainBadgeInSnapshot(ctx.workingSnap, params?.badge ?? null);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export interface ISetDocAreaBadgeCommandParams {
  unitId?: string;
  areaId: string;
  badge: IDocCornerBadge | null;
}

export const SetDocAreaBadgeCommand: ICommand<ISetDocAreaBadgeCommandParams> = {
  id: 'yudao-docs.command.set-doc-area-badge',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.areaId) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = setDocAreaBadgeInSnapshot(ctx.workingSnap, params.areaId, params.badge ?? null);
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

export interface IInsertDocLabelBadgeCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertLabelBadgeSpec;
  onResult?: (badge: IDocLabelBadge) => void;
}

export const InsertDocLabelBadgeCommand: ICommand<IInsertDocLabelBadgeCommandParams> = {
  id: 'yudao-docs.command.insert-doc-label-badge',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.text?.trim()) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertDocLabelBadgeInSnapshot(ctx.workingSnap, params.spec, offset);
    if (!inserted) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
    if (ok) params.onResult?.(inserted.badge);
    return ok;
  },
};

export interface IRemoveDocLabelBadgeCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocLabelBadgeCommand: ICommand<IRemoveDocLabelBadgeCommandParams> = {
  id: 'yudao-docs.command.remove-doc-label-badge',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = removeDocLabelBadgeFromSnapshot(ctx.workingSnap, params.id);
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
// 2. Declarative Control Cascade Engine Commands
// ============================================================================

export interface ISetDocCascadeRulesCommandParams {
  unitId?: string;
  rules: IDocCascadeRule[];
  evaluateImmediately?: boolean;
  onResult?: (res: IDocCascadeEvaluationResult) => void;
}

export const SetDocCascadeRulesCommand: ICommand<ISetDocCascadeRulesCommandParams> = {
  id: 'yudao-docs.command.set-doc-cascade-rules',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!Array.isArray(params?.rules)) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const evaluated = setDocCascadeRulesInSnapshot(
      ctx.workingSnap,
      params.rules,
      params.evaluateImmediately !== false
    );
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      evaluated.snapshot
    );
    if (ok) params.onResult?.(evaluated);
    return ok;
  },
};

export interface IAddDocCascadeRuleCommandParams {
  unitId?: string;
  rule: IDocCascadeRule;
  evaluateImmediately?: boolean;
  onResult?: (res: IDocCascadeEvaluationResult) => void;
}

export const AddDocCascadeRuleCommand: ICommand<IAddDocCascadeRuleCommandParams> = {
  id: 'yudao-docs.command.add-doc-cascade-rule',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rule?.id || !params.rule.conditionExpr) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const evaluated = addDocCascadeRuleInSnapshot(
      ctx.workingSnap,
      params.rule,
      params.evaluateImmediately !== false
    );
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      evaluated.snapshot
    );
    if (ok) params.onResult?.(evaluated);
    return ok;
  },
};

export interface IRemoveDocCascadeRuleCommandParams {
  unitId?: string;
  ruleId: string;
}

export const RemoveDocCascadeRuleCommand: ICommand<IRemoveDocCascadeRuleCommandParams> = {
  id: 'yudao-docs.command.remove-doc-cascade-rule',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.ruleId) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const evaluated = removeDocCascadeRuleFromSnapshot(ctx.workingSnap, params.ruleId, true);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      evaluated.snapshot
    );
  },
};

export interface IEvaluateDocCascadeRulesCommandParams {
  unitId?: string;
  extraData?: Record<string, unknown>;
  onResult?: (res: IDocCascadeEvaluationResult) => void;
}

export const EvaluateDocCascadeRulesCommand: ICommand<IEvaluateDocCascadeRulesCommandParams> = {
  id: 'yudao-docs.command.evaluate-doc-cascade-rules',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareBatch3Snapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const evaluated = evaluateDocCascadeRules(ctx.workingSnap, params?.extraData);
    params?.onResult?.(evaluated);
    if (!evaluated.changed) {
      return true;
    }
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      evaluated.snapshot
    );
  },
};

// ============================================================================
// 3. Styled Separators, Embed Blocks, Macros & Freehand Graffiti Commands
// ============================================================================

export interface IInsertStyledSeparatorCommandParams {
  unitId?: string;
  dashStyle: DocSeparatorDashStyle;
  color?: string;
  widthPt?: number;
  offset?: number;
  onResult?: (sep: IDocStyledSeparatorEntry) => void;
}

export const InsertStyledSeparatorCommand: ICommand<IInsertStyledSeparatorCommandParams> = {
  id: 'yudao-docs.command.insert-styled-separator',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareBatch3Snapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params?.offset);
    const inserted = insertStyledSeparatorInSnapshot(
      ctx.workingSnap,
      params?.dashStyle ?? 'single',
      params?.color,
      params?.widthPt,
      offset
    );
    if (!inserted) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
    if (ok) params?.onResult?.(inserted.separator);
    return ok;
  },
};

export interface IInsertDocEmbedBlockCommandParams {
  unitId?: string;
  offset?: number;
  spec: IDocInsertEmbedBlockSpec;
  onResult?: (embed: IDocEmbedBlock) => void;
}

export const InsertDocEmbedBlockCommand: ICommand<IInsertDocEmbedBlockCommandParams> = {
  id: 'yudao-docs.command.insert-doc-embed-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.url?.trim()) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset = resolveActiveInsertOffset(accessor, ctx.workingSnap.body!, params.offset);
    const inserted = insertDocEmbedBlockInSnapshot(ctx.workingSnap, params.spec, offset);
    if (!inserted) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
    if (ok) params.onResult?.(inserted.embedBlock);
    return ok;
  },
};

export interface IRemoveDocEmbedBlockCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocEmbedBlockCommand: ICommand<IRemoveDocEmbedBlockCommandParams> = {
  id: 'yudao-docs.command.remove-doc-embed-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const nextSnap = removeDocEmbedBlockFromSnapshot(ctx.workingSnap, params.id);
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

export interface IApplyDocMacrosCommandParams {
  unitId?: string;
  extraMacros?: Record<string, DocMacroResolver>;
  onResult?: (count: number, resolvedValues: Record<string, string>) => void;
}

export const ApplyDocMacrosCommand: ICommand<IApplyDocMacrosCommandParams> = {
  id: 'yudao-docs.command.apply-doc-macros',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareBatch3Snapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const applied = applyDocMacrosInSnapshot(ctx.workingSnap, {
      unitId: ctx.unitId,
      extraMacros: params?.extraMacros,
    });
    params?.onResult?.(applied.replacedCount, applied.resolvedValues);
    if (applied.replacedCount === 0) return true;
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      applied.snapshot
    );
  },
};

export interface IAddDocGraffitiStrokeCommandParams {
  unitId?: string;
  spec: IDocAddGraffitiStrokeSpec;
  onResult?: (stroke: IDocGraffitiStroke) => void;
}

export const AddDocGraffitiStrokeCommand: ICommand<IAddDocGraffitiStrokeCommandParams> = {
  id: 'yudao-docs.command.add-doc-graffiti-stroke',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.points?.length) return false;
    const ctx = prepareBatch3Snapshot(accessor, params.unitId);
    if (!ctx) return false;
    const added = addDocGraffitiStrokeInSnapshot(ctx.workingSnap, params.spec);
    if (!added) return false;
    const ok = executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      added.snapshot
    );
    if (ok) params.onResult?.(added.stroke);
    return ok;
  },
};

export interface IClearDocGraffitiStrokesCommandParams {
  unitId?: string;
  pageIndex?: number;
}

export const ClearDocGraffitiStrokesCommand: ICommand<IClearDocGraffitiStrokesCommandParams> = {
  id: 'yudao-docs.command.clear-doc-graffiti-strokes',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareBatch3Snapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const nextSnap = clearDocGraffitiStrokesInSnapshot(ctx.workingSnap, params?.pageIndex);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      ctx.docModel,
      ctx.prevSnap,
      ctx.prevMeta,
      nextSnap
    );
  },
};

export const ALL_DOC_BATCH3_COMMANDS: Array<ICommand<any>> = [
  InsertDocAreaCommand,
  SetDocAreaValueCommand,
  SetDocAreaPropertiesCommand,
  DeleteDocAreaCommand,
  SetDocMainBadgeCommand,
  SetDocAreaBadgeCommand,
  InsertDocLabelBadgeCommand,
  RemoveDocLabelBadgeCommand,
  SetDocCascadeRulesCommand,
  AddDocCascadeRuleCommand,
  RemoveDocCascadeRuleCommand,
  EvaluateDocCascadeRulesCommand,
  InsertStyledSeparatorCommand,
  InsertDocEmbedBlockCommand,
  RemoveDocEmbedBlockCommand,
  ApplyDocMacrosCommand,
  AddDocGraffitiStrokeCommand,
  ClearDocGraffitiStrokesCommand,
];
