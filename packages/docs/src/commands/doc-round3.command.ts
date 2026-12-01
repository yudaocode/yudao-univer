import {
  CommandType,
  type IAccessor,
  type ICommand,
  type IDocumentData,
  Tools,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  IDocAddCommentSpec,
  IDocCommentReply,
  IDocCommentThread,
  IDocHyperlinkEntry,
  IDocInsertHyperlinkSpec,
  IDocInsertTitleSpec,
  IDocReplyCommentSpec,
  IDocTitleEntry,
  IDocTitleProperties,
  IDocUpdateHyperlinkSpec,
} from '../types/doc-sdt';
import {
  addDocCommentInSnapshot,
  cancelHyperlinkInSnapshot,
  deleteDocCommentFromSnapshot,
  deleteHyperlinkFromSnapshot,
  insertDocTitleInSnapshot,
  insertHyperlinkIntoSnapshot,
  replyDocCommentInSnapshot,
  resolveDocCommentInSnapshot,
  setDocTitlePropertiesInSnapshot,
  toggleDocScriptInSnapshot,
  updateHyperlinkInSnapshot,
} from '../utils/doc-round3-enhancements';
import {
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  executeBodyUpdateViaRichTextMutation,
  getTargetDocModel,
  syncSnapshotAuxFields,
} from './doc-sdt.command';

function prepareRound3MutableSnapshot(accessor: IAccessor, unitId?: string) {
  const docModel = getTargetDocModel(accessor, unitId);
  const prevBody = docModel?.getSnapshot().body;
  if (!docModel || !prevBody) return null;
  const resolvedUnitId = docModel.getUnitId();
  const sdtService = accessor.get(IDocSdtService);
  if (sdtService.getDocMode(resolvedUnitId) === 'view') return null;

  const prevSnap = Tools.deepClone(docModel.getSnapshot());
  const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(resolvedUnitId));
  writeDocTemplateMetadataToSnapshot(prevSnap, prevMeta);
  return { docModel, unitId: resolvedUnitId, sdtService, workingSnap: prevSnap };
}

function resolveSelectionOffsets(
  accessor: IAccessor,
  fallbackOffset: number
): { startOffset: number; endOffset: number } {
  try {
    const sel = accessor.get(DocSelectionManagerService);
    const active = sel.getActiveTextRange();
    if (active && typeof active.startOffset === 'number') {
      const startOffset = active.startOffset;
      const endOffset =
        typeof active.endOffset === 'number' && active.endOffset >= startOffset
          ? active.endOffset
          : startOffset;
      return { startOffset, endOffset };
    }
  } catch {
    // Headless environment without active selection
  }
  return { startOffset: fallbackOffset, endOffset: fallbackOffset };
}

function commitRound3Snapshot(
  accessor: IAccessor,
  ctx: NonNullable<ReturnType<typeof prepareRound3MutableSnapshot>>,
  nextSnap: IDocumentData,
  cursorOffset?: number
): boolean {
  if (!nextSnap.body) return false;
  syncSnapshotAuxFields(ctx.docModel, nextSnap);
  ctx.sdtService.setTemplateMetadata(ctx.unitId, readDocTemplateMetadataFromSnapshot(nextSnap));
  const prevBody = ctx.docModel.getSnapshot().body!;
  if (Tools.diffValue(prevBody, nextSnap.body)) {
    ctx.sdtService.bumpRevision(ctx.unitId);
    return true;
  }
  const ok = executeBodyUpdateViaRichTextMutation(
    accessor,
    ctx.docModel,
    nextSnap.body,
    cursorOffset,
    true
  );
  if (ok) {
    ctx.sdtService.bumpRevision(ctx.unitId);
  }
  return ok;
}

// ---- 1. Hyperlink Commands ----

export interface IInsertDocHyperlinkCommandParams {
  unitId?: string;
  spec: IDocInsertHyperlinkSpec;
  onInserted?: (entry: IDocHyperlinkEntry) => void;
}

export const InsertDocHyperlinkCommand: ICommand<IInsertDocHyperlinkCommandParams> = {
  id: 'yudao-docs.command.insert-hyperlink',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.url) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const maxOff = Math.max(0, (ctx.workingSnap.body?.dataStream.length ?? 2) - 2);
    const sel = resolveSelectionOffsets(accessor, maxOff);
    const mergedSpec: IDocInsertHyperlinkSpec = {
      ...params.spec,
      startOffset: params.spec.startOffset ?? sel.startOffset,
      endOffset: params.spec.endOffset ?? sel.endOffset,
    };

    const res = insertHyperlinkIntoSnapshot(ctx.workingSnap, mergedSpec);
    if (!res.entry) return false;
    const ok = commitRound3Snapshot(accessor, ctx, res.snapshot, res.entry.endIndex + 1);
    if (ok && params.onInserted) {
      params.onInserted(res.entry);
    }
    return ok;
  },
};

export interface IUpdateDocHyperlinkCommandParams {
  unitId?: string;
  idOrOffset?: string | number;
  patch: IDocUpdateHyperlinkSpec;
}

export const UpdateDocHyperlinkCommand: ICommand<IUpdateDocHyperlinkCommandParams> = {
  id: 'yudao-docs.command.update-hyperlink',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const target =
      params.idOrOffset !== undefined
        ? params.idOrOffset
        : resolveSelectionOffsets(accessor, 0).startOffset;
    const res = updateHyperlinkInSnapshot(ctx.workingSnap, target, params.patch);
    if (!res.updated) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

export interface ICancelDocHyperlinkCommandParams {
  unitId?: string;
  idOrOffset?: string | number;
}

export const CancelDocHyperlinkCommand: ICommand<ICancelDocHyperlinkCommandParams> = {
  id: 'yudao-docs.command.cancel-hyperlink',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareRound3MutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;

    const target =
      params?.idOrOffset !== undefined
        ? params.idOrOffset
        : resolveSelectionOffsets(accessor, 0).startOffset;
    const res = cancelHyperlinkInSnapshot(ctx.workingSnap, target);
    if (!res.canceled) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

export interface IDeleteDocHyperlinkCommandParams {
  unitId?: string;
  idOrOffset?: string | number;
}

export const DeleteDocHyperlinkCommand: ICommand<IDeleteDocHyperlinkCommandParams> = {
  id: 'yudao-docs.command.delete-hyperlink',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareRound3MutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;

    const target =
      params?.idOrOffset !== undefined
        ? params.idOrOffset
        : resolveSelectionOffsets(accessor, 0).startOffset;
    const res = deleteHyperlinkFromSnapshot(ctx.workingSnap, target);
    if (!res.deleted) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

// ---- 2. Comment Commands ----

export interface IAddDocCommentCommandParams {
  unitId?: string;
  spec: IDocAddCommentSpec;
  onAdded?: (comment: IDocCommentThread) => void;
}

export const AddDocCommentCommand: ICommand<IAddDocCommentCommandParams> = {
  id: 'yudao-docs.command.add-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.content) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const sel = resolveSelectionOffsets(accessor, 0);
    const mergedSpec: IDocAddCommentSpec = {
      ...params.spec,
      startOffset: params.spec.startOffset ?? sel.startOffset,
      endOffset: params.spec.endOffset ?? sel.endOffset,
    };
    const res = addDocCommentInSnapshot(ctx.workingSnap, mergedSpec);
    if (!res.comment) return false;
    const ok = commitRound3Snapshot(accessor, ctx, res.snapshot);
    if (ok && params.onAdded) {
      params.onAdded(res.comment);
    }
    return ok;
  },
};

export interface IReplyDocCommentCommandParams {
  unitId?: string;
  commentId: string;
  spec: IDocReplyCommentSpec;
  onReplied?: (reply: IDocCommentReply) => void;
}

export const ReplyDocCommentCommand: ICommand<IReplyDocCommentCommandParams> = {
  id: 'yudao-docs.command.reply-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId || !params.spec?.content) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const res = replyDocCommentInSnapshot(ctx.workingSnap, params.commentId, params.spec);
    if (!res.reply) return false;
    const ok = commitRound3Snapshot(accessor, ctx, res.snapshot);
    if (ok && params.onReplied) {
      params.onReplied(res.reply);
    }
    return ok;
  },
};

export interface IResolveDocCommentCommandParams {
  unitId?: string;
  commentId: string;
  resolved?: boolean;
}

export const ResolveDocCommentCommand: ICommand<IResolveDocCommentCommandParams> = {
  id: 'yudao-docs.command.resolve-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const res = resolveDocCommentInSnapshot(
      ctx.workingSnap,
      params.commentId,
      params.resolved ?? true
    );
    if (!res.updated) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

export interface IDeleteDocCommentCommandParams {
  unitId?: string;
  commentId: string;
}

export const DeleteDocCommentCommand: ICommand<IDeleteDocCommentCommandParams> = {
  id: 'yudao-docs.command.delete-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.commentId) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const res = deleteDocCommentFromSnapshot(ctx.workingSnap, params.commentId);
    if (!res.deleted) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

// ---- 3. Subscript & Superscript Commands ----

export interface IToggleDocScriptCommandParams {
  unitId?: string;
  startOffset?: number;
  endOffset?: number;
}

export const ToggleDocSuperscriptCommand: ICommand<IToggleDocScriptCommandParams> = {
  id: 'yudao-docs.command.toggle-superscript',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareRound3MutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;

    const sel = resolveSelectionOffsets(accessor, 0);
    const startOffset = params?.startOffset ?? sel.startOffset;
    const endOffset = params?.endOffset ?? sel.endOffset;
    if (endOffset <= startOffset) return false;

    const res = toggleDocScriptInSnapshot(ctx.workingSnap, startOffset, endOffset, 3);
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

export const ToggleDocSubscriptCommand: ICommand<IToggleDocScriptCommandParams> = {
  id: 'yudao-docs.command.toggle-subscript',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareRound3MutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;

    const sel = resolveSelectionOffsets(accessor, 0);
    const startOffset = params?.startOffset ?? sel.startOffset;
    const endOffset = params?.endOffset ?? sel.endOffset;
    if (endOffset <= startOffset) return false;

    const res = toggleDocScriptInSnapshot(ctx.workingSnap, startOffset, endOffset, 2);
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

// ---- 4. Structured Title Concept Commands ----

export interface IInsertDocTitleCommandParams {
  unitId?: string;
  spec: IDocInsertTitleSpec;
  onInserted?: (entry: IDocTitleEntry) => void;
}

export const InsertDocTitleCommand: ICommand<IInsertDocTitleCommandParams> = {
  id: 'yudao-docs.command.insert-title',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.text || !params.spec.titleProperties?.conceptId) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const sel = resolveSelectionOffsets(accessor, 0);
    const mergedSpec: IDocInsertTitleSpec = {
      ...params.spec,
      offset: params.spec.offset ?? sel.startOffset,
    };
    const res = insertDocTitleInSnapshot(ctx.workingSnap, mergedSpec);
    if (!res.entry) return false;
    const ok = commitRound3Snapshot(accessor, ctx, res.snapshot, res.entry.endIndex);
    if (ok && params.onInserted) {
      params.onInserted(res.entry);
    }
    return ok;
  },
};

export interface ISetDocTitlePropertiesCommandParams {
  unitId?: string;
  idOrConceptId: string;
  patch: Partial<IDocTitleProperties>;
}

export const SetDocTitlePropertiesCommand: ICommand<ISetDocTitlePropertiesCommandParams> = {
  id: 'yudao-docs.command.set-title-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.idOrConceptId || !params.patch) return false;
    const ctx = prepareRound3MutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;

    const res = setDocTitlePropertiesInSnapshot(
      ctx.workingSnap,
      params.idOrConceptId,
      params.patch
    );
    if (!res.updated) return false;
    return commitRound3Snapshot(accessor, ctx, res.snapshot);
  },
};

export const ALL_DOC_ROUND3_COMMANDS: ICommand[] = [
  InsertDocHyperlinkCommand,
  UpdateDocHyperlinkCommand,
  CancelDocHyperlinkCommand,
  DeleteDocHyperlinkCommand,
  AddDocCommentCommand,
  ReplyDocCommentCommand,
  ResolveDocCommentCommand,
  DeleteDocCommentCommand,
  ToggleDocSuperscriptCommand,
  ToggleDocSubscriptCommand,
  InsertDocTitleCommand,
  SetDocTitlePropertiesCommand,
];
