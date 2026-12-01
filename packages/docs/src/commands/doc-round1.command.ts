import {
  CommandType,
  CustomRangeType,
  type IAccessor,
  type ICommand,
  type IDocumentData,
  Tools,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  DocListGlyphType,
  DocNoteType,
  DocPageOrientation,
  DocTableAutoFitMode,
  DocTableBorderPreset,
  DocTextDirection,
  IDocCleanUpFormattingOptions,
  IDocCleanUpFormattingResult,
  IDocColumnGroupConfig,
  IDocCopyPastePolicy,
  IDocListInsertSpec,
  IDocNoteEntry,
  IDocNoteSettings,
  IDocTableCellProperties,
  IDocVisualComparisonOptions,
  IDocVisualComparisonResult,
} from '../types/doc-sdt';
import {
  autoFitDocTableInSnapshot,
  buildVisualComparisonSnapshot,
  cleanUpDocFormattingInSnapshot,
  setDocCopyPastePolicyInSnapshot,
  setDocTableBorderPresetInSnapshot,
  setDocTableCellPropertiesInSnapshot,
  setDocTextDirectionInSnapshot,
} from '../utils/doc-bidi-and-editing';
import {
  deleteColumnGroupFromSnapshot,
  setSectionOrientationInSnapshot,
  updateColumnGroupInSnapshot,
} from '../utils/doc-layout-and-typography';
import {
  deleteDocNoteFromSnapshot,
  insertDocListInSnapshot,
  insertDocNoteIntoSnapshot,
  setDocListGlyphTypeInSnapshot,
  setDocListLevelInSnapshot,
  setDocNoteSettingsInSnapshot,
  toggleDocListCheckboxInSnapshot,
  updateDocNoteInSnapshot,
} from '../utils/doc-notes-and-lists';
import {
  buildSdtPropertiesFromSpec,
  computeSdtVisualStyle,
  listDocSdtControls,
  matchSdtHighlightRule,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  resolveRangeAnchorTypography,
  validateDocForm,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  setDocCustomPropertiesInSnapshot,
  updateAllDocFieldsInSnapshot,
} from '../utils/doc-smartart-and-fields';
import { removeTableOfContentsFromSnapshot } from '../utils/doc-v204-enhancements';
import {
  executeBodyUpdateViaRichTextMutation,
  getTargetDocModel,
  syncSnapshotAuxFields,
} from './doc-sdt.command';

function prepareMutableSnapshot(accessor: IAccessor, unitId?: string) {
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

function resolveCursorOffset(accessor: IAccessor, fallbackOffset: number): number {
  try {
    const sel = accessor.get(DocSelectionManagerService);
    const active = sel.getActiveTextRange();
    if (active && typeof active.startOffset === 'number') {
      return active.startOffset;
    }
  } catch {
    // Headless environment without active selection
  }
  return fallbackOffset;
}

function commitUpdatedSnapshot(
  accessor: IAccessor,
  ctx: NonNullable<ReturnType<typeof prepareMutableSnapshot>>,
  nextSnap: IDocumentData,
  cursorOffset?: number
): boolean {
  if (!nextSnap.body) return false;
  syncSnapshotAuxFields(ctx.docModel, nextSnap);
  ctx.sdtService.setTemplateMetadata(ctx.unitId, readDocTemplateMetadataFromSnapshot(nextSnap));
  const prevBody = ctx.docModel.getSnapshot().body!;
  if (Tools.diffValue(prevBody, nextSnap.body)) {
    ctx.sdtService.bumpRevision();
    return true;
  }
  return executeBodyUpdateViaRichTextMutation(
    accessor,
    ctx.docModel,
    nextSnap.body,
    cursorOffset,
    true
  );
}

// ============================================================================
// 1. Advanced SDT Highlight Invalid & Tab Jump Commands
// ============================================================================

export interface IHighlightInvalidDocSdtCommandParams {
  unitId?: string;
  clear?: boolean;
}

export const HighlightInvalidDocSdtCommand: ICommand<IHighlightInvalidDocSdtCommandParams> = {
  id: 'yudao-docs.command.highlight-invalid-sdt',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareMutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const validation = params?.clear
      ? { valid: true, issues: [] }
      : validateDocForm(ctx.workingSnap);
    const invalidIds = new Set(validation.issues.map((e) => e.controlId));
    const nextBody = Tools.deepClone(ctx.workingSnap.body!);

    for (const rng of nextBody.customRanges ?? []) {
      if (rng.rangeType !== CustomRangeType.SDT) continue;
      const resolved = parseSdtRangeToResolved(nextBody, rng);
      if (!resolved || resolved.kind === 'group') continue;
      const isInvalid = invalidIds.has(resolved.id);
      const anchorTypo = resolveRangeAnchorTypography(nextBody, rng);
      const rawText = nextBody.dataStream
        .slice(rng.startIndex, rng.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      const matchedRule = !resolved.showingPlaceholder
        ? matchSdtHighlightRule(resolved.highlightRules, `${rawText} ${resolved.value}`)
        : undefined;
      const nextStyle = computeSdtVisualStyle(
        resolved.kind,
        resolved.lock,
        resolved.showingPlaceholder,
        Boolean(resolved.bindingPath),
        matchedRule,
        resolved.visualChrome,
        anchorTypo,
        {
          underlineBlank: resolved.underlineBlank,
          minWidthPt: resolved.minWidthPt,
          invalidHighlight: isInvalid,
        }
      );
      rng.properties = buildSdtPropertiesFromSpec(
        { ...resolved, anchorTextStyle: anchorTypo, invalidHighlight: isInvalid },
        resolved.showingPlaceholder,
        resolved.showingPlaceholder ? '' : resolved.value
      );
      if (!rawText.includes('\b') && resolved.kind !== 'richText') {
        const st = rng.startIndex;
        const ed = rng.endIndex + 1;
        const trimmedRuns: NonNullable<typeof nextBody.textRuns> = [];
        for (const tr of nextBody.textRuns ?? []) {
          if (tr.ed <= st || tr.st >= ed) {
            trimmedRuns.push(tr);
          } else {
            if (tr.st < st) trimmedRuns.push({ ...tr, ed: st });
            if (tr.ed > ed) trimmedRuns.push({ ...tr, st: ed });
          }
        }
        trimmedRuns.push({ st, ed, ts: nextStyle });
        trimmedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
        nextBody.textRuns = trimmedRuns;
      }
    }

    ctx.workingSnap.body = nextBody;
    return commitUpdatedSnapshot(accessor, ctx, ctx.workingSnap);
  },
};

export interface IJumpDocSdtControlCommandParams {
  unitId?: string;
  direction?: 'next' | 'prev';
  controlId?: string;
}

export const JumpDocSdtControlCommand: ICommand<IJumpDocSdtControlCommandParams> = {
  id: 'yudao-docs.command.jump-sdt-control',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    const controls = listDocSdtControls(docModel.getSnapshot()).filter(
      (c) => !c.segmentId && c.kind !== 'group'
    );
    if (controls.length === 0) return false;

    let target = params?.controlId ? controls.find((c) => c.id === params.controlId) : undefined;
    if (!target) {
      const dir = params?.direction ?? 'next';
      const activeId = sdtService.getActiveControlId();
      const curIdx = activeId ? controls.findIndex((c) => c.id === activeId) : -1;
      if (curIdx >= 0) {
        const nextIdx =
          dir === 'prev'
            ? (curIdx - 1 + controls.length) % controls.length
            : (curIdx + 1) % controls.length;
        target = controls[nextIdx];
      } else {
        const curOffset = resolveCursorOffset(accessor, 0);
        if (dir === 'prev') {
          target =
            [...controls].reverse().find((c) => c.startIndex < curOffset) ??
            controls[controls.length - 1];
        } else {
          target = controls.find((c) => c.startIndex > curOffset) ?? controls[0];
        }
      }
    }

    if (!target) return false;
    sdtService.setActiveControlId(target.id);
    try {
      const sel = accessor.get(DocSelectionManagerService);
      sel.replaceDocRanges(
        [
          {
            startOffset: target.startIndex,
            endOffset: target.startIndex,
            collapsed: true,
          },
        ],
        {
          unitId: docModel.getUnitId(),
          subUnitId: docModel.getUnitId(),
        }
      );
    } catch {
      // Headless environment without canvas selection manager
    }
    return true;
  },
};

// ============================================================================
// 2. Footnotes & Endnotes Commands
// ============================================================================

export interface IInsertDocNoteCommandParams {
  unitId?: string;
  text: string;
  offset?: number;
  id?: string;
  onResult?: (note: IDocNoteEntry) => void;
}

export const InsertDocFootnoteCommand: ICommand<IInsertDocNoteCommandParams> = {
  id: 'yudao-docs.command.insert-footnote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.text?.trim()) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset =
      typeof params.offset === 'number'
        ? params.offset
        : resolveCursorOffset(accessor, Math.max(0, ctx.workingSnap.body!.dataStream.length - 2));
    const inserted = insertDocNoteIntoSnapshot(ctx.workingSnap, {
      noteType: 'footnote',
      text: params.text,
      offset,
      id: params.id,
    });
    params.onResult?.(inserted.note);
    const nextCursor = (inserted.note.endIndex ?? inserted.note.startIndex) + 1;
    return commitUpdatedSnapshot(accessor, ctx, inserted.snapshot, nextCursor);
  },
};

export const InsertDocEndnoteCommand: ICommand<IInsertDocNoteCommandParams> = {
  id: 'yudao-docs.command.insert-endnote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.text?.trim()) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const offset =
      typeof params.offset === 'number'
        ? params.offset
        : resolveCursorOffset(accessor, Math.max(0, ctx.workingSnap.body!.dataStream.length - 2));
    const inserted = insertDocNoteIntoSnapshot(ctx.workingSnap, {
      noteType: 'endnote',
      text: params.text,
      offset,
      id: params.id,
    });
    params.onResult?.(inserted.note);
    const nextCursor = (inserted.note.endIndex ?? inserted.note.startIndex) + 1;
    return commitUpdatedSnapshot(accessor, ctx, inserted.snapshot, nextCursor);
  },
};

export interface IUpdateDocNoteCommandParams {
  unitId?: string;
  noteId: string;
  text: string;
}

export const UpdateDocNoteCommand: ICommand<IUpdateDocNoteCommandParams> = {
  id: 'yudao-docs.command.update-note',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.noteId || typeof params.text !== 'string') return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = updateDocNoteInSnapshot(ctx.workingSnap, params.noteId, params.text);
    if (!updated.updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated.snapshot);
  },
};

export interface IDeleteDocNoteCommandParams {
  unitId?: string;
  noteId: string;
}

export const DeleteDocNoteCommand: ICommand<IDeleteDocNoteCommandParams> = {
  id: 'yudao-docs.command.delete-note',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.noteId) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const deleted = deleteDocNoteFromSnapshot(ctx.workingSnap, params.noteId);
    if (!deleted.deleted) return false;
    return commitUpdatedSnapshot(accessor, ctx, deleted.snapshot);
  },
};

export interface ISetDocNoteSettingsCommandParams {
  unitId?: string;
  noteType: DocNoteType;
  settings: Partial<IDocNoteSettings>;
}

export const SetDocNoteSettingsCommand: ICommand<ISetDocNoteSettingsCommandParams> = {
  id: 'yudao-docs.command.set-note-settings',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.noteType || !params.settings) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocNoteSettingsInSnapshot(
      ctx.workingSnap,
      params.noteType,
      params.settings
    );
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

// ============================================================================
// 3. Multi-Level Lists, TOC Remove, Column Update/Delete & Custom Properties
// ============================================================================

export interface IInsertDocListCommandParams extends IDocListInsertSpec {
  unitId?: string;
  offset?: number;
  items?: Array<{ text: string; level?: number; checked?: boolean; glyphType?: DocListGlyphType }>;
  onResult?: (res: { listId: string; affectedParagraphIds: string[] }) => void;
}

export const InsertDocListCommand: ICommand<IInsertDocListCommandParams> = {
  id: 'yudao-docs.command.insert-list',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareMutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;

    if (params?.items?.length) {
      let curSnap = ctx.workingSnap;
      let sharedListId = params.listId;
      const allIds: string[] = [];
      let curOffset =
        typeof params.offset === 'number'
          ? params.offset
          : typeof params.startOffset === 'number'
            ? params.startOffset
            : resolveCursorOffset(accessor, Math.max(0, curSnap.body!.dataStream.length - 2));
      for (const item of params.items) {
        const res = insertDocListInSnapshot(curSnap, {
          listId: sharedListId,
          glyphType: item.glyphType ?? params.glyphType ?? 'bullet',
          nestingLevel: item.level ?? params.nestingLevel ?? 0,
          checked: item.checked ?? params.checked,
          text: item.text,
          startOffset: curOffset,
        });
        curSnap = res.snapshot;
        if (!sharedListId) sharedListId = res.listId;
        allIds.push(...res.affectedParagraphIds);
        curOffset = Math.max(0, curSnap.body!.dataStream.length - 2);
      }
      params.onResult?.({ listId: sharedListId || '', affectedParagraphIds: allIds });
      return commitUpdatedSnapshot(accessor, ctx, curSnap, curOffset);
    }

    const startOffset =
      typeof params?.startOffset === 'number'
        ? params.startOffset
        : typeof params?.offset === 'number'
          ? params.offset
          : resolveCursorOffset(accessor, Math.max(0, ctx.workingSnap.body!.dataStream.length - 2));
    const inserted = insertDocListInSnapshot(ctx.workingSnap, {
      ...(params ?? {}),
      startOffset,
    });
    params?.onResult?.({
      listId: inserted.listId,
      affectedParagraphIds: inserted.affectedParagraphIds,
    });
    return commitUpdatedSnapshot(accessor, ctx, inserted.snapshot);
  },
};

export interface ISetDocListGlyphTypeCommandParams {
  unitId?: string;
  listIdOrParagraphId: string;
  glyphType: DocListGlyphType;
  level?: number;
}

export const SetDocListGlyphTypeCommand: ICommand<ISetDocListGlyphTypeCommandParams> = {
  id: 'yudao-docs.command.set-list-glyph-type',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.listIdOrParagraphId || !params.glyphType) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocListGlyphTypeInSnapshot(
      ctx.workingSnap,
      params.listIdOrParagraphId,
      params.glyphType,
      params.level
    );
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface ISetDocListLevelCommandParams {
  unitId?: string;
  paragraphIdOrOffset?: string | number;
  nestingLevel: number;
}

export const SetDocListLevelCommand: ICommand<ISetDocListLevelCommandParams> = {
  id: 'yudao-docs.command.set-list-level',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || typeof params.nestingLevel !== 'number') return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const target =
      params.paragraphIdOrOffset !== undefined
        ? params.paragraphIdOrOffset
        : resolveCursorOffset(accessor, 0);
    const updated = setDocListLevelInSnapshot(ctx.workingSnap, target, params.nestingLevel);
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface IToggleDocListCheckboxCommandParams {
  unitId?: string;
  paragraphId: string;
  checked?: boolean;
}

export const ToggleDocListCheckboxCommand: ICommand<IToggleDocListCheckboxCommandParams> = {
  id: 'yudao-docs.command.toggle-list-checkbox',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.paragraphId) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = toggleDocListCheckboxInSnapshot(
      ctx.workingSnap,
      params.paragraphId,
      params.checked
    );
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface IRemoveDocTableOfContentsCommandParams {
  unitId?: string;
}

export const RemoveDocTableOfContentsCommand: ICommand<IRemoveDocTableOfContentsCommandParams> = {
  id: 'yudao-docs.command.remove-toc',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareMutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const res = removeTableOfContentsFromSnapshot(ctx.workingSnap);
    if (!res.removed) return false;
    return commitUpdatedSnapshot(accessor, ctx, res.snapshot);
  },
};

export interface IUpdateDocColumnGroupCommandParams {
  unitId?: string;
  patch: Partial<IDocColumnGroupConfig>;
}

export const UpdateDocColumnGroupCommand: ICommand<IUpdateDocColumnGroupCommandParams> = {
  id: 'yudao-docs.command.update-column-group',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = updateColumnGroupInSnapshot(ctx.workingSnap, params.patch);
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated.snapshot);
  },
};

export interface IDeleteDocColumnGroupCommandParams {
  unitId?: string;
}

export const DeleteDocColumnGroupCommand: ICommand<IDeleteDocColumnGroupCommandParams> = {
  id: 'yudao-docs.command.delete-column-group',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareMutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const res = deleteColumnGroupFromSnapshot(ctx.workingSnap);
    if (!res.deleted) return false;
    return commitUpdatedSnapshot(accessor, ctx, res.snapshot);
  },
};

export interface ISetDocCustomPropertiesCommandParams {
  unitId?: string;
  customProperties?: Record<string, string | number | boolean>;
  company?: string;
  title?: string;
}

export const SetDocCustomPropertiesCommand: ICommand<ISetDocCustomPropertiesCommandParams> = {
  id: 'yudao-docs.command.set-custom-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    if (typeof params.title === 'string') {
      ctx.workingSnap.title = params.title;
      ctx.docModel.getSnapshot().title = params.title;
    }
    const nextSnap = setDocCustomPropertiesInSnapshot(
      ctx.workingSnap,
      params.customProperties ?? {},
      params.company
    );
    updateAllDocFieldsInSnapshot(nextSnap);
    return commitUpdatedSnapshot(accessor, ctx, nextSnap);
  },
};

export interface ISetDocSectionOrientationCommandParams {
  unitId?: string;
  orientation: DocPageOrientation;
  sectionKeyOrOffset?: string | number;
}

export const SetDocSectionOrientationCommand: ICommand<ISetDocSectionOrientationCommandParams> = {
  id: 'yudao-docs.command.set-section-orientation',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.orientation) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setSectionOrientationInSnapshot(
      ctx.workingSnap,
      params.orientation,
      params.sectionKeyOrOffset
    );
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

// ============================================================================
// 4. Bidi/RTL, Copy/Paste Policy, Table Presets/Slash/AutoFit, WordTool & Visual Diff
// ============================================================================

export interface ISetDocTextDirectionCommandParams {
  unitId?: string;
  direction: DocTextDirection;
  paragraphIds?: string[];
  startOffset?: number;
  endOffset?: number;
  tableIndex?: number;
  tableId?: string;
}

export const SetDocTextDirectionCommand: ICommand<ISetDocTextDirectionCommandParams> = {
  id: 'yudao-docs.command.set-text-direction',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.direction) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    let startOffset = params.startOffset;
    let endOffset = params.endOffset;
    if (
      startOffset === undefined &&
      !params.paragraphIds?.length &&
      params.tableIndex === undefined &&
      !params.tableId
    ) {
      try {
        const sel = accessor.get(DocSelectionManagerService);
        const active = sel.getActiveTextRange();
        if (active && typeof active.startOffset === 'number') {
          startOffset = active.startOffset;
          endOffset = typeof active.endOffset === 'number' ? active.endOffset : active.startOffset;
        }
      } catch {
        // Headless fallback applies to document paragraphs
      }
    }
    const updated = setDocTextDirectionInSnapshot(ctx.workingSnap, params.direction, {
      paragraphIds: params.paragraphIds,
      startOffset,
      endOffset,
      tableIndex: params.tableIndex,
      tableId: params.tableId,
    });
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface ISetDocCopyPastePolicyCommandParams {
  unitId?: string;
  policy: Partial<IDocCopyPastePolicy>;
}

export const SetDocCopyPastePolicyCommand: ICommand<ISetDocCopyPastePolicyCommandParams> = {
  id: 'yudao-docs.command.set-copy-paste-policy',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.policy) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocCopyPastePolicyInSnapshot(ctx.workingSnap, params.policy);
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface ISetDocTableBorderPresetCommandParams {
  unitId?: string;
  tableIndexOrId: number | string;
  preset: DocTableBorderPreset;
  color?: string;
  widthPt?: number;
}

export const SetDocTableBorderPresetCommand: ICommand<ISetDocTableBorderPresetCommandParams> = {
  id: 'yudao-docs.command.set-table-border-preset',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (params?.tableIndexOrId === undefined || !params.preset) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocTableBorderPresetInSnapshot(
      ctx.workingSnap,
      params.tableIndexOrId,
      params.preset,
      params.color,
      params.widthPt
    );
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface ISetDocTableCellPropertiesCommandParams {
  unitId?: string;
  tableIndexOrId: number | string;
  rowIndex: number;
  colIndex: number;
  properties: IDocTableCellProperties;
}

export const SetDocTableCellPropertiesCommand: ICommand<ISetDocTableCellPropertiesCommandParams> = {
  id: 'yudao-docs.command.set-table-cell-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (
      params?.tableIndexOrId === undefined ||
      typeof params.rowIndex !== 'number' ||
      typeof params.colIndex !== 'number' ||
      !params.properties
    ) {
      return false;
    }
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = setDocTableCellPropertiesInSnapshot(
      ctx.workingSnap,
      params.tableIndexOrId,
      params.rowIndex,
      params.colIndex,
      params.properties
    );
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface IAutoFitDocTableCommandParams {
  unitId?: string;
  tableIndexOrId: number | string;
  mode?: DocTableAutoFitMode;
}

export const AutoFitDocTableCommand: ICommand<IAutoFitDocTableCommandParams> = {
  id: 'yudao-docs.command.autofit-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (params?.tableIndexOrId === undefined) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const updated = autoFitDocTableInSnapshot(
      ctx.workingSnap,
      params.tableIndexOrId,
      params.mode ?? 'window'
    );
    if (!updated) return false;
    return commitUpdatedSnapshot(accessor, ctx, updated);
  },
};

export interface ICleanUpDocFormattingCommandParams {
  unitId?: string;
  options?: IDocCleanUpFormattingOptions;
  onResult?: (res: IDocCleanUpFormattingResult) => void;
}

export const CleanUpDocFormattingCommand: ICommand<ICleanUpDocFormattingCommandParams> = {
  id: 'yudao-docs.command.clean-up-formatting',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = prepareMutableSnapshot(accessor, params?.unitId);
    if (!ctx) return false;
    const res = cleanUpDocFormattingInSnapshot(ctx.workingSnap, params?.options);
    params?.onResult?.(res.result);
    return commitUpdatedSnapshot(accessor, ctx, res.snapshot);
  },
};

export interface ICompareDocSnapshotsToTrackCommandParams {
  unitId?: string;
  baseSnapshot: IDocumentData;
  revisedSnapshot?: IDocumentData;
  options?: IDocVisualComparisonOptions;
  onResult?: (res: IDocVisualComparisonResult) => void;
}

export const CompareDocSnapshotsToTrackCommand: ICommand<ICompareDocSnapshotsToTrackCommandParams> = {
  id: 'yudao-docs.command.compare-snapshots-track',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.baseSnapshot) return false;
    const ctx = prepareMutableSnapshot(accessor, params.unitId);
    if (!ctx) return false;
    const revised = params.revisedSnapshot ?? ctx.workingSnap;
    const diffRes = buildVisualComparisonSnapshot(
      params.baseSnapshot,
      revised,
      params.options
    );
    params.onResult?.(diffRes);
    return commitUpdatedSnapshot(accessor, ctx, diffRes.snapshot, 0);
  },
};

export const ALL_DOC_ROUND1_COMMANDS: ICommand[] = [
  HighlightInvalidDocSdtCommand,
  JumpDocSdtControlCommand,
  InsertDocFootnoteCommand,
  InsertDocEndnoteCommand,
  UpdateDocNoteCommand,
  DeleteDocNoteCommand,
  SetDocNoteSettingsCommand,
  InsertDocListCommand,
  SetDocListGlyphTypeCommand,
  SetDocListLevelCommand,
  ToggleDocListCheckboxCommand,
  RemoveDocTableOfContentsCommand,
  UpdateDocColumnGroupCommand,
  DeleteDocColumnGroupCommand,
  SetDocCustomPropertiesCommand,
  SetDocSectionOrientationCommand,
  SetDocTextDirectionCommand,
  SetDocCopyPastePolicyCommand,
  SetDocTableBorderPresetCommand,
  SetDocTableCellPropertiesCommand,
  AutoFitDocTableCommand,
  CleanUpDocFormattingCommand,
  CompareDocSnapshotsToTrackCommand,
];
