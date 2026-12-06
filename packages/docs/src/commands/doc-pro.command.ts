import {
  CommandType,
  type ICommand,
  Tools,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import { IDocSdtService } from '../services/doc-sdt.service';
import type {
  CitationStyle,
  DocInlineFormulaFormat,
  IDocFormulaExternalContext,
  IDocIndexEntry,
  IDocInlineFormula,
  IDocInsertLiveFormulaOptions,
  IDocInsertMiniSheetSpec,
  IDocInsertQuoteSpec,
  IDocMarkIndexEntrySpec,
  IDocMiniSheet,
  IDocTermIndexBlock,
  IDocTermIndexOptions,
} from '../types/doc-sdt';
import {
  insertLiveFormulaIntoSnapshot,
  insertTermIndexIntoSnapshot,
  markDocIndexEntryInSnapshot,
  refreshTermIndexInSnapshot,
  removeLiveFormulaFromSnapshot,
  updateLiveFormulaInSnapshot,
} from '../utils/doc-live-formula-and-index';
import {
  applyDocMarkdownShortcutInSnapshot,
  convertDocTableToTextInSnapshot,
  convertSelectedTextToTableInSnapshot,
  insertDocMiniSheetInSnapshot,
  recalculateDocTableFormulas,
  removeDocMiniSheetFromSnapshot,
  removeSyntaxCodeBlockFromSnapshot,
  setDocParagraphHeadingInSnapshot,
  setDocTableCellFormulaInSnapshot,
  updateDocMiniSheetInSnapshot,
  updateSyntaxCodeBlockInSnapshot,
} from '../utils/doc-pro-enhancements';
import {
  refreshCitationsAndBibliographyInSnapshot,
  setDocCitationStyleInSnapshot,
} from '../utils/doc-smartart-and-fields';
import {
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import { recalculateInlineFormulasInPlace } from '../utils/doc-v204-enhancements';
import {
  executeBodyUpdateViaRichTextMutation,
  getTargetDocModel,
  resolveActiveInsertOffset,
} from './doc-sdt.command';
import { InsertDocQuoteCommand } from './doc-v204.command';
import { executeWave2SnapshotUpdateWithUndoRedo } from './doc-wave2.command';

// ============================================================================
// 1. Blockquote Alias & Paragraph Heading Commands
// ============================================================================

export interface IInsertDocBlockquoteCommandParams {
  unitId?: string;
  offset?: number;
  spec?: IDocInsertQuoteSpec;
  text?: string;
  citation?: string;
}

export const InsertDocBlockquoteCommand: ICommand<IInsertDocBlockquoteCommandParams> = {
  id: 'yudao-docs.command.insert-blockquote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const spec: IDocInsertQuoteSpec = params?.spec ?? {
      text: params?.text ?? '引用内容',
      ...(params?.citation !== undefined ? { citation: params.citation } : {}),
    };
    return InsertDocQuoteCommand.handler(accessor, {
      unitId: params?.unitId,
      offset: params?.offset,
      spec,
    }) as boolean;
  },
};

export interface ISetDocParagraphHeadingCommandParams {
  unitId?: string;
  level: 0 | 1 | 2 | 3 | 4 | 5 | 6;
  offset?: number;
  textOverride?: string;
}

export const SetDocParagraphHeadingCommand: ICommand<ISetDocParagraphHeadingCommandParams> = {
  id: 'yudao-docs.command.set-paragraph-heading',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (params?.level === undefined) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const updated = setDocParagraphHeadingInSnapshot(
      docModel.getSnapshot(),
      params.level,
      offset,
      params.textOverride
    );
    if (!updated) return false;

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      updated.snapshot.body!,
      updated.cursorOffset,
      true
    );
  },
};

// ============================================================================
// 2. Code Block Live Update & Delete Commands
// ============================================================================

export interface IUpdateDocCodeBlockCommandParams {
  unitId?: string;
  id: string;
  code?: string;
  language?: string;
}

export const UpdateDocCodeBlockCommand: ICommand<IUpdateDocCodeBlockCommandParams> = {
  id: 'yudao-docs.command.update-code-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const updated = updateSyntaxCodeBlockInSnapshot(workingSnap, params.id, {
      code: params.code,
      language: params.language,
    });
    if (!updated) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      updated.snapshot,
      updated.entry.endIndex
    );
  },
};

export interface IRemoveDocCodeBlockCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocCodeBlockCommand: ICommand<IRemoveDocCodeBlockCommandParams> = {
  id: 'yudao-docs.command.remove-code-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const removed = removeSyntaxCodeBlockFromSnapshot(workingSnap, params.id);
    if (!removed) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      removed
    );
  },
};

// ============================================================================
// 3. Markdown Auto-Shortcuts Command
// ============================================================================

export interface IApplyDocMarkdownShortcutCommandParams {
  unitId?: string;
  offset?: number;
}

export const ApplyDocMarkdownShortcutCommand: ICommand<IApplyDocMarkdownShortcutCommandParams> = {
  id: 'yudao-docs.command.apply-markdown-shortcut',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params?.offset);
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const outcome = applyDocMarkdownShortcutInSnapshot(workingSnap, offset);
    if (!outcome) return false;

    if (outcome.snapshot.lists) {
      docModel.getSnapshot().lists = Tools.deepClone(outcome.snapshot.lists);
    }

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      outcome.snapshot,
      outcome.cursorOffset
    );
  },
};

// ============================================================================
// 4. Embedded Live Calculable Mini-Spreadsheet Commands
// ============================================================================

export interface IInsertDocMiniSheetCommandParams {
  unitId?: string;
  offset?: number;
  spec?: IDocInsertMiniSheetSpec;
}

export const InsertDocMiniSheetCommand: ICommand<IInsertDocMiniSheetCommandParams> = {
  id: 'yudao-docs.command.insert-mini-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params?.offset);
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const inserted = insertDocMiniSheetInSnapshot(workingSnap, params?.spec, offset);

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IUpdateDocMiniSheetCommandParams {
  unitId?: string;
  id: string;
  patch: Partial<Omit<IDocMiniSheet, 'id'>>;
}

export const UpdateDocMiniSheetCommand: ICommand<IUpdateDocMiniSheetCommandParams> = {
  id: 'yudao-docs.command.update-mini-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const updated = updateDocMiniSheetInSnapshot(workingSnap, params.id, params.patch);
    if (!updated) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      updated.snapshot
    );
  },
};

export interface IRemoveDocMiniSheetCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocMiniSheetCommand: ICommand<IRemoveDocMiniSheetCommandParams> = {
  id: 'yudao-docs.command.remove-mini-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const removed = removeDocMiniSheetFromSnapshot(workingSnap, params.id);
    if (!removed) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      removed
    );
  },
};

// ============================================================================
// 5. Text <-> Table Delimiter Conversion & Word Positional Table Formula Commands
// ============================================================================

export interface IConvertTextToTableCommandParams {
  unitId?: string;
  text?: string;
  delimiter?: string;
  startOffset?: number;
  endOffset?: number;
}

export const ConvertTextToTableCommand: ICommand<IConvertTextToTableCommandParams> = {
  id: 'yudao-docs.command.convert-delimited-text-to-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    let startOffset = params?.startOffset;
    let endOffset = params?.endOffset;
    if (params?.text === undefined && typeof startOffset !== 'number') {
      try {
        const sel = accessor.get(DocSelectionManagerService).getActiveTextRange();
        if (sel && typeof sel.startOffset === 'number') {
          startOffset = sel.startOffset;
          endOffset = typeof sel.endOffset === 'number' ? sel.endOffset : sel.startOffset;
        }
      } catch {
        // Headless fallback
      }
    }
    if (params?.text !== undefined && typeof startOffset !== 'number') {
      startOffset = resolveActiveInsertOffset(accessor, prevBody);
    }

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const converted = convertSelectedTextToTableInSnapshot(workingSnap, {
      text: params?.text,
      delimiter: params?.delimiter,
      startOffset,
      endOffset,
    });
    if (!converted) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      converted.snapshot,
      converted.endOffset
    );
  },
};

export interface IConvertTableToTextCommandParams {
  unitId?: string;
  tableIndexOrId?: number | string;
  delimiter?: string;
}

export const ConvertTableToTextCommand: ICommand<IConvertTableToTextCommandParams> = {
  id: 'yudao-docs.command.convert-table-to-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody?.tables?.length) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    let targetTable: number | string = params?.tableIndexOrId ?? 0;
    if (params?.tableIndexOrId === undefined) {
      try {
        const sel = accessor.get(DocSelectionManagerService).getActiveTextRange();
        if (sel && typeof sel.startOffset === 'number') {
          const hitIdx = prevBody.tables.findIndex(
            (t) => sel.startOffset! >= t.startIndex && sel.startOffset! < t.endIndex
          );
          if (hitIdx >= 0) targetTable = hitIdx;
        }
      } catch {
        // Default to table 0
      }
    }

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const converted = convertDocTableToTextInSnapshot(
      workingSnap,
      targetTable,
      params?.delimiter ?? '\t'
    );
    if (!converted) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      converted.snapshot,
      converted.insertOffset
    );
  },
};

export interface ISetDocTableCellFormulaCommandParams {
  unitId?: string;
  tableIndexOrId: number | string;
  rowIndex: number;
  colIndex: number;
  formula: string;
}

export const SetDocTableCellFormulaCommand: ICommand<ISetDocTableCellFormulaCommandParams> = {
  id: 'yudao-docs.command.set-table-cell-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (
      params?.tableIndexOrId === undefined ||
      typeof params.rowIndex !== 'number' ||
      typeof params.colIndex !== 'number'
    ) {
      return false;
    }
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const updated = setDocTableCellFormulaInSnapshot(
      workingSnap,
      params.tableIndexOrId,
      params.rowIndex,
      params.colIndex,
      params.formula ?? ''
    );
    if (!updated) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      updated
    );
  },
};

export interface IRecalculateDocTableFormulasCommandParams {
  unitId?: string;
}

export const RecalculateDocTableFormulasCommand: ICommand<IRecalculateDocTableFormulasCommandParams> = {
  id: 'yudao-docs.command.recalculate-table-formulas',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const recalculated = recalculateDocTableFormulas(workingSnap);
    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(recalculated));
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      recalculated.body!,
      undefined,
      true
    );
  },
};

// ============================================================================
// 6. Live Document Formulas, Multi-Standard Citations & Term Index Commands
// ============================================================================

export interface IInsertDocLiveFormulaCommandParams {
  unitId?: string;
  expression: string;
  options?: IDocInsertLiveFormulaOptions;
  onInserted?: (entry: IDocInlineFormula) => void;
}

export const InsertDocLiveFormulaCommand: ICommand<IInsertDocLiveFormulaCommandParams> = {
  id: 'yudao-docs.command.insert-live-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.expression?.trim()) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.options?.offset);
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const inserted = insertLiveFormulaIntoSnapshot(workingSnap, params.expression, {
      ...(params.options ?? {}),
      offset,
    });
    params.onInserted?.(inserted.entry);

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IUpdateDocLiveFormulaCommandParams {
  unitId?: string;
  id: string;
  expression?: string;
  format?: DocInlineFormulaFormat;
  decimals?: number;
  numberFormat?: string;
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>;
}

export const UpdateDocLiveFormulaCommand: ICommand<IUpdateDocLiveFormulaCommandParams> = {
  id: 'yudao-docs.command.update-live-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const updated = updateLiveFormulaInSnapshot(
      workingSnap,
      params.id,
      {
        expression: params.expression,
        format: params.format,
        decimals: params.decimals,
        numberFormat: params.numberFormat,
      },
      params.externalContext
    );
    if (!updated) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      updated.snapshot
    );
  },
};

export interface IRemoveDocLiveFormulaCommandParams {
  unitId?: string;
  id: string;
}

export const RemoveDocLiveFormulaCommand: ICommand<IRemoveDocLiveFormulaCommandParams> = {
  id: 'yudao-docs.command.remove-live-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.id) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const removed = removeLiveFormulaFromSnapshot(workingSnap, params.id);
    if (!removed) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      removed
    );
  },
};

export interface IRecalculateAllDocLiveFormulasCommandParams {
  unitId?: string;
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>;
}

export const RecalculateAllDocLiveFormulasCommand: ICommand<IRecalculateAllDocLiveFormulasCommandParams> =
  {
    id: 'yudao-docs.command.recalculate-all-live-formulas',
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      const docModel = getTargetDocModel(accessor, params?.unitId);
      if (!docModel?.getSnapshot().body) return false;
      const unitId = docModel.getUnitId();
      const sdtService = accessor.get(IDocSdtService);
      if (sdtService.getDocMode(unitId) === 'view') return false;

      const prevSnap = Tools.deepClone(docModel.getSnapshot());
      const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
      const workingSnap = Tools.deepClone(prevSnap);
      writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

      recalculateInlineFormulasInPlace(
        workingSnap,
        params?.externalContext as Record<string, unknown> | undefined
      );

      return executeWave2SnapshotUpdateWithUndoRedo(
        accessor,
        docModel,
        prevSnap,
        prevMeta,
        workingSnap
      );
    },
  };

export interface ISetDocCitationStyleCommandParams {
  unitId?: string;
  style: CitationStyle;
}

export const SetDocCitationStyleCommand: ICommand<ISetDocCitationStyleCommandParams> = {
  id: 'yudao-docs.command.set-citation-style',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.style) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const updated = setDocCitationStyleInSnapshot(workingSnap, params.style);
    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      updated
    );
  },
};

export interface IRefreshDocCitationsAndBibliographyCommandParams {
  unitId?: string;
  style?: CitationStyle;
}

export const RefreshDocCitationsAndBibliographyCommand: ICommand<IRefreshDocCitationsAndBibliographyCommandParams> =
  {
    id: 'yudao-docs.command.refresh-citations-and-bibliography',
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      const docModel = getTargetDocModel(accessor, params?.unitId);
      if (!docModel?.getSnapshot().body) return false;
      const unitId = docModel.getUnitId();
      const sdtService = accessor.get(IDocSdtService);
      if (sdtService.getDocMode(unitId) === 'view') return false;

      const prevSnap = Tools.deepClone(docModel.getSnapshot());
      const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
      const workingSnap = Tools.deepClone(prevSnap);
      writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

      const refreshed = refreshCitationsAndBibliographyInSnapshot(workingSnap, params?.style);
      return executeWave2SnapshotUpdateWithUndoRedo(
        accessor,
        docModel,
        prevSnap,
        prevMeta,
        refreshed
      );
    },
  };

export interface IMarkDocIndexEntryCommandParams {
  unitId?: string;
  spec: IDocMarkIndexEntrySpec;
  onMarked?: (entry: IDocIndexEntry) => void;
}

export const MarkDocIndexEntryCommand: ICommand<IMarkDocIndexEntryCommandParams> = {
  id: 'yudao-docs.command.mark-index-entry',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec?.term?.trim()) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset =
      params.spec.offset !== undefined
        ? params.spec.offset
        : resolveActiveInsertOffset(accessor, prevBody);
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const marked = markDocIndexEntryInSnapshot(workingSnap, {
      ...params.spec,
      offset,
    });
    if (!marked) return false;
    params.onMarked?.(marked.entry);

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      marked.snapshot,
      marked.endOffset
    );
  },
};

export interface IInsertDocTermIndexCommandParams {
  unitId?: string;
  options?: IDocTermIndexOptions;
  onInserted?: (block: IDocTermIndexBlock) => void;
}

export const InsertDocTermIndexCommand: ICommand<IInsertDocTermIndexCommandParams> = {
  id: 'yudao-docs.command.insert-term-index',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const hasExisting = (prevBody.customRanges ?? []).some(
      (r) => (r.properties as any)?.yudaoBlockKind === 'termIndex'
    );
    const offset =
      params?.options?.offset === undefined && hasExisting
        ? undefined
        : resolveActiveInsertOffset(accessor, prevBody, params?.options?.offset);
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const inserted = insertTermIndexIntoSnapshot(workingSnap, {
      ...(params?.options ?? {}),
      offset,
    });
    if (!inserted) return false;
    params?.onInserted?.(inserted.indexBlock);

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      inserted.snapshot,
      inserted.endOffset
    );
  },
};

export interface IRefreshDocTermIndexCommandParams {
  unitId?: string;
  onRefreshed?: (block: IDocTermIndexBlock) => void;
}

export const RefreshDocTermIndexCommand: ICommand<IRefreshDocTermIndexCommandParams> = {
  id: 'yudao-docs.command.refresh-term-index',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel?.getSnapshot().body) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(workingSnap, prevMeta);

    const refreshed = refreshTermIndexInSnapshot(workingSnap);
    if (!refreshed) return false;
    params?.onRefreshed?.(refreshed.indexBlock);

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      refreshed.snapshot
    );
  },
};

export const ALL_DOC_PRO_COMMANDS: ICommand<any>[] = [
  InsertDocBlockquoteCommand,
  SetDocParagraphHeadingCommand,
  UpdateDocCodeBlockCommand,
  RemoveDocCodeBlockCommand,
  ApplyDocMarkdownShortcutCommand,
  InsertDocMiniSheetCommand,
  UpdateDocMiniSheetCommand,
  RemoveDocMiniSheetCommand,
  ConvertTextToTableCommand,
  ConvertTableToTextCommand,
  SetDocTableCellFormulaCommand,
  RecalculateDocTableFormulasCommand,
  InsertDocLiveFormulaCommand,
  UpdateDocLiveFormulaCommand,
  RemoveDocLiveFormulaCommand,
  RecalculateAllDocLiveFormulasCommand,
  SetDocCitationStyleCommand,
  RefreshDocCitationsAndBibliographyCommand,
  MarkDocIndexEntryCommand,
  InsertDocTermIndexCommand,
  RefreshDocTermIndexCommand,
];
