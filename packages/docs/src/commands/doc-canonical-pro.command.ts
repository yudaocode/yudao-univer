import {
  CommandType,
  CustomRangeType,
  DataStreamTreeTokenType,
  type DocumentDataModel,
  DocumentFlavor,
  type IAccessor,
  type ICommand,
  ICommandService,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type ISdtCustomRange,
  type ISdtListItem,
  type ISdtRangeProperties,
  IUndoRedoService,
  type SdtLock,
  type TableAlignmentType,
  Tools,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import type {
  DocSdtControlKind,
  DocSdtLockPolicy,
  IDocSdtControlSpec,
  InsertableSdtKind,
} from '../types/doc-sdt';
import {
  findSdtAtOffset,
  insertSdtControlIntoBody,
  isSdtContentLocked,
  isSdtWrapperLocked,
  resolveSegmentBodyInSnapshot,
  spliceDocumentBodySpan,
  writeSegmentBodyInSnapshot,
} from '../utils/doc-sdt-utils';
import {
  clampSafeInsertOffset,
  insertTableOfContentsIntoSnapshot,
  refreshTableOfContentsInSnapshot,
  removeTableOfContentsFromSnapshot,
  spliceMultiParagraphBodySpan,
} from '../utils/doc-v204-enhancements';
import {
  DeleteDocSdtCommand,
  getTargetDocModel,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
} from './doc-sdt.command';
import { IDocSdtService } from '../services/doc-sdt.service';
import { executeWave2SnapshotUpdateWithUndoRedo } from './doc-wave2.command';

function commitCanonicalSnapshotUpdate(
  accessor: IAccessor,
  docModel: DocumentDataModel,
  nextSnapshot: IDocumentData,
  cursorOffset?: number
): boolean {
  const prevSnap = Tools.deepClone(docModel.getSnapshot());
  const prevMeta = Tools.deepClone(
    accessor.get(IDocSdtService).getTemplateMetadata(docModel.getUnitId())
  );
  return executeWave2SnapshotUpdateWithUndoRedo(
    accessor,
    docModel,
    prevSnap,
    prevMeta,
    nextSnapshot,
    cursorOffset
  );
}

// ============================================================================
// 1. Canonical SDT Commands (`@univerjs-pro/docs-sdt` & `@univerjs-pro/docs-sdt-ui`)
// ============================================================================

export interface IInsertSdtCommandParams {
  unitId?: string;
  kind: InsertableSdtKind | DocSdtControlKind;
  offset?: number;
  startOffset?: number;
  endOffset?: number;
  segmentId?: string;
  id?: string;
  alias?: string;
  tag?: string;
  placeholder?: string;
  lock?: SdtLock;
  initialValue?: string | boolean;
  onCreated?: (id: string) => void;
  listItems?: ISdtListItem[];
  repeatingSection?: {
    sectionTitle?: string;
    doNotAllowInsertDelete?: boolean;
  };
  docPart?: {
    gallery?: string;
    category?: string;
    unique?: boolean;
  };
}

export interface IUpdateSdtValueCommandParams {
  unitId?: string;
  rangeId?: string;
  controlId?: string;
  value: string | boolean;
  segmentId?: string;
  force?: boolean;
}

export interface IUpdateSdtPropertiesCommandParams {
  unitId?: string;
  rangeId?: string;
  controlId?: string;
  properties?: Partial<ISdtRangeProperties & IDocSdtControlSpec>;
  patch?: Partial<IDocSdtControlSpec>;
  segmentId?: string;
}

export interface IRemoveSdtCommandParams {
  unitId?: string;
  rangeId?: string;
  controlId?: string;
  keepContent?: boolean;
  keepText?: boolean;
  segmentId?: string;
  force?: boolean;
}

export interface IDuplicateRepeatingSdtItemCommandParams {
  unitId?: string;
  rangeId?: string;
  controlId?: string;
  itemIndex?: number;
  itemRangeId?: string;
  segmentId?: string;
}

export interface IDeleteRepeatingSdtItemCommandParams {
  unitId?: string;
  rangeId?: string;
  controlId?: string;
  itemIndex?: number;
  itemRangeId?: string;
  segmentId?: string;
}

const DEFAULT_SDT_ALIAS_BY_KIND: Partial<Record<DocSdtControlKind, string>> = {
  text: '纯文本',
  richText: '富文本',
  checkbox: '复选框',
  date: '日期',
  dropDownList: '下拉列表',
  comboBox: '组合框',
  picture: '图片',
  group: '分组',
  repeatingSection: '重复节',
  docPartObj: '文档部件',
};

export const InsertSdtCommand: ICommand<IInsertSdtCommandParams> = {
  id: 'docs-sdt.command.insert-sdt',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    if (!params?.kind) return false;
    // Repeating-section items are created through their parent section rather than inserted independently.
    if (params.kind === 'repeatingSectionItem') return false;

    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;
    const unitId = docModel.getUnitId();

    const snap = Tools.deepClone(docModel.getSnapshot());
    const segId = params.segmentId || undefined;
    const targetBody = resolveSegmentBodyInSnapshot(snap, segId);
    if (!targetBody) return false;

    let selStart = params.startOffset ?? params.offset;
    let selEnd = params.endOffset ?? selStart;
    if (selStart === undefined) {
      try {
        const selService = accessor.get(DocSelectionManagerService);
        const active =
          selService.getActiveTextRange() ??
          selService.getTextRanges({ unitId, subUnitId: segId || unitId })?.[0];
        if (active && typeof active.startOffset === 'number') {
          selStart = active.startOffset;
          selEnd = typeof active.endOffset === 'number' ? active.endOffset : active.startOffset;
        }
      } catch {
        // Headless fallback
      }
    }

    const kind = params.kind as DocSdtControlKind;
    const alias = params.alias || DEFAULT_SDT_ALIAS_BY_KIND[kind] || kind;
    const tag = params.tag || `${kind}_${Math.random().toString(36).slice(2, 6)}`;
    const lock: DocSdtLockPolicy =
      params.lock ?? (kind === 'group' ? 'contentLocked' : 'unlocked');

    let workingBody = Tools.deepClone(targetBody);
    let insertAt = clampSafeInsertOffset(workingBody, selStart);
    let initialVal: string | boolean | undefined = params.initialValue;

    if (
      typeof selStart === 'number' &&
      typeof selEnd === 'number' &&
      selEnd > selStart &&
      initialVal === undefined
    ) {
      const wrappedSlice = workingBody.dataStream
        .slice(selStart, selEnd)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      if (wrappedSlice.length > 0 && kind !== 'checkbox') {
        workingBody = spliceDocumentBodySpan(workingBody, selStart, selEnd - 1, '');
        insertAt = clampSafeInsertOffset(workingBody, selStart);
        initialVal = wrappedSlice;
      }
    }

    if (kind === 'docPartObj' && initialVal === undefined) {
      const gallery = params.docPart?.gallery || 'Quick Parts';
      initialVal = params.placeholder || `[文档部件: ${gallery}]`;
    } else if (kind === 'repeatingSection' && initialVal === undefined) {
      initialVal = params.placeholder || '重复节第 1 项';
    }

    const sdtId = params.id || `sdt_${Math.random().toString(36).slice(2, 8)}`;
    const inserted = insertSdtControlIntoBody(
      workingBody,
      insertAt,
      {
        id: sdtId,
        kind,
        alias,
        tag,
        lock,
        placeholder: params.placeholder,
        listItems: params.listItems,
        repeatingSection: params.repeatingSection,
        doNotAllowInsertDelete: params.repeatingSection?.doNotAllowInsertDelete,
        docPart:
          kind === 'docPartObj'
            ? params.docPart ?? { gallery: 'Quick Parts', category: 'General', unique: false }
            : params.docPart,
      },
      initialVal
    );
    workingBody = inserted.body;

    // When inserting a `repeatingSection`, wrap its initial content inside a child `repeatingSectionItem` SDT range
    if (kind === 'repeatingSection') {
      const parentRange = (workingBody.customRanges ?? []).find(
        (r) => r.rangeType === CustomRangeType.SDT && r.startIndex === insertAt
      );
      if (parentRange) {
        workingBody.customRanges = workingBody.customRanges ?? [];
        workingBody.customRanges.push({
          rangeId: `${parentRange.rangeId}_item_0`,
          rangeType: CustomRangeType.SDT,
          startIndex: parentRange.startIndex,
          endIndex: parentRange.endIndex,
          properties: {
            kind: 'repeatingSectionItem',
            yudaoKind: 'repeatingSectionItem',
            placement: 'inline',
            parentSdtId: parentRange.rangeId,
            lock: 'unlocked',
          },
        });
        workingBody.customRanges.sort(
          (a, b) =>
            a.startIndex - b.startIndex || b.endIndex - b.startIndex - (a.endIndex - a.startIndex)
        );
      }
    }

    writeSegmentBodyInSnapshot(snap, workingBody, segId);
    const ok = commitCanonicalSnapshotUpdate(accessor, docModel, snap, inserted.endOffset);
    if (ok) {
      params.onCreated?.(sdtId);
    }
    return ok;
  },
};

export const UpdateSdtValueCommand: ICommand<IUpdateSdtValueCommandParams> = {
  id: 'docs-sdt.command.update-sdt-value',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetId = params?.rangeId || params?.controlId;
    if (!targetId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const segBody = resolveSegmentBodyInSnapshot(docModel.getSnapshot(), params.segmentId);
    const hitRange = (segBody?.customRanges ?? []).find(
      (r) =>
        r.rangeType === CustomRangeType.SDT &&
        (r.rangeId === targetId || r.properties?.tag === targetId)
    );
    if (!hitRange) return false;
    if (!params.force && isSdtContentLocked(hitRange)) {
      return false;
    }

    return accessor.get(ICommandService).syncExecuteCommand(UpdateDocSdtValueCommand.id, {
      unitId: docModel.getUnitId(),
      controlId: hitRange.rangeId,
      value: params.value,
      force: Boolean(params.force),
      segmentId: params.segmentId,
    });
  },
};

export const UpdateSdtPropertiesCommand: ICommand<IUpdateSdtPropertiesCommandParams> = {
  id: 'docs-sdt.command.update-sdt-properties',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetId = params?.rangeId || params?.controlId;
    const rawPatch = params?.properties ?? params?.patch;
    if (!targetId || !rawPatch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const patch: Partial<IDocSdtControlSpec> = {
      ...(rawPatch as Partial<IDocSdtControlSpec>),
      ...(rawPatch.repeatingSection !== undefined
        ? {
            repeatingSection: Tools.deepClone(rawPatch.repeatingSection),
            ...(rawPatch.repeatingSection.doNotAllowInsertDelete !== undefined
              ? { doNotAllowInsertDelete: rawPatch.repeatingSection.doNotAllowInsertDelete }
              : {}),
          }
        : {}),
      ...(rawPatch.docPart !== undefined ? { docPart: Tools.deepClone(rawPatch.docPart) } : {}),
    };

    return accessor.get(ICommandService).syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
      unitId: docModel.getUnitId(),
      controlId: targetId,
      patch,
      segmentId: params.segmentId,
    });
  },
};

export const RemoveSdtCommand: ICommand<IRemoveSdtCommandParams> = {
  id: 'docs-sdt.command.remove-sdt',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetId = params?.rangeId || params?.controlId;
    if (!targetId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const segBody = resolveSegmentBodyInSnapshot(docModel.getSnapshot(), params.segmentId);
    const hitRange = (segBody?.customRanges ?? []).find(
      (r) =>
        r.rangeType === CustomRangeType.SDT &&
        (r.rangeId === targetId || r.properties?.tag === targetId)
    );
    if (!hitRange) return false;
    if (!params.force && isSdtWrapperLocked(hitRange)) {
      return false;
    }

    const keepText = params.keepContent ?? params.keepText ?? true;
    return accessor.get(ICommandService).syncExecuteCommand(DeleteDocSdtCommand.id, {
      unitId: docModel.getUnitId(),
      controlId: hitRange.rangeId,
      keepText,
      force: true,
      segmentId: params.segmentId,
    });
  },
};

function resolveRepeatingSectionItems(
  body: IDocumentBody,
  parentRange: ISdtCustomRange
): ISdtCustomRange[] {
  return (body.customRanges ?? [])
    .filter(
      (r): r is ISdtCustomRange =>
        r.rangeType === CustomRangeType.SDT &&
        r.rangeId !== parentRange.rangeId &&
        (r.properties?.kind === 'repeatingSectionItem' ||
          (r.properties as Record<string, unknown> | undefined)?.yudaoKind ===
            'repeatingSectionItem' ||
          (r.properties as Record<string, unknown> | undefined)?.parentSdtId ===
            parentRange.rangeId) &&
        r.startIndex >= parentRange.startIndex &&
        r.endIndex <= parentRange.endIndex
    )
    .sort((a, b) => a.startIndex - b.startIndex);
}

function isRepeatingSectionInsertDeleteLocked(parentRange: ISdtCustomRange): boolean {
  const props = (parentRange.properties ?? {}) as ISdtRangeProperties & Record<string, unknown>;
  if (isSdtContentLocked(parentRange)) return true;
  if (props.repeatingSection?.doNotAllowInsertDelete === true) return true;
  if (props.doNotAllowInsertDelete === true) return true;
  return false;
}

export const DuplicateRepeatingSdtItemCommand: ICommand<IDuplicateRepeatingSdtItemCommandParams> = {
  id: 'docs-sdt.command.duplicate-repeating-sdt-item',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetId = params?.rangeId || params?.controlId || params?.itemRangeId;
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const snap = Tools.deepClone(docModel.getSnapshot());
    const body = resolveSegmentBodyInSnapshot(snap, params?.segmentId);
    if (!body?.customRanges) return false;

    let parentRange = body.customRanges.find(
      (r): r is ISdtCustomRange =>
        r.rangeType === CustomRangeType.SDT &&
        (r.properties?.kind === 'repeatingSection' ||
          (r.properties as Record<string, unknown> | undefined)?.yudaoKind ===
            'repeatingSection') &&
        (!targetId || r.rangeId === targetId || r.properties?.tag === targetId)
    );

    if (!parentRange && targetId) {
      const itemHit = body.customRanges.find(
        (r): r is ISdtCustomRange => r.rangeType === CustomRangeType.SDT && r.rangeId === targetId
      );
      if (itemHit) {
        parentRange = body.customRanges.find(
          (r): r is ISdtCustomRange =>
            r.rangeType === CustomRangeType.SDT &&
            (r.properties?.kind === 'repeatingSection' ||
              (r.properties as Record<string, unknown> | undefined)?.yudaoKind ===
                'repeatingSection') &&
            r.startIndex <= itemHit.startIndex &&
            r.endIndex >= itemHit.endIndex
        );
      }
    }
    if (!parentRange || isRepeatingSectionInsertDeleteLocked(parentRange)) {
      return false;
    }

    let items = resolveRepeatingSectionItems(body, parentRange);
    let workingBody = Tools.deepClone(body);

    if (items.length === 0) {
      const seedItemId = `${parentRange.rangeId}_item_0`;
      workingBody.customRanges = workingBody.customRanges ?? [];
      workingBody.customRanges.push({
        rangeId: seedItemId,
        rangeType: CustomRangeType.SDT,
        startIndex: parentRange.startIndex,
        endIndex: parentRange.endIndex,
        properties: {
          kind: 'repeatingSectionItem',
          yudaoKind: 'repeatingSectionItem',
          placement: 'inline',
          parentSdtId: parentRange.rangeId,
          lock: 'unlocked',
        },
      } as any);
      items = resolveRepeatingSectionItems(workingBody, parentRange);
    }

    const sourceItem =
      (params?.itemRangeId && items.find((it) => it.rangeId === params.itemRangeId)) ||
      (typeof params?.itemIndex === 'number' ? items[params.itemIndex] : undefined) ||
      items[items.length - 1];
    if (!sourceItem) return false;

    const itemText = workingBody.dataStream
      .slice(sourceItem.startIndex, sourceItem.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    const sep = DataStreamTreeTokenType.PARAGRAPH;
    const insertPos = sourceItem.endIndex + 1;
    const chunk = `${sep}${itemText}`;

    // Temporarily detach `sourceItem` end so splicing at `sourceItem.endIndex + 1` doesn't stretch `sourceItem`,
    // while stretching the outer `parentRange` to encompass the newly duplicated item!
    const parentId = parentRange.rangeId;
    const prevParentEnd = parentRange.endIndex;
    workingBody = spliceMultiParagraphBodySpan(workingBody, insertPos, insertPos - 1, chunk);

    const newItemStart = insertPos + sep.length;
    const newItemEnd = newItemStart + Math.max(0, itemText.length - 1);
    const newItemId = `${parentId}_item_${Math.random().toString(36).slice(2, 7)}`;

    workingBody.customRanges = (workingBody.customRanges ?? []).map((r) => {
      if (r.rangeId === parentId) {
        return {
          ...r,
          endIndex: Math.max(r.endIndex, prevParentEnd + chunk.length, newItemEnd),
        };
      }
      return r;
    });
    workingBody.customRanges.push({
      rangeId: newItemId,
      rangeType: CustomRangeType.SDT,
      startIndex: newItemStart,
      endIndex: newItemEnd,
      properties: {
        kind: 'repeatingSectionItem',
        yudaoKind: 'repeatingSectionItem',
        placement: 'inline',
        parentSdtId: parentId,
        lock: 'unlocked',
      },
    } as any);
    workingBody.customRanges.sort(
      (a, b) =>
        a.startIndex - b.startIndex || b.endIndex - b.startIndex - (a.endIndex - a.startIndex)
    );

    writeSegmentBodyInSnapshot(snap, workingBody, params?.segmentId);
    return commitCanonicalSnapshotUpdate(accessor, docModel, snap, newItemEnd + 1);
  },
};

export const DeleteRepeatingSdtItemCommand: ICommand<IDeleteRepeatingSdtItemCommandParams> = {
  id: 'docs-sdt.command.delete-repeating-sdt-item',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetId = params?.rangeId || params?.controlId;
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const snap = Tools.deepClone(docModel.getSnapshot());
    const body = resolveSegmentBodyInSnapshot(snap, params?.segmentId);
    if (!body?.customRanges) return false;

    let parentRange = body.customRanges.find(
      (r): r is ISdtCustomRange =>
        r.rangeType === CustomRangeType.SDT &&
        (r.properties?.kind === 'repeatingSection' ||
          (r.properties as Record<string, unknown> | undefined)?.yudaoKind ===
            'repeatingSection') &&
        (!targetId || r.rangeId === targetId || r.properties?.tag === targetId)
    );

    if (!parentRange && params?.itemRangeId) {
      const itemHit = body.customRanges.find(
        (r): r is ISdtCustomRange =>
          r.rangeType === CustomRangeType.SDT && r.rangeId === params.itemRangeId
      );
      if (itemHit) {
        parentRange = body.customRanges.find(
          (r): r is ISdtCustomRange =>
            r.rangeType === CustomRangeType.SDT &&
            (r.properties?.kind === 'repeatingSection' ||
              (r.properties as Record<string, unknown> | undefined)?.yudaoKind ===
                'repeatingSection') &&
            r.startIndex <= itemHit.startIndex &&
            r.endIndex >= itemHit.endIndex
        );
      }
    }
    if (!parentRange || isRepeatingSectionInsertDeleteLocked(parentRange)) {
      return false;
    }

    const items = resolveRepeatingSectionItems(body, parentRange);
    if (items.length <= 1) {
      // Must retain at least one item inside the repeating section
      return false;
    }

    const targetItem =
      (params?.itemRangeId && items.find((it) => it.rangeId === params.itemRangeId)) ||
      (typeof params?.itemIndex === 'number' ? items[params.itemIndex] : undefined) ||
      items[items.length - 1];
    if (!targetItem) return false;

    let delStart = targetItem.startIndex;
    let delEnd = targetItem.endIndex;
    if (
      delStart > parentRange.startIndex &&
      body.dataStream[delStart - 1] === DataStreamTreeTokenType.PARAGRAPH
    ) {
      delStart -= 1;
    } else if (
      delEnd < parentRange.endIndex &&
      body.dataStream[delEnd + 1] === DataStreamTreeTokenType.PARAGRAPH
    ) {
      delEnd += 1;
    }

    const workingBody = spliceMultiParagraphBodySpan(body, delStart, delEnd, '');
    workingBody.customRanges = (workingBody.customRanges ?? []).filter(
      (r) => r.rangeId !== targetItem.rangeId
    );

    writeSegmentBodyInSnapshot(snap, workingBody, params?.segmentId);
    return commitCanonicalSnapshotUpdate(accessor, docModel, snap, delStart);
  },
};

// ============================================================================
// 2. Canonical TOC Commands & Helpers (`@univerjs/docs-toc`)
// ============================================================================

export enum TableOfContentsFormat {
  FromTemplate = 'fromTemplate',
  Classic = 'classic',
  Distinctive = 'distinctive',
  Fancy = 'fancy',
  Modern = 'modern',
  Formal = 'formal',
  Simple = 'simple',
}

export enum TableOfContentsTabLeader {
  None = 'none',
  Dots = 'dots',
  Dashes = 'dashes',
  Underline = 'underline',
}

export interface IInsertTableOfContentsCommandParams {
  unitId?: string;
  offset?: number;
  levels?: number | { minLevel?: number; maxLevel?: number };
  showPageNumbers?: boolean;
  rightAlignPageNumbers?: boolean;
  tabLeader?: TableOfContentsTabLeader | string;
  format?: TableOfContentsFormat | string;
  title?: string;
}

export interface IUpdateTableOfContentsCommandParams {
  unitId?: string;
  rangeId?: string;
  mode?: 'pageNumbersOnly' | 'entireTable';
}

export interface IDeleteTableOfContentsCommandParams {
  unitId?: string;
  rangeId?: string;
}

export function findTableOfContentsAtOffset(
  snapshotOrBody: Partial<IDocumentData> | IDocumentBody | null | undefined,
  offset: number
): ICustomRange | null {
  if (!snapshotOrBody || typeof offset !== 'number' || offset < 0) return null;
  const body: IDocumentBody | undefined =
    'dataStream' in snapshotOrBody && typeof snapshotOrBody.dataStream === 'string'
      ? (snapshotOrBody as IDocumentBody)
      : (snapshotOrBody as Partial<IDocumentData>).body;
  if (!body?.customRanges?.length) return null;

  const hit = body.customRanges.find((r) => {
    const props = (r.properties ?? {}) as Record<string, unknown>;
    const isToc =
      props.yudaoBlockKind === 'toc' ||
      props.fieldType === 'TOC' ||
      (typeof props.instruction === 'string' && /^TOC\b/i.test(props.instruction.trim()));
    return isToc && offset >= r.startIndex && offset <= r.endIndex;
  });

  return hit ? Tools.deepClone(hit) : null;
}

export const InsertTableOfContentsCommand: ICommand<IInsertTableOfContentsCommandParams> = {
  id: 'docs-toc.command.insert-table-of-contents',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;
    const unitId = docModel.getUnitId();

    let offset = params?.offset;
    if (offset === undefined) {
      try {
        const sel = accessor.get(DocSelectionManagerService).getActiveTextRange();
        if (sel && typeof sel.startOffset === 'number') {
          offset = sel.startOffset;
        } else {
          offset = 0;
        }
      } catch {
        offset = 0;
      }
    }

    const maxLevel =
      typeof params?.levels === 'number'
        ? Math.max(1, Math.min(6, Math.floor(params.levels)))
        : typeof params?.levels === 'object' && params.levels?.maxLevel
          ? Math.max(1, Math.min(6, Math.floor(params.levels.maxLevel)))
          : 3;
    const minLevel =
      typeof params?.levels === 'object' && params.levels?.minLevel
        ? Math.max(1, Math.min(maxLevel, Math.floor(params.levels.minLevel)))
        : 1;

    const res = insertTableOfContentsIntoSnapshot(
      docModel.getSnapshot(),
      {
        title: params?.title,
        maxLevel,
        showPageNumbers: params?.showPageNumbers ?? true,
        rightAlignPageNumbers: params?.rightAlignPageNumbers ?? true,
      },
      offset
    );

    // Enrich the TOC customRange with canonical TOC metadata (`TOC \o "1-3"`)
    const tocRange = res.snapshot.body?.customRanges?.find((r) => r.rangeId === res.toc.id);
    if (tocRange) {
      tocRange.properties = {
        ...(tocRange.properties ?? {}),
        fieldType: 'TOC',
        instruction: `TOC \\o "${minLevel}-${maxLevel}" \\h \\z`,
        format: params?.format ?? TableOfContentsFormat.FromTemplate,
        tabLeader: params?.tabLeader ?? TableOfContentsTabLeader.Dots,
      };
    }

    return commitCanonicalSnapshotUpdate(
      accessor,
      docModel,
      res.snapshot,
      res.endOffset
    );
  },
};

export const UpdateTableOfContentsCommand: ICommand<IUpdateTableOfContentsCommandParams> = {
  id: 'docs-toc.command.update-table-of-contents',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const snap = docModel.getSnapshot();
    if (params?.rangeId) {
      const exists = (snap.body?.customRanges ?? []).some(
        (r) =>
          r.rangeId === params.rangeId &&
          ((r.properties as any)?.yudaoBlockKind === 'toc' ||
            (r.properties as any)?.fieldType === 'TOC')
      );
      if (!exists) return false;
    }

    const refreshed = refreshTableOfContentsInSnapshot(snap, {
      mode: params?.mode ?? 'entireTable',
    });
    if (!refreshed) return false;

    // Preserve canonical TOC metadata on refreshed TOC
    const tocRange = refreshed.snapshot.body?.customRanges?.find(
      (r) => r.rangeId === refreshed.toc.id
    );
    if (tocRange) {
      tocRange.properties = {
        ...(tocRange.properties ?? {}),
        fieldType: 'TOC',
        instruction: `TOC \\o "1-${refreshed.toc.maxLevel}" \\h \\z`,
      };
    }

    return commitCanonicalSnapshotUpdate(
      accessor,
      docModel,
      refreshed.snapshot,
      refreshed.endOffset
    );
  },
};

export const DeleteTableOfContentsCommand: ICommand<IDeleteTableOfContentsCommandParams> = {
  id: 'docs-toc.command.delete-table-of-contents',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel || docModel.getSnapshot().disabled) return false;

    const snap = docModel.getSnapshot();
    if (params?.rangeId) {
      const exists = (snap.body?.customRanges ?? []).some(
        (r) =>
          r.rangeId === params.rangeId &&
          ((r.properties as any)?.yudaoBlockKind === 'toc' ||
            (r.properties as any)?.fieldType === 'TOC')
      );
      if (!exists) return false;
    }

    const removed = removeTableOfContentsFromSnapshot(snap);
    if (!removed.removed) return false;

    return commitCanonicalSnapshotUpdate(accessor, docModel, removed.snapshot);
  },
};

// ============================================================================
// 3. Canonical Table Alignment Command (`@univerjs-pro/docs-table`)
// ============================================================================

export interface IDocsTableSetTableAlignCommandParams {
  unitId?: string;
  tableId: string;
  value?: TableAlignmentType;
  align?: TableAlignmentType;
}

export interface IDocsTableSetTableAlignMutationParams {
  unitId: string;
  tableId: string;
  value: TableAlignmentType;
}

export const DocsTableSetTableAlignMutation: ICommand<IDocsTableSetTableAlignMutationParams> = {
  id: 'docs-table.mutation.set-table-align',
  type: CommandType.MUTATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.unitId || !params.tableId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const tbl = docModel?.getSnapshot()?.tableSource?.[params.tableId];
    if (!tbl) return false;
    tbl.align = params.value;
    return true;
  },
};

export const DocsTableSetTableAlignCommand: ICommand<IDocsTableSetTableAlignCommandParams> = {
  id: 'docs-table.command.set-table-align',
  type: CommandType.COMMAND,
  handler: (accessor: IAccessor, params) => {
    const targetAlign = params?.value ?? params?.align;
    if (!params?.tableId || targetAlign === undefined) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;

    const snap = docModel.getSnapshot();
    if (snap.disabled) return false;
    if (snap.documentStyle?.documentFlavor === DocumentFlavor.MODERN) {
      return false;
    }

    const tbl = snap.tableSource?.[params.tableId];
    if (!tbl) return false;

    const prevAlign = tbl.align;
    if (prevAlign === targetAlign) {
      return true;
    }

    const unitId = docModel.getUnitId();
    const commandService = accessor.get(ICommandService);
    const ok = commandService.syncExecuteCommand(DocsTableSetTableAlignMutation.id, {
      unitId,
      tableId: params.tableId,
      value: targetAlign,
    });
    if (!ok) return false;

    try {
      const undoRedoService = accessor.get(IUndoRedoService);
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations: [
          {
            id: DocsTableSetTableAlignMutation.id,
            params: { unitId, tableId: params.tableId, value: prevAlign },
          },
        ],
        redoMutations: [
          {
            id: DocsTableSetTableAlignMutation.id,
            params: { unitId, tableId: params.tableId, value: targetAlign },
          },
        ],
      });
    } catch {
      // Headless environment without IUndoRedoService
    }

    return true;
  },
};

export const ALL_DOC_CANONICAL_PRO_COMMANDS: ICommand<any>[] = [
  InsertSdtCommand,
  UpdateSdtValueCommand,
  UpdateSdtPropertiesCommand,
  RemoveSdtCommand,
  DuplicateRepeatingSdtItemCommand,
  DeleteRepeatingSdtItemCommand,
  InsertTableOfContentsCommand,
  UpdateTableOfContentsCommand,
  DeleteTableOfContentsCommand,
  DocsTableSetTableAlignMutation,
  DocsTableSetTableAlignCommand,
];

export { findSdtAtOffset, isSdtContentLocked, isSdtWrapperLocked };
