import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ITextRun,
  type ITextStyle,
  Tools,
} from '@univerjs/core';
import type {
  IDocAddCommentSpec,
  IDocCommentReply,
  IDocCommentThread,
  IDocHyperlinkEntry,
  IDocInsertHyperlinkSpec,
  IDocInsertTitleSpec,
  IDocMultiOptionSpan,
  IDocReplyCommentSpec,
  IDocResolvedSdtControl,
  IDocTitleEntry,
  IDocTitleProperties,
  IDocUpdateHyperlinkSpec,
} from '../types/doc-sdt';
import {
  listDocSdtControls,
  normalizeSdtListItems,
  readDocTemplateMetadataFromSnapshot,
  resolveEffectiveSdtAffixes,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';

// ============================================================================
// 1. Hyperlinks Full-Lifecycle Utilities
// ============================================================================

export const DOC_HYPERLINK_DEFAULT_COLOR = '#2563eb';

export function sanitizeDocHyperlinkUrl(rawUrl: string): string {
  const trimmed = String(rawUrl ?? '').trim();
  if (!trimmed) return '';
  const compactForSchemeCheck = trimmed.replace(/[\u0000-\u0020]+/g, '');
  if (/^(?:javascript|vbscript|jscript|file):/i.test(compactForSchemeCheck)) {
    return 'about:blank';
  }
  if (/^data:(?!image\/(?:png|jpeg|jpg|gif|webp|svg\+xml);)/i.test(compactForSchemeCheck)) {
    return 'about:blank';
  }
  return trimmed;
}

function mergeStyleRangeInBody(
  sourceBody: IDocumentBody,
  start: number,
  endExclusive: number,
  patchFn: (prev: ITextStyle | undefined) => ITextStyle
): IDocumentBody {
  const body = Tools.deepClone(sourceBody);
  if (endExclusive <= start) return body;

  const existingRuns = [...(body.textRuns ?? [])].sort((a, b) => a.st - b.st || a.ed - b.ed);
  const nextRuns: ITextRun[] = [];
  let cursor = start;

  for (const run of existingRuns) {
    if (run.ed <= start) {
      nextRuns.push(run);
      continue;
    }
    if (run.st >= endExclusive) {
      if (cursor < endExclusive) {
        nextRuns.push({ st: cursor, ed: endExclusive, ts: patchFn(undefined) });
        cursor = endExclusive;
      }
      nextRuns.push(run);
      continue;
    }

    if (run.st < start) {
      nextRuns.push({ ...run, ed: start });
    }
    const segStart = Math.max(start, run.st);
    const segEnd = Math.min(endExclusive, run.ed);
    if (cursor < segStart) {
      nextRuns.push({ st: cursor, ed: segStart, ts: patchFn(undefined) });
    }
    if (segEnd > segStart) {
      nextRuns.push({
        ...run,
        st: segStart,
        ed: segEnd,
        ts: patchFn(run.ts),
      });
      cursor = segEnd;
    }
    if (run.ed > endExclusive) {
      nextRuns.push({ ...run, st: endExclusive });
    }
  }

  if (cursor < endExclusive) {
    nextRuns.push({ st: cursor, ed: endExclusive, ts: patchFn(undefined) });
  }

  nextRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  body.textRuns = nextRuns.filter((r) => r.ed > r.st);
  return body;
}

export function listDocHyperlinks(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocHyperlinkEntry[] {
  const body = snapshot?.body;
  if (!body?.customRanges?.length) return [];
  const stream = body.dataStream ?? '';
  const entries: IDocHyperlinkEntry[] = [];

  for (const r of body.customRanges) {
    if (r.rangeType !== CustomRangeType.HYPERLINK) continue;
    const props = (r.properties ?? {}) as Record<string, unknown>;
    const rawUrl = String(props.url ?? '');
    const url = sanitizeDocHyperlinkUrl(rawUrl);
    const tooltip = props.tooltip ? String(props.tooltip) : undefined;
    const text = stream
      .slice(r.startIndex, r.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    const isInternalAnchor = url.startsWith('#');
    entries.push({
      id: r.rangeId,
      url,
      text,
      ...(tooltip ? { tooltip } : {}),
      isInternalAnchor,
      ...(isInternalAnchor ? { anchor: url.slice(1) } : {}),
      startIndex: r.startIndex,
      endIndex: r.endIndex,
    });
  }

  entries.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  return entries;
}

function findHyperlinkRange(
  body: IDocumentBody,
  idOrOffset: string | number
) {
  const ranges = (body.customRanges ?? []).filter((r) => r.rangeType === CustomRangeType.HYPERLINK);
  if (typeof idOrOffset === 'string') {
    return ranges.find((r) => r.rangeId === idOrOffset) ?? null;
  }
  return (
    ranges.find((r) => idOrOffset >= r.startIndex && idOrOffset <= r.endIndex) ??
    ranges.find((r) => idOrOffset === r.endIndex + 1) ??
    null
  );
}

export function insertHyperlinkIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertHyperlinkSpec
): { snapshot: IDocumentData; entry: IDocHyperlinkEntry | null } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, entry: null };
  }

  const url = sanitizeDocHyperlinkUrl(spec.url);
  if (!url) {
    return { snapshot: nextSnapshot, entry: null };
  }

  let body = nextSnapshot.body;
  const maxOffset = Math.max(0, body.dataStream.length - 2);
  const rangeId = spec.id?.trim() || `hl_${generateRandomId(6)}`;
  const hasSelection =
    typeof spec.startOffset === 'number' &&
    typeof spec.endOffset === 'number' &&
    spec.endOffset > spec.startOffset;

  let linkStart: number;
  let linkEndInclusive: number;

  if (hasSelection) {
    const start = Math.min(Math.max(0, spec.startOffset!), maxOffset);
    const endExcl = Math.min(Math.max(start, spec.endOffset!), maxOffset);
    const existingText = body.dataStream
      .slice(start, endExcl)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    const desiredText = spec.text !== undefined ? spec.text.replace(/[\r\n\u0000-\u001F]/g, '') : existingText;
    if (!desiredText) {
      return { snapshot: nextSnapshot, entry: null };
    }
    if (spec.text !== undefined && desiredText !== existingText) {
      const oldLen = endExcl - start;
      body = spliceDocumentBodySpan(body, start, endExcl - 1, desiredText);
      const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
      if (meta.revisions?.length && desiredText.length !== oldLen) {
        writeDocTemplateMetadataToSnapshot(nextSnapshot, {
          ...meta,
          revisions: shiftTrackRevisions(meta.revisions, start, oldLen, desiredText.length),
        });
      }
      linkStart = start;
      linkEndInclusive = start + desiredText.length - 1;
    } else {
      linkStart = start;
      linkEndInclusive = endExcl - 1;
    }
  } else {
    const insertAt = Math.min(Math.max(0, spec.startOffset ?? maxOffset), maxOffset);
    const displayText = (spec.text || url).replace(/[\r\n\u0000-\u001F]/g, '');
    if (!displayText) {
      return { snapshot: nextSnapshot, entry: null };
    }
    body = spliceDocumentBodySpan(body, insertAt, insertAt - 1, displayText);
    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    if (meta.revisions?.length) {
      writeDocTemplateMetadataToSnapshot(nextSnapshot, {
        ...meta,
        revisions: shiftTrackRevisions(meta.revisions, insertAt, 0, displayText.length),
      });
    }
    linkStart = insertAt;
    linkEndInclusive = insertAt + displayText.length - 1;
  }

  // Remove any existing overlapping hyperlink range before inserting the new one
  body.customRanges = (body.customRanges ?? []).filter(
    (r) =>
      r.rangeType !== CustomRangeType.HYPERLINK ||
      r.endIndex < linkStart ||
      r.startIndex > linkEndInclusive
  );

  body.customRanges.push({
    rangeId,
    rangeType: CustomRangeType.HYPERLINK,
    startIndex: linkStart,
    endIndex: linkEndInclusive,
    wholeEntity: false,
    properties: {
      url,
      ...(spec.tooltip ? { tooltip: spec.tooltip } : {}),
    },
  });
  body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  body = mergeStyleRangeInBody(body, linkStart, linkEndInclusive + 1, (prev) => ({
    ...(prev ? Tools.deepClone(prev) : {}),
    cl: { rgb: DOC_HYPERLINK_DEFAULT_COLOR },
    ul: { s: 1 },
  }));

  nextSnapshot.body = body;
  const entry = listDocHyperlinks(nextSnapshot).find((e) => e.id === rangeId) ?? null;
  return { snapshot: nextSnapshot, entry };
}

export function updateHyperlinkInSnapshot(
  sourceSnapshot: IDocumentData,
  idOrOffset: string | number,
  patch: IDocUpdateHyperlinkSpec
): { snapshot: IDocumentData; updated: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, updated: false };

  let body = nextSnapshot.body;
  const hit = findHyperlinkRange(body, idOrOffset);
  if (!hit) return { snapshot: nextSnapshot, updated: false };

  const prevProps = (hit.properties ?? {}) as Record<string, unknown>;
  const nextUrl =
    patch.url !== undefined ? sanitizeDocHyperlinkUrl(patch.url) : String(prevProps.url ?? '');
  const nextTooltip =
    patch.tooltip !== undefined ? patch.tooltip : (prevProps.tooltip as string | undefined);
  const nextProps: Record<string, unknown> = {
    ...prevProps,
    url: nextUrl,
  };
  if (nextTooltip) {
    nextProps.tooltip = nextTooltip;
  } else {
    delete nextProps.tooltip;
  }

  if (patch.text !== undefined) {
    const cleanText = patch.text.replace(/[\r\n\u0000-\u001F]/g, '');
    if (!cleanText) return { snapshot: nextSnapshot, updated: false };
    const start = hit.startIndex;
    const oldLen = hit.endIndex - hit.startIndex + 1;
    body = spliceDocumentBodySpan(body, start, hit.endIndex, cleanText, {
      targetRangeId: hit.rangeId,
      updatedRangeProperties: nextProps,
    });
    body = mergeStyleRangeInBody(body, start, start + cleanText.length, (prev) => ({
      ...(prev ? Tools.deepClone(prev) : {}),
      cl: { rgb: DOC_HYPERLINK_DEFAULT_COLOR },
      ul: { s: 1 },
    }));
    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    if (meta.revisions?.length && cleanText.length !== oldLen) {
      writeDocTemplateMetadataToSnapshot(nextSnapshot, {
        ...meta,
        revisions: shiftTrackRevisions(meta.revisions, start, oldLen, cleanText.length),
      });
    }
  } else {
    body.customRanges = (body.customRanges ?? []).map((r) =>
      r.rangeId === hit.rangeId ? { ...r, properties: nextProps } : r
    );
  }

  nextSnapshot.body = body;
  return { snapshot: nextSnapshot, updated: true };
}

export function cancelHyperlinkInSnapshot(
  sourceSnapshot: IDocumentData,
  idOrOffset: string | number
): { snapshot: IDocumentData; canceled: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, canceled: false };

  let body = nextSnapshot.body;
  const hit = findHyperlinkRange(body, idOrOffset);
  if (!hit) return { snapshot: nextSnapshot, canceled: false };

  const start = hit.startIndex;
  const endExcl = hit.endIndex + 1;
  body.customRanges = (body.customRanges ?? []).filter((r) => r.rangeId !== hit.rangeId);
  body = mergeStyleRangeInBody(body, start, endExcl, (prev) => {
    const cloned: ITextStyle = prev ? Tools.deepClone(prev) : {};
    if (cloned.cl?.rgb?.toLowerCase() === DOC_HYPERLINK_DEFAULT_COLOR) {
      delete cloned.cl;
    }
    if (cloned.ul?.s === 1) {
      delete cloned.ul;
    }
    return cloned;
  });

  nextSnapshot.body = body;
  return { snapshot: nextSnapshot, canceled: true };
}

export function deleteHyperlinkFromSnapshot(
  sourceSnapshot: IDocumentData,
  idOrOffset: string | number
): { snapshot: IDocumentData; deleted: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, deleted: false };

  let body = nextSnapshot.body;
  const hit = findHyperlinkRange(body, idOrOffset);
  if (!hit) return { snapshot: nextSnapshot, deleted: false };

  const start = hit.startIndex;
  const oldLen = hit.endIndex - hit.startIndex + 1;
  body.customRanges = (body.customRanges ?? []).filter((r) => r.rangeId !== hit.rangeId);
  body = spliceDocumentBodySpan(body, start, hit.endIndex, '');

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  if (meta.revisions?.length) {
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      revisions: shiftTrackRevisions(meta.revisions, start, oldLen, 0),
    });
  }

  nextSnapshot.body = body;
  return { snapshot: nextSnapshot, deleted: true };
}

// ============================================================================
// 2. Document Comments (`CustomRangeType.COMMENT` + `IDocCommentThread`)
// ============================================================================

export function computeAuthorInitials(author: string): string {
  const clean = (author || '').trim();
  if (!clean) return 'U';
  const words = clean.split(/\s+/).filter(Boolean);
  if (words.length >= 2) {
    return (words[0]![0]! + words[words.length - 1]![0]!).toUpperCase();
  }
  return Array.from(clean).slice(0, 2).join('').toUpperCase();
}

export function listDocCommentsFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCommentThread[] {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const commentRanges = new Map<string, { startIndex: number; endIndex: number; properties?: Record<string, unknown> }>();

  for (const r of body?.customRanges ?? []) {
    if (r.rangeType === CustomRangeType.COMMENT) {
      commentRanges.set(r.rangeId, {
        startIndex: r.startIndex,
        endIndex: r.endIndex,
        properties: (r.properties ?? undefined) as Record<string, unknown> | undefined,
      });
    }
  }

  const threads: IDocCommentThread[] = [];
  const seenIds = new Set<string>();

  for (const stored of meta.comments ?? []) {
    seenIds.add(stored.id);
    const liveRange = commentRanges.get(stored.id);
    const startIndex = liveRange ? liveRange.startIndex : stored.startIndex;
    const endIndex = liveRange ? liveRange.endIndex : stored.endIndex;
    const liveQuote =
      stream && endIndex >= startIndex && startIndex >= 0
        ? stream.slice(startIndex, endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '')
        : '';
    threads.push({
      ...Tools.deepClone(stored),
      startIndex,
      endIndex,
      quoteText: liveQuote || stored.quoteText || '',
      replies: Tools.deepClone(stored.replies ?? []),
    });
  }

  // Also include any `CustomRangeType.COMMENT` present in body without metadata entry
  for (const [rangeId, info] of commentRanges.entries()) {
    if (seenIds.has(rangeId)) continue;
    const props = info.properties ?? {};
    const author = String(props.author ?? '审阅者');
    const quoteText = stream
      .slice(info.startIndex, info.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    threads.push({
      id: rangeId,
      author,
      createdAt: String(props.createdAt ?? new Date().toISOString()),
      initials: props.initials ? String(props.initials) : computeAuthorInitials(author),
      content: String(props.content ?? ''),
      quoteText,
      resolved: Boolean(props.resolved),
      startIndex: info.startIndex,
      endIndex: info.endIndex,
      replies: Array.isArray(props.replies) ? Tools.deepClone(props.replies as IDocCommentReply[]) : [],
    });
  }

  threads.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  return threads;
}

export function addDocCommentInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocAddCommentSpec
): { snapshot: IDocumentData; comment: IDocCommentThread | null } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, comment: null };
  }

  const content = String(spec.content ?? '').trim();
  if (!content) {
    return { snapshot: nextSnapshot, comment: null };
  }

  const body = nextSnapshot.body;
  const maxCharIdx = Math.max(0, body.dataStream.length - 3);
  const rawStart = typeof spec.startOffset === 'number' ? spec.startOffset : 0;
  const startIndex = Math.min(Math.max(0, rawStart), maxCharIdx);
  const rawEndExcl =
    typeof spec.endOffset === 'number' && spec.endOffset > startIndex
      ? spec.endOffset
      : startIndex + 1;
  const endIndex = Math.min(Math.max(startIndex, rawEndExcl - 1), maxCharIdx);

  const id = spec.id?.trim() || `cmt_${generateRandomId(6)}`;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const author = spec.author?.trim() || meta.trackAuthor || '审阅者';
  const initials = spec.initials?.trim() || computeAuthorInitials(author);
  const createdAt = spec.createdAt || new Date().toISOString();
  const quoteText = body.dataStream
    .slice(startIndex, endIndex + 1)
    .replace(/[\r\n\u0000-\u001F]/g, '');

  const thread: IDocCommentThread = {
    id,
    author,
    createdAt,
    initials,
    content,
    quoteText,
    resolved: false,
    startIndex,
    endIndex,
    replies: [],
  };

  body.customRanges = [
    ...(body.customRanges ?? []).filter(
      (r) => !(r.rangeType === CustomRangeType.COMMENT && r.rangeId === id)
    ),
    {
      rangeId: id,
      rangeType: CustomRangeType.COMMENT,
      startIndex,
      endIndex,
      wholeEntity: false,
      properties: {
        author,
        createdAt,
        initials,
        content,
        resolved: false,
        replies: [],
      },
    },
  ].sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  const existingComments = listDocCommentsFromSnapshot(sourceSnapshot).filter((c) => c.id !== id);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    comments: [...existingComments, thread],
  });

  return { snapshot: nextSnapshot, comment: thread };
}

export function replyDocCommentInSnapshot(
  sourceSnapshot: IDocumentData,
  commentId: string,
  spec: IDocReplyCommentSpec
): { snapshot: IDocumentData; reply: IDocCommentReply | null } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const content = String(spec.content ?? '').trim();
  if (!content || !nextSnapshot.body) {
    return { snapshot: nextSnapshot, reply: null };
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const comments = listDocCommentsFromSnapshot(nextSnapshot);
  const targetIdx = comments.findIndex((c) => c.id === commentId);
  if (targetIdx < 0) {
    return { snapshot: nextSnapshot, reply: null };
  }

  const author = spec.author?.trim() || meta.trackAuthor || '审阅者';
  const reply: IDocCommentReply = {
    id: spec.id?.trim() || `cmtr_${generateRandomId(6)}`,
    author,
    createdAt: spec.createdAt || new Date().toISOString(),
    initials: spec.initials?.trim() || computeAuthorInitials(author),
    content,
  };

  const updatedThread: IDocCommentThread = {
    ...comments[targetIdx]!,
    replies: [...comments[targetIdx]!.replies, reply],
  };
  comments[targetIdx] = updatedThread;

  nextSnapshot.body.customRanges = (nextSnapshot.body.customRanges ?? []).map((r) =>
    r.rangeType === CustomRangeType.COMMENT && r.rangeId === commentId
      ? {
          ...r,
          properties: {
            ...(r.properties ?? {}),
            replies: Tools.deepClone(updatedThread.replies),
          },
        }
      : r
  );

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    comments,
  });

  return { snapshot: nextSnapshot, reply };
}

export function resolveDocCommentInSnapshot(
  sourceSnapshot: IDocumentData,
  commentId: string,
  resolved = true
): { snapshot: IDocumentData; updated: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, updated: false };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const comments = listDocCommentsFromSnapshot(nextSnapshot);
  const targetIdx = comments.findIndex((c) => c.id === commentId);
  if (targetIdx < 0) return { snapshot: nextSnapshot, updated: false };

  comments[targetIdx] = {
    ...comments[targetIdx]!,
    resolved,
  };

  nextSnapshot.body.customRanges = (nextSnapshot.body.customRanges ?? []).map((r) =>
    r.rangeType === CustomRangeType.COMMENT && r.rangeId === commentId
      ? {
          ...r,
          properties: {
            ...(r.properties ?? {}),
            resolved,
          },
        }
      : r
  );

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    comments,
  });

  return { snapshot: nextSnapshot, updated: true };
}

export function deleteDocCommentFromSnapshot(
  sourceSnapshot: IDocumentData,
  commentId: string
): { snapshot: IDocumentData; deleted: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, deleted: false };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const existing = listDocCommentsFromSnapshot(nextSnapshot);
  const hadThread = existing.some((c) => c.id === commentId);
  const beforeLen = nextSnapshot.body.customRanges?.length ?? 0;

  nextSnapshot.body.customRanges = (nextSnapshot.body.customRanges ?? []).filter(
    (r) => !(r.rangeType === CustomRangeType.COMMENT && r.rangeId === commentId)
  );
  const hadRange = (nextSnapshot.body.customRanges?.length ?? 0) !== beforeLen;
  if (!hadThread && !hadRange) {
    return { snapshot: nextSnapshot, deleted: false };
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    comments: existing.filter((c) => c.id !== commentId),
  });

  return { snapshot: nextSnapshot, deleted: true };
}

// ============================================================================
// 3. Subscript (`va = 2`) & Superscript (`va = 3`) Toggling
// ============================================================================

export function toggleDocScriptInSnapshot(
  sourceSnapshot: IDocumentData,
  startOffset: number,
  endOffset: number,
  targetVa: 2 | 3
): { snapshot: IDocumentData; active: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, active: false };

  const maxOffset = Math.max(0, nextSnapshot.body.dataStream.length - 2);
  const start = Math.min(Math.max(0, startOffset), maxOffset);
  const endExcl = Math.min(Math.max(start, endOffset), maxOffset);
  if (endExcl <= start) {
    return { snapshot: nextSnapshot, active: false };
  }

  const runs = nextSnapshot.body.textRuns ?? [];
  let allAlreadyTarget = true;
  for (let pos = start; pos < endExcl; pos++) {
    const hitRun = runs.find((r) => pos >= r.st && pos < r.ed);
    if (hitRun?.ts?.va !== targetVa) {
      allAlreadyTarget = false;
      break;
    }
  }

  const nextVa = allAlreadyTarget ? 1 : targetVa;
  nextSnapshot.body = mergeStyleRangeInBody(nextSnapshot.body, start, endExcl, (prev) => {
    const cloned: ITextStyle = prev ? Tools.deepClone(prev) : {};
    if (nextVa === 1) {
      delete cloned.va;
    } else {
      cloned.va = nextVa;
    }
    return cloned;
  });

  return { snapshot: nextSnapshot, active: !allAlreadyTarget };
}

// ============================================================================
// 4. 1-Click Multi-Option Hit-Index for Radio & Multi-Option Checkbox SDTs
// ============================================================================

export function getMultiOptionSpansForSdtControl(
  ctrl: IDocResolvedSdtControl
): IDocMultiOptionSpan[] {
  const resolvedListItems = normalizeSdtListItems(ctrl);
  const { prefix: effPrefix } = resolveEffectiveSdtAffixes(ctrl);
  const preText = ctrl.preText ?? '';

  if (ctrl.kind === 'checkbox') {
    if (!resolvedListItems || resolvedListItems.length === 0) {
      return [];
    }
    const checkedGlyph = ctrl.checkboxMarkType === 'cross' ? '\u2612' : '\u2611';
    const uncheckedGlyph = '\u2610';
    const rawVal = ctrl.value;
    const selectedTokens =
      typeof rawVal === 'string'
        ? rawVal
            .split(/[,，;；|]/)
            .map((s) => s.trim())
            .filter(Boolean)
        : rawVal === true
          ? [resolvedListItems[0]!.value]
          : [];

    const checkedStates = resolvedListItems.map((it) =>
      selectedTokens.some((tok) => tok === it.value || tok === it.displayText)
    );
    const hasAny = checkedStates.some(Boolean);
    let cursor = ctrl.startIndex + (hasAny ? effPrefix.length + preText.length : effPrefix.length);

    return resolvedListItems.map((it, idx) => {
      const checked = checkedStates[idx]!;
      const label = it.displayText || it.value;
      const piece = `${checked ? checkedGlyph : uncheckedGlyph} ${label}`;
      const startIndex = cursor;
      const endIndex = cursor + piece.length - 1;
      cursor = endIndex + 1 + 2; // `'  '` two-space separator
      return {
        index: idx,
        label,
        value: it.value,
        checked,
        startIndex,
        endIndex,
      };
    });
  }

  if (ctrl.kind === 'radio') {
    const radioItems =
      resolvedListItems && resolvedListItems.length > 0
        ? resolvedListItems
        : [
            { displayText: '选项一', value: 'opt_1' },
            { displayText: '选项二', value: 'opt_2' },
          ];
    const strVal = ctrl.value == null || typeof ctrl.value === 'boolean' ? '' : String(ctrl.value).trim();
    const matched = strVal
      ? radioItems.find((it) => it.value === strVal || it.displayText === strVal)
      : undefined;
    let cursor = ctrl.startIndex + (matched ? effPrefix.length + preText.length : 0);

    return radioItems.map((it, idx) => {
      const checked = Boolean(matched && matched.value === it.value);
      const label = it.displayText || it.value;
      const piece = `${checked ? '\u25c9' : '\u25cb'} ${label}`;
      const startIndex = cursor;
      const endIndex = cursor + piece.length - 1;
      cursor = endIndex + 1 + 2; // `'  '` two-space separator
      return {
        index: idx,
        label,
        value: it.value,
        checked,
        startIndex,
        endIndex,
      };
    });
  }

  return [];
}

/**
 * Computes the 0-based option index hit at `clickOffset` inside a `radio` or multi-option `checkbox` SDT.
 * Supports:
 * - `getMultiOptionHitIndexAtOffset(ctrl, clickOffset)`
 * - `getMultiOptionHitIndexAtOffset(snapshot, controlId, clickOffset)`
 * - `getMultiOptionHitIndexAtOffset(snapshot, clickOffset)`
 */
export function getMultiOptionHitIndexAtOffset(
  snapshotOrCtrl: Partial<IDocumentData> | IDocResolvedSdtControl,
  controlIdOrOffset: string | number,
  maybeOffset?: number
): number {
  let targetCtrl: IDocResolvedSdtControl | undefined;
  let clickOffset: number;

  if ('kind' in snapshotOrCtrl && typeof snapshotOrCtrl.startIndex === 'number') {
    targetCtrl = snapshotOrCtrl as IDocResolvedSdtControl;
    clickOffset = Number(controlIdOrOffset);
  } else {
    const snap = snapshotOrCtrl as Partial<IDocumentData>;
    const controls = listDocSdtControls(snap as IDocumentData);
    if (typeof controlIdOrOffset === 'string') {
      targetCtrl = controls.find((c) => c.id === controlIdOrOffset);
      clickOffset = Number(maybeOffset ?? -1);
    } else {
      clickOffset = controlIdOrOffset;
      targetCtrl = controls.find(
        (c) =>
          (c.kind === 'radio' || c.kind === 'checkbox') &&
          clickOffset >= c.startIndex &&
          clickOffset <= c.endIndex + 1
      );
    }
  }

  if (!targetCtrl || !Number.isFinite(clickOffset)) return -1;
  const spans = getMultiOptionSpansForSdtControl(targetCtrl);
  if (spans.length === 0) return -1;

  for (const span of spans) {
    if (clickOffset >= span.startIndex && clickOffset <= span.endIndex) {
      return span.index;
    }
  }
  for (const span of spans) {
    if (clickOffset === span.endIndex + 1) {
      return span.index;
    }
  }
  return -1;
}

export function computeToggledMultiOptionValue(
  ctrl: IDocResolvedSdtControl,
  optionIndex: number
): { allowed: boolean; value: string; reason?: 'minChecked' | 'maxChecked' | 'outOfRange' } {
  const spans = getMultiOptionSpansForSdtControl(ctrl);
  if (optionIndex < 0 || optionIndex >= spans.length) {
    return {
      allowed: false,
      value: typeof ctrl.value === 'string' ? ctrl.value : '',
      reason: 'outOfRange',
    };
  }

  const target = spans[optionIndex]!;
  if (ctrl.kind === 'radio') {
    return { allowed: true, value: target.value };
  }

  const currentCheckedCount = spans.filter((s) => s.checked).length;
  if (target.checked) {
    const nextCount = currentCheckedCount - 1;
    if (typeof ctrl.minChecked === 'number' && nextCount < ctrl.minChecked) {
      return {
        allowed: false,
        value: spans.filter((s) => s.checked).map((s) => s.value).join(','),
        reason: 'minChecked',
      };
    }
  } else {
    const nextCount = currentCheckedCount + 1;
    if (typeof ctrl.maxChecked === 'number' && nextCount > ctrl.maxChecked) {
      return {
        allowed: false,
        value: spans.filter((s) => s.checked).map((s) => s.value).join(','),
        reason: 'maxChecked',
      };
    }
  }

  const nextValues = spans
    .filter((s) => (s.index === optionIndex ? !s.checked : s.checked))
    .map((s) => s.value);

  return {
    allowed: true,
    value: nextValues.join(','),
  };
}

// ============================================================================
// 5. Structured `Title` Concept Block & Lock Inspection
// ============================================================================

const TITLE_FONT_SIZE_BY_LEVEL: Record<1 | 2 | 3 | 4 | 5 | 6, number> = {
  1: 18,
  2: 16,
  3: 14,
  4: 13,
  5: 12,
  6: 11,
};

function resolveTitlePropsOnParagraph(
  para: IParagraph,
  metaTitleMap: Record<string, IDocTitleProperties> | undefined
): IDocTitleProperties | null {
  const pStyle = (para.paragraphStyle ?? {}) as Record<string, unknown>;
  const inlineProps = pStyle.yudaoTitleProperties as IDocTitleProperties | undefined;
  const fromMeta = para.paragraphId ? metaTitleMap?.[para.paragraphId] : undefined;
  const merged = inlineProps || fromMeta ? { ...(fromMeta ?? {}), ...(inlineProps ?? {}) } : null;
  if (!merged?.conceptId) return null;
  return {
    conceptId: merged.conceptId,
    deletable: merged.deletable !== false,
    disabled: Boolean(merged.disabled),
  };
}

export function getDocTitleEntriesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocTitleEntry[] {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return [];
  const stream = body.dataStream ?? '';
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
  const out: IDocTitleEntry[] = [];

  const getIntrinsicLevel = (p: IParagraph): 1 | 2 | 3 | 4 | 5 | 6 | null => {
    const namedType = Number((p.paragraphStyle as Record<string, unknown> | undefined)?.namedStyleType ?? 0);
    if (namedType >= 2 && namedType <= 7) {
      return Math.min(6, namedType - 1) as 1 | 2 | 3 | 4 | 5 | 6;
    }
    if (namedType === 1) return 1;
    return null;
  };

  for (let i = 0; i < sortedParas.length; i++) {
    const para = sortedParas[i]!;
    const titleProps = resolveTitlePropsOnParagraph(para, meta.titleProperties);
    if (!titleProps) continue;

    const pStart = i === 0 ? 0 : sortedParas[i - 1]!.startIndex + 1;
    const pEnd = para.startIndex;
    const level = getIntrinsicLevel(para) ?? 1;
    const text = stream.slice(pStart, pEnd).replace(/[\r\n\u0000-\u001F]/g, '');

    let sectionEndParaIdx = sortedParas.length;
    for (let k = i + 1; k < sortedParas.length; k++) {
      const nextP = sortedParas[k]!;
      const nextLvl = getIntrinsicLevel(nextP);
      const nextTitle = resolveTitlePropsOnParagraph(nextP, meta.titleProperties);
      if ((nextLvl !== null && nextLvl <= level) || (nextTitle && (nextLvl ?? 1) <= level)) {
        sectionEndParaIdx = k;
        break;
      }
    }

    const sectionLines: string[] = [];
    for (let k = i + 1; k < sectionEndParaIdx; k++) {
      const spStart = sortedParas[k - 1]!.startIndex + 1;
      const spEnd = sortedParas[k]!.startIndex;
      const line = stream.slice(spStart, spEnd).replace(/[\r\n\u0000-\u001F]/g, '');
      if (line) sectionLines.push(line);
    }

    const paraId = para.paragraphId || `title_${i}`;
    out.push({
      id: paraId,
      paragraphId: paraId,
      paragraphIndex: i,
      level,
      text,
      sectionText: sectionLines.join('\n'),
      startIndex: pStart,
      endIndex: pEnd,
      conceptId: titleProps.conceptId,
      deletable: titleProps.deletable !== false,
      disabled: Boolean(titleProps.disabled),
    });
  }

  return out;
}

export function getDocTitleValueFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  conceptId: string
): string | null {
  const target = (conceptId || '').trim();
  if (!target) return null;
  const matches = getDocTitleEntriesFromSnapshot(snapshot).filter((e) => e.conceptId === target);
  if (matches.length === 0) return null;
  return matches.map((m) => m.text).join('\n');
}

export function insertDocTitleInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertTitleSpec
): { snapshot: IDocumentData; entry: IDocTitleEntry | null } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, entry: null };

  const cleanText = (spec.text ?? '').replace(/[\r\n\u0000-\u001F]/g, '').trim();
  const conceptId = spec.titleProperties?.conceptId?.trim();
  if (!cleanText || !conceptId) {
    return { snapshot: nextSnapshot, entry: null };
  }

  const level: 1 | 2 | 3 | 4 | 5 | 6 =
    spec.level && spec.level >= 1 && spec.level <= 6 ? spec.level : 1;
  const paraId = spec.id?.trim() || `title_${generateRandomId(6)}`;
  const normalizedProps: IDocTitleProperties = {
    conceptId,
    deletable: spec.titleProperties.deletable !== false,
    disabled: Boolean(spec.titleProperties.disabled),
  };

  let body = nextSnapshot.body;
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const maxBodyOffset = Math.max(0, body.dataStream.length - 2);
  const requestedOffset =
    typeof spec.offset === 'number' ? Math.min(Math.max(0, spec.offset), maxBodyOffset) : 0;

  // Find target paragraph boundary so Title is always a clean standalone heading paragraph
  let insertAt = requestedOffset;
  let replaceEmptyParaIdx = -1;
  for (let i = 0; i < sortedParas.length; i++) {
    const p = sortedParas[i]!;
    const pStart = i === 0 ? 0 : sortedParas[i - 1]!.startIndex + 1;
    if (requestedOffset >= pStart && requestedOffset <= p.startIndex) {
      const existingContent = body.dataStream.slice(pStart, p.startIndex);
      const existingTitle = resolveTitlePropsOnParagraph(
        p,
        readDocTemplateMetadataFromSnapshot(nextSnapshot).titleProperties
      );
      if (existingContent.length === 0 && !existingTitle) {
        insertAt = pStart;
        replaceEmptyParaIdx = i;
      } else if (requestedOffset === pStart) {
        insertAt = pStart;
      } else {
        insertAt = p.startIndex + 1;
      }
      break;
    }
  }

  const headingRunStyle: ITextStyle = {
    fs: TITLE_FONT_SIZE_BY_LEVEL[level],
    bl: 1,
    cl: { rgb: '#1b1c1f' },
  };
  const headingParaStyle = {
    namedStyleType: level + 1,
    spaceAbove: { v: 8 },
    spaceBelow: { v: 4 },
    yudaoTitleProperties: Tools.deepClone(normalizedProps),
  };

  if (replaceEmptyParaIdx >= 0) {
    const targetParaStartIdx = sortedParas[replaceEmptyParaIdx]!.startIndex;
    body = spliceDocumentBodySpan(body, insertAt, insertAt - 1, cleanText, {
      textStyle: headingRunStyle,
    });
    const expectedNewParaEnd = targetParaStartIdx + cleanText.length;
    body.paragraphs = (body.paragraphs ?? []).map((p) =>
      p.startIndex === expectedNewParaEnd
        ? {
            ...p,
            paragraphId: paraId,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              ...headingParaStyle,
            } as any,
          }
        : p
    );
  } else {
    const insertedStream = `${cleanText}${DataStreamTreeTokenType.PARAGRAPH}`;
    const delta = insertedStream.length;
    body.dataStream =
      body.dataStream.slice(0, insertAt) + insertedStream + body.dataStream.slice(insertAt);

    body.paragraphs = [
      ...(body.paragraphs ?? []).map((p) =>
        p.startIndex >= insertAt ? { ...p, startIndex: p.startIndex + delta } : p
      ),
      {
        startIndex: insertAt + cleanText.length,
        paragraphId: paraId,
        paragraphStyle: headingParaStyle as any,
      },
    ].sort((a, b) => a.startIndex - b.startIndex);

    if (body.sectionBreaks) {
      body.sectionBreaks = body.sectionBreaks.map((s) =>
        s.startIndex >= insertAt ? { ...s, startIndex: s.startIndex + delta } : s
      );
    }
    if (body.customBlocks) {
      body.customBlocks = body.customBlocks.map((b) =>
        b.startIndex >= insertAt ? { ...b, startIndex: b.startIndex + delta } : b
      );
    }
    if (body.tables) {
      body.tables = body.tables.map((t) => ({
        ...t,
        startIndex: t.startIndex >= insertAt ? t.startIndex + delta : t.startIndex,
        endIndex: t.endIndex > insertAt ? t.endIndex + delta : t.endIndex,
      }));
    }
    if (body.customRanges) {
      body.customRanges = body.customRanges.map((r) =>
        r.startIndex >= insertAt
          ? { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta }
          : r.endIndex >= insertAt
            ? { ...r, endIndex: r.endIndex + delta }
            : r
      );
    }
    const nextRuns: ITextRun[] = [];
    for (const run of body.textRuns ?? []) {
      if (run.ed <= insertAt) {
        nextRuns.push(run);
      } else if (run.st >= insertAt) {
        nextRuns.push({ ...run, st: run.st + delta, ed: run.ed + delta });
      } else {
        nextRuns.push({ ...run, ed: insertAt });
        nextRuns.push({ ...run, st: insertAt + delta, ed: run.ed + delta });
      }
    }
    nextRuns.push({
      st: insertAt,
      ed: insertAt + cleanText.length,
      ts: headingRunStyle,
    });
    nextRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
    body.textRuns = nextRuns.filter((r) => r.ed > r.st);
  }

  nextSnapshot.body = body;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    titleProperties: {
      ...(meta.titleProperties ?? {}),
      [paraId]: normalizedProps,
    },
    ...(meta.revisions?.length
      ? {
          revisions: shiftTrackRevisions(
            meta.revisions,
            insertAt,
            0,
            replaceEmptyParaIdx >= 0 ? cleanText.length : cleanText.length + 1
          ),
        }
      : {}),
  });

  const entry = getDocTitleEntriesFromSnapshot(nextSnapshot).find((e) => e.id === paraId) ?? null;
  return { snapshot: nextSnapshot, entry };
}

export function setDocTitlePropertiesInSnapshot(
  sourceSnapshot: IDocumentData,
  idOrConceptId: string,
  patch: Partial<IDocTitleProperties>
): { snapshot: IDocumentData; updated: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body?.paragraphs?.length) {
    return { snapshot: nextSnapshot, updated: false };
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const titleMap = { ...(meta.titleProperties ?? {}) };
  let updated = false;

  nextSnapshot.body.paragraphs = nextSnapshot.body.paragraphs.map((p) => {
    const existing = resolveTitlePropsOnParagraph(p, titleMap);
    const matches =
      (p.paragraphId && p.paragraphId === idOrConceptId) ||
      (existing && existing.conceptId === idOrConceptId);
    if (!matches) return p;

    const paraId = p.paragraphId || `title_${generateRandomId(6)}`;
    const nextProps: IDocTitleProperties = {
      conceptId: patch.conceptId?.trim() || existing?.conceptId || idOrConceptId,
      deletable:
        patch.deletable !== undefined ? patch.deletable : (existing?.deletable ?? true),
      disabled:
        patch.disabled !== undefined ? patch.disabled : Boolean(existing?.disabled),
    };
    titleMap[paraId] = nextProps;
    updated = true;

    return {
      ...p,
      paragraphId: paraId,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoTitleProperties: Tools.deepClone(nextProps),
      } as any,
    };
  });

  if (!updated) {
    return { snapshot: nextSnapshot, updated: false };
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    titleProperties: titleMap,
  });

  return { snapshot: nextSnapshot, updated: true };
}

export function isEditBlockedByTitleLock(
  snapshot: Partial<IDocumentData> | null | undefined,
  editStart: number,
  editEndExclusive: number,
  isDeletion: boolean
): boolean {
  const titles = getDocTitleEntriesFromSnapshot(snapshot);
  if (titles.length === 0) return false;

  for (const title of titles) {
    const pStart = title.startIndex;
    const pBreakIdx = title.endIndex; // `\r` paragraph break index
    if (title.disabled) {
      // Block any insertion inside `[pStart, pBreakIdx]` or deletion overlapping `[pStart, pBreakIdx]`
      if (editEndExclusive === editStart) {
        if (editStart >= pStart && editStart <= pBreakIdx) {
          return true;
        }
      } else if (editStart <= pBreakIdx && editEndExclusive > pStart) {
        return true;
      }
    }
    if (!title.deletable && isDeletion && editEndExclusive > editStart) {
      // Block deleting the paragraph break `\r` or deleting the entire title text
      const deletesParaBreak = editStart <= pBreakIdx && editEndExclusive > pBreakIdx;
      const deletesAllTitleText =
        pBreakIdx > pStart && editStart <= pStart && editEndExclusive >= pBreakIdx;
      if (deletesParaBreak || deletesAllTitleText) {
        return true;
      }
    }
  }

  return false;
}
