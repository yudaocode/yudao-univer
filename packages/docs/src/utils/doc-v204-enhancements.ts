import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ISectionBreak,
  type ITable,
  type ITableCell,
  type ITableRow,
  type ITextRun,
  type ITextStyle,
  NumberUnitType,
  TableAlignmentType,
  TableRowHeightRule,
  TableTextWrapType,
  Tools,
} from '@univerjs/core';
import type {
  DocCalloutPreset,
  DocEmbeddedShapeKind,
  DocInlineFormulaFormat,
  IDocBookmark,
  IDocCalloutBlock,
  IDocEmbeddedChart,
  IDocEmbeddedShape,
  IDocInlineFormula,
  IDocInsertBookmarkSpec,
  IDocInsertCalloutSpec,
  IDocInsertInlineFormulaSpec,
  IDocInsertQuoteSpec,
  IDocLatexFormulaSpec,
  IDocQuoteBlock,
  IDocRepeatingSectionSpec,
  IDocSmartArtSpec,
  IDocTableOfContentsEntry,
  IDocTableOfContentsSpec,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
import { renderDocChartToSvgDataUri, renderDocShapeToSvgDataUri } from './doc-charts-and-shapes';
import { layoutLatexFormulaWidget } from './doc-latex-engine';
import {
  evaluateLiveDocFormula,
  formatLiveFormulaDisplay,
  listDocIndexEntries,
} from './doc-live-formula-and-index';
import { getCollapsedHeadingsFromSnapshot } from './doc-layout-and-typography';
import {
  listDocCaptions,
  listDocCrossRefs,
  listDocFields,
  renderSmartArtToSvgDataUri,
} from './doc-smartart-and-fields';
import {
  evaluateSafeDocExpression,
  extractDocCatalog,
  listDocSdtControls,
  numberToChineseUpperMoney,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  resolvePathValue,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';

// ============================================================================
// Shared Multi-Paragraph Body Splice Helper (1-to-1 `\r` <-> `IParagraph`)
// ============================================================================

export function clampSafeInsertOffset(body: IDocumentBody, rawOffset?: number): number {
  const maxOffset = Math.max(0, body.dataStream.length - 2);
  let insertAt =
    typeof rawOffset === 'number' ? Math.min(Math.max(0, rawOffset), maxOffset) : maxOffset;
  for (const existing of body.customRanges ?? []) {
    if (insertAt > existing.startIndex && insertAt <= existing.endIndex) {
      insertAt = Math.min(existing.endIndex + 1, maxOffset);
    }
  }
  return insertAt;
}

/**
 * Splices `[start, endInclusive]` with `replacementStream` (which may contain internal `\r` paragraph breaks),
 * removing superseded internal `IParagraph` entries in `[start, endInclusive]` and creating matching `IParagraph`
 * entries for every `\r` inside `replacementStream`.
 */
export function spliceMultiParagraphBodySpan(
  sourceBody: IDocumentBody,
  start: number,
  endInclusive: number,
  replacementStream: string,
  options?: {
    targetRangeId?: string;
    updatedRangeProperties?: Record<string, unknown>;
    textStyle?: ITextStyle;
    paragraphStyle?: Record<string, unknown>;
  }
): IDocumentBody {
  const oldLen = endInclusive >= start ? endInclusive - start + 1 : 0;
  const newLen = replacementStream.length;
  const delta = newLen - oldLen;

  const body = Tools.deepClone(sourceBody);
  body.dataStream =
    body.dataStream.slice(0, start) +
    replacementStream +
    body.dataStream.slice(start + oldLen);

  // Collect `\r` positions inside `replacementStream`
  const insertedParas: IParagraph[] = [];
  for (let i = 0; i < replacementStream.length; i++) {
    if (replacementStream[i] === DataStreamTreeTokenType.PARAGRAPH) {
      insertedParas.push({
        startIndex: start + i,
        paragraphId: `p_mp_${generateRandomId(6)}`,
        ...(options?.paragraphStyle ? { paragraphStyle: Tools.deepClone(options.paragraphStyle) as any } : {}),
      });
    }
  }

  const keptParas: IParagraph[] = [];
  for (const p of body.paragraphs ?? []) {
    if (oldLen > 0 && p.startIndex >= start && p.startIndex <= endInclusive) {
      // Removed old internal `\r`
      continue;
    }
    if (p.startIndex >= start + oldLen) {
      keptParas.push({ ...p, startIndex: p.startIndex + delta });
    } else {
      keptParas.push(p);
    }
  }
  body.paragraphs = [...keptParas, ...insertedParas].sort((a, b) => a.startIndex - b.startIndex);

  if (body.sectionBreaks) {
    body.sectionBreaks = body.sectionBreaks.map((s) => ({
      ...s,
      startIndex: s.startIndex >= start + oldLen ? s.startIndex + delta : s.startIndex,
    }));
  }

  if (body.customBlocks) {
    body.customBlocks = body.customBlocks.map((b) => ({
      ...b,
      startIndex: b.startIndex >= start + oldLen ? b.startIndex + delta : b.startIndex,
    }));
  }

  if (body.tables) {
    body.tables = body.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex >= start + oldLen ? t.startIndex + delta : t.startIndex,
      endIndex: t.endIndex > start ? t.endIndex + delta : t.endIndex,
    }));
  }

  if (body.columnGroups) {
    body.columnGroups = body.columnGroups.map((cg) => ({
      ...cg,
      startIndex: cg.startIndex >= start + oldLen ? cg.startIndex + delta : cg.startIndex,
      endIndex: cg.endIndex >= start ? cg.endIndex + delta : cg.endIndex,
    }));
  }

  if (body.blockRanges) {
    body.blockRanges = body.blockRanges.map((br) => ({
      ...br,
      startIndex: br.startIndex >= start + oldLen ? br.startIndex + delta : br.startIndex,
      endIndex: br.endIndex >= start ? br.endIndex + delta : br.endIndex,
    }));
  }

  if (body.customRanges) {
    body.customRanges = body.customRanges.map((r) => {
      if (options?.targetRangeId && r.rangeId === options.targetRangeId) {
        return {
          ...r,
          startIndex: start,
          endIndex: start + Math.max(0, newLen - 1),
          properties: options.updatedRangeProperties ?? r.properties,
        };
      }
      if (r.startIndex >= start + oldLen) {
        return {
          ...r,
          startIndex: r.startIndex + delta,
          endIndex: r.endIndex + delta,
        };
      }
      if (
        oldLen > 0
          ? r.startIndex <= start && r.endIndex >= endInclusive
          : start > r.startIndex && start <= r.endIndex
      ) {
        return {
          ...r,
          endIndex: r.endIndex + delta,
        };
      }
      return r;
    });
  }

  const shiftedRuns: ITextRun[] = [];
  for (const run of body.textRuns ?? []) {
    if (run.ed <= start) {
      shiftedRuns.push(run);
    } else if (run.st >= start + oldLen) {
      shiftedRuns.push({
        ...run,
        st: run.st + delta,
        ed: run.ed + delta,
      });
    } else {
      if (run.st < start) {
        shiftedRuns.push({ ...run, ed: start });
      }
      if (!options?.textStyle && newLen > 0) {
        shiftedRuns.push({ ...run, st: start, ed: start + newLen });
      }
      if (run.ed > start + oldLen) {
        shiftedRuns.push({ ...run, st: start + newLen, ed: run.ed + delta });
      }
    }
  }

  if (options?.textStyle && newLen > 0) {
    // Emit non-CR runs so `\r` breaks stay clean
    let segStart = 0;
    for (let i = 0; i <= replacementStream.length; i++) {
      if (i === replacementStream.length || replacementStream[i] === DataStreamTreeTokenType.PARAGRAPH) {
        if (i > segStart) {
          shiftedRuns.push({
            st: start + segStart,
            ed: start + i,
            ts: Tools.deepClone(options.textStyle),
          });
        }
        segStart = i + 1;
      }
    }
  }

  shiftedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  body.textRuns = shiftedRuns.filter((r) => r.ed > r.st);

  return body;
}

/**
 * Inserts a standalone styled block paragraph into `sourceBody` at `rawOffset`, wrapping the block text
 * with a `CustomRange` so `RichTextEditingMutation` Undo/Redo preserves full block metadata.
 */
function insertStandaloneBlockParagraph(
  sourceBody: IDocumentBody,
  rawOffset: number | undefined,
  displayText: string,
  rangeId: string,
  rangeType: CustomRangeType,
  rangeProperties: Record<string, unknown>,
  textStyle: ITextStyle,
  paragraphStyle: Record<string, unknown>
): { body: IDocumentBody; startIndex: number; endIndex: number; cursorAfter: number } {
  const safeText = (displayText || ' ').replace(/[\r\n]/g, ' ');
  const insertAt = clampSafeInsertOffset(sourceBody, rawOffset);

  const sortedParas = [...(sourceBody.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostParaIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostPara = hostParaIdx >= 0 ? sortedParas[hostParaIdx] : undefined;
  const hostParaStart = hostParaIdx > 0 ? sortedParas[hostParaIdx - 1].startIndex + 1 : 0;

  const needsLeadingBreak = insertAt > hostParaStart;
  const streamChunk = needsLeadingBreak
    ? `${DataStreamTreeTokenType.PARAGRAPH}${safeText}`
    : `${safeText}${DataStreamTreeTokenType.PARAGRAPH}`;

  const body = spliceMultiParagraphBodySpan(sourceBody, insertAt, insertAt - 1, streamChunk, {
    textStyle,
  });

  const textStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const textEndInclusive = textStart + safeText.length - 1;
  const blockCrOffset = textStart + safeText.length;

  // Apply `paragraphStyle` to the `\r` terminating this block paragraph
  if (body.paragraphs) {
    body.paragraphs = body.paragraphs.map((p) =>
      p.startIndex === blockCrOffset
        ? {
            ...p,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              ...Tools.deepClone(paragraphStyle),
            } as any,
          }
        : p
    );
  }

  if (needsLeadingBreak && hostPara && body.paragraphs) {
    // When splitting a non-empty paragraph at `insertAt`, the newly inserted `\r` at `insertAt`
    // terminates the preceding text; keep the preceding paragraph's original style on `insertAt`
    const prevStyle = hostPara.paragraphStyle;
    body.paragraphs = body.paragraphs.map((p) =>
      p.startIndex === insertAt && prevStyle ? { ...p, paragraphStyle: Tools.deepClone(prevStyle) } : p
    );
  }

  if (!body.customRanges) body.customRanges = [];
  body.customRanges.push({
    rangeId,
    rangeType,
    startIndex: textStart,
    endIndex: textEndInclusive,
    properties: Tools.deepClone(rangeProperties),
  });
  body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  return {
    body,
    startIndex: textStart,
    endIndex: textEndInclusive,
    cursorAfter: Math.min(Math.max(0, body.dataStream.length - 2), textEndInclusive + 2),
  };
}

function removeStandaloneBlockRangeFromBody(sourceBody: IDocumentBody, rangeId: string): IDocumentBody | null {
  const target = (sourceBody.customRanges ?? []).find((r) => r.rangeId === rangeId);
  if (!target) return null;

  let removeStart = target.startIndex;
  let removeEnd = target.endIndex;
  const stream = sourceBody.dataStream;

  // Also consume one adjacent `\r` if this block owns its own dedicated paragraph line
  const prevIsLineStart = removeStart === 0 || stream[removeStart - 1] === DataStreamTreeTokenType.PARAGRAPH;
  const nextIsCr = stream[removeEnd + 1] === DataStreamTreeTokenType.PARAGRAPH;
  const totalCrCount = (sourceBody.paragraphs ?? []).length;

  if (prevIsLineStart && nextIsCr && totalCrCount > 1) {
    removeEnd += 1;
  } else if (!prevIsLineStart && removeStart > 0 && stream[removeStart - 1] === DataStreamTreeTokenType.PARAGRAPH && totalCrCount > 1) {
    removeStart -= 1;
  }

  const nextBody = spliceMultiParagraphBodySpan(sourceBody, removeStart, removeEnd, '');
  nextBody.customRanges = (nextBody.customRanges ?? []).filter((r) => r.rangeId !== rangeId);
  return nextBody;
}

// ============================================================================
// 1. Callout Blocks & Quote Blocks (`IDocCalloutBlock` & `IDocQuoteBlock`)
// ============================================================================

export function resolveCalloutPresetTheme(
  preset: DocCalloutPreset = 'info',
  overrides?: {
    title?: string;
    backgroundColor?: string;
    borderColor?: string;
    textColor?: string;
  }
): {
  defaultLabel: string;
  effectiveTitle: string;
  backgroundColor: string;
  borderColor: string;
  textColor: string;
} {
  const presetMap: Record<
    DocCalloutPreset,
    { label: string; bg: string; border: string; text: string }
  > = {
    info: { label: '[提示]', bg: '#F3F5FF', border: '#2C53F1', text: '#1B1C1F' },
    warning: { label: '[注意]', bg: '#F9FAFB', border: '#4E5565', text: '#1B1C1F' },
    success: { label: '[合规]', bg: '#F3F5FF', border: '#2C53F1', text: '#1B1C1F' },
    danger: { label: '[重要]', bg: '#F9FAFB', border: '#31363F', text: '#1B1C1F' },
    neutral: { label: '[说明]', bg: '#EEEFF1', border: '#7D8698', text: '#31363F' },
  };
  const base = presetMap[preset] ?? presetMap.info;
  const effectiveTitle = overrides?.title !== undefined ? overrides.title : base.label;
  return {
    defaultLabel: base.label,
    effectiveTitle,
    backgroundColor: overrides?.backgroundColor || base.bg,
    borderColor: overrides?.borderColor || base.border,
    textColor: overrides?.textColor || base.text,
  };
}

export function formatCalloutDisplayText(block: Pick<IDocCalloutBlock, 'preset' | 'title' | 'text'>): string {
  const theme = resolveCalloutPresetTheme(block.preset, { title: block.title });
  const prefix = theme.effectiveTitle.trim();
  const bodyText = (block.text ?? '').replace(/[\r\n]/g, ' ').trim();
  return prefix ? `${prefix} ${bodyText}` : bodyText || prefix || '[提示]';
}

export function insertCalloutIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertCalloutSpec,
  offset?: number
): { snapshot: IDocumentData; callout: IDocCalloutBlock; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const id = spec.id || `callout_${generateRandomId(6)}`;
  const preset: DocCalloutPreset = spec.preset ?? 'info';
  const theme = resolveCalloutPresetTheme(preset, spec);

  const callout: IDocCalloutBlock = {
    id,
    preset,
    title: spec.title !== undefined ? spec.title : theme.defaultLabel,
    text: spec.text,
    backgroundColor: theme.backgroundColor,
    borderColor: theme.borderColor,
    textColor: theme.textColor,
  };

  const display = formatCalloutDisplayText(callout);
  const inserted = insertStandaloneBlockParagraph(
    nextSnapshot.body!,
    offset,
    display,
    id,
    CustomRangeType.CUSTOM,
    {
      yudaoBlockKind: 'callout',
      callout: Tools.deepClone(callout),
    },
    {
      cl: { rgb: theme.textColor },
      bg: { rgb: theme.backgroundColor },
      fs: 10.5,
    },
    {
      indentStart: { v: 12 },
      spaceAbove: { v: 4 },
      spaceBelow: { v: 4 },
      yudaoCalloutId: id,
    }
  );

  callout.startIndex = inserted.startIndex;
  callout.endIndex = inserted.endIndex;
  nextSnapshot.body = inserted.body;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextCallouts = [...(meta.callouts ?? []).filter((c) => c.id !== id), callout];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    callouts: nextCallouts,
  });

  return {
    snapshot: nextSnapshot,
    callout,
    endOffset: inserted.cursorAfter,
  };
}

export function updateCalloutInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: Partial<Omit<IDocCalloutBlock, 'id'>>
): { snapshot: IDocumentData; callout: IDocCalloutBlock } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const currentList = listDocCallouts(nextSnapshot);
  const existing = currentList.find((c) => c.id === id);
  if (!existing) return null;

  const nextPreset = patch.preset ?? existing.preset;
  const mergedRaw = {
    ...existing,
    ...patch,
    id,
    preset: nextPreset,
  };
  const theme = resolveCalloutPresetTheme(nextPreset, {
    title: mergedRaw.title,
    backgroundColor:
      patch.backgroundColor ?? (patch.preset && patch.preset !== existing.preset ? undefined : existing.backgroundColor),
    borderColor:
      patch.borderColor ?? (patch.preset && patch.preset !== existing.preset ? undefined : existing.borderColor),
    textColor:
      patch.textColor ?? (patch.preset && patch.preset !== existing.preset ? undefined : existing.textColor),
  });

  const updated: IDocCalloutBlock = {
    id,
    preset: nextPreset,
    title: mergedRaw.title,
    text: mergedRaw.text,
    backgroundColor: theme.backgroundColor,
    borderColor: theme.borderColor,
    textColor: theme.textColor,
  };

  const range = (body.customRanges ?? []).find((r) => r.rangeId === id);
  if (range) {
    const nextDisplay = formatCalloutDisplayText(updated);
    updated.startIndex = range.startIndex;
    updated.endIndex = range.startIndex + Math.max(0, nextDisplay.length - 1);
    nextSnapshot.body = spliceDocumentBodySpan(
      body,
      range.startIndex,
      range.endIndex,
      nextDisplay,
      {
        targetRangeId: id,
        updatedRangeProperties: {
          yudaoBlockKind: 'callout',
          callout: Tools.deepClone(updated),
        },
        textStyle: {
          cl: { rgb: updated.textColor! },
          bg: { rgb: updated.backgroundColor! },
          fs: 10.5,
        },
      }
    );
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    callouts: (meta.callouts ?? currentList).map((c) => (c.id === id ? updated : c)),
  });

  return { snapshot: nextSnapshot, callout: updated };
}

export function removeCalloutFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const existing = listDocCallouts(nextSnapshot).find((c) => c.id === id);
  if (!existing) return null;

  const removedBody = removeStandaloneBlockRangeFromBody(body, id);
  if (removedBody) {
    nextSnapshot.body = removedBody;
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    callouts: (meta.callouts ?? []).filter((c) => c.id !== id),
  });
  return nextSnapshot;
}

export function listDocCallouts(snapshot: Partial<IDocumentData> | null | undefined): IDocCalloutBlock[] {
  const body = snapshot?.body;
  const fromRanges: IDocCalloutBlock[] = [];
  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'callout' && props.callout) {
      fromRanges.push({
        ...(Tools.deepClone(props.callout) as IDocCalloutBlock),
        id: r.rangeId,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }
  if (fromRanges.length > 0) {
    return fromRanges.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
  }
  // If body has customRanges array managed by live editor, check whether metadata callouts have startIndex (i.e. were body-managed and undone)
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return (meta.callouts ?? []).filter((c) => c.startIndex === undefined);
}

export function formatQuoteDisplayText(quote: Pick<IDocQuoteBlock, 'text' | 'citation'>): string {
  const cleanText = (quote.text ?? '').replace(/[\r\n]/g, ' ').trim();
  const cleanCit = (quote.citation ?? '').replace(/[\r\n]/g, ' ').trim();
  return cleanCit ? `${cleanText} — ${cleanCit}` : cleanText || '引用内容';
}

export function insertQuoteIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertQuoteSpec,
  offset?: number
): { snapshot: IDocumentData; quote: IDocQuoteBlock; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const id = spec.id || `quote_${generateRandomId(6)}`;
  const lineColor = spec.lineColor || '#2C53F1';
  const textColor = spec.textColor || '#4E5565';

  const quote: IDocQuoteBlock = {
    id,
    text: spec.text,
    ...(spec.citation !== undefined ? { citation: spec.citation } : {}),
    lineColor,
    textColor,
  };

  const display = formatQuoteDisplayText(quote);
  const inserted = insertStandaloneBlockParagraph(
    nextSnapshot.body!,
    offset,
    display,
    id,
    CustomRangeType.CUSTOM,
    {
      yudaoBlockKind: 'quote',
      quote: Tools.deepClone(quote),
    },
    {
      cl: { rgb: textColor },
      it: 1,
      fs: 10.5,
    },
    {
      indentStart: { v: 24 },
      spaceAbove: { v: 4 },
      spaceBelow: { v: 4 },
      yudaoQuoteId: id,
    }
  );

  quote.startIndex = inserted.startIndex;
  quote.endIndex = inserted.endIndex;
  nextSnapshot.body = inserted.body;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    quotes: [...(meta.quotes ?? []).filter((q) => q.id !== id), quote],
  });

  return {
    snapshot: nextSnapshot,
    quote,
    endOffset: inserted.cursorAfter,
  };
}

export function updateQuoteInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: Partial<Omit<IDocQuoteBlock, 'id'>>
): { snapshot: IDocumentData; quote: IDocQuoteBlock } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const currentList = listDocQuotes(nextSnapshot);
  const existing = currentList.find((q) => q.id === id);
  if (!existing) return null;

  const updated: IDocQuoteBlock = {
    ...existing,
    ...patch,
    id,
    lineColor: patch.lineColor || existing.lineColor || '#2C53F1',
    textColor: patch.textColor || existing.textColor || '#4E5565',
  };

  const range = (body.customRanges ?? []).find((r) => r.rangeId === id);
  if (range) {
    const nextDisplay = formatQuoteDisplayText(updated);
    updated.startIndex = range.startIndex;
    updated.endIndex = range.startIndex + Math.max(0, nextDisplay.length - 1);
    nextSnapshot.body = spliceDocumentBodySpan(
      body,
      range.startIndex,
      range.endIndex,
      nextDisplay,
      {
        targetRangeId: id,
        updatedRangeProperties: {
          yudaoBlockKind: 'quote',
          quote: Tools.deepClone(updated),
        },
        textStyle: {
          cl: { rgb: updated.textColor! },
          it: 1,
          fs: 10.5,
        },
      }
    );
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    quotes: (meta.quotes ?? currentList).map((q) => (q.id === id ? updated : q)),
  });

  return { snapshot: nextSnapshot, quote: updated };
}

export function removeQuoteFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const existing = listDocQuotes(nextSnapshot).find((q) => q.id === id);
  if (!existing) return null;

  const removedBody = removeStandaloneBlockRangeFromBody(body, id);
  if (removedBody) {
    nextSnapshot.body = removedBody;
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    quotes: (meta.quotes ?? []).filter((q) => q.id !== id),
  });
  return nextSnapshot;
}

export function listDocQuotes(snapshot: Partial<IDocumentData> | null | undefined): IDocQuoteBlock[] {
  const body = snapshot?.body;
  const fromRanges: IDocQuoteBlock[] = [];
  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'quote' && props.quote) {
      fromRanges.push({
        ...(Tools.deepClone(props.quote) as IDocQuoteBlock),
        id: r.rangeId,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }
  if (fromRanges.length > 0) {
    return fromRanges.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
  }
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return (meta.quotes ?? []).filter((q) => q.startIndex === undefined);
}

// ============================================================================
// 2. Inline Drawing Helpers for LaTeX Formulas, Charts & Shapes (Undo/Redo-safe)
// ============================================================================

export function attachDrawingMetaRangeOnBody(
  body: IDocumentBody,
  blockId: string,
  insertOffset: number,
  blockKind:
    | 'latexFormula'
    | 'docChart'
    | 'docShape'
    | 'smartArt'
    | 'labelBadge'
    | 'styledSeparator'
    | 'embedBlock',
  spec: unknown
): void {
  if (!body.customRanges) body.customRanges = [];
  const metaRangeId = `drw_meta_${blockId}`;
  body.customRanges = body.customRanges.filter((r) => r.rangeId !== metaRangeId);
  body.customRanges.push({
    rangeId: metaRangeId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: insertOffset,
    endIndex: insertOffset,
    wholeEntity: true,
    properties: {
      yudaoBlockKind: blockKind,
      blockId,
      spec: Tools.deepClone(spec),
    },
  });
  body.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
}

export function removeInlineDrawingBlockFromBody(
  sourceBody: IDocumentBody,
  blockId: string
): IDocumentBody | null {
  const blk = (sourceBody.customBlocks ?? []).find((b) => b.blockId === blockId);
  if (!blk) return null;

  const pos = blk.startIndex;
  const nextBody = Tools.deepClone(sourceBody);
  nextBody.dataStream = nextBody.dataStream.slice(0, pos) + nextBody.dataStream.slice(pos + 1);

  if (nextBody.paragraphs) {
    nextBody.paragraphs = nextBody.paragraphs.map((p) => ({
      ...p,
      startIndex: p.startIndex > pos ? p.startIndex - 1 : p.startIndex,
    }));
  }
  if (nextBody.sectionBreaks) {
    nextBody.sectionBreaks = nextBody.sectionBreaks.map((s) => ({
      ...s,
      startIndex: s.startIndex > pos ? s.startIndex - 1 : s.startIndex,
    }));
  }
  if (nextBody.tables) {
    nextBody.tables = nextBody.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex > pos ? t.startIndex - 1 : t.startIndex,
      endIndex: t.endIndex > pos ? t.endIndex - 1 : t.endIndex,
    }));
  }
  nextBody.customBlocks = (nextBody.customBlocks ?? [])
    .filter((b) => b.blockId !== blockId)
    .map((b) => ({
      ...b,
      startIndex: b.startIndex > pos ? b.startIndex - 1 : b.startIndex,
    }));

  nextBody.customRanges = (nextBody.customRanges ?? [])
    .filter((r) => r.rangeId !== `drw_meta_${blockId}`)
    .map((r) => {
      if (r.startIndex > pos) {
        return { ...r, startIndex: r.startIndex - 1, endIndex: r.endIndex - 1 };
      }
      if (r.startIndex <= pos && r.endIndex >= pos) {
        return { ...r, endIndex: Math.max(r.startIndex, r.endIndex - 1) };
      }
      return r;
    });

  if (nextBody.textRuns) {
    nextBody.textRuns = nextBody.textRuns
      .map((tr) => {
        if (tr.ed <= pos) return tr;
        if (tr.st > pos) return { ...tr, st: tr.st - 1, ed: tr.ed - 1 };
        return { ...tr, ed: tr.ed - 1 };
      })
      .filter((tr) => tr.ed > tr.st);
  }

  return nextBody;
}

export function listLiveLatexFormulas(snapshot: Partial<IDocumentData> | null | undefined): IDocLatexFormulaSpec[] {
  const body = snapshot?.body;
  const liveBlockIds = new Set((body?.customBlocks ?? []).map((b) => b.blockId));
  const fromRanges = new Map<string, { order: number; spec: IDocLatexFormulaSpec }>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'latexFormula' && props.blockId && props.spec) {
      if (liveBlockIds.has(props.blockId) || props.inlineRichTextLatex === true) {
        fromRanges.set(props.blockId, {
          order: r.startIndex,
          spec: Tools.deepClone(props.spec) as IDocLatexFormulaSpec,
        });
      }
    } else if (
      props?.inlineRichTextLatex === true &&
      typeof props.latex === 'string' &&
      props.latex.trim().length > 0
    ) {
      const id = String(props.blockId || r.rangeId);
      fromRanges.set(id, {
        order: r.startIndex,
        spec: {
          id,
          latex: props.latex,
          displayMode: Boolean(props.displayMode),
        },
      });
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  for (const [id, spec] of Object.entries(meta.latexFormulas ?? {})) {
    if (!fromRanges.has(id) && (liveBlockIds.size === 0 || liveBlockIds.has(id))) {
      const blk = (body?.customBlocks ?? []).find((b) => b.blockId === id);
      fromRanges.set(id, { order: blk?.startIndex ?? 999999, spec: Tools.deepClone(spec) });
    }
  }

  return Array.from(fromRanges.values())
    .sort((a, b) => a.order - b.order)
    .map((x) => x.spec);
}

export function listLiveDocCharts(
  snapshot: Partial<IDocumentData> | null | undefined
): Array<IDocEmbeddedChart & { id: string }> {
  const body = snapshot?.body;
  const liveBlockIds = new Set((body?.customBlocks ?? []).map((b) => b.blockId));
  const fromRanges = new Map<string, { order: number; spec: IDocEmbeddedChart & { id: string } }>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'docChart' && props.blockId && props.spec) {
      if (liveBlockIds.has(props.blockId)) {
        fromRanges.set(props.blockId, {
          order: r.startIndex,
          spec: { ...(Tools.deepClone(props.spec) as IDocEmbeddedChart), id: props.blockId },
        });
      }
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  for (const [id, spec] of Object.entries(meta.docCharts ?? {})) {
    if (!fromRanges.has(id) && (liveBlockIds.size === 0 || liveBlockIds.has(id))) {
      const blk = (body?.customBlocks ?? []).find((b) => b.blockId === id);
      fromRanges.set(id, { order: blk?.startIndex ?? 999999, spec: { ...Tools.deepClone(spec), id } });
    }
  }

  return Array.from(fromRanges.values())
    .sort((a, b) => a.order - b.order)
    .map((x) => x.spec);
}

export function listLiveDocShapes(
  snapshot: Partial<IDocumentData> | null | undefined
): Array<IDocEmbeddedShape & { id: string }> {
  const body = snapshot?.body;
  const liveBlockIds = new Set((body?.customBlocks ?? []).map((b) => b.blockId));
  const fromRanges = new Map<string, { order: number; spec: IDocEmbeddedShape & { id: string } }>();

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'docShape' && props.blockId && props.spec) {
      if (liveBlockIds.has(props.blockId)) {
        fromRanges.set(props.blockId, {
          order: r.startIndex,
          spec: { ...(Tools.deepClone(props.spec) as IDocEmbeddedShape), id: props.blockId },
        });
      }
    }
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  for (const [id, spec] of Object.entries(meta.docShapes ?? {})) {
    if (!fromRanges.has(id) && (liveBlockIds.size === 0 || liveBlockIds.has(id))) {
      const blk = (body?.customBlocks ?? []).find((b) => b.blockId === id);
      fromRanges.set(id, { order: blk?.startIndex ?? 999999, spec: { ...Tools.deepClone(spec), id } });
    }
  }

  return Array.from(fromRanges.values())
    .sort((a, b) => a.order - b.order)
    .map((x) => x.spec);
}

// ============================================================================
// 3. Inline Document Data Formulas (`IDocInlineFormula`)
// ============================================================================

function buildInlineFormulaEvalContext(
  snapshot: IDocumentData,
  extraVars?: Record<string, unknown>
): Record<string, unknown> {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const ctx: Record<string, unknown> = {
    ...(meta.sampleData ? Tools.deepClone(meta.sampleData) : {}),
    ...(extraVars ? Tools.deepClone(extraVars) : {}),
  };

  const assignNested = (path: string, val: unknown) => {
    ctx[path] = val;
    if (!path.includes('.')) return;
    const parts = path.split('.').filter(Boolean);
    let cur: Record<string, unknown> = ctx;
    for (let i = 0; i < parts.length - 1; i++) {
      const k = parts[i];
      if (cur[k] == null || typeof cur[k] !== 'object') {
        cur[k] = {};
      }
      cur = cur[k] as Record<string, unknown>;
    }
    cur[parts[parts.length - 1]] = val;
  };

  for (const ctrl of listDocSdtControls(snapshot)) {
    const val = ctrl.showingPlaceholder ? 0 : ctrl.value;
    if (ctrl.tag && extraVars?.[ctrl.tag] === undefined) {
      ctx[ctrl.tag] = val;
    }
    if (ctrl.alias && ctx[ctrl.alias] === undefined) {
      ctx[ctrl.alias] = val;
    }
    if (ctrl.bindingPath && resolvePathValue(extraVars, ctrl.bindingPath) === undefined) {
      assignNested(ctrl.bindingPath, val);
    }
    ctx[ctrl.id] = val;
  }

  return ctx;
}

export function formatInlineFormulaResult(
  rawEval: string | null,
  format?: DocInlineFormulaFormat,
  decimals?: number
): string {
  if (rawEval === null) return '0';
  const num = Number(rawEval);
  const isNumeric = Number.isFinite(num) && rawEval.trim() !== '';

  if (format === 'cnmoney') {
    return isNumeric ? numberToChineseUpperMoney(num) : rawEval;
  }
  if (format === 'currency') {
    if (!isNumeric) return rawEval;
    const d = decimals ?? 2;
    return `¥${num.toFixed(d)}`;
  }
  if (format === 'percent') {
    if (!isNumeric) return rawEval;
    const d = decimals ?? 2;
    return `${(num * 100).toFixed(d)}%`;
  }
  if (isNumeric && typeof decimals === 'number') {
    return num.toFixed(decimals);
  }
  return rawEval;
}

export function insertInlineFormulaIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertInlineFormulaSpec,
  offset?: number,
  extraVars?: Record<string, unknown>
): { snapshot: IDocumentData; entry: IDocInlineFormula; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const id = spec.id || `ifml_${generateRandomId(6)}`;
  const normalizedFormula = spec.formula.trim().startsWith('=')
    ? spec.formula.trim()
    : `=${spec.formula.trim()}`;

  const { rawValue, evaluatedString } = evaluateLiveDocFormula(
    nextSnapshot,
    normalizedFormula,
    extraVars
  );
  const displayText = formatLiveFormulaDisplay(rawValue, evaluatedString, {
    format: spec.format,
    decimals: spec.decimals,
    numberFormat: spec.numberFormat,
  });

  const insertAt = clampSafeInsertOffset(body, offset);
  const nextBody = spliceDocumentBodySpan(body, insertAt, insertAt - 1, displayText, {
    textStyle: {
      cl: { rgb: '#2C53F1' },
      bg: { rgb: '#F3F5FF' },
      bl: 1,
    },
  });

  const entry: IDocInlineFormula = {
    id,
    formula: normalizedFormula,
    ...(spec.format ? { format: spec.format } : {}),
    ...(typeof spec.decimals === 'number' ? { decimals: spec.decimals } : {}),
    ...(spec.numberFormat ? { numberFormat: spec.numberFormat } : {}),
    rawValue,
    value: displayText,
    startIndex: insertAt,
    endIndex: insertAt + Math.max(0, displayText.length - 1),
  };

  if (!nextBody.customRanges) nextBody.customRanges = [];
  nextBody.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: entry.startIndex!,
    endIndex: entry.endIndex!,
    properties: {
      yudaoBlockKind: 'inlineFormula',
      spec: Tools.deepClone(entry),
    },
  });
  nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = nextBody;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    inlineFormulas: {
      ...(meta.inlineFormulas ?? {}),
      [id]: entry,
    },
  });

  return {
    snapshot: nextSnapshot,
    entry,
    endOffset: insertAt + displayText.length,
  };
}

export function recalculateInlineFormulasInPlace(
  snapshot: IDocumentData,
  extraVars?: Record<string, unknown>
): boolean {
  if (!snapshot.body) return false;
  const formulas = listDocInlineFormulas(snapshot);
  if (formulas.length === 0) return false;

  let changed = false;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const nextMap: Record<string, IDocInlineFormula> = { ...(meta.inlineFormulas ?? {}) };

  for (const fml of formulas) {
    const liveBody = snapshot.body!;
    const range = (liveBody.customRanges ?? []).find(
      (r) => r.rangeId === fml.id && (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
    );
    if (!range) continue;

    const { rawValue, evaluatedString } = evaluateLiveDocFormula(
      snapshot,
      fml.formula,
      extraVars
    );
    const nextText = formatLiveFormulaDisplay(rawValue, evaluatedString, {
      format: fml.format,
      decimals: fml.decimals,
      numberFormat: fml.numberFormat,
    });
    const currentText = liveBody.dataStream
      .slice(range.startIndex, range.endIndex + 1)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    const updatedEntry: IDocInlineFormula = {
      ...fml,
      rawValue,
      value: nextText,
      startIndex: range.startIndex,
      endIndex: range.startIndex + Math.max(0, nextText.length - 1),
    };
    nextMap[fml.id] = updatedEntry;

    if (currentText === nextText) {
      range.properties = {
        ...(range.properties ?? {}),
        yudaoBlockKind: 'inlineFormula',
        spec: Tools.deepClone(updatedEntry),
      };
      continue;
    }

    snapshot.body = spliceDocumentBodySpan(
      liveBody,
      range.startIndex,
      range.endIndex,
      nextText,
      {
        targetRangeId: fml.id,
        updatedRangeProperties: {
          yudaoBlockKind: 'inlineFormula',
          spec: Tools.deepClone(updatedEntry),
        },
        textStyle: {
          cl: { rgb: '#2C53F1' },
          bg: { rgb: '#F3F5FF' },
          bl: 1,
        },
      }
    );
    changed = true;
  }

  // Refresh indices after all splices
  for (const r of snapshot.body.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'inlineFormula' && nextMap[r.rangeId]) {
      nextMap[r.rangeId] = {
        ...nextMap[r.rangeId],
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      };
    }
  }

  writeDocTemplateMetadataToSnapshot(snapshot, {
    ...meta,
    inlineFormulas: nextMap,
  });
  return changed;
}

export function listDocInlineFormulas(snapshot: Partial<IDocumentData> | null | undefined): IDocInlineFormula[] {
  const body = snapshot?.body;
  const stream = body?.dataStream ?? '';
  const out: IDocInlineFormula[] = [];

  for (const r of body?.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'inlineFormula' && props.spec) {
      const spec = props.spec as IDocInlineFormula;
      const liveText = stream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
      out.push({
        ...Tools.deepClone(spec),
        id: r.rangeId,
        value: liveText || spec.value,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }

  return out.sort((a, b) => (a.startIndex ?? 0) - (b.startIndex ?? 0));
}

// ============================================================================
// 4. Enhanced Document Tables (Column Sort + Repeat Header + Text/Table Conversion)
// ============================================================================

function tryParseSortableDateMs(raw: string): number | null {
  const trimmed = raw.trim();
  const m = trimmed.match(
    /^(\d{4})\s*[-/年.]\s*(\d{1,2})\s*[-/月.]\s*(\d{1,2})日?(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/
  );
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]) - 1;
  const day = Number(m[3]);
  const hh = Number(m[4] ?? 0);
  const mm = Number(m[5] ?? 0);
  const ss = Number(m[6] ?? 0);
  const ts = Date.UTC(year, month, day, hh, mm, ss);
  return Number.isFinite(ts) ? ts : null;
}

function tryParseSortableNumber(raw: string): number | null {
  const cleaned = raw.replace(/[¥￥$,，\s]/g, '').trim();
  if (!cleaned) return null;
  if (cleaned.endsWith('%')) {
    const pct = Number(cleaned.slice(0, -1));
    return Number.isFinite(pct) ? pct / 100 : null;
  }
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

export function compareDocTableCellValues(
  rawA: string,
  rawB: string,
  direction: 'asc' | 'desc' = 'asc'
): number {
  const a = rawA.trim();
  const b = rawB.trim();
  if (a === b) return 0;
  if (!a) return 1;
  if (!b) return -1;

  const sign = direction === 'desc' ? -1 : 1;

  const dateA = tryParseSortableDateMs(a);
  const dateB = tryParseSortableDateMs(b);
  if (dateA !== null && dateB !== null) {
    return (dateA - dateB) * sign;
  }

  const numA = tryParseSortableNumber(a);
  const numB = tryParseSortableNumber(b);
  if (numA !== null && numB !== null) {
    return (numA - numB) * sign;
  }

  return a.localeCompare(b, 'zh-CN') * sign;
}

/**
 * Sorts body rows (`rowIndex >= headerRowCount`) of `body.tables[tableIndex]` by `columnIndex`
 * while preserving header rows and accurately shifting all cell `paragraphs`, `sectionBreaks`,
 * `textRuns`, `customRanges`, `customBlocks`, and `tableSource.tableRows`!
 */
export function sortDocTableByColumnInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  columnIndex: number,
  direction: 'asc' | 'desc' = 'asc',
  headerRowCount = 1
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef || columnIndex < 0) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  const hdrCount = Math.max(0, Math.min(headerRowCount, parsedRows.length));
  if (parsedRows.length - hdrCount <= 1) {
    return Tools.deepClone(sourceSnapshot);
  }

  const bodyRowIndices = Array.from(
    { length: parsedRows.length - hdrCount },
    (_, k) => hdrCount + k
  );

  const sortedIndices = [...bodyRowIndices].sort((idxA, idxB) => {
    const cellA = (parsedRows[idxA].cells[columnIndex]?.rawText ?? '').replace(/[\r\n\u0000-\u001F]/g, '');
    const cellB = (parsedRows[idxB].cells[columnIndex]?.rawText ?? '').replace(/[\r\n\u0000-\u001F]/g, '');
    const cmp = compareDocTableCellValues(cellA, cellB, direction);
    return cmp !== 0 ? cmp : idxA - idxB;
  });

  // Check if order is already identical
  if (sortedIndices.every((val, k) => val === bodyRowIndices[k])) {
    return Tools.deepClone(sourceSnapshot);
  }

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const stream = body.dataStream;

  const regionStart = parsedRows[hdrCount].rowStart;
  const regionEndInclusive = parsedRows[parsedRows.length - 1].rowEndInclusive;

  let rebuiltRowsStream = '';
  const rowPlacements: Array<{ oldStart: number; oldEndInclusive: number; shift: number }> = [];
  let cursor = regionStart;

  for (const oldRowIdx of sortedIndices) {
    const rSpan = parsedRows[oldRowIdx];
    const rowStr = stream.slice(rSpan.rowStart, rSpan.rowEndInclusive + 1);
    const shift = cursor - rSpan.rowStart;
    rowPlacements.push({
      oldStart: rSpan.rowStart,
      oldEndInclusive: rSpan.rowEndInclusive,
      shift,
    });
    rebuiltRowsStream += rowStr;
    cursor += rowStr.length;
  }

  nextBody.dataStream =
    stream.slice(0, regionStart) + rebuiltRowsStream + stream.slice(regionEndInclusive + 1);

  const mapOffsetInRegion = (pos: number): number => {
    if (pos < regionStart || pos > regionEndInclusive) return pos;
    for (const pl of rowPlacements) {
      if (pos >= pl.oldStart && pos <= pl.oldEndInclusive) {
        return pos + pl.shift;
      }
    }
    return pos;
  };

  if (nextBody.paragraphs) {
    nextBody.paragraphs = nextBody.paragraphs
      .map((p) => ({ ...p, startIndex: mapOffsetInRegion(p.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
  }
  if (nextBody.sectionBreaks) {
    nextBody.sectionBreaks = nextBody.sectionBreaks
      .map((s) => ({ ...s, startIndex: mapOffsetInRegion(s.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
  }
  if (nextBody.customBlocks) {
    nextBody.customBlocks = nextBody.customBlocks
      .map((b) => ({ ...b, startIndex: mapOffsetInRegion(b.startIndex) }))
      .sort((a, b) => a.startIndex - b.startIndex);
  }
  if (nextBody.customRanges) {
    nextBody.customRanges = nextBody.customRanges
      .map((r) => {
        if (r.startIndex >= regionStart && r.endIndex <= regionEndInclusive) {
          for (const pl of rowPlacements) {
            if (r.startIndex >= pl.oldStart && r.endIndex <= pl.oldEndInclusive) {
              return { ...r, startIndex: r.startIndex + pl.shift, endIndex: r.endIndex + pl.shift };
            }
          }
        }
        return r;
      })
      .sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  }

  if (nextBody.textRuns) {
    const nextRuns: ITextRun[] = [];
    for (const tr of body.textRuns ?? []) {
      if (tr.ed <= regionStart || tr.st > regionEndInclusive) {
        nextRuns.push(Tools.deepClone(tr));
        continue;
      }
      if (tr.st < regionStart) {
        nextRuns.push({ ...Tools.deepClone(tr), ed: regionStart });
      }
      for (const pl of rowPlacements) {
        const ovSt = Math.max(tr.st, pl.oldStart);
        const ovEd = Math.min(tr.ed, pl.oldEndInclusive + 1);
        if (ovEd > ovSt) {
          nextRuns.push({
            ...Tools.deepClone(tr),
            st: ovSt + pl.shift,
            ed: ovEd + pl.shift,
          });
        }
      }
      if (tr.ed > regionEndInclusive + 1) {
        nextRuns.push({ ...Tools.deepClone(tr), st: regionEndInclusive + 1 });
      }
    }
    nextRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
    nextBody.textRuns = nextRuns.filter((r) => r.ed > r.st);
  }

  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef?.tableRows && tblDef.tableRows.length >= parsedRows.length) {
    const headerDefs = tblDef.tableRows.slice(0, hdrCount);
    const sortedDefs = sortedIndices.map((oldIdx) => {
      const cloned = Tools.deepClone(tblDef.tableRows[oldIdx]);
      cloned.isFirstRow = BooleanNumber.FALSE;
      cloned.repeatHeaderRow = BooleanNumber.FALSE;
      return cloned;
    });
    tblDef.tableRows = [...headerDefs, ...sortedDefs, ...tblDef.tableRows.slice(parsedRows.length)];
  }

  return nextSnapshot;
}

export function setDocTableRepeatHeaderInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndex: number,
  headerRowCount: number
): IDocumentData | null {
  const body = sourceSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const clampedCount = Math.max(0, Math.floor(headerRowCount));
  const tblDef = nextSnapshot.tableSource?.[tblRef.tableId];
  if (tblDef?.tableRows) {
    tblDef.tableRows = tblDef.tableRows.map((row, rIdx) => ({
      ...row,
      isFirstRow: rIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      repeatHeaderRow: rIdx < clampedCount ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    }));
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextRepeatHeaders = { ...(meta.tableRepeatHeaders ?? {}) };
  if (clampedCount > 0) {
    nextRepeatHeaders[tblRef.tableId] = clampedCount;
  } else {
    delete nextRepeatHeaders[tblRef.tableId];
  }
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tableRepeatHeaders: nextRepeatHeaders,
  });

  return nextSnapshot;
}

export function resolveTableHeaderRowCount(
  snapshot: Partial<IDocumentData> | null | undefined,
  tableId: string
): number {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const explicitCount = meta.tableRepeatHeaders?.[tableId];
  if (typeof explicitCount === 'number') {
    return Math.max(0, explicitCount);
  }
  const rows = snapshot?.tableSource?.[tableId]?.tableRows ?? [];
  let count = 0;
  for (const r of rows) {
    if (r.repeatHeaderRow === BooleanNumber.TRUE) count++;
    else break;
  }
  return count;
}

export function convertTextToDocTableInSnapshot(
  sourceSnapshot: IDocumentData,
  text: string,
  delimiter?: string,
  offset?: number
): { snapshot: IDocumentData; tableId: string; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const normalized = (text ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const rawLines = normalized.split('\n');
  while (rawLines.length > 1 && rawLines[rawLines.length - 1].trim() === '') {
    rawLines.pop();
  }
  if (rawLines.length === 0 || (rawLines.length === 1 && rawLines[0] === '')) {
    return null;
  }

  const effectiveDelim =
    delimiter !== undefined && delimiter !== ''
      ? delimiter
      : normalized.includes('\t')
        ? '\t'
        : normalized.includes('|')
          ? '|'
          : normalized.includes(',')
            ? ','
            : '\t';

  const matrix = rawLines.map((ln) => ln.split(effectiveDelim).map((cell) => cell.trim()));
  const colCount = Math.max(1, ...matrix.map((r) => r.length));
  const paddedRows = matrix.map((r) =>
    Array.from({ length: colCount }, (_, c) => r[c] ?? '')
  );

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(nextBody, offset);
  const tableId = `tbl_${generateRandomId(6)}`;
  const colW = Math.floor(460 / colCount);

  let tblStream: string = DataStreamTreeTokenType.TABLE_START;
  const newParas: IParagraph[] = [];
  const newSections: ISectionBreak[] = [];
  const newRuns: ITextRun[] = [];
  const tableRows: ITableRow[] = [];
  const border = {
    color: { rgb: '#E3E5EA' },
    width: { v: 1, u: NumberUnitType.POINT },
  };

  paddedRows.forEach((rowCells, rIdx) => {
    tblStream += DataStreamTreeTokenType.TABLE_ROW_START;
    const cellDefs: ITableCell[] = [];
    for (let cIdx = 0; cIdx < colCount; cIdx++) {
      const cellText = rowCells[cIdx];
      tblStream += DataStreamTreeTokenType.TABLE_CELL_START;
      const st = insertAt + tblStream.length;
      tblStream += cellText;
      const ed = insertAt + tblStream.length;
      if (rIdx === 0 && ed > st) {
        newRuns.push({
          st,
          ed,
          ts: { bl: 1, cl: { rgb: '#1B1C1F' } },
        });
      }
      const pPos = insertAt + tblStream.length;
      tblStream += DataStreamTreeTokenType.PARAGRAPH;
      newParas.push({
        startIndex: pPos,
        paragraphId: `p_tc_${generateRandomId(6)}`,
      });
      const sPos = insertAt + tblStream.length;
      tblStream += DataStreamTreeTokenType.SECTION_BREAK;
      newSections.push({
        startIndex: sPos,
        sectionId: `s_tc_${generateRandomId(6)}`,
      });
      tblStream += DataStreamTreeTokenType.TABLE_CELL_END;

      cellDefs.push({
        margin: {
          start: { v: 8, u: NumberUnitType.POINT },
          end: { v: 8, u: NumberUnitType.POINT },
          top: { v: 4, u: NumberUnitType.POINT },
          bottom: { v: 4, u: NumberUnitType.POINT },
        },
        rowSpan: 1,
        columnSpan: 1,
        ...(rIdx === 0 ? { backgroundColor: { rgb: '#F9FAFB' } } : {}),
        borderTop: border,
        borderBottom: border,
        borderLeft: border,
        borderRight: border,
      });
    }
    tblStream += DataStreamTreeTokenType.TABLE_ROW_END;
    tableRows.push({
      tableCells: cellDefs,
      trHeight: {
        val: { v: 24, u: NumberUnitType.POINT },
        hRule: TableRowHeightRule.AT_LEAST,
      },
      isFirstRow: rIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      repeatHeaderRow: rIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    });
  });

  tblStream += DataStreamTreeTokenType.TABLE_END;
  const delta = tblStream.length;

  nextBody.dataStream =
    nextBody.dataStream.slice(0, insertAt) + tblStream + nextBody.dataStream.slice(insertAt);

  nextBody.paragraphs = [
    ...(nextBody.paragraphs ?? []).filter((p) => p.startIndex < insertAt),
    ...newParas,
    ...(nextBody.paragraphs ?? [])
      .filter((p) => p.startIndex >= insertAt)
      .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  nextBody.sectionBreaks = [
    ...(nextBody.sectionBreaks ?? []).filter((s) => s.startIndex < insertAt),
    ...newSections,
    ...(nextBody.sectionBreaks ?? [])
      .filter((s) => s.startIndex >= insertAt)
      .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (nextBody.customBlocks) {
    nextBody.customBlocks = nextBody.customBlocks.map((b) => ({
      ...b,
      startIndex: b.startIndex >= insertAt ? b.startIndex + delta : b.startIndex,
    }));
  }

  if (nextBody.customRanges) {
    nextBody.customRanges = nextBody.customRanges.map((r) => {
      if (r.startIndex >= insertAt) {
        return { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta };
      }
      if (insertAt > r.startIndex && insertAt <= r.endIndex) {
        return { ...r, endIndex: r.endIndex + delta };
      }
      return r;
    });
  }

  const shiftedTables = (nextBody.tables ?? []).map((t) => ({
    ...t,
    startIndex: t.startIndex >= insertAt ? t.startIndex + delta : t.startIndex,
    endIndex: t.endIndex > insertAt ? t.endIndex + delta : t.endIndex,
  }));
  shiftedTables.push({
    tableId,
    startIndex: insertAt,
    endIndex: insertAt + delta,
  });
  shiftedTables.sort((a, b) => a.startIndex - b.startIndex);
  nextBody.tables = shiftedTables;

  const shiftedRuns: ITextRun[] = [];
  for (const run of nextBody.textRuns ?? []) {
    if (run.ed <= insertAt) {
      shiftedRuns.push(run);
    } else if (run.st >= insertAt) {
      shiftedRuns.push({ ...run, st: run.st + delta, ed: run.ed + delta });
    } else {
      shiftedRuns.push({ ...run, ed: insertAt });
      shiftedRuns.push({ ...run, st: insertAt + delta, ed: run.ed + delta });
    }
  }
  shiftedRuns.push(...newRuns);
  shiftedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  nextBody.textRuns = shiftedRuns.filter((r) => r.ed > r.st);

  if (!nextSnapshot.tableSource) nextSnapshot.tableSource = {};
  const tblDef: ITable = {
    tableId,
    tableRows,
    tableColumns: Array.from({ length: colCount }, () => ({
      size: { width: { v: colW, u: NumberUnitType.POINT }, type: 0 as any },
    })),
    align: TableAlignmentType.START,
    indent: { v: 0, u: NumberUnitType.POINT },
    textWrap: TableTextWrapType.NONE,
    position: {
      positionH: { relativeFrom: 0 as any, posOffset: 0 },
      positionV: { relativeFrom: 0 as any, posOffset: 0 },
    },
    dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
    size: {
      width: { v: colW * colCount, u: NumberUnitType.POINT },
      type: 0 as any,
    },
  };
  nextSnapshot.tableSource[tableId] = tblDef;

  return {
    snapshot: nextSnapshot,
    tableId,
    endOffset: insertAt + delta,
  };
}

export function convertDocTableToText(
  snapshot: Partial<IDocumentData> | null | undefined,
  tableIndex: number,
  delimiter = '\t'
): string {
  const body = snapshot?.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return '';

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  return parsedRows
    .map((r) =>
      r.cells
        .map((c) => c.rawText.replace(/[\r\n\u0000-\u001F]/g, '').trim())
        .join(delimiter)
    )
    .join('\n');
}

// ============================================================================
// 5. Repeating Section SDT (`repeatingSection`)
// ============================================================================

const REPEAT_TOKEN_RE = /(?:\$|#)\{([#a-zA-Z0-9_\u4e00-\u9fa5.[\]-]+)\}/g;

export function expandRepeatingSectionTemplate(
  templateText: string,
  bindingPath: string,
  items: unknown[],
  rootData: Record<string, unknown>,
  emptyText = ''
): string {
  if (!Array.isArray(items) || items.length === 0) {
    return emptyText;
  }

  const listShortName = bindingPath.split('.').pop() || bindingPath;

  const expandedItems = items.map((rawItem, idx) => {
    return templateText.replace(REPEAT_TOKEN_RE, (fullMatch, rawToken: string) => {
      const cleanTok = rawToken.replace(/^#/, '').trim();
      if (cleanTok === '_index' || cleanTok === 'index') {
        return String(idx + 1);
      }
      if (cleanTok === '_item' || cleanTok === 'value') {
        return rawItem != null && typeof rawItem !== 'object' ? String(rawItem) : fullMatch;
      }

      // Strip leading `${bindingPath}.` or `${listShortName}.` if present
      let itemSubPath = cleanTok;
      if (cleanTok.startsWith(`${bindingPath}.`)) {
        itemSubPath = cleanTok.slice(bindingPath.length + 1);
      } else if (cleanTok.startsWith(`${listShortName}.`)) {
        itemSubPath = cleanTok.slice(listShortName.length + 1);
      }

      if (itemSubPath === '_index' || itemSubPath === 'index') {
        return String(idx + 1);
      }

      if (rawItem != null && typeof rawItem === 'object') {
        const fromItem = resolvePathValue(rawItem as Record<string, unknown>, itemSubPath);
        if (fromItem !== undefined && fromItem !== null && typeof fromItem !== 'object') {
          return String(fromItem);
        }
      } else if (rawItem != null && itemSubPath === cleanTok) {
        return String(rawItem);
      }

      const fromRoot = resolvePathValue(rootData, cleanTok);
      if (fromRoot !== undefined && fromRoot !== null && typeof fromRoot !== 'object') {
        return String(fromRoot);
      }

      return '';
    });
  });

  return expandedItems.join(DataStreamTreeTokenType.PARAGRAPH);
}

// ============================================================================
// 6. Bookmarks (`<w:bookmarkStart>` / `<w:bookmarkEnd>`)
// ============================================================================

export function insertBookmarkIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertBookmarkSpec
): { snapshot: IDocumentData; bookmark: IDocBookmark } | null {
  const body = sourceSnapshot.body;
  if (!body || !spec.name?.trim()) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const maxBodyOffset = Math.max(0, nextBody.dataStream.length - 2);
  const startOffset = Math.min(Math.max(0, spec.startOffset), maxBodyOffset);
  const endOffset = Math.min(Math.max(startOffset, spec.endOffset), maxBodyOffset);
  const id = spec.id || `bm_${generateRandomId(6)}`;
  const name = spec.name.trim();
  const collapsed = endOffset === startOffset;

  const bookmark: IDocBookmark = {
    id,
    name,
    startOffset,
    endOffset,
  };

  if (!nextBody.customRanges) nextBody.customRanges = [];
  nextBody.customRanges = nextBody.customRanges.filter(
    (r) =>
      !(
        r.rangeType === CustomRangeType.BOOKMARK &&
        (r.rangeId === id || (r.properties as any)?.bookmarkName === name)
      )
  );
  nextBody.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.BOOKMARK,
    startIndex: startOffset,
    endIndex: collapsed ? startOffset : endOffset - 1,
    properties: {
      yudaoBlockKind: 'bookmark',
      bookmarkId: id,
      bookmarkName: name,
      collapsed,
    },
  });
  nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextBookmarks = [
    ...(meta.bookmarks ?? []).filter((b) => b.id !== id && b.name !== name),
    bookmark,
  ].sort((a, b) => a.startOffset - b.startOffset);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    bookmarks: nextBookmarks,
  });

  return { snapshot: nextSnapshot, bookmark };
}

export function removeBookmarkFromSnapshot(
  sourceSnapshot: IDocumentData,
  nameOrId: string
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body || !nameOrId) return null;

  const existing = listDocBookmarks(sourceSnapshot).find(
    (b) => b.id === nameOrId || b.name === nameOrId
  );
  if (!existing) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  nextBody.customRanges = (nextBody.customRanges ?? []).filter(
    (r) =>
      !(
        r.rangeType === CustomRangeType.BOOKMARK &&
        (r.rangeId === existing.id || (r.properties as any)?.bookmarkName === existing.name)
      )
  );

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    bookmarks: (meta.bookmarks ?? []).filter(
      (b) => b.id !== existing.id && b.name !== existing.name
    ),
  });

  return nextSnapshot;
}

export function listDocBookmarks(snapshot: Partial<IDocumentData> | null | undefined): IDocBookmark[] {
  const body = snapshot?.body;
  const fromRanges: IDocBookmark[] = [];
  for (const r of body?.customRanges ?? []) {
    if (r.rangeType === CustomRangeType.BOOKMARK) {
      const props = (r.properties ?? {}) as Record<string, any>;
      const name = String(props.bookmarkName || props.name || r.rangeId);
      const collapsed = Boolean(props.collapsed);
      fromRanges.push({
        id: r.rangeId,
        name,
        startOffset: r.startIndex,
        endOffset: collapsed ? r.startIndex : r.endIndex + 1,
      });
    }
  }
  if (fromRanges.length > 0) {
    return fromRanges.sort((a, b) => a.startOffset - b.startOffset);
  }
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  // If body exists and had bookmarks undone, only return metadata bookmarks when no customRanges exist at all
  if (body?.customRanges) {
    return [];
  }
  return [...(meta.bookmarks ?? [])].sort((a, b) => a.startOffset - b.startOffset);
}

// ============================================================================
// 7. In-Document Table of Contents (`insertTableOfContents` & `refreshTableOfContents`)
// ============================================================================

/**
 * Estimates the 1-based physical page number at `targetOffset` in `snapshot.body` using real
 * page dimensions, margins, paragraph wrapped line heights, inline drawings, table rows,
 * explicit `\f` (`PAGE_BREAK`) tokens, `pageBreakBefore` flags, and section breaks!
 */
export function estimateDocOffsetPageNumber(
  snapshot: Partial<IDocumentData>,
  targetOffset: number,
  extraLeadingHeightPt = 0
): number {
  const body = snapshot.body;
  if (!body?.dataStream) return 1;

  const docStyle = snapshot.documentStyle;
  const basePageW = docStyle?.pageSize?.width ?? 595.28;
  const basePageH = docStyle?.pageSize?.height ?? 841.89;
  const marTop = docStyle?.marginTop ?? 56;
  const marBottom = docStyle?.marginBottom ?? 56;
  const marLeft = docStyle?.marginLeft ?? 64;
  const marRight = docStyle?.marginRight ?? 64;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const orientations = meta.sectionOrientations ?? {};

  const getSectionBox = (orient: 'portrait' | 'landscape') => {
    const minSide = Math.min(basePageW, basePageH);
    const maxSide = Math.max(basePageW, basePageH);
    const w = orient === 'landscape' ? maxSide : minSide;
    const h = orient === 'landscape' ? minSide : maxSide;
    return {
      contentW: Math.max(120, w - marLeft - marRight),
      usableH: Math.max(120, h - marTop - marBottom),
    };
  };

  let curOrient: 'portrait' | 'landscape' =
    basePageW > basePageH ? 'landscape' : (orientations.__default__ ?? 'portrait');
  let { contentW, usableH } = getSectionBox(curOrient);

  let pageNo = 1;
  let usedH = Math.max(0, extraLeadingHeightPt);
  while (usedH > usableH) {
    pageNo++;
    usedH -= usableH;
  }

  const stream = body.dataStream;
  const clampedTarget = Math.max(0, Math.min(targetOffset, stream.length));
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const tables = body.tables ?? [];
  const drawings = (snapshot.drawings ?? {}) as Record<string, any>;
  const customBlocks = body.customBlocks ?? [];

  for (let pIdx = 0; pIdx < sortedParas.length; pIdx++) {
    const p = sortedParas[pIdx];
    const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1].startIndex + 1;
    if (pStart >= clampedTarget) break;

    const pStyle = (p.paragraphStyle ?? {}) as Record<string, any>;
    const pagination = pStyle.yudaoPagination ?? (p.paragraphId ? meta.paragraphPagination?.[p.paragraphId] : undefined);

    if (pagination?.pageBreakBefore && pStart > 0) {
      pageNo++;
      usedH = 0;
    }

    const scanEnd = Math.min(p.startIndex, clampedTarget);
    const rawSlice = stream.slice(pStart, scanEnd);

    // Count explicit `\f` (`PAGE_BREAK`) tokens inside this slice
    const pbSegments = rawSlice.split(DataStreamTreeTokenType.PAGE_BREAK);
    for (let sIdx = 0; sIdx < pbSegments.length; sIdx++) {
      if (sIdx > 0) {
        pageNo++;
        usedH = 0;
      }
      const seg = pbSegments[sIdx];
      const inTable = tables.some((t) => pStart >= t.startIndex && p.startIndex < t.endIndex);
      if (inTable) {
        // Table cell paragraph: count height only on last cell of the row to avoid multiplying by columns
        const nextCh = stream[p.startIndex + 2];
        if (nextCh === DataStreamTreeTokenType.TABLE_ROW_END) {
          const rowH = 24;
          if (usedH + rowH > usableH && usedH > 0) {
            pageNo++;
            usedH = rowH;
          } else {
            usedH += rowH;
          }
        }
        continue;
      }

      const cleanChars = seg.replace(/[\r\n\u0000-\u001F]/g, '');
      const hitRun = body.textRuns?.find((r) => r.st <= pStart && r.ed > pStart);
      const fs =
        hitRun?.ts?.fs ??
        (pStyle.namedStyleType === 1 ? 18 : pStyle.namedStyleType === 2 ? 15 : 11);

      let visualWidthPt = 0;
      for (const ch of cleanChars) {
        visualWidthPt += ch.charCodeAt(0) > 255 ? fs : fs * 0.55;
      }
      const wrappedLines = Math.max(1, Math.ceil(visualWidthPt / contentW));
      const spaceAbove = Number(pStyle.spaceAbove?.v ?? 0);
      const spaceBelow = Number(pStyle.spaceBelow?.v ?? 4);
      let blockH = wrappedLines * (fs * 1.45) + spaceAbove + spaceBelow;

      // Add height of any inline drawings inside `[pStart, scanEnd]`
      for (const cb of customBlocks) {
        if (cb.startIndex >= pStart && cb.startIndex < scanEnd) {
          const drw = drawings[cb.blockId];
          const dh = Number(drw?.docTransform?.size?.height ?? drw?.transform?.height ?? 0);
          if (dh > 0) blockH = Math.max(blockH, dh + 6);
        }
      }

      if (p.startIndex <= clampedTarget) {
        if (usedH + blockH > usableH && usedH > 0) {
          pageNo++;
          usedH = blockH;
        } else {
          usedH += blockH;
        }
      }
    }

    // Check section break at end of paragraph `p` (when `p.startIndex < clampedTarget`)
    if (p.startIndex < clampedTarget) {
      const sbType =
        pStyle.yudaoSectionBreakType ??
        (p.paragraphId ? meta.sectionBreakTypes?.[p.paragraphId] : undefined);
      const nextOrient =
        pStyle.yudaoSectionOrientation ??
        (p.paragraphId ? orientations[p.paragraphId] : undefined);
      if (nextOrient === 'landscape' || nextOrient === 'portrait') {
        curOrient = nextOrient;
        ({ contentW, usableH } = getSectionBox(curOrient));
      }
      if (sbType && sbType !== 'continuous') {
        // Note: if `\f` was already emitted right before `\r`, avoid double-counting unless parity requires another page
        const hadExplicitPb = p.startIndex > 0 && stream[p.startIndex - 1] === DataStreamTreeTokenType.PAGE_BREAK;
        if (!hadExplicitPb) {
          pageNo++;
          usedH = 0;
        }
        if (sbType === 'evenPage' && pageNo % 2 !== 0) {
          pageNo++;
          usedH = 0;
        } else if (sbType === 'oddPage' && pageNo % 2 === 0) {
          pageNo++;
          usedH = 0;
        }
      }
    }
  }

  return Math.max(1, pageNo);
}

export function buildTocBlockLines(
  snapshot: Partial<IDocumentData>,
  title: string,
  maxLevel: number,
  excludeRange?: { startIndex: number; endIndex: number },
  options?: {
    showPageNumbers?: boolean;
    rightAlignPageNumbers?: boolean;
    tocInsertOffset?: number;
  }
): string[] {
  const showPageNumbers = options?.showPageNumbers ?? true;
  const rightAlign = options?.rightAlignPageNumbers ?? true;

  const rawOutline = extractDocCatalog(snapshot).filter((item) => {
    if (item.level > maxLevel) return false;
    if (
      excludeRange &&
      item.startIndex >= excludeRange.startIndex &&
      item.startIndex <= excludeRange.endIndex
    ) {
      return false;
    }
    if (item.title.trim() === title.trim()) {
      return false;
    }
    return true;
  });

  const lines: string[] = [title];
  if (rawOutline.length === 0) {
    lines.push('（暂无章节标题）');
    return lines;
  }

  // If inserting a new TOC before headings (when `excludeRange` is not yet in body), account for the TOC's own height
  const tocOwnHeightPt = !excludeRange ? (rawOutline.length + 1) * 18 : 0;
  const tocAnchor = options?.tocInsertOffset ?? excludeRange?.startIndex ?? 0;

  rawOutline.forEach((item) => {
    const indent = '  '.repeat(Math.max(0, item.level - 1));
    if (!showPageNumbers) {
      lines.push(`${indent}${item.title}`);
      return;
    }
    const extraH = !excludeRange && item.startIndex >= tocAnchor ? tocOwnHeightPt : 0;
    const realPageNo = estimateDocOffsetPageNumber(snapshot, item.startIndex, extraH);
    const sep = rightAlign ? DataStreamTreeTokenType.TAB : '  ';
    lines.push(`${indent}${item.title}${sep}${realPageNo}`);
  });

  return lines;
}

export function insertTableOfContentsIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec?: IDocTableOfContentsSpec,
  offset?: number
): { snapshot: IDocumentData; toc: IDocTableOfContentsEntry; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const tocTitle = spec?.title?.trim() || '目录';
  const maxLevel = Math.max(1, Math.min(6, spec?.maxLevel ?? 3));
  const showPageNumbers = spec?.showPageNumbers ?? true;
  const rightAlignPageNumbers = spec?.rightAlignPageNumbers ?? true;

  // If a TOC already exists, update it in-place when no explicit offset is requested
  const existingTocRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'toc'
  );
  if (existingTocRange && offset === undefined) {
    const refreshed = refreshTableOfContentsInSnapshot(nextSnapshot, {
      title: tocTitle,
      maxLevel,
      showPageNumbers,
      rightAlignPageNumbers,
      mode: spec?.mode,
    });
    if (refreshed) return refreshed;
  }

  const tocId = `toc_${generateRandomId(6)}`;
  const insertAt = clampSafeInsertOffset(body, offset ?? 0);
  const lines = buildTocBlockLines(nextSnapshot, tocTitle, maxLevel, undefined, {
    showPageNumbers,
    rightAlignPageNumbers,
    tocInsertOffset: insertAt,
  });
  const tocStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);

  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostParaIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostParaStart = hostParaIdx > 0 ? sortedParas[hostParaIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostParaStart;
  const needsTrailingBreak = insertAt < Math.max(0, body.dataStream.length - 2);

  const fullInsert =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    tocStream +
    (needsTrailingBreak ? DataStreamTreeTokenType.PARAGRAPH : '');

  const updatedBody = spliceMultiParagraphBodySpan(body, insertAt, insertAt - 1, fullInsert, {
    textStyle: {
      cl: { rgb: '#31363F' },
      fs: 10.5,
    },
  });

  const tocStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const tocEndInclusive = tocStart + tocStream.length - 1;

  // Bold style on TOC title line + automatic right dot-leader tab stops on TOC item paragraphs when rightAlignPageNumbers
  const titleEnd = tocStart + lines[0].length;
  if (titleEnd > tocStart) {
    updatedBody.textRuns = [
      ...(updatedBody.textRuns ?? []).filter((r) => r.ed <= tocStart || r.st >= titleEnd),
      {
        st: tocStart,
        ed: titleEnd,
        ts: { bl: 1, fs: 13, cl: { rgb: '#1B1C1F' } },
      },
    ].sort((a, b) => a.st - b.st || a.ed - b.ed);
  }
  if (updatedBody.paragraphs && showPageNumbers && rightAlignPageNumbers) {
    updatedBody.paragraphs = updatedBody.paragraphs.map((p) =>
      p.startIndex > titleEnd && p.startIndex <= tocEndInclusive + 1
        ? {
            ...p,
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              yudaoTabStops: [{ positionPt: 440, alignment: 'right', leader: 'dot' }],
            } as any,
          }
        : p
    );
  }

  if (!updatedBody.customRanges) updatedBody.customRanges = [];
  const tocEntry: IDocTableOfContentsEntry = {
    id: tocId,
    title: tocTitle,
    maxLevel,
    showPageNumbers,
    rightAlignPageNumbers,
    startIndex: tocStart,
    endIndex: tocEndInclusive,
  };
  updatedBody.customRanges.push({
    rangeId: tocId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: tocStart,
    endIndex: tocEndInclusive,
    properties: {
      yudaoBlockKind: 'toc',
      toc: Tools.deepClone(tocEntry),
    },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = updatedBody;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tocConfig: tocEntry,
  });

  return {
    snapshot: nextSnapshot,
    toc: tocEntry,
    endOffset: tocEndInclusive + 1,
  };
}

export function refreshTableOfContentsInSnapshot(
  sourceSnapshot: IDocumentData,
  overrideSpec?: IDocTableOfContentsSpec
): { snapshot: IDocumentData; toc: IDocTableOfContentsEntry; endOffset: number } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const tocRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'toc'
  );
  if (!tocRange) return null;

  const prevProps = ((tocRange.properties as any)?.toc ?? {}) as Partial<IDocTableOfContentsEntry>;
  const tocTitle = overrideSpec?.title?.trim() || prevProps.title || '目录';
  const maxLevel = Math.max(1, Math.min(6, overrideSpec?.maxLevel ?? prevProps.maxLevel ?? 3));
  const showPageNumbers = overrideSpec?.showPageNumbers ?? prevProps.showPageNumbers ?? true;
  const rightAlignPageNumbers =
    overrideSpec?.rightAlignPageNumbers ?? prevProps.rightAlignPageNumbers ?? true;
  const mode = overrideSpec?.mode ?? 'entireTable';

  let lines: string[];
  if (mode === 'pageNumbersOnly') {
    const existingLines = body.dataStream
      .slice(tocRange.startIndex, tocRange.endIndex + 1)
      .split(DataStreamTreeTokenType.PARAGRAPH);
    const liveOutline = extractDocCatalog(nextSnapshot).filter(
      (item) =>
        item.level <= maxLevel &&
        !(item.startIndex >= tocRange.startIndex && item.startIndex <= tocRange.endIndex) &&
        item.title.trim() !== tocTitle.trim()
    );
    lines = existingLines.map((ln, idx) => {
      if (idx === 0) return ln;
      const heading = liveOutline[idx - 1];
      if (!heading || !showPageNumbers) return ln;
      const pg = estimateDocOffsetPageNumber(nextSnapshot, heading.startIndex);
      if (ln.includes(DataStreamTreeTokenType.TAB)) {
        return ln.replace(/\t\d*$/, `${DataStreamTreeTokenType.TAB}${pg}`);
      }
      return ln.replace(/\s+\d+$/, `  ${pg}`);
    });
  } else {
    lines = buildTocBlockLines(
      nextSnapshot,
      tocTitle,
      maxLevel,
      {
        startIndex: tocRange.startIndex,
        endIndex: tocRange.endIndex,
      },
      {
        showPageNumbers,
        rightAlignPageNumbers,
      }
    );
  }
  const tocStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);

  const tocEntry: IDocTableOfContentsEntry = {
    id: tocRange.rangeId,
    title: tocTitle,
    maxLevel,
    showPageNumbers,
    rightAlignPageNumbers,
    startIndex: tocRange.startIndex,
    endIndex: tocRange.startIndex + Math.max(0, tocStream.length - 1),
  };

  const updatedBody = spliceMultiParagraphBodySpan(
    body,
    tocRange.startIndex,
    tocRange.endIndex,
    tocStream,
    {
      targetRangeId: tocRange.rangeId,
      updatedRangeProperties: {
        yudaoBlockKind: 'toc',
        toc: Tools.deepClone(tocEntry),
      },
      textStyle: {
        cl: { rgb: '#31363F' },
        fs: 10.5,
      },
    }
  );

  const titleEnd = tocRange.startIndex + lines[0].length;
  if (titleEnd > tocRange.startIndex) {
    updatedBody.textRuns = [
      ...(updatedBody.textRuns ?? []).filter((r) => r.ed <= tocRange.startIndex || r.st >= titleEnd),
      {
        st: tocRange.startIndex,
        ed: titleEnd,
        ts: { bl: 1, fs: 13, cl: { rgb: '#1B1C1F' } },
      },
    ].sort((a, b) => a.st - b.st || a.ed - b.ed);
  }
  if (updatedBody.paragraphs) {
    updatedBody.paragraphs = updatedBody.paragraphs.map((p) => {
      if (p.startIndex <= titleEnd || p.startIndex > tocEntry.endIndex + 1) return p;
      const nextStyle = { ...((p.paragraphStyle as Record<string, unknown>) ?? {}) };
      if (showPageNumbers && rightAlignPageNumbers) {
        nextStyle.yudaoTabStops = [{ positionPt: 440, alignment: 'right', leader: 'dot' }];
      } else {
        delete nextStyle.yudaoTabStops;
      }
      return { ...p, paragraphStyle: nextStyle as any };
    });
  }

  nextSnapshot.body = updatedBody;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tocConfig: tocEntry,
  });

  return {
    snapshot: nextSnapshot,
    toc: tocEntry,
    endOffset: tocEntry.endIndex + 1,
  };
}

export function removeTableOfContentsFromSnapshot(
  sourceSnapshot: IDocumentData
): { snapshot: IDocumentData; removed: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return { snapshot: nextSnapshot, removed: false };

  const tocRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'toc'
  );
  if (!tocRange) return { snapshot: nextSnapshot, removed: false };

  let removeEnd = tocRange.endIndex;
  // Also consume trailing `\r` paragraph break if followed by another paragraph before `\r\n`
  if (
    removeEnd + 1 < body.dataStream.length - 2 &&
    body.dataStream[removeEnd + 1] === DataStreamTreeTokenType.PARAGRAPH
  ) {
    removeEnd += 1;
  }

  const updatedBody = spliceMultiParagraphBodySpan(body, tocRange.startIndex, removeEnd, '');
  updatedBody.customRanges = (updatedBody.customRanges ?? []).filter(
    (r) => r.rangeId !== tocRange.rangeId
  );
  nextSnapshot.body = updatedBody;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextMeta = { ...meta };
  delete nextMeta.tocConfig;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);

  return { snapshot: nextSnapshot, removed: true };
}

// ============================================================================
// 8. Live Undo/Redo Body <-> Metadata & Drawing Reconciliation
// ============================================================================

/**
 * Synchronizes `IDocTemplateMetadata` and inline SVG drawings (`drawings`) with the live `body`
 * after `UndoCommand` / `RedoCommand` so every `v1.6.204` block/formula/chart/shape/bookmark
 * stays 100% consistent across Undo/Redo!
 */
export function reconcileTemplateMetadataWithLiveSnapshot(
  snapshot: IDocumentData,
  baseMeta: IDocTemplateMetadata
): IDocTemplateMetadata {
  const nextMeta = Tools.deepClone(baseMeta);
  const body = snapshot.body;
  if (!body) return nextMeta;

  nextMeta.callouts = listDocCallouts(snapshot);
  nextMeta.quotes = listDocQuotes(snapshot);
  nextMeta.bookmarks = listDocBookmarks(snapshot);

  const liveFormulas: Record<string, IDocInlineFormula> = {};
  for (const f of listDocInlineFormulas(snapshot)) {
    liveFormulas[f.id] = f;
  }
  nextMeta.inlineFormulas = liveFormulas;

  const liveBlockIds = new Set((body.customBlocks ?? []).map((b) => b.blockId));
  const nextLatex: Record<string, IDocLatexFormulaSpec> = {};
  const nextCharts: Record<string, IDocEmbeddedChart & { id: string }> = {};
  const nextShapes: Record<string, IDocEmbeddedShape & { id: string }> = {};
  const nextSmartArts: Record<string, IDocSmartArtSpec & { id: string }> = {};

  for (const r of body.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (!props?.blockId || !liveBlockIds.has(props.blockId)) continue;
    const blockId = String(props.blockId);

    if (props.yudaoBlockKind === 'latexFormula' && props.spec) {
      const spec = props.spec as IDocLatexFormulaSpec;
      nextLatex[blockId] = Tools.deepClone(spec);
      const drw = (snapshot.drawings as Record<string, any> | undefined)?.[blockId];
      if (drw) {
        const rendered = layoutLatexFormulaWidget(spec.latex, {
          displayMode: spec.displayMode,
          fontSize: spec.fontSize,
          color: spec.color,
        });
        drw.source = rendered.dataUri;
        drw.docTransform = {
          ...(drw.docTransform ?? {}),
          size: { width: rendered.widthPt, height: rendered.heightPt },
        };
      }
    } else if (props.yudaoBlockKind === 'docChart' && props.spec) {
      const spec = { ...(props.spec as IDocEmbeddedChart), id: blockId };
      nextCharts[blockId] = Tools.deepClone(spec);
      const drw = (snapshot.drawings as Record<string, any> | undefined)?.[blockId];
      if (drw) {
        const rendered = renderDocChartToSvgDataUri(spec);
        drw.source = rendered.dataUri;
        drw.docTransform = {
          ...(drw.docTransform ?? {}),
          size: { width: rendered.widthPt, height: rendered.heightPt },
        };
      }
    } else if (props.yudaoBlockKind === 'docShape' && props.spec) {
      const spec: IDocEmbeddedShape & { id: string } = {
        ...(props.spec as IDocEmbeddedShape),
        id: blockId,
        shapeType: ((props.spec as IDocEmbeddedShape).shapeType ??
          (props.spec as IDocEmbeddedShape).kind ??
          'roundRect') as DocEmbeddedShapeKind,
      };
      nextShapes[blockId] = Tools.deepClone(spec);
      const drw = (snapshot.drawings as Record<string, any> | undefined)?.[blockId];
      if (drw) {
        const rendered = renderDocShapeToSvgDataUri(spec);
        drw.source = rendered.dataUri;
        drw.docTransform = {
          ...(drw.docTransform ?? {}),
          size: { width: rendered.widthPt, height: rendered.heightPt },
        };
      }
    } else if (props.yudaoBlockKind === 'smartArt' && props.spec) {
      const spec: IDocSmartArtSpec & { id: string } = {
        ...(props.spec as IDocSmartArtSpec),
        id: blockId,
      };
      nextSmartArts[blockId] = Tools.deepClone(spec);
      const drw = (snapshot.drawings as Record<string, any> | undefined)?.[blockId];
      if (drw) {
        const rendered = renderSmartArtToSvgDataUri(spec);
        drw.source = rendered.dataUri;
        drw.docTransform = {
          ...(drw.docTransform ?? {}),
          size: { width: rendered.widthPt, height: rendered.heightPt },
        };
      }
    } else if (props.yudaoBlockKind === 'labelBadge' && props.spec) {
      if (!nextMeta.labelBadges) nextMeta.labelBadges = {};
      nextMeta.labelBadges[blockId] = Tools.deepClone(props.spec);
    } else if (props.yudaoBlockKind === 'styledSeparator' && props.spec) {
      if (!nextMeta.styledSeparators) nextMeta.styledSeparators = {};
      nextMeta.styledSeparators[blockId] = Tools.deepClone(props.spec);
    } else if (props.yudaoBlockKind === 'embedBlock' && props.spec) {
      if (!nextMeta.embedBlocks) nextMeta.embedBlocks = {};
      nextMeta.embedBlocks[blockId] = Tools.deepClone(props.spec);
    }
  }

  if (nextMeta.labelBadges) {
    for (const k of Object.keys(nextMeta.labelBadges)) {
      if (!liveBlockIds.has(k)) delete nextMeta.labelBadges[k];
    }
  }
  if (nextMeta.embedBlocks) {
    for (const k of Object.keys(nextMeta.embedBlocks)) {
      if (!liveBlockIds.has(k)) delete nextMeta.embedBlocks[k];
    }
  }

  nextMeta.latexFormulas = nextLatex;
  nextMeta.docCharts = nextCharts;
  nextMeta.docShapes = nextShapes;
  nextMeta.smartArts = nextSmartArts;

  const liveFieldsMap: Record<string, any> = {};
  for (const f of listDocFields(snapshot)) {
    liveFieldsMap[f.id] = f;
  }
  nextMeta.docFields = liveFieldsMap;
  nextMeta.captions = listDocCaptions(snapshot);
  nextMeta.crossRefs = listDocCrossRefs(snapshot);
  nextMeta.indexEntries = listDocIndexEntries(snapshot);
  nextMeta.collapsedHeadings = getCollapsedHeadingsFromSnapshot(snapshot);

  const termIndexRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'termIndex'
  );
  if (termIndexRange) {
    const ti = (termIndexRange.properties as any)?.termIndex;
    nextMeta.termIndexConfig = {
      id: termIndexRange.rangeId,
      title: ti?.title || '术语索引',
      columns: ti?.columns === 2 ? 2 : 1,
      groupByInitial: ti?.groupByInitial !== false,
      instrText: ti?.instrText || 'INDEX \\c "1" \\h "A"',
      lines: Array.isArray(ti?.lines) ? ti.lines : [],
      startIndex: termIndexRange.startIndex,
      endIndex: termIndexRange.endIndex,
    };
  } else {
    delete nextMeta.termIndexConfig;
  }

  const tocRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'toc'
  );
  if (tocRange) {
    const t = (tocRange.properties as any)?.toc as IDocTableOfContentsEntry | undefined;
    nextMeta.tocConfig = {
      id: tocRange.rangeId,
      title: t?.title || '目录',
      maxLevel: t?.maxLevel ?? 3,
      startIndex: tocRange.startIndex,
      endIndex: tocRange.endIndex,
    };
  } else {
    delete nextMeta.tocConfig;
  }

  // Reconcile Round 3 comments & Title concept properties with live snapshot
  const liveCommentRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.COMMENT
  );
  if (liveCommentRanges.length > 0 || nextMeta.comments) {
    const prevById = new Map((nextMeta.comments ?? []).map((c) => [c.id, c]));
    nextMeta.comments = liveCommentRanges.map((r) => {
      const existing = prevById.get(r.rangeId);
      const props = (r.properties ?? {}) as Record<string, any>;
      const quoteText = (body.dataStream ?? '')
        .slice(r.startIndex, r.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      return {
        id: r.rangeId,
        author: existing?.author || String(props.author ?? '审阅者'),
        createdAt: existing?.createdAt || String(props.createdAt ?? new Date().toISOString()),
        initials: existing?.initials || (props.initials ? String(props.initials) : undefined),
        content: existing?.content || String(props.content ?? ''),
        quoteText,
        resolved: existing?.resolved ?? Boolean(props.resolved),
        startIndex: r.startIndex,
        endIndex: r.endIndex,
        replies: existing?.replies ?? (Array.isArray(props.replies) ? props.replies : []),
      };
    });
  }

  const nextTitleProps: Record<string, any> = {};
  for (const p of body.paragraphs ?? []) {
    const pStyle = (p.paragraphStyle ?? {}) as Record<string, any>;
    const inlineTp = pStyle.yudaoTitleProperties;
    const prevTp = p.paragraphId ? nextMeta.titleProperties?.[p.paragraphId] : undefined;
    if (p.paragraphId && (inlineTp || prevTp)) {
      nextTitleProps[p.paragraphId] = { ...(prevTp ?? {}), ...(inlineTp ?? {}) };
    }
  }
  if (Object.keys(nextTitleProps).length > 0) {
    nextMeta.titleProperties = nextTitleProps;
  } else {
    delete nextMeta.titleProperties;
  }

  return nextMeta;
}
