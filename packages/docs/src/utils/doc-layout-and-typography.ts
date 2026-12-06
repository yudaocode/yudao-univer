import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  NumberUnitType,
  Tools,
} from '@univerjs/core';
import { sha512Bytes } from '../exporter/docx-encryption';
import type {
  DocCustomGlossaryInput,
  DocHorizontalDividerStyle,
  DocPageBorderScope,
  DocPageBorderStyle,
  DocSectionBreakKind,
  DocTabStopAlignment,
  DocTabStopLeader,
  IDocCollapsedHeadingEntry,
  IDocColumnGroupConfig,
  IDocColumnGroupOptions,
  IDocCustomGlossaryRule,
  IDocFindReplaceOptions,
  IDocLineNumberingConfig,
  IDocPageBorderAndGutterConfig,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocReadabilityStatistics,
  IDocSignatureSealInput,
  IDocSignatureSealMetadata,
  IDocSignatureVerificationResult,
  IDocTabStop,
  IDocTermDiagnostic,
  IDocTrackRevision,
} from '../types/doc-sdt';

export type {
  DocPageBorderScope,
  DocPageBorderStyle,
  DocTabStopAlignment,
  DocTabStopLeader,
  IDocPageBorderAndGutterConfig,
  IDocSignatureSealInput,
  IDocSignatureSealMetadata,
  IDocSignatureVerificationResult,
  IDocTabStop,
};
import { isOffsetReadonlyByArea } from './doc-areas-and-badges';
import { isOffsetInLockedTableCell } from './doc-bidi-and-editing';
import { isEditBlockedByTitleLock } from './doc-round3-enhancements';
import {
  applyTextStyleToBodySpan,
  DOC_TRACK_DELETE_STYLE,
  DOC_TRACK_INSERT_STYLE,
  isOffsetLockedByGroupSdt,
  listDocSdtControls,
  readDocTemplateMetadataFromSnapshot,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';
import { clampSafeInsertOffset, spliceMultiParagraphBodySpan } from './doc-v204-enhancements';

// ============================================================================
// 1. Paragraph Borders, Shading & Horizontal Divider
// ============================================================================

export interface IParsedParagraphBorderLine {
  style: 'single' | 'double' | 'dashed';
  widthPt: number;
  color: string;
}

export function parseParagraphBorderLine(raw?: string): IParsedParagraphBorderLine | null {
  if (!raw || !raw.trim() || raw.trim().toLowerCase() === 'none') return null;
  const s = raw.trim();
  const style: 'single' | 'double' | 'dashed' = /double/i.test(s)
    ? 'double'
    : /dash|dot/i.test(s)
      ? 'dashed'
      : 'single';
  const ptMatch = s.match(/(\d+(?:\.\d+)?)\s*(?:pt|px)?/i);
  let widthPt = 1;
  if (ptMatch && !s.startsWith('#')) {
    const n = Number(ptMatch[1]);
    if (Number.isFinite(n) && n > 0 && n <= 24) {
      widthPt = s.toLowerCase().includes('px') ? Math.max(0.5, n * 0.75) : n;
    }
  }
  const hexMatch = s.match(/#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})\b/);
  let color = '#2C53F1';
  if (hexMatch) {
    const h = hexMatch[1];
    color =
      h.length === 3
        ? `#${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`.toUpperCase()
        : `#${h.toUpperCase()}`;
  } else if (/^[0-9a-fA-F]{6}$/.test(s)) {
    color = `#${s.toUpperCase()}`;
  }
  return { style, widthPt, color };
}

function getSortedTopLevelOrAllParagraphs(body: IDocumentBody): IParagraph[] {
  return [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
}

export function setParagraphBorderAndShadingInSnapshot(
  sourceSnapshot: IDocumentData,
  paragraphIndex: number,
  spec: IDocParagraphBorderShadingSpec
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.paragraphs?.length) return null;
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  if (paragraphIndex < 0 || paragraphIndex >= sorted.length) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const targetStart = sorted[paragraphIndex].startIndex;
  let paraId = sorted[paragraphIndex].paragraphId || `p_${paragraphIndex}`;

  nextBody.paragraphs = (nextBody.paragraphs ?? []).map((p) => {
    if (p.startIndex !== targetStart) return p;
    paraId = p.paragraphId || paraId;
    return {
      ...p,
      paragraphId: paraId,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoBorderShading: Tools.deepClone(spec),
      } as any,
    };
  });

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphBorders: {
      ...(meta.paragraphBorders ?? {}),
      [paraId]: Tools.deepClone(spec),
    },
  });

  return nextSnapshot;
}

export function getParagraphBorderAndShading(
  snapshot: Partial<IDocumentData> | null | undefined,
  paragraphIndex: number
): IDocParagraphBorderShadingSpec | undefined {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return undefined;
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  const p = sorted[paragraphIndex];
  if (!p) return undefined;
  const fromStyle = (p.paragraphStyle as any)?.yudaoBorderShading as
    | IDocParagraphBorderShadingSpec
    | undefined;
  if (fromStyle) return Tools.deepClone(fromStyle);
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (p.paragraphId && meta.paragraphBorders?.[p.paragraphId]) {
    return Tools.deepClone(meta.paragraphBorders[p.paragraphId]);
  }
  return undefined;
}

export function insertHorizontalDividerInSnapshot(
  sourceSnapshot: IDocumentData,
  style: DocHorizontalDividerStyle = 'single',
  offset?: number
): { snapshot: IDocumentData; dividerId: string; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const dividerId = `hr_${generateRandomId(6)}`;
  const insertAt = clampSafeInsertOffset(nextBody, offset);

  const sortedParas = getSortedTopLevelOrAllParagraphs(nextBody);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  const dividerToken = ' ';
  const chunk = needsLeadingBreak
    ? `${DataStreamTreeTokenType.PARAGRAPH}${dividerToken}${DataStreamTreeTokenType.PARAGRAPH}`
    : `${dividerToken}${DataStreamTreeTokenType.PARAGRAPH}`;

  const bdrSpec: IDocParagraphBorderShadingSpec = {
    bottomBorder: `${style === 'double' ? 1.5 : 1}pt ${style} #7D8698`,
    paddingPt: 2,
  };

  const spliced = spliceMultiParagraphBodySpan(nextBody, insertAt, insertAt - 1, chunk, {
    textStyle: { fs: 6, cl: { rgb: '#7D8698' } },
  });

  const textStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const crPos = textStart + dividerToken.length;
  let dividerParaId = `p_${dividerId}`;

  if (spliced.paragraphs) {
    spliced.paragraphs = spliced.paragraphs.map((p) => {
      if (p.startIndex !== crPos) return p;
      dividerParaId = p.paragraphId || dividerParaId;
      return {
        ...p,
        paragraphId: dividerParaId,
        paragraphStyle: {
          ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
          spaceAbove: { v: 4 },
          spaceBelow: { v: 4 },
          yudaoHorizontalDivider: style,
          yudaoBorderShading: bdrSpec,
        } as any,
      };
    });
  }

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId: dividerId,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: textStart,
    endIndex: textStart,
    wholeEntity: true,
    properties: {
      yudaoBlockKind: 'horizontalDivider',
      dividerStyle: style,
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  nextSnapshot.body = spliced;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphBorders: {
      ...(meta.paragraphBorders ?? {}),
      [dividerParaId]: bdrSpec,
    },
  });

  return {
    snapshot: nextSnapshot,
    dividerId,
    endOffset: Math.min(Math.max(0, spliced.dataStream.length - 2), crPos + 1),
  };
}

// ============================================================================
// 2. Tab Stops & Leaders (`IDocTabStop`)
// ============================================================================

const VALID_TAB_ALIGNMENTS = new Set<DocTabStopAlignment>([
  'left',
  'center',
  'right',
  'decimal',
  'bar',
]);

const VALID_TAB_LEADERS = new Set<DocTabStopLeader>(['none', 'dot', 'hyphen', 'underscore']);

export function setParagraphTabStopsInSnapshot(
  sourceSnapshot: IDocumentData,
  paragraphIndex: number,
  tabStops: IDocTabStop[]
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.paragraphs?.length) return null;
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  if (paragraphIndex < 0 || paragraphIndex >= sorted.length) return null;

  const normalized = (tabStops ?? [])
    .map((t) => ({
      positionPt: Math.max(0, Number(t.positionPt) || 0),
      alignment: VALID_TAB_ALIGNMENTS.has(t.alignment) ? t.alignment : ('left' as DocTabStopAlignment),
      leader:
        t.leader && VALID_TAB_LEADERS.has(t.leader) ? t.leader : ('none' as DocTabStopLeader),
    }))
    .sort((a, b) => a.positionPt - b.positionPt);

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const targetStart = sorted[paragraphIndex].startIndex;
  let paraId = sorted[paragraphIndex].paragraphId || `p_${paragraphIndex}`;

  nextBody.paragraphs = (nextBody.paragraphs ?? []).map((p) => {
    if (p.startIndex !== targetStart) return p;
    paraId = p.paragraphId || paraId;
    return {
      ...p,
      paragraphId: paraId,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoTabStops: Tools.deepClone(normalized),
      } as any,
    };
  });

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphTabStops: {
      ...(meta.paragraphTabStops ?? {}),
      [paraId]: Tools.deepClone(normalized),
    },
  });

  return nextSnapshot;
}

export function getParagraphTabStops(
  snapshot: Partial<IDocumentData> | null | undefined,
  paragraphIndex: number
): IDocTabStop[] {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return [];
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  const p = sorted[paragraphIndex];
  if (!p) return [];
  const fromStyle = (p.paragraphStyle as any)?.yudaoTabStops as IDocTabStop[] | undefined;
  if (Array.isArray(fromStyle)) return Tools.deepClone(fromStyle);
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (p.paragraphId && Array.isArray(meta.paragraphTabStops?.[p.paragraphId])) {
    return Tools.deepClone(meta.paragraphTabStops[p.paragraphId]);
  }
  return [];
}

// ============================================================================
// 3. Collapsible Headings (`toggleHeadingCollapse` & `getCollapsedHeadings`)
// ============================================================================

function detectIntrinsicHeadingLevelAt(
  body: IDocumentBody,
  sortedParas: IParagraph[],
  idx: number
): number | null {
  const p = sortedParas[idx];
  if (!p) return null;
  const pStart = idx === 0 ? 0 : sortedParas[idx - 1].startIndex + 1;
  const pEnd = p.startIndex;
  const text = body.dataStream
    .slice(pStart, pEnd)
    .replace(/[\r\n\u0000-\u001F]/g, '')
    .trim();
  if (!text) return null;

  const namedType = Number((p.paragraphStyle as any)?.namedStyleType ?? 0);
  if (namedType >= 1 && namedType <= 6) {
    return namedType;
  }

  if (/^第[一二三四五六七八九十百千\d]+[章篇编]\b/.test(text) || /^[一二三四五六七八九十]+、/.test(text)) {
    return 1;
  }
  if (/^第[一二三四五六七八九十百千\d]+[条节]\b/.test(text)) {
    return 2;
  }
  if (/^\d+\.\d+\.\d+\b/.test(text)) {
    return 3;
  }
  if (/^\d+\.\d+\b/.test(text) || /^（[一二三四五六七八九十]+）/.test(text)) {
    return 2;
  }
  if (/^\d+[.、]\s*\S/.test(text)) {
    return 1;
  }

  const run = (body.textRuns ?? []).find((r) => r.st <= pStart && r.ed > pStart);
  if (run?.ts?.bl === 1 && (run.ts.fs ?? 11) >= 13 && text.length <= 60) {
    return (run.ts.fs ?? 14) >= 16 ? 1 : 2;
  }

  return null;
}

export function getCollapsedHeadingsFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCollapsedHeadingEntry[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const body = snapshot?.body;
  const list = meta.collapsedHeadings ?? [];
  if (!body?.paragraphs?.length) return Tools.deepClone(list);

  const sorted = getSortedTopLevelOrAllParagraphs(body);
  return list
    .map((entry) => {
      const liveIdx = sorted.findIndex(
        (p) =>
          (entry.paragraphId && p.paragraphId === entry.paragraphId) ||
          (p.paragraphStyle as any)?.yudaoCollapsedHeadingId === entry.id
      );
      if (liveIdx < 0) return null;
      return {
        ...Tools.deepClone(entry),
        paragraphIndex: liveIdx,
      };
    })
    .filter((e): e is IDocCollapsedHeadingEntry => e !== null);
}

export function toggleHeadingCollapseInSnapshot(
  sourceSnapshot: IDocumentData,
  headingParagraphIndex: number
): { snapshot: IDocumentData; collapsed: boolean } | null {
  const body = sourceSnapshot.body;
  if (!body?.paragraphs?.length) return null;

  const sorted = getSortedTopLevelOrAllParagraphs(body);
  if (headingParagraphIndex < 0 || headingParagraphIndex >= sorted.length) return null;

  const targetPara = sorted[headingParagraphIndex];
  const paraId = targetPara.paragraphId || `p_hd_${headingParagraphIndex}`;
  const meta = readDocTemplateMetadataFromSnapshot(sourceSnapshot);
  const existingList = meta.collapsedHeadings ?? [];

  const existingEntryIdx = existingList.findIndex(
    (e) =>
      (e.paragraphId && e.paragraphId === paraId) ||
      (targetPara.paragraphStyle as any)?.yudaoCollapsedHeadingId === e.id ||
      e.paragraphIndex === headingParagraphIndex
  );

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;

  // Case 1: Expand previously collapsed heading by restoring exact cached slice
  if (existingEntryIdx >= 0) {
    const entry = existingList[existingEntryIdx];
    const slice = entry.cachedSlice;
    const insertPos = targetPara.startIndex + 1;
    const delta = slice.dataStream.length;

    nextBody.dataStream =
      nextBody.dataStream.slice(0, insertPos) +
      slice.dataStream +
      nextBody.dataStream.slice(insertPos);

    nextBody.paragraphs = [
      ...(nextBody.paragraphs ?? [])
        .filter((p) => p.startIndex < insertPos)
        .map((p) => {
          if (p.startIndex !== targetPara.startIndex) return p;
          const nextStyle = { ...((p.paragraphStyle as Record<string, unknown>) ?? {}) };
          delete nextStyle.yudaoCollapsedHeadingId;
          return { ...p, paragraphId: paraId, paragraphStyle: nextStyle as any };
        }),
      ...slice.paragraphs.map((p) => ({ ...Tools.deepClone(p), startIndex: p.startIndex + insertPos })),
      ...(nextBody.paragraphs ?? [])
        .filter((p) => p.startIndex >= insertPos)
        .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
    ].sort((a, b) => a.startIndex - b.startIndex);

    nextBody.sectionBreaks = [
      ...(nextBody.sectionBreaks ?? []).filter((s) => s.startIndex < insertPos),
      ...slice.sectionBreaks.map((s) => ({ ...Tools.deepClone(s), startIndex: s.startIndex + insertPos })),
      ...(nextBody.sectionBreaks ?? [])
        .filter((s) => s.startIndex >= insertPos)
        .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
    ].sort((a, b) => a.startIndex - b.startIndex);

    nextBody.tables = [
      ...(nextBody.tables ?? []).filter((t) => t.endIndex <= insertPos),
      ...slice.tables.map((t) => ({
        ...Tools.deepClone(t),
        startIndex: t.startIndex + insertPos,
        endIndex: t.endIndex + insertPos,
      })),
      ...(nextBody.tables ?? [])
        .filter((t) => t.startIndex >= insertPos)
        .map((t) => ({ ...t, startIndex: t.startIndex + delta, endIndex: t.endIndex + delta })),
    ].sort((a, b) => a.startIndex - b.startIndex);

    nextBody.customBlocks = [
      ...(nextBody.customBlocks ?? []).filter((b) => b.startIndex < insertPos),
      ...slice.customBlocks.map((b) => ({ ...Tools.deepClone(b), startIndex: b.startIndex + insertPos })),
      ...(nextBody.customBlocks ?? [])
        .filter((b) => b.startIndex >= insertPos)
        .map((b) => ({ ...b, startIndex: b.startIndex + delta })),
    ].sort((a, b) => a.startIndex - b.startIndex);

    nextBody.customRanges = [
      ...(nextBody.customRanges ?? []).filter((r) => r.endIndex < insertPos),
      ...slice.customRanges.map((r) => ({
        ...Tools.deepClone(r),
        startIndex: r.startIndex + insertPos,
        endIndex: r.endIndex + insertPos,
      })),
      ...(nextBody.customRanges ?? [])
        .filter((r) => r.startIndex >= insertPos)
        .map((r) => ({ ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta })),
    ].sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

    const expandedRuns = [
      ...(nextBody.textRuns ?? []).filter((tr) => tr.ed <= insertPos),
      ...(nextBody.textRuns ?? [])
        .filter((tr) => tr.st < insertPos && tr.ed > insertPos)
        .flatMap((tr) => [
          { ...tr, ed: insertPos },
          { ...tr, st: insertPos + delta, ed: tr.ed + delta },
        ]),
      ...slice.textRuns.map((tr) => ({
        ...Tools.deepClone(tr),
        st: tr.st + insertPos,
        ed: tr.ed + insertPos,
      })),
      ...(nextBody.textRuns ?? [])
        .filter((tr) => tr.st >= insertPos)
        .map((tr) => ({ ...tr, st: tr.st + delta, ed: tr.ed + delta })),
    ]
      .filter((tr) => tr.ed > tr.st)
      .sort((a, b) => a.st - b.st || a.ed - b.ed);
    nextBody.textRuns = expandedRuns;

    if (slice.tableSourceEntries && Object.keys(slice.tableSourceEntries).length > 0) {
      nextSnapshot.tableSource = {
        ...(nextSnapshot.tableSource ?? {}),
        ...Tools.deepClone(slice.tableSourceEntries),
      };
    }

    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      collapsedHeadings: existingList.filter((_, idx) => idx !== existingEntryIdx),
    });

    return { snapshot: nextSnapshot, collapsed: false };
  }

  // Case 2: Collapse heading by caching `[sliceStart, sliceEndExclusive)` into metadata
  const targetLevel = detectIntrinsicHeadingLevelAt(body, sorted, headingParagraphIndex) ?? 1;
  const pStart = headingParagraphIndex === 0 ? 0 : sorted[headingParagraphIndex - 1].startIndex + 1;
  const headingTitle = body.dataStream
    .slice(pStart, targetPara.startIndex)
    .replace(/[\r\n\u0000-\u001F]/g, '')
    .trim();

  const isInsideTable = (pos: number): boolean =>
    (body.tables ?? []).some((t) => pos >= t.startIndex && pos < t.endIndex);

  let nextHeadingIdx = -1;
  for (let k = headingParagraphIndex + 1; k < sorted.length; k++) {
    if (isInsideTable(sorted[k].startIndex)) continue;
    const lvl = detectIntrinsicHeadingLevelAt(body, sorted, k);
    if (lvl !== null && lvl <= targetLevel) {
      nextHeadingIdx = k;
      break;
    }
  }

  const sliceStart = targetPara.startIndex + 1;
  const sliceEndExclusive =
    nextHeadingIdx >= 0
      ? sorted[nextHeadingIdx - 1].startIndex + 1
      : Math.max(sliceStart, body.dataStream.length - 1);

  const removedLen = Math.max(0, sliceEndExclusive - sliceStart);
  const collapseId = `chd_${generateRandomId(6)}`;

  const sliceTables = (body.tables ?? [])
    .filter((t) => t.startIndex >= sliceStart && t.endIndex <= sliceEndExclusive)
    .map((t) => ({
      ...Tools.deepClone(t),
      startIndex: t.startIndex - sliceStart,
      endIndex: t.endIndex - sliceStart,
    }));
  const tableSourceEntries: Record<string, any> = {};
  for (const t of sliceTables) {
    if (sourceSnapshot.tableSource?.[t.tableId]) {
      tableSourceEntries[t.tableId] = Tools.deepClone(sourceSnapshot.tableSource[t.tableId]);
    }
  }

  const cachedSlice = {
    dataStream: body.dataStream.slice(sliceStart, sliceEndExclusive),
    paragraphs: (body.paragraphs ?? [])
      .filter((p) => p.startIndex >= sliceStart && p.startIndex < sliceEndExclusive)
      .map((p) => ({ ...Tools.deepClone(p), startIndex: p.startIndex - sliceStart })),
    sectionBreaks: (body.sectionBreaks ?? [])
      .filter((s) => s.startIndex >= sliceStart && s.startIndex < sliceEndExclusive)
      .map((s) => ({ ...Tools.deepClone(s), startIndex: s.startIndex - sliceStart })),
    tables: sliceTables,
    customBlocks: (body.customBlocks ?? [])
      .filter((b) => b.startIndex >= sliceStart && b.startIndex < sliceEndExclusive)
      .map((b) => ({ ...Tools.deepClone(b), startIndex: b.startIndex - sliceStart })),
    customRanges: (body.customRanges ?? [])
      .filter((r) => r.startIndex >= sliceStart && r.endIndex < sliceEndExclusive)
      .map((r) => ({
        ...Tools.deepClone(r),
        startIndex: r.startIndex - sliceStart,
        endIndex: r.endIndex - sliceStart,
      })),
    textRuns: (body.textRuns ?? [])
      .filter((tr) => tr.ed > sliceStart && tr.st < sliceEndExclusive)
      .map((tr) => ({
        ...Tools.deepClone(tr),
        st: Math.max(0, tr.st - sliceStart),
        ed: Math.min(removedLen, tr.ed - sliceStart),
      }))
      .filter((tr) => tr.ed > tr.st),
    ...(Object.keys(tableSourceEntries).length > 0 ? { tableSourceEntries } : {}),
  };

  nextBody.dataStream =
    nextBody.dataStream.slice(0, sliceStart) + nextBody.dataStream.slice(sliceEndExclusive);

  nextBody.paragraphs = (nextBody.paragraphs ?? [])
    .filter((p) => p.startIndex < sliceStart || p.startIndex >= sliceEndExclusive)
    .map((p) => {
      if (p.startIndex === targetPara.startIndex) {
        return {
          ...p,
          paragraphId: paraId,
          paragraphStyle: {
            ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
            yudaoCollapsedHeadingId: collapseId,
          } as any,
        };
      }
      return p.startIndex >= sliceEndExclusive ? { ...p, startIndex: p.startIndex - removedLen } : p;
    });

  nextBody.sectionBreaks = (nextBody.sectionBreaks ?? [])
    .filter((s) => s.startIndex < sliceStart || s.startIndex >= sliceEndExclusive)
    .map((s) =>
      s.startIndex >= sliceEndExclusive ? { ...s, startIndex: s.startIndex - removedLen } : s
    );

  nextBody.tables = (nextBody.tables ?? [])
    .filter((t) => t.endIndex <= sliceStart || t.startIndex >= sliceEndExclusive)
    .map((t) =>
      t.startIndex >= sliceEndExclusive
        ? { ...t, startIndex: t.startIndex - removedLen, endIndex: t.endIndex - removedLen }
        : t
    );

  nextBody.customBlocks = (nextBody.customBlocks ?? [])
    .filter((b) => b.startIndex < sliceStart || b.startIndex >= sliceEndExclusive)
    .map((b) =>
      b.startIndex >= sliceEndExclusive ? { ...b, startIndex: b.startIndex - removedLen } : b
    );

  nextBody.customRanges = (nextBody.customRanges ?? [])
    .filter((r) => r.endIndex < sliceStart || r.startIndex >= sliceEndExclusive)
    .map((r) =>
      r.startIndex >= sliceEndExclusive
        ? { ...r, startIndex: r.startIndex - removedLen, endIndex: r.endIndex - removedLen }
        : r
    );

  nextBody.textRuns = (nextBody.textRuns ?? [])
    .flatMap((tr) => {
      if (tr.ed <= sliceStart) return [tr];
      if (tr.st >= sliceEndExclusive) {
        return [{ ...tr, st: tr.st - removedLen, ed: tr.ed - removedLen }];
      }
      const pieces: typeof nextBody.textRuns = [];
      if (tr.st < sliceStart) pieces.push({ ...tr, ed: sliceStart });
      if (tr.ed > sliceEndExclusive) {
        pieces.push({ ...tr, st: sliceStart, ed: tr.ed - removedLen });
      }
      return pieces;
    })
    .filter((tr) => tr.ed > tr.st);

  const newEntry: IDocCollapsedHeadingEntry = {
    id: collapseId,
    paragraphId: paraId,
    paragraphIndex: headingParagraphIndex,
    level: targetLevel,
    title: headingTitle || `标题 ${headingParagraphIndex + 1}`,
    hiddenCharCount: cachedSlice.dataStream.replace(/[\r\n\u0000-\u001F]/g, '').length,
    cachedSlice,
  };

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    collapsedHeadings: [...existingList, newEntry],
  });

  return { snapshot: nextSnapshot, collapsed: true };
}

// ============================================================================
// 4. Find & Replace + Word/Readability Statistics + Spelling & Term Check
// ============================================================================

function escapeRegexLiteral(raw: string): string {
  return raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function findAndReplaceDocTextInSnapshot(
  sourceSnapshot: IDocumentData,
  query: string,
  replacement: string,
  options?: IDocFindReplaceOptions
): { snapshot: IDocumentData; count: number } {
  if (!query || !sourceSnapshot.body?.dataStream) {
    return { snapshot: Tools.deepClone(sourceSnapshot), count: 0 };
  }

  let patternSource = options?.useRegex ? query : escapeRegexLiteral(query);
  if (options?.wholeWord) {
    patternSource = `(?<![a-zA-Z0-9_])(?:${patternSource})(?![a-zA-Z0-9_])`;
  }
  const flags = options?.matchCase ? 'g' : 'gi';

  let regex: RegExp;
  try {
    regex = new RegExp(patternSource, flags);
  } catch {
    return { snapshot: Tools.deepClone(sourceSnapshot), count: 0 };
  }

  const stream = sourceSnapshot.body.dataStream;
  // Match strictly inside contiguous non-control text spans so `\r`, `\n`, `\x1A..` sentinels stay intact
  const controlBoundaryRe = /[^\r\n\u0000-\u001F]+/g;
  const matches: Array<{ start: number; endInclusive: number; replaced: string }> = [];
  let segMatch: RegExpExecArray | null;

  const cleanReplacement = (replacement ?? '').replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, ' ');

  while ((segMatch = controlBoundaryRe.exec(stream)) !== null) {
    const segText = segMatch[0];
    const segOffset = segMatch.index;
    regex.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = regex.exec(segText)) !== null) {
      if (m[0].length === 0) {
        regex.lastIndex++;
        continue;
      }
      const repStr = options?.useRegex ? m[0].replace(new RegExp(patternSource, options.matchCase ? '' : 'i'), cleanReplacement) : cleanReplacement;
      matches.push({
        start: segOffset + m.index,
        endInclusive: segOffset + m.index + m[0].length - 1,
        replaced: repStr,
      });
    }
  }

  if (matches.length === 0) {
    return { snapshot: Tools.deepClone(sourceSnapshot), count: 0 };
  }

  let eligibleMatches = matches;
  if (options?.respectLocks) {
    const controls = listDocSdtControls(sourceSnapshot);
    const isMatchLocked = (start: number, endInc: number): boolean => {
      for (const ctrl of controls) {
        if (ctrl.startIndex <= endInc && ctrl.endIndex >= start) {
          if (ctrl.lock === 'contentLocked' || ctrl.lock === 'sdtContentLocked') {
            return true;
          }
        }
      }
      if (isOffsetLockedByGroupSdt(sourceSnapshot, start, endInc + 1)) {
        return true;
      }
      if (
        isOffsetReadonlyByArea(sourceSnapshot, start, 'design') ||
        isOffsetReadonlyByArea(sourceSnapshot, endInc, 'design')
      ) {
        return true;
      }
      if (
        isOffsetInLockedTableCell(sourceSnapshot, start) ||
        isOffsetInLockedTableCell(sourceSnapshot, endInc)
      ) {
        return true;
      }
      if (isEditBlockedByTitleLock(sourceSnapshot, start, endInc + 1, true)) {
        return true;
      }
      return false;
    };
    eligibleMatches = eligibleMatches.filter((m) => !isMatchLocked(m.start, m.endInclusive));
  }

  if (typeof options?.replaceIndex === 'number') {
    const idx = options.replaceIndex;
    eligibleMatches =
      idx >= 0 && idx < eligibleMatches.length ? [eligibleMatches[idx]!] : [];
  }

  if (eligibleMatches.length === 0) {
    return { snapshot: Tools.deepClone(sourceSnapshot), count: 0 };
  }

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  let workingBody = nextSnapshot.body!;
  let meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const trackEnabled = Boolean(meta.trackChangesEnabled);
  const trackAuthor = meta.trackAuthor || '法务审阅';
  const createdAt = new Date().toISOString();

  for (let i = eligibleMatches.length - 1; i >= 0; i--) {
    const hit = eligibleMatches[i]!;
    const oldLen = hit.endInclusive - hit.start + 1;
    const oldText = workingBody.dataStream.slice(hit.start, hit.endInclusive + 1);

    if (trackEnabled) {
      let revisions: IDocTrackRevision[] = [...(meta.revisions ?? [])];
      // 1. Keep deleted text inline with `DOC_TRACK_DELETE_STYLE`
      workingBody = applyTextStyleToBodySpan(
        workingBody,
        hit.start,
        hit.start + oldLen,
        DOC_TRACK_DELETE_STYLE
      );
      const delRev: IDocTrackRevision = {
        id: `rev_${generateRandomId(6)}`,
        type: 'delete',
        author: trackAuthor,
        createdAt,
        startIndex: hit.start,
        endIndex: hit.start + oldLen,
        text: oldText,
        status: 'pending',
      };
      revisions.push(delRev);

      // 2. Insert replacement text right after the deleted span with `DOC_TRACK_INSERT_STYLE`
      if (hit.replaced.length > 0) {
        const insAt = hit.start + oldLen;
        workingBody = spliceDocumentBodySpan(workingBody, insAt, insAt - 1, hit.replaced, {
          textStyle: DOC_TRACK_INSERT_STYLE,
        });
        revisions = shiftTrackRevisions(revisions, insAt, 0, hit.replaced.length);
        const insRev: IDocTrackRevision = {
          id: `rev_${generateRandomId(6)}`,
          type: 'insert',
          author: trackAuthor,
          createdAt,
          startIndex: insAt,
          endIndex: insAt + hit.replaced.length,
          text: hit.replaced,
          status: 'pending',
        };
        revisions.push(insRev);
      }

      revisions.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
      meta = {
        ...meta,
        trackAuthor,
        revisions,
      };
    } else {
      workingBody = spliceDocumentBodySpan(workingBody, hit.start, hit.endInclusive, hit.replaced);
      if (meta.revisions?.length) {
        meta = {
          ...meta,
          revisions: shiftTrackRevisions(meta.revisions, hit.start, oldLen, hit.replaced.length),
        };
      }
    }
  }

  nextSnapshot.body = workingBody;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, meta);
  return { snapshot: nextSnapshot, count: eligibleMatches.length };
}

export function getDocumentStatistics(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocReadabilityStatistics {
  const body = snapshot?.body;
  const rawStream = body?.dataStream ?? '';
  const visibleText = rawStream.replace(
    /[\r\n\u200B-\u200D\uFEFF\uFFFC\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,
    ''
  );
  const charCount = visibleText.length;
  const noSpaceText = visibleText.replace(/\s+/g, '');
  const charCountNoSpaces = noSpaceText.length;
  const cjkMatches = visibleText.match(/[\u4E00-\u9FFF\u3400-\u4DBF]/g);
  const cjkCharCount = cjkMatches ? cjkMatches.length : 0;
  const nonCjkWords = visibleText
    .replace(/[\u4E00-\u9FFF\u3400-\u4DBF]/g, ' ')
    .match(/[A-Za-z0-9]+(?:['-][A-Za-z0-9]+)*/g);
  const latinWordCount = nonCjkWords ? nonCjkWords.length : 0;
  const wordCount = cjkCharCount + latinWordCount;

  const paragraphCount = body?.paragraphs?.length ?? 0;
  const tableCount = body?.tables?.length ?? 0;
  const estimatedReadingMinutes =
    wordCount === 0 ? 0 : Math.max(1, Math.round((wordCount / 300) * 10) / 10);

  return {
    charCount,
    charCountNoSpaces,
    wordCount,
    cjkCharCount,
    paragraphCount,
    tableCount,
    estimatedReadingMinutes,
  };
}

export { getDocumentStatistics as getReadabilityStatistics };

const BUILTIN_ENGLISH_TYPOS: Record<string, string> = {
  teh: 'the',
  recieve: 'receive',
  occured: 'occurred',
  seperate: 'separate',
  definately: 'definitely',
  accomodate: 'accommodate',
  agrement: 'agreement',
  liabilty: 'liability',
  waranty: 'warranty',
  governement: 'government',
  independant: 'independent',
  arbitartion: 'arbitration',
  confidental: 'confidential',
};

const BUILTIN_CHINESE_CONTRACT_TERMS: Array<{ wrong: string; preferred: string; message: string }> = [
  { wrong: '帐号', preferred: '账号', message: '规范法律与金融文书用语：建议将「帐号」统一为「账号」' },
  { wrong: '帐户', preferred: '账户', message: '规范法律与金融文书用语：建议将「帐户」统一为「账户」' },
  { wrong: '法津', preferred: '法律', message: '疑似错别字：「法津」应为「法律」' },
  { wrong: '违约金率', preferred: '违约金比例', message: '建议规范合同表述为「违约金比例」或「违约金标准」' },
  { wrong: '签定', preferred: '签订', message: '合同签署规范用语：建议将「签定」改为「签订」' },
];

export function checkDocumentSpellingAndTerms(
  snapshot: Partial<IDocumentData> | null | undefined,
  customGlossary?: DocCustomGlossaryInput
): IDocTermDiagnostic[] {
  const stream = snapshot?.body?.dataStream ?? '';
  if (!stream) return [];

  const diagnostics: IDocTermDiagnostic[] = [];

  // 1. Built-in English spelling typos
  const wordRe = /\b([A-Za-z]{3,})\b/g;
  let wm: RegExpExecArray | null;
  while ((wm = wordRe.exec(stream)) !== null) {
    const rawWord = wm[1];
    const lower = rawWord.toLowerCase();
    const fix = BUILTIN_ENGLISH_TYPOS[lower];
    if (fix) {
      const casedFix =
        rawWord[0] === rawWord[0].toUpperCase() ? fix[0].toUpperCase() + fix.slice(1) : fix;
      diagnostics.push({
        type: 'spelling',
        term: rawWord,
        suggestion: casedFix,
        offset: wm.index,
        message: `疑似拼写错误：「${rawWord}」建议修正为「${casedFix}」`,
      });
    }
  }

  // 2. Built-in Chinese legal/contract term checks
  for (const rule of BUILTIN_CHINESE_CONTRACT_TERMS) {
    let idx = stream.indexOf(rule.wrong);
    while (idx >= 0) {
      diagnostics.push({
        type: 'terminology',
        term: rule.wrong,
        suggestion: rule.preferred,
        offset: idx,
        message: rule.message,
      });
      idx = stream.indexOf(rule.wrong, idx + rule.wrong.length);
    }
  }

  // 3. Inconsistent contract terminology detection (`定金` vs `订金`, `甲方/乙方` vs undeclared `丙方`)
  const dingJinIdx = stream.indexOf('定金');
  const orderJinIdx = stream.indexOf('订金');
  if (dingJinIdx >= 0 && orderJinIdx >= 0) {
    diagnostics.push({
      type: 'inconsistency',
      term: '订金',
      suggestion: '定金',
      offset: orderJinIdx,
      message: '同一合同中同时出现「定金」（担保性质）与「订金」（预付款性质），存在法律适用混淆风险',
    });
  }

  // 4. Custom glossary rules
  const normalizedCustom: IDocCustomGlossaryRule[] = Array.isArray(customGlossary)
    ? customGlossary
    : customGlossary && typeof customGlossary === 'object'
      ? Object.entries(customGlossary).map(([wrong, preferred]) => ({ wrong, preferred }))
      : [];

  for (const rule of normalizedCustom) {
    if (!rule.wrong) continue;
    let idx = stream.indexOf(rule.wrong);
    while (idx >= 0) {
      diagnostics.push({
        type: 'terminology',
        term: rule.wrong,
        suggestion: rule.preferred,
        offset: idx,
        message:
          rule.message || `术语一致性提示：建议将「${rule.wrong}」统一替换为标准术语「${rule.preferred}」`,
      });
      idx = stream.indexOf(rule.wrong, idx + rule.wrong.length);
    }
  }

  return diagnostics.sort((a, b) => a.offset - b.offset);
}

// ============================================================================
// 5. Breaks, Proportional Multi-Column Groups (`2..5`), Pagination & Print Setup
// ============================================================================

export function insertPageBreakInSnapshot(
  sourceSnapshot: IDocumentData,
  offset?: number
): { snapshot: IDocumentData; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const insertAt = clampSafeInsertOffset(nextSnapshot.body!, offset);
  nextSnapshot.body = spliceDocumentBodySpan(
    nextSnapshot.body!,
    insertAt,
    insertAt - 1,
    DataStreamTreeTokenType.PAGE_BREAK
  );
  return { snapshot: nextSnapshot, endOffset: insertAt + 1 };
}

export function insertSectionBreakInSnapshot(
  sourceSnapshot: IDocumentData,
  type: DocSectionBreakKind = 'nextPage',
  offset?: number,
  orientation?: 'portrait' | 'landscape'
): { snapshot: IDocumentData; sectionId: string; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(nextBody, offset);
  const sectionId = `sec_${generateRandomId(6)}`;

  // Insert a paragraph break carrying the sectionBreak marker in `paragraphStyle` + `metadata.sectionBreakTypes`
  // (plus pageBreak token when `type !== 'continuous'` so visual pagination honors the break)
  const tokenSeq =
    type === 'continuous'
      ? DataStreamTreeTokenType.PARAGRAPH
      : `${DataStreamTreeTokenType.PAGE_BREAK}${DataStreamTreeTokenType.PARAGRAPH}`;

  const spliced = spliceMultiParagraphBodySpan(nextBody, insertAt, insertAt - 1, tokenSeq);
  const crPos = insertAt + tokenSeq.length - 1;
  let hostParaId = `p_${sectionId}`;

  if (spliced.paragraphs) {
    spliced.paragraphs = spliced.paragraphs.map((p) => {
      if (p.startIndex !== crPos) return p;
      hostParaId = p.paragraphId || hostParaId;
      return {
        ...p,
        paragraphId: hostParaId,
        paragraphStyle: {
          ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
          yudaoSectionBreak: true,
          yudaoSectionBreakType: type,
          ...(orientation ? { yudaoSectionOrientation: orientation } : {}),
        } as any,
      };
    });
  }

  nextSnapshot.body = spliced;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    sectionBreakTypes: {
      ...(meta.sectionBreakTypes ?? {}),
      [hostParaId]: type,
    },
    ...(orientation
      ? {
          sectionOrientations: {
            ...(meta.sectionOrientations ?? {}),
            [hostParaId]: orientation,
          },
        }
      : {}),
  });

  return {
    snapshot: nextSnapshot,
    sectionId,
    endOffset: Math.min(Math.max(0, spliced.dataStream.length - 2), crPos + 1),
  };
}

export function setSectionOrientationInSnapshot(
  sourceSnapshot: IDocumentData,
  orientation: 'portrait' | 'landscape',
  sectionKeyOrOffset?: string | number
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const orientations = { ...(meta.sectionOrientations ?? {}) };

  let resolvedKey = '__trailing__';
  if (typeof sectionKeyOrOffset === 'string' && sectionKeyOrOffset.trim()) {
    resolvedKey = sectionKeyOrOffset.trim();
  } else if (typeof sectionKeyOrOffset === 'number' && nextSnapshot.body?.paragraphs) {
    const sorted = [...nextSnapshot.body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
    const sbHit = sorted.find(
      (p) =>
        p.startIndex >= sectionKeyOrOffset &&
        Boolean((p.paragraphStyle as Record<string, unknown> | undefined)?.yudaoSectionBreakType)
    );
    if (sbHit?.paragraphId) {
      resolvedKey = sbHit.paragraphId;
      sbHit.paragraphStyle = {
        ...((sbHit.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoSectionOrientation: orientation,
      } as any;
    }
  }

  orientations[resolvedKey] = orientation;
  if (resolvedKey === '__trailing__' || resolvedKey === '__default__') {
    const pageSize = nextSnapshot.documentStyle?.pageSize ?? { width: 595.28, height: 841.89 };
    const minSide = Math.min(pageSize.width ?? 595.28, pageSize.height ?? 841.89);
    const maxSide = Math.max(pageSize.width ?? 595.28, pageSize.height ?? 841.89);
    if (Object.keys(meta.sectionBreakTypes ?? {}).length === 0) {
      nextSnapshot.documentStyle = {
        ...(nextSnapshot.documentStyle ?? {}),
        pageSize:
          orientation === 'landscape'
            ? { width: maxSide, height: minSide }
            : { width: minSide, height: maxSide },
      };
    }
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    sectionOrientations: orientations,
  });
  return nextSnapshot;
}

export function insertColumnGroupInSnapshot(
  sourceSnapshot: IDocumentData,
  columnCount: 2 | 3 | 4 | 5,
  options?: IDocColumnGroupOptions
): { snapshot: IDocumentData; config: IDocColumnGroupConfig } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const clampedCount = Math.max(2, Math.min(5, Math.round(columnCount))) as 2 | 3 | 4 | 5;
  const gapPt = Math.max(6, Number(options?.gapPt ?? 24));
  const rawRatios = options?.widthRatios;
  let normalizedRatios: number[];
  let equalWidth: boolean;

  if (Array.isArray(rawRatios) && rawRatios.length === clampedCount) {
    const safeVals = rawRatios.map((v) => Math.max(0.05, Number(v) || 1));
    const sum = safeVals.reduce((a, b) => a + b, 0) || clampedCount;
    normalizedRatios = safeVals.map((v) => Math.round((v / sum) * 10000) / 10000);
    const firstR = normalizedRatios[0];
    equalWidth =
      options?.equalWidth !== undefined
        ? options.equalWidth
        : normalizedRatios.every((r) => Math.abs(r - firstR) < 0.001);
  } else {
    const eq = Math.round((1 / clampedCount) * 10000) / 10000;
    normalizedRatios = Array.from({ length: clampedCount }, () => eq);
    equalWidth = options?.equalWidth ?? true;
  }

  const separatorLine = Boolean(options?.separatorLine);
  const config: IDocColumnGroupConfig = {
    columnCount: clampedCount,
    gapPt,
    widthRatios: normalizedRatios,
    equalWidth,
    separatorLine,
  };

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const pageW = nextSnapshot.documentStyle?.pageSize?.width ?? 595.28;
  const marL = nextSnapshot.documentStyle?.marginLeft ?? 64;
  const marR = nextSnapshot.documentStyle?.marginRight ?? 64;
  const totalAvailPt = Math.max(144, pageW - marL - marR - gapPt * (clampedCount - 1));

  const colProps = normalizedRatios.map((ratio, idx) => ({
    width: Math.max(36, Math.round(totalAvailPt * ratio * 100) / 100),
    paddingEnd: idx < clampedCount - 1 ? gapPt : 0,
  }));

  if (!nextSnapshot.documentStyle) {
    nextSnapshot.documentStyle = {};
  }
  (nextSnapshot.documentStyle as any).columnProperties = colProps;
  (nextSnapshot.documentStyle as any).columnSeparatorType = separatorLine ? 1 : 0;
  if (nextBody.sectionBreaks?.length) {
    nextBody.sectionBreaks[nextBody.sectionBreaks.length - 1] = {
      ...nextBody.sectionBreaks[nextBody.sectionBreaks.length - 1],
      columnProperties: colProps,
      columnSeparatorType: separatorLine ? 1 : 0,
    } as any;
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    columnGroupConfig: config,
  });

  return { snapshot: nextSnapshot, config };
}

export function getColumnGroupConfigFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocColumnGroupConfig | undefined {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (meta.columnGroupConfig) {
    return Tools.deepClone(meta.columnGroupConfig);
  }
  const cg = snapshot?.body?.columnGroups?.[0];
  if (cg && cg.columns && cg.columns.length >= 2) {
    const count = Math.max(2, Math.min(5, cg.columns.length)) as 2 | 3 | 4 | 5;
    const ratios = cg.columns.slice(0, count).map((c) => c.widthRatio ?? 1 / count);
    const eq = ratios.every((r) => Math.abs(r - ratios[0]) < 0.002);
    return {
      columnCount: count,
      gapPt: cg.gap?.v ?? 24,
      widthRatios: ratios,
      equalWidth: eq,
      separatorLine: Boolean((snapshot?.documentStyle as any)?.columnSeparatorType),
    };
  }
  const colProps = (snapshot?.documentStyle as any)?.columnProperties as
    | Array<{ width?: number; paddingEnd?: number }>
    | undefined;
  if (Array.isArray(colProps) && colProps.length >= 2) {
    const count = Math.max(2, Math.min(5, colProps.length)) as 2 | 3 | 4 | 5;
    const widths = colProps.slice(0, count).map((c) => Math.max(1, Number(c.width) || 100));
    const sumW = widths.reduce((a, b) => a + b, 0) || count;
    const ratios = widths.map((w) => Math.round((w / sumW) * 10000) / 10000);
    const eq = ratios.every((r) => Math.abs(r - ratios[0]) < 0.002);
    return {
      columnCount: count,
      gapPt: Number(colProps[0]?.paddingEnd) || 24,
      widthRatios: ratios,
      equalWidth: eq,
      separatorLine: Boolean((snapshot?.documentStyle as any)?.columnSeparatorType),
    };
  }
  return undefined;
}

export function updateColumnGroupInSnapshot(
  sourceSnapshot: IDocumentData,
  patch: Partial<IDocColumnGroupConfig>
): { snapshot: IDocumentData; config: IDocColumnGroupConfig } | null {
  const existing = getColumnGroupConfigFromSnapshot(sourceSnapshot);
  const nextCount = (patch.columnCount ?? existing?.columnCount ?? 2) as 2 | 3 | 4 | 5;
  return insertColumnGroupInSnapshot(sourceSnapshot, nextCount, {
    gapPt: patch.gapPt ?? existing?.gapPt ?? 24,
    widthRatios: patch.widthRatios ?? existing?.widthRatios,
    equalWidth: patch.equalWidth ?? existing?.equalWidth,
    separatorLine: patch.separatorLine ?? existing?.separatorLine ?? false,
  });
}

export function deleteColumnGroupFromSnapshot(
  sourceSnapshot: IDocumentData
): { snapshot: IDocumentData; deleted: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const existing = getColumnGroupConfigFromSnapshot(nextSnapshot);
  if (!existing) {
    return { snapshot: nextSnapshot, deleted: false };
  }
  if (nextSnapshot.documentStyle) {
    delete (nextSnapshot.documentStyle as any).columnProperties;
    delete (nextSnapshot.documentStyle as any).columnSeparatorType;
  }
  if (nextSnapshot.body?.columnGroups) {
    delete nextSnapshot.body.columnGroups;
  }
  if (nextSnapshot.body?.sectionBreaks) {
    nextSnapshot.body.sectionBreaks = nextSnapshot.body.sectionBreaks.map((sb) => {
      const cloned = { ...sb } as any;
      delete cloned.columnProperties;
      delete cloned.columnSeparatorType;
      return cloned;
    });
  }
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextMeta = { ...meta };
  delete nextMeta.columnGroupConfig;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return { snapshot: nextSnapshot, deleted: true };
}

export function setParagraphPaginationInSnapshot(
  sourceSnapshot: IDocumentData,
  paragraphIndex: number,
  spec: IDocParagraphPaginationSpec
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.paragraphs?.length) return null;
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  if (paragraphIndex < 0 || paragraphIndex >= sorted.length) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const targetStart = sorted[paragraphIndex].startIndex;
  let paraId = sorted[paragraphIndex].paragraphId || `p_${paragraphIndex}`;

  nextBody.paragraphs = (nextBody.paragraphs ?? []).map((p) => {
    if (p.startIndex !== targetStart) return p;
    paraId = p.paragraphId || paraId;
    const prevStyle = ((p.paragraphStyle as Record<string, unknown>) ?? {});
    const mergedPag: IDocParagraphPaginationSpec = {
      ...((prevStyle.yudaoPagination as IDocParagraphPaginationSpec | undefined) ?? {}),
      ...spec,
    };
    return {
      ...p,
      paragraphId: paraId,
      paragraphStyle: {
        ...prevStyle,
        ...(spec.keepLines !== undefined ? { keepLines: spec.keepLines ? 1 : 0 } : {}),
        ...(spec.keepNext !== undefined ? { keepNext: spec.keepNext ? 1 : 0 } : {}),
        ...(spec.widowControl !== undefined ? { widowControl: spec.widowControl ? 1 : 0 } : {}),
        ...(spec.pageBreakBefore !== undefined ? { pageBreakBefore: spec.pageBreakBefore ? 1 : 0 } : {}),
        yudaoPagination: mergedPag,
      } as any,
    };
  });

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphPagination: {
      ...(meta.paragraphPagination ?? {}),
      [paraId]: {
        ...(meta.paragraphPagination?.[paraId] ?? {}),
        ...spec,
      },
    },
  });

  return nextSnapshot;
}

export function getParagraphPagination(
  snapshot: Partial<IDocumentData> | null | undefined,
  paragraphIndex: number
): IDocParagraphPaginationSpec {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return {};
  const sorted = getSortedTopLevelOrAllParagraphs(body);
  const p = sorted[paragraphIndex];
  if (!p) return {};
  const pStyle = (p.paragraphStyle ?? {}) as Record<string, any>;
  if (pStyle.yudaoPagination) {
    return Tools.deepClone(pStyle.yudaoPagination);
  }
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (p.paragraphId && meta.paragraphPagination?.[p.paragraphId]) {
    return Tools.deepClone(meta.paragraphPagination[p.paragraphId]);
  }
  const out: IDocParagraphPaginationSpec = {};
  if (pStyle.keepLines !== undefined) out.keepLines = Boolean(pStyle.keepLines);
  if (pStyle.keepNext !== undefined) out.keepNext = Boolean(pStyle.keepNext);
  if (pStyle.widowControl !== undefined) out.widowControl = Boolean(pStyle.widowControl);
  if (pStyle.pageBreakBefore !== undefined) out.pageBreakBefore = Boolean(pStyle.pageBreakBefore);
  return out;
}

export function setDocPrintConfigInSnapshot(
  sourceSnapshot: IDocumentData,
  patch: Partial<IDocPrintConfig>
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const merged: IDocPrintConfig = {
    ...(meta.printConfig ?? {}),
    ...Tools.deepClone(patch),
  };
  const syncedLineNumbering: IDocLineNumberingConfig | undefined =
    patch.showLineNumbers !== undefined ||
    patch.lineNumberCountBy !== undefined ||
    patch.lineNumberStart !== undefined ||
    patch.lineNumberRestart !== undefined
      ? {
          enabled: Boolean(merged.showLineNumbers),
          countBy: Math.max(1, merged.lineNumberCountBy ?? meta.lineNumbering?.countBy ?? 1),
          start: Math.max(1, merged.lineNumberStart ?? meta.lineNumbering?.start ?? 1),
          restart: merged.lineNumberRestart ?? meta.lineNumbering?.restart ?? 'newPage',
          distanceDxa: meta.lineNumbering?.distanceDxa ?? 360,
        }
      : meta.lineNumbering;

  const nextPageBorderAndGutter: IDocPageBorderAndGutterConfig | undefined =
    patch.pageBorder !== undefined ||
    patch.gutterPt !== undefined ||
    patch.gutterPosition !== undefined
      ? {
          ...(meta.pageBorderAndGutter ?? {}),
          borderStyle: merged.pageBorder
            ? (merged.pageBorder.style ?? 'single')
            : patch.pageBorder === undefined
              ? (meta.pageBorderAndGutter?.borderStyle ?? 'none')
              : 'none',
          borderColor:
            merged.pageBorder?.color ?? meta.pageBorderAndGutter?.borderColor ?? '#2C53F1',
          borderWidthPt:
            merged.pageBorder?.widthPt ?? meta.pageBorderAndGutter?.borderWidthPt ?? 1,
          ...(merged.pageBorder?.marginPt !== undefined
            ? { borderMarginPt: merged.pageBorder.marginPt }
            : {}),
          scope: merged.pageBorder?.scope ?? meta.pageBorderAndGutter?.scope ?? 'allPages',
          gutterPt: Math.max(
            0,
            Number(merged.gutterPt ?? meta.pageBorderAndGutter?.gutterPt ?? 0) || 0
          ),
          gutterPosition:
            (merged.gutterPosition ?? meta.pageBorderAndGutter?.gutterPosition) === 'top'
              ? 'top'
              : 'left',
        }
      : meta.pageBorderAndGutter;

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    printConfig: merged,
    ...(syncedLineNumbering !== undefined ? { lineNumbering: syncedLineNumbering } : {}),
    ...(nextPageBorderAndGutter !== undefined
      ? { pageBorderAndGutter: nextPageBorderAndGutter }
      : {}),
  });
  return nextSnapshot;
}

export function getDocPrintConfigFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocPrintConfig {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return Tools.deepClone(meta.printConfig ?? {});
}

export function getDocLineNumberingFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocLineNumberingConfig {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (meta.lineNumbering) {
    return {
      enabled: Boolean(meta.lineNumbering.enabled),
      countBy: Math.max(1, Number(meta.lineNumbering.countBy ?? 1) || 1),
      start: Math.max(1, Number(meta.lineNumbering.start ?? 1) || 1),
      restart: meta.lineNumbering.restart ?? 'newPage',
      distanceDxa: Math.max(0, Math.round(Number(meta.lineNumbering.distanceDxa ?? 360) || 360)),
    };
  }
  const printCfg = meta.printConfig;
  if (printCfg?.showLineNumbers) {
    return {
      enabled: true,
      countBy: Math.max(1, Number(printCfg.lineNumberCountBy ?? 1) || 1),
      start: Math.max(1, Number(printCfg.lineNumberStart ?? 1) || 1),
      restart: printCfg.lineNumberRestart ?? 'newPage',
      distanceDxa: 360,
    };
  }
  return {
    enabled: false,
    countBy: 1,
    start: 1,
    restart: 'newPage',
    distanceDxa: 360,
  };
}

export function setDocLineNumberingInSnapshot(
  sourceSnapshot: IDocumentData,
  patch: Partial<IDocLineNumberingConfig>
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const current = getDocLineNumberingFromSnapshot(nextSnapshot);
  const merged: IDocLineNumberingConfig = {
    enabled: patch.enabled !== undefined ? Boolean(patch.enabled) : current.enabled,
    countBy: Math.max(1, Number(patch.countBy ?? current.countBy ?? 1) || 1),
    start: Math.max(1, Number(patch.start ?? current.start ?? 1) || 1),
    restart: patch.restart ?? current.restart ?? 'newPage',
    distanceDxa: Math.max(
      0,
      Math.round(Number(patch.distanceDxa ?? current.distanceDxa ?? 360) || 360)
    ),
  };
  const nextPrintCfg: IDocPrintConfig = {
    ...(meta.printConfig ?? {}),
    showLineNumbers: merged.enabled,
    lineNumberCountBy: merged.countBy,
    lineNumberStart: merged.start,
    lineNumberRestart: merged.restart,
  };
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    lineNumbering: merged,
    printConfig: nextPrintCfg,
  });
  return nextSnapshot;
}

// ============================================================================
// 6. Page Borders & Binding Gutter (`IDocPageBorderAndGutterConfig`)
// ============================================================================

function normalizePageBorderHexColor(raw?: string): string {
  if (!raw || !raw.trim()) return '#2C53F1';
  const cleaned = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) {
    return `#${cleaned.toUpperCase()}`;
  }
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
    return `#${cleaned[0]}${cleaned[0]}${cleaned[1]}${cleaned[1]}${cleaned[2]}${cleaned[2]}`.toUpperCase();
  }
  return '#2C53F1';
}

export function getDocPageBorderAndGutterFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): Required<Omit<IDocPageBorderAndGutterConfig, 'borderMarginPt'>> & { borderMarginPt?: number } {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const pb = meta.printConfig?.pageBorder;
  const saved = meta.pageBorderAndGutter;

  if (pb && pb.style !== 'none') {
    const style: DocPageBorderStyle =
      pb.style === 'double' || pb.style === 'dashed' || pb.style === 'single'
        ? pb.style
        : 'single';
    return {
      borderStyle: style,
      borderColor: normalizePageBorderHexColor(pb.color || saved?.borderColor),
      borderWidthPt: Math.max(0.25, Number(pb.widthPt ?? saved?.borderWidthPt ?? 1) || 1),
      ...(pb.marginPt !== undefined
        ? { borderMarginPt: pb.marginPt }
        : saved?.borderMarginPt !== undefined
          ? { borderMarginPt: saved.borderMarginPt }
          : {}),
      scope: pb.scope === 'firstPageOnly' ? 'firstPageOnly' : (saved?.scope ?? 'allPages'),
      gutterPt: Math.max(
        0,
        Number(meta.printConfig?.gutterPt ?? saved?.gutterPt ?? 0) || 0
      ),
      gutterPosition:
        (meta.printConfig?.gutterPosition ?? saved?.gutterPosition) === 'top' ? 'top' : 'left',
    };
  }

  const savedStyle: DocPageBorderStyle =
    saved?.borderStyle === 'single' ||
    saved?.borderStyle === 'double' ||
    saved?.borderStyle === 'dashed'
      ? saved.borderStyle
      : 'none';

  return {
    borderStyle: pb?.style === 'none' ? 'none' : savedStyle,
    borderColor: normalizePageBorderHexColor(saved?.borderColor),
    borderWidthPt: Math.max(0.25, Number(saved?.borderWidthPt ?? 1) || 1),
    ...(saved?.borderMarginPt !== undefined ? { borderMarginPt: saved.borderMarginPt } : {}),
    scope: saved?.scope === 'firstPageOnly' ? 'firstPageOnly' : 'allPages',
    gutterPt: Math.max(
      0,
      Number(meta.printConfig?.gutterPt ?? saved?.gutterPt ?? 0) || 0
    ),
    gutterPosition:
      (meta.printConfig?.gutterPosition ?? saved?.gutterPosition) === 'top' ? 'top' : 'left',
  };
}

export function setDocPageBorderAndGutterInSnapshot(
  sourceSnapshot: IDocumentData,
  config: IDocPageBorderAndGutterConfig
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const current = getDocPageBorderAndGutterFromSnapshot(nextSnapshot);

  let resolvedStyle: DocPageBorderStyle;
  if (config.borderStyle !== undefined) {
    resolvedStyle =
      config.borderStyle === 'single' ||
      config.borderStyle === 'double' ||
      config.borderStyle === 'dashed'
        ? config.borderStyle
        : 'none';
  } else if (current.borderStyle !== 'none') {
    resolvedStyle = current.borderStyle;
  } else if (
    config.borderColor !== undefined ||
    config.borderWidthPt !== undefined ||
    config.scope !== undefined
  ) {
    resolvedStyle = 'single';
  } else {
    resolvedStyle = 'none';
  }

  const resolvedColor = normalizePageBorderHexColor(config.borderColor ?? current.borderColor);
  const resolvedWidthPt = Math.max(
    0.25,
    Math.min(24, Number(config.borderWidthPt ?? current.borderWidthPt ?? 1) || 1)
  );
  const resolvedMarginPt =
    config.borderMarginPt !== undefined
      ? Math.max(0, Number(config.borderMarginPt) || 0)
      : (current.borderMarginPt ?? meta.printConfig?.pageBorder?.marginPt ?? 24);
  const resolvedScope: DocPageBorderScope =
    (config.scope ?? current.scope) === 'firstPageOnly' ? 'firstPageOnly' : 'allPages';
  const resolvedGutterPt = Math.max(
    0,
    Math.round(Number(config.gutterPt ?? current.gutterPt ?? 0) * 100) / 100 || 0
  );
  const resolvedGutterPos: 'left' | 'top' =
    (config.gutterPosition ?? current.gutterPosition) === 'top' ? 'top' : 'left';

  const normalizedConfig: IDocPageBorderAndGutterConfig = {
    borderStyle: resolvedStyle,
    borderColor: resolvedColor,
    borderWidthPt: resolvedWidthPt,
    borderMarginPt: resolvedMarginPt,
    scope: resolvedScope,
    gutterPt: resolvedGutterPt,
    gutterPosition: resolvedGutterPos,
  };

  const nextPrintCfg: IDocPrintConfig = {
    ...(meta.printConfig ?? {}),
    gutterPt: resolvedGutterPt,
    gutterPosition: resolvedGutterPos,
  };

  if (resolvedStyle === 'none') {
    delete nextPrintCfg.pageBorder;
  } else {
    nextPrintCfg.pageBorder = {
      color: resolvedColor,
      widthPt: resolvedWidthPt,
      marginPt: resolvedMarginPt,
      style: resolvedStyle,
      scope: resolvedScope,
    };
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    printConfig: nextPrintCfg,
    pageBorderAndGutter: normalizedConfig,
  });

  return nextSnapshot;
}

// ============================================================================
// 7. Cryptographic Document Signature Seal (Pure-TS SHA-512 Digest)
// ============================================================================

function bytesToHexLower(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i++) {
    out += bytes[i].toString(16).padStart(2, '0');
  }
  return out;
}

function buildCanonicalDocSealPayloadBytes(
  snapshot: Partial<IDocumentData> | null | undefined,
  signer: { signerName: string; reason: string; location: string; signedAt: string }
): Uint8Array {
  const headerEntries = Object.entries(snapshot?.headers ?? {})
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
    .map(([id, h]) => [id, h?.body?.dataStream ?? '']);
  const footerEntries = Object.entries(snapshot?.footers ?? {})
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
    .map(([id, f]) => [id, f?.body?.dataStream ?? '']);

  const canonical = {
    v: 'UNIVER_DOC_SHA512_SEAL_V1',
    bodyDataStream: snapshot?.body?.dataStream ?? '',
    headers: headerEntries,
    footers: footerEntries,
    signerName: signer.signerName,
    reason: signer.reason,
    location: signer.location,
    signedAt: signer.signedAt,
  };
  return new TextEncoder().encode(JSON.stringify(canonical));
}

export function getDocSignatureFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocSignatureSealMetadata | undefined {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return meta.signatureSeal ? Tools.deepClone(meta.signatureSeal) : undefined;
}

export function clearDocSignatureFromSnapshot(sourceSnapshot: IDocumentData): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  if (!meta.signatureSeal) return nextSnapshot;
  const nextMeta = { ...meta };
  delete nextMeta.signatureSeal;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return nextSnapshot;
}

/**
 * Computes a deterministic pure-TS SHA-512 digest over canonical document story streams
 * (`body.dataStream`, `headers`, `footers`) bound to signer metadata (`signerName`, `reason`,
 * `location`, `signedAt`) and persists the seal inside `IDocumentData` template metadata.
 */
export function signDocSnapshotWithDigest(
  sourceSnapshot: IDocumentData,
  input: IDocSignatureSealInput
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const signerName = (input?.signerName ?? '').trim() || 'Authorized Signer';
  const reason = (input?.reason ?? '').trim();
  const location = (input?.location ?? '').trim();
  const signedAt = (input?.signedAt ?? '').trim() || new Date().toISOString();

  const digestHex = bytesToHexLower(
    sha512Bytes(
      buildCanonicalDocSealPayloadBytes(nextSnapshot, {
        signerName,
        reason,
        location,
        signedAt,
      })
    )
  );

  const seal: IDocSignatureSealMetadata = {
    algorithm: 'SHA-512',
    signerName,
    reason,
    location,
    signedAt,
    digestHex,
  };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    signatureSeal: seal,
  });

  return nextSnapshot;
}

/**
 * Verifies the cryptographic SHA-512 signature seal stored in `snapshot` template metadata.
 * Any tampering with `body.dataStream`, `headers`, `footers`, or signer fields invalidates the seal.
 */
export function verifyDocSnapshotSignature(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocSignatureVerificationResult {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const seal = meta.signatureSeal;

  if (!seal || typeof seal.digestHex !== 'string' || !seal.digestHex.trim()) {
    const unsignedDigest = bytesToHexLower(
      sha512Bytes(
        buildCanonicalDocSealPayloadBytes(snapshot, {
          signerName: '',
          reason: '',
          location: '',
          signedAt: '',
        })
      )
    );
    return {
      valid: false,
      signed: false,
      computedDigestHex: unsignedDigest,
      failureReason: 'UNSIGNED_DOCUMENT',
    };
  }

  const computedDigestHex = bytesToHexLower(
    sha512Bytes(
      buildCanonicalDocSealPayloadBytes(snapshot, {
        signerName: seal.signerName ?? '',
        reason: seal.reason ?? '',
        location: seal.location ?? '',
        signedAt: seal.signedAt ?? '',
      })
    )
  );

  const expectedLower = seal.digestHex.trim().toLowerCase();
  let diff = computedDigestHex.length ^ expectedLower.length;
  const minLen = Math.min(computedDigestHex.length, expectedLower.length);
  for (let i = 0; i < minLen; i++) {
    diff |= computedDigestHex.charCodeAt(i) ^ expectedLower.charCodeAt(i);
  }
  const isValid = diff === 0 && expectedLower.length === 128;

  return {
    valid: isValid,
    signed: true,
    signerName: seal.signerName,
    reason: seal.reason,
    location: seal.location,
    signedAt: seal.signedAt,
    digestHex: seal.digestHex,
    computedDigestHex,
    signature: Tools.deepClone(seal),
    ...(isValid ? {} : { failureReason: 'CONTENT_OR_METADATA_TAMPERED' }),
  };
}
