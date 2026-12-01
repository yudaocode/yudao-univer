import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ITable,
  type ITextRun,
  Tools,
} from '@univerjs/core';
import type {
  DocAreaMode,
  DocLabelBadgeTone,
  DocWorkMode,
  IDocAreaHiddenSlice,
  IDocAreaRegion,
  IDocAreaValueResult,
  IDocCornerBadge,
  IDocInsertAreaSpec,
  IDocInsertLabelBadgeSpec,
  IDocLabelBadge,
  IDocParagraphBorderShadingSpec,
} from '../types/doc-sdt';
import {
  encodeUtf8Base64DataUri,
  insertInlineDrawingIntoSnapshot,
} from './doc-medical-and-blocks';
import {
  listDocSdtControls,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  shiftTrackRevisions,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';
import {
  attachDrawingMetaRangeOnBody,
  clampSafeInsertOffset,
  removeInlineDrawingBlockFromBody,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

function escapeXmlAttr(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getSortedParagraphs(body: IDocumentBody): IParagraph[] {
  return [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
}

function buildAreaParagraphBorderShading(
  backgroundColor?: string,
  borderColor?: string
): IDocParagraphBorderShadingSpec {
  const bdrColor = borderColor || '#D2DAFA';
  const bgFill = backgroundColor || '#F9FAFB';
  return {
    topBorder: `0.75pt single ${bdrColor}`,
    bottomBorder: `0.75pt single ${bdrColor}`,
    leftBorder: `2pt single ${bdrColor}`,
    rightBorder: `0.75pt single ${bdrColor}`,
    shadingFill: bgFill,
    paddingPt: 4,
  };
}

/**
 * Resolves live paragraph indices and character offsets `[charStart, charEndInclusive]` for a visible `IDocAreaRegion`.
 */
export function resolveLiveDocAreaSpan(
  snapshot: Partial<IDocumentData> | null | undefined,
  area: IDocAreaRegion
): {
  area: IDocAreaRegion;
  charStart: number;
  charEndInclusive: number;
  contentEndExclusive: number;
} | null {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return null;
  if (area.hide) {
    return {
      area: Tools.deepClone(area),
      charStart: area.startIndex ?? 0,
      charEndInclusive: area.endIndex ?? -1,
      contentEndExclusive: area.startIndex ?? 0,
    };
  }

  const sortedParas = getSortedParagraphs(body);
  const taggedIndices: number[] = [];
  sortedParas.forEach((p, idx) => {
    if ((p.paragraphStyle as Record<string, unknown> | undefined)?.yudaoAreaId === area.id) {
      taggedIndices.push(idx);
    }
  });

  let startParaIdx = area.startParagraphIndex;
  let endParaIdx = area.endParagraphIndex;

  if (taggedIndices.length > 0) {
    startParaIdx = taggedIndices[0];
    endParaIdx = taggedIndices[taggedIndices.length - 1];
  } else {
    if (area.startParagraphId) {
      const foundStart = sortedParas.findIndex((p) => p.paragraphId === area.startParagraphId);
      if (foundStart >= 0) startParaIdx = foundStart;
    }
    if (area.endParagraphId) {
      const foundEnd = sortedParas.findIndex((p) => p.paragraphId === area.endParagraphId);
      if (foundEnd >= 0) endParaIdx = foundEnd;
    }
  }

  startParaIdx = Math.max(0, Math.min(startParaIdx, sortedParas.length - 1));
  endParaIdx = Math.max(startParaIdx, Math.min(endParaIdx, sortedParas.length - 1));

  const charStart = startParaIdx === 0 ? 0 : sortedParas[startParaIdx - 1].startIndex + 1;
  const charEndInclusive = sortedParas[endParaIdx].startIndex;

  const resolvedArea: IDocAreaRegion = {
    ...Tools.deepClone(area),
    startParagraphIndex: startParaIdx,
    endParagraphIndex: endParaIdx,
    startParagraphId: sortedParas[startParaIdx].paragraphId,
    endParagraphId: sortedParas[endParaIdx].paragraphId,
    startIndex: charStart,
    endIndex: charEndInclusive,
  };

  return {
    area: resolvedArea,
    charStart,
    charEndInclusive,
    contentEndExclusive: charEndInclusive,
  };
}

// ============================================================================
// 1. Named Document Sub-Regions (`IDocAreaRegion`)
// ============================================================================

export function getDocAreasFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocAreaRegion[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const rawAreas = meta.docAreas ?? [];
  if (rawAreas.length === 0) return [];

  return rawAreas.map((area) => {
    if (area.hide) {
      return Tools.deepClone(area);
    }
    const resolved = resolveLiveDocAreaSpan(snapshot, area);
    return resolved ? resolved.area : Tools.deepClone(area);
  });
}

export { getDocAreasFromSnapshot as getDocAreas };

export function insertDocAreaInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertAreaSpec,
  offset?: number
): { snapshot: IDocumentData; area: IDocAreaRegion; endOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  const areaId = spec.id?.trim() || `area_${generateRandomId(6)}`;
  const name = spec.name?.trim() || '命名子区域';
  const mode: DocAreaMode = spec.mode ?? 'edit';
  const backgroundColor = spec.backgroundColor || '#F9FAFB';
  const borderColor = spec.borderColor || '#D2DAFA';
  const placeholder = spec.placeholder;
  const deletable = spec.deletable !== undefined ? Boolean(spec.deletable) : true;

  const effectiveRawText =
    spec.text !== undefined
      ? spec.text
      : placeholder !== undefined
        ? placeholder
        : `请填写${name}`;
  const lines = effectiveRawText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const safeLines = lines.length > 0 ? lines : [''];

  const sortedParas = getSortedParagraphs(nextBody);
  const clampedOffset = clampSafeInsertOffset(nextBody, offset);
  let hostIdx = sortedParas.findIndex((p) => p.startIndex >= clampedOffset);
  if (hostIdx < 0) hostIdx = Math.max(0, sortedParas.length - 1);
  const hostPara = sortedParas[hostIdx];
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;

  let spliceAt = clampedOffset;
  let needsLeadingBreak = false;
  let areaStartParaIdx = hostIdx;

  if (hostPara && clampedOffset === hostPara.startIndex && clampedOffset > hostStart) {
    // End of a non-empty paragraph (including default end-of-document): insert cleanly right after `hostPara`
    spliceAt = hostPara.startIndex + 1;
    needsLeadingBreak = false;
    areaStartParaIdx = hostIdx + 1;
  } else if (clampedOffset > hostStart) {
    // Strictly inside a non-empty paragraph: split preceding text with a leading `\r`
    spliceAt = clampedOffset;
    needsLeadingBreak = true;
    areaStartParaIdx = hostIdx + 1;
  } else {
    // Start of a paragraph
    spliceAt = clampedOffset;
    needsLeadingBreak = false;
    areaStartParaIdx = hostIdx;
  }

  const areaParagraphChunk = safeLines
    .map((ln) => `${ln}${DataStreamTreeTokenType.PARAGRAPH}`)
    .join('');
  const fullInsertChunk = needsLeadingBreak
    ? `${DataStreamTreeTokenType.PARAGRAPH}${areaParagraphChunk}`
    : areaParagraphChunk;

  const bdrShading = buildAreaParagraphBorderShading(backgroundColor, borderColor);
  const spliced = spliceMultiParagraphBodySpan(nextBody, spliceAt, spliceAt - 1, fullInsertChunk, {
    textStyle: {
      cl: { rgb: '#1B1C1F' },
      fs: 10.5,
    },
  });

  if (needsLeadingBreak && hostPara && spliced.paragraphs) {
    const prevStyle = hostPara.paragraphStyle;
    spliced.paragraphs = spliced.paragraphs.map((p) =>
      p.startIndex === spliceAt && prevStyle
        ? { ...p, paragraphStyle: Tools.deepClone(prevStyle) }
        : p
    );
  }

  const areaCharStart = needsLeadingBreak ? spliceAt + 1 : spliceAt;
  const areaCharEndInclusive = areaCharStart + areaParagraphChunk.length - 1;
  const areaParaCount = safeLines.length;
  const areaEndParaIdx = areaStartParaIdx + areaParaCount - 1;

  // Stamp `yudaoAreaId` & visual border/shading on all paragraphs inside the area
  const updatedSorted = getSortedParagraphs(spliced);
  let startParaId = '';
  let endParaId = '';
  spliced.paragraphs = updatedSorted.map((p, idx) => {
    if (idx < areaStartParaIdx || idx > areaEndParaIdx) return p;
    const pid = p.paragraphId || `p_area_${generateRandomId(6)}`;
    if (idx === areaStartParaIdx) startParaId = pid;
    if (idx === areaEndParaIdx) endParaId = pid;
    return {
      ...p,
      paragraphId: pid,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoAreaId: areaId,
        yudaoAreaMode: mode,
        yudaoBorderShading: Tools.deepClone(bdrShading),
      } as any,
    };
  });

  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const totalAddedParas = areaParaCount + (needsLeadingBreak ? 1 : 0);
  const shiftedExistingAreas = (meta.docAreas ?? [])
    .filter((a) => a.id !== areaId)
    .map((existing) => {
      if (existing.startParagraphIndex >= areaStartParaIdx - (needsLeadingBreak ? 1 : 0) && existing.startIndex !== undefined && existing.startIndex >= spliceAt) {
        return {
          ...existing,
          startParagraphIndex: existing.startParagraphIndex + totalAddedParas,
          endParagraphIndex: existing.endParagraphIndex + totalAddedParas,
          startIndex: existing.startIndex + fullInsertChunk.length,
          endIndex:
            existing.endIndex !== undefined
              ? existing.endIndex + fullInsertChunk.length
              : undefined,
        };
      }
      if (existing.startParagraphIndex >= areaStartParaIdx) {
        return {
          ...existing,
          startParagraphIndex: existing.startParagraphIndex + totalAddedParas,
          endParagraphIndex: existing.endParagraphIndex + totalAddedParas,
        };
      }
      return existing;
    });

  if (meta.revisions?.length) {
    meta.revisions = shiftTrackRevisions(meta.revisions, spliceAt, 0, fullInsertChunk.length);
  }

  const newArea: IDocAreaRegion = {
    id: areaId,
    name,
    mode,
    backgroundColor,
    borderColor,
    ...(placeholder !== undefined ? { placeholder } : {}),
    deletable,
    hide: false,
    startParagraphIndex: areaStartParaIdx,
    endParagraphIndex: areaEndParaIdx,
    startParagraphId: startParaId || undefined,
    endParagraphId: endParaId || undefined,
    startIndex: areaCharStart,
    endIndex: areaCharEndInclusive,
  };

  const nextParaBorders = { ...(meta.paragraphBorders ?? {}) };
  for (const p of spliced.paragraphs) {
    if ((p.paragraphStyle as any)?.yudaoAreaId === areaId && p.paragraphId) {
      nextParaBorders[p.paragraphId] = Tools.deepClone(bdrShading);
    }
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphBorders: nextParaBorders,
    docAreas: [...shiftedExistingAreas, newArea].sort(
      (a, b) => a.startParagraphIndex - b.startParagraphIndex
    ),
  });

  const refreshed = resolveLiveDocAreaSpan(nextSnapshot, newArea)?.area ?? newArea;
  return {
    snapshot: nextSnapshot,
    area: refreshed,
    endOffset: Math.min(Math.max(0, spliced.dataStream.length - 2), areaCharEndInclusive),
  };
}

export { insertDocAreaInSnapshot as insertDocArea };

export function getDocAreaValueFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  areaId: string
): IDocAreaValueResult | null {
  if (!snapshot?.body || !areaId) return null;
  const areas = getDocAreasFromSnapshot(snapshot);
  const target = areas.find((a) => a.id === areaId);
  if (!target) return null;

  if (target.hide && target.cachedHiddenSlice) {
    const slice = target.cachedHiddenSlice;
    const tempSnap: IDocumentData = {
      id: 'area_slice_tmp',
      body: {
        dataStream: `${slice.dataStream}${DataStreamTreeTokenType.SECTION_BREAK}`,
        paragraphs: Tools.deepClone(slice.paragraphs),
        sectionBreaks: [
          ...Tools.deepClone(slice.sectionBreaks),
          { startIndex: slice.dataStream.length, sectionId: 's_tmp' },
        ],
        tables: Tools.deepClone(slice.tables),
        customRanges: Tools.deepClone(slice.customRanges),
        customBlocks: Tools.deepClone(slice.customBlocks),
        textRuns: Tools.deepClone(slice.textRuns),
      },
      documentStyle: {},
    };
    const sortedSliceParas = getSortedParagraphs(tempSnap.body!);
    const paraStrings = sortedSliceParas.map((p, idx) => {
      const st = idx === 0 ? 0 : sortedSliceParas[idx - 1].startIndex + 1;
      return slice.dataStream.slice(st, p.startIndex).replace(/[\r\n\u0000-\u001F]/g, '');
    });
    const sdtValues: Record<string, string | boolean> = {};
    for (const ctrl of listDocSdtControls(tempSnap)) {
      sdtValues[ctrl.tag || ctrl.bindingPath || ctrl.id] = ctrl.value;
    }
    return {
      id: target.id,
      name: target.name,
      text: paraStrings.join('\n'),
      paragraphs: paraStrings,
      sdtValues,
    };
  }

  const resolved = resolveLiveDocAreaSpan(snapshot, target);
  if (!resolved) return null;
  const body = snapshot.body;
  const sortedParas = getSortedParagraphs(body);
  const { startParagraphIndex, endParagraphIndex } = resolved.area;

  const tables = body.tables ?? [];
  const isCellPara = (pEnd: number) =>
    tables.some((t) => pEnd >= t.startIndex && pEnd < t.endIndex);

  const paraStrings: string[] = [];
  for (let i = startParagraphIndex; i <= endParagraphIndex && i < sortedParas.length; i++) {
    const p = sortedParas[i];
    if (isCellPara(p.startIndex)) continue;
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const clean = body.dataStream
      .slice(pStart, p.startIndex)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    paraStrings.push(clean);
  }

  const sdtValues: Record<string, string | boolean> = {};
  for (const ctrl of listDocSdtControls(snapshot as IDocumentData)) {
    if (ctrl.startIndex >= resolved.charStart && ctrl.endIndex <= resolved.charEndInclusive) {
      sdtValues[ctrl.tag || ctrl.bindingPath || ctrl.id] = ctrl.value;
    }
  }

  return {
    id: target.id,
    name: target.name,
    text: paraStrings.join('\n'),
    paragraphs: paraStrings,
    sdtValues,
  };
}

export { getDocAreaValueFromSnapshot as getDocAreaValue };

/**
 * Atomically replaces body content inside `areaId`, shifting all downstream
 * `paragraphs`, `textRuns`, `tables`, `customRanges`, `customBlocks`, `revisions`, and downstream `docAreas`!
 */
export function setDocAreaValueInSnapshot(
  sourceSnapshot: IDocumentData,
  areaId: string,
  newText: string
): { snapshot: IDocumentData; area: IDocAreaRegion } | null {
  if (!sourceSnapshot.body || !areaId) return null;
  const existingAreas = getDocAreasFromSnapshot(sourceSnapshot);
  const current = existingAreas.find((a) => a.id === areaId);
  if (!current) return null;

  // If currently hidden, unhide -> replace -> re-hide so offsets & cachedHiddenSlice remain 100% lossless
  if (current.hide) {
    const unhidden = setDocAreaPropertiesInSnapshot(sourceSnapshot, areaId, { hide: false });
    if (!unhidden) return null;
    const replaced = setDocAreaValueInSnapshot(unhidden.snapshot, areaId, newText);
    if (!replaced) return null;
    return setDocAreaPropertiesInSnapshot(replaced.snapshot, areaId, { hide: true });
  }

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const resolved = resolveLiveDocAreaSpan(nextSnapshot, current);
  if (!resolved) return null;

  const { charStart, charEndInclusive } = resolved;
  const oldStartParaIdx = resolved.area.startParagraphIndex;
  const oldEndParaIdx = resolved.area.endParagraphIndex;

  // Strip internal ranges/blocks/tables strictly inside `[charStart, charEndInclusive]` before splicing
  const preBody = Tools.deepClone(nextSnapshot.body!);
  const oldParaCount = getSortedParagraphs(preBody).filter(
    (p) => p.startIndex >= charStart && p.startIndex <= charEndInclusive
  ).length;

  const removedTableIds = new Set<string>();
  preBody.tables = (preBody.tables ?? []).filter((t) => {
    const inside = t.startIndex >= charStart && t.endIndex <= charEndInclusive + 1;
    if (inside) removedTableIds.add(t.tableId);
    return !inside;
  });
  if (removedTableIds.size > 0 && nextSnapshot.tableSource) {
    for (const tid of removedTableIds) {
      delete nextSnapshot.tableSource[tid];
    }
  }
  const removedBlockIds = new Set<string>();
  preBody.customBlocks = (preBody.customBlocks ?? []).filter((b) => {
    const inside = b.startIndex >= charStart && b.startIndex <= charEndInclusive;
    if (inside) removedBlockIds.add(b.blockId);
    return !inside;
  });
  if (removedBlockIds.size > 0 && nextSnapshot.drawings) {
    for (const bid of removedBlockIds) {
      delete (nextSnapshot.drawings as Record<string, unknown>)[bid];
    }
    if (nextSnapshot.drawingsOrder) {
      nextSnapshot.drawingsOrder = nextSnapshot.drawingsOrder.filter((id) => !removedBlockIds.has(id));
    }
  }
  preBody.customRanges = (preBody.customRanges ?? []).filter(
    (r) => r.endIndex < charStart || r.startIndex > charEndInclusive
  );
  // Also strip internal cell sectionBreaks inside `[charStart, charEndInclusive]`
  preBody.sectionBreaks = (preBody.sectionBreaks ?? []).filter(
    (s) => s.startIndex < charStart || s.startIndex > charEndInclusive
  );

  const lines = (newText ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const safeLines = lines.length > 0 ? lines : [''];
  const replacementStream = safeLines
    .map((ln) => `${ln}${DataStreamTreeTokenType.PARAGRAPH}`)
    .join('');

  const bdrShading = buildAreaParagraphBorderShading(
    current.backgroundColor,
    current.borderColor
  );

  const spliced = spliceMultiParagraphBodySpan(
    preBody,
    charStart,
    charEndInclusive,
    replacementStream,
    {
      textStyle: {
        cl: { rgb: '#1B1C1F' },
        fs: 10.5,
      },
    }
  );

  const newParaCount = safeLines.length;
  const deltaParas = newParaCount - oldParaCount;
  const newEndParaIdx = oldStartParaIdx + newParaCount - 1;
  const newCharEndInclusive = charStart + replacementStream.length - 1;

  const sortedAfter = getSortedParagraphs(spliced);
  let startParaId = '';
  let endParaId = '';
  spliced.paragraphs = sortedAfter.map((p, idx) => {
    if (idx < oldStartParaIdx || idx > newEndParaIdx) return p;
    const pid = p.paragraphId || `p_area_${generateRandomId(6)}`;
    if (idx === oldStartParaIdx) startParaId = pid;
    if (idx === newEndParaIdx) endParaId = pid;
    return {
      ...p,
      paragraphId: pid,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        yudaoAreaId: areaId,
        yudaoAreaMode: current.mode,
        yudaoBorderShading: Tools.deepClone(bdrShading),
      } as any,
    };
  });

  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const oldCharLen = charEndInclusive - charStart + 1;
  const deltaChars = replacementStream.length - oldCharLen;

  if (meta.revisions?.length) {
    meta.revisions = shiftTrackRevisions(
      meta.revisions,
      charStart,
      oldCharLen,
      replacementStream.length
    );
  }
  if (meta.codeBlocks?.length && deltaChars !== 0) {
    meta.codeBlocks = meta.codeBlocks.map((cb) =>
      cb.startIndex > charEndInclusive
        ? { ...cb, startIndex: cb.startIndex + deltaChars, endIndex: cb.endIndex + deltaChars }
        : cb
    );
  }

  let updatedTargetArea: IDocAreaRegion = {
    ...current,
    startParagraphIndex: oldStartParaIdx,
    endParagraphIndex: newEndParaIdx,
    startParagraphId: startParaId || undefined,
    endParagraphId: endParaId || undefined,
    startIndex: charStart,
    endIndex: newCharEndInclusive,
  };

  const nextAreas = (meta.docAreas ?? []).map((a) => {
    if (a.id === areaId) {
      return updatedTargetArea;
    }
    if (a.startParagraphIndex > oldEndParaIdx) {
      return {
        ...a,
        startParagraphIndex: Math.max(0, a.startParagraphIndex + deltaParas),
        endParagraphIndex: Math.max(0, a.endParagraphIndex + deltaParas),
        ...(a.startIndex !== undefined
          ? { startIndex: Math.max(0, a.startIndex + deltaChars) }
          : {}),
        ...(a.endIndex !== undefined
          ? { endIndex: Math.max(0, a.endIndex + deltaChars) }
          : {}),
      };
    }
    return a;
  });

  const nextParaBorders = { ...(meta.paragraphBorders ?? {}) };
  for (const p of spliced.paragraphs) {
    if ((p.paragraphStyle as any)?.yudaoAreaId === areaId && p.paragraphId) {
      nextParaBorders[p.paragraphId] = Tools.deepClone(bdrShading);
    }
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    paragraphBorders: nextParaBorders,
    docAreas: nextAreas,
  });

  updatedTargetArea = resolveLiveDocAreaSpan(nextSnapshot, updatedTargetArea)?.area ?? updatedTargetArea;
  return {
    snapshot: nextSnapshot,
    area: updatedTargetArea,
  };
}

export { setDocAreaValueInSnapshot as setDocAreaValue };

function hideDocAreaSliceInSnapshot(
  sourceSnapshot: IDocumentData,
  targetArea: IDocAreaRegion
): { snapshot: IDocumentData; area: IDocAreaRegion } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const resolved = resolveLiveDocAreaSpan(nextSnapshot, targetArea);
  if (!resolved || !nextSnapshot.body) return null;

  const nextBody = nextSnapshot.body;
  const sortedParas = getSortedParagraphs(nextBody);
  const { charStart, charEndInclusive } = resolved;
  const oldStartParaIdx = resolved.area.startParagraphIndex;
  const oldEndParaIdx = resolved.area.endParagraphIndex;
  const beforeParagraphId =
    oldStartParaIdx > 0 ? sortedParas[oldStartParaIdx - 1]?.paragraphId : undefined;

  const sliceLen = charEndInclusive - charStart + 1;
  const sliceParas = sortedParas
    .filter((p) => p.startIndex >= charStart && p.startIndex <= charEndInclusive)
    .map((p) => ({
      ...Tools.deepClone(p),
      startIndex: p.startIndex - charStart,
    }));
  const removedParaCount = sliceParas.length;

  const sliceSections = (nextBody.sectionBreaks ?? [])
    .filter((s) => s.startIndex >= charStart && s.startIndex <= charEndInclusive)
    .map((s) => ({
      ...Tools.deepClone(s),
      startIndex: s.startIndex - charStart,
    }));

  const tableSourceEntries: Record<string, ITable> = {};
  const sliceTables = (nextBody.tables ?? [])
    .filter((t) => t.startIndex >= charStart && t.endIndex <= charEndInclusive + 1)
    .map((t) => {
      if (nextSnapshot.tableSource?.[t.tableId]) {
        tableSourceEntries[t.tableId] = Tools.deepClone(nextSnapshot.tableSource[t.tableId]);
      }
      return {
        ...Tools.deepClone(t),
        startIndex: t.startIndex - charStart,
        endIndex: t.endIndex - charStart,
      };
    });

  const drawingEntries: Record<string, unknown> = {};
  const sliceBlocks = (nextBody.customBlocks ?? [])
    .filter((b) => b.startIndex >= charStart && b.startIndex <= charEndInclusive)
    .map((b) => {
      const drw = (nextSnapshot.drawings as Record<string, unknown> | undefined)?.[b.blockId];
      if (drw) drawingEntries[b.blockId] = Tools.deepClone(drw);
      return {
        ...Tools.deepClone(b),
        startIndex: b.startIndex - charStart,
      };
    });

  const sliceRanges = (nextBody.customRanges ?? [])
    .filter((r) => r.startIndex >= charStart && r.endIndex <= charEndInclusive)
    .map((r) => ({
      ...Tools.deepClone(r),
      startIndex: r.startIndex - charStart,
      endIndex: r.endIndex - charStart,
    }));

  const sliceRuns: ITextRun[] = [];
  for (const r of nextBody.textRuns ?? []) {
    if (r.ed <= charStart || r.st >= charEndInclusive + 1) continue;
    const st = Math.max(r.st, charStart) - charStart;
    const ed = Math.min(r.ed, charEndInclusive + 1) - charStart;
    if (ed > st) {
      sliceRuns.push({ ...Tools.deepClone(r), st, ed });
    }
  }

  // Safeguard Univer invariant: document body must retain at least 1 paragraph `\r`
  const remainingParasCount = sortedParas.length - removedParaCount;
  const needTempAnchor = remainingParasCount === 0;
  const tempAnchorParaId = needTempAnchor ? `p_area_anchor_${generateRandomId(6)}` : undefined;
  const replacement = needTempAnchor ? DataStreamTreeTokenType.PARAGRAPH : '';
  const deltaChars = replacement.length - sliceLen;
  const deltaParas = (needTempAnchor ? 1 : 0) - removedParaCount;

  nextBody.dataStream =
    nextBody.dataStream.slice(0, charStart) +
    replacement +
    nextBody.dataStream.slice(charEndInclusive + 1);

  nextBody.paragraphs = [
    ...sortedParas.filter((p) => p.startIndex < charStart),
    ...(needTempAnchor
      ? [{ startIndex: charStart, paragraphId: tempAnchorParaId! }]
      : []),
    ...sortedParas
      .filter((p) => p.startIndex > charEndInclusive)
      .map((p) => ({ ...p, startIndex: p.startIndex + deltaChars })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  nextBody.sectionBreaks = (nextBody.sectionBreaks ?? [])
    .filter((s) => s.startIndex < charStart || s.startIndex > charEndInclusive)
    .map((s) =>
      s.startIndex > charEndInclusive ? { ...s, startIndex: s.startIndex + deltaChars } : s
    );

  nextBody.tables = (nextBody.tables ?? [])
    .filter((t) => t.endIndex <= charStart || t.startIndex > charEndInclusive)
    .map((t) =>
      t.startIndex > charEndInclusive
        ? { ...t, startIndex: t.startIndex + deltaChars, endIndex: t.endIndex + deltaChars }
        : t
    );

  nextBody.customBlocks = (nextBody.customBlocks ?? [])
    .filter((b) => b.startIndex < charStart || b.startIndex > charEndInclusive)
    .map((b) =>
      b.startIndex > charEndInclusive ? { ...b, startIndex: b.startIndex + deltaChars } : b
    );

  nextBody.customRanges = (nextBody.customRanges ?? [])
    .filter((r) => r.endIndex < charStart || r.startIndex > charEndInclusive)
    .map((r) =>
      r.startIndex > charEndInclusive
        ? { ...r, startIndex: r.startIndex + deltaChars, endIndex: r.endIndex + deltaChars }
        : r
    );

  const keptRuns: ITextRun[] = [];
  for (const r of nextBody.textRuns ?? []) {
    if (r.ed <= charStart) {
      keptRuns.push(r);
    } else if (r.st >= charEndInclusive + 1) {
      keptRuns.push({ ...r, st: r.st + deltaChars, ed: r.ed + deltaChars });
    } else {
      if (r.st < charStart) keptRuns.push({ ...r, ed: charStart });
      if (r.ed > charEndInclusive + 1) {
        keptRuns.push({ ...r, st: charStart + replacement.length, ed: r.ed + deltaChars });
      }
    }
  }
  nextBody.textRuns = keptRuns.filter((r) => r.ed > r.st);

  const hiddenSlice: IDocAreaHiddenSlice = {
    dataStream: sourceSnapshot.body!.dataStream.slice(charStart, charEndInclusive + 1),
    paragraphs: sliceParas,
    sectionBreaks: sliceSections,
    tables: sliceTables,
    customRanges: sliceRanges,
    customBlocks: sliceBlocks,
    textRuns: sliceRuns,
    paragraphCount: removedParaCount,
    ...(Object.keys(tableSourceEntries).length > 0 ? { tableSourceEntries } : {}),
    ...(Object.keys(drawingEntries).length > 0 ? { drawingEntries } : {}),
    ...(beforeParagraphId ? { beforeParagraphId } : {}),
    ...(tempAnchorParaId ? { insertedTempAnchorParaId: tempAnchorParaId } : {}),
  };

  const hiddenArea: IDocAreaRegion = {
    ...resolved.area,
    hide: true,
    startIndex: charStart,
    endIndex: charStart - 1,
    cachedHiddenSlice: hiddenSlice,
  };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextAreas = (meta.docAreas ?? []).map((a) => {
    if (a.id === targetArea.id) return hiddenArea;
    if (a.startParagraphIndex > oldEndParaIdx) {
      return {
        ...a,
        startParagraphIndex: Math.max(0, a.startParagraphIndex + deltaParas),
        endParagraphIndex: Math.max(0, a.endParagraphIndex + deltaParas),
        ...(a.startIndex !== undefined
          ? { startIndex: Math.max(0, a.startIndex + deltaChars) }
          : {}),
        ...(a.endIndex !== undefined
          ? { endIndex: Math.max(0, a.endIndex + deltaChars) }
          : {}),
      };
    }
    return a;
  });

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    docAreas: nextAreas,
  });

  return { snapshot: nextSnapshot, area: hiddenArea };
}

function restoreHiddenDocAreaSliceInSnapshot(
  sourceSnapshot: IDocumentData,
  targetArea: IDocAreaRegion
): { snapshot: IDocumentData; area: IDocAreaRegion } | null {
  const slice = targetArea.cachedHiddenSlice;
  if (!slice || !sourceSnapshot.body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = nextSnapshot.body!;
  let sortedParas = getSortedParagraphs(nextBody);

  // Remove temporary anchor paragraph if one was inserted to preserve 1-paragraph invariant
  let consumedTempAnchor = false;
  let insertPos = 0;
  let restoreParaIdx = 0;

  if (slice.insertedTempAnchorParaId) {
    const anchorIdx = sortedParas.findIndex(
      (p) => p.paragraphId === slice.insertedTempAnchorParaId
    );
    if (
      anchorIdx >= 0 &&
      sortedParas[anchorIdx].startIndex === (anchorIdx === 0 ? 0 : sortedParas[anchorIdx - 1].startIndex + 1)
    ) {
      consumedTempAnchor = true;
      restoreParaIdx = anchorIdx;
      insertPos = sortedParas[anchorIdx].startIndex;
    }
  }

  if (!consumedTempAnchor) {
    if (slice.beforeParagraphId) {
      const prevIdx = sortedParas.findIndex((p) => p.paragraphId === slice.beforeParagraphId);
      if (prevIdx >= 0) {
        restoreParaIdx = prevIdx + 1;
        insertPos = sortedParas[prevIdx].startIndex + 1;
      } else {
        restoreParaIdx = Math.max(0, Math.min(targetArea.startParagraphIndex, sortedParas.length));
        insertPos =
          restoreParaIdx === 0 ? 0 : sortedParas[restoreParaIdx - 1].startIndex + 1;
      }
    } else {
      restoreParaIdx = Math.max(0, Math.min(targetArea.startParagraphIndex, sortedParas.length));
      insertPos =
        restoreParaIdx === 0 ? 0 : sortedParas[restoreParaIdx - 1].startIndex + 1;
    }
  }

  const removedOldLen = consumedTempAnchor ? 1 : 0;
  const deltaChars = slice.dataStream.length - removedOldLen;
  const deltaParas = slice.paragraphCount - (consumedTempAnchor ? 1 : 0);

  nextBody.dataStream =
    nextBody.dataStream.slice(0, insertPos) +
    slice.dataStream +
    nextBody.dataStream.slice(insertPos + removedOldLen);

  const bdrShading = buildAreaParagraphBorderShading(
    targetArea.backgroundColor,
    targetArea.borderColor
  );

  const restoredParas = slice.paragraphs.map((p) => {
    const isCellPara = slice.tables.some(
      (t) => p.startIndex >= t.startIndex && p.startIndex < t.endIndex
    );
    return {
      ...Tools.deepClone(p),
      startIndex: p.startIndex + insertPos,
      ...(isCellPara
        ? {}
        : {
            paragraphStyle: {
              ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
              yudaoAreaId: targetArea.id,
              yudaoAreaMode: targetArea.mode,
              yudaoBorderShading: Tools.deepClone(bdrShading),
            } as any,
          }),
    };
  });

  nextBody.paragraphs = [
    ...sortedParas.filter((p) => p.startIndex < insertPos),
    ...restoredParas,
    ...sortedParas
      .filter((p) => p.startIndex >= insertPos + removedOldLen)
      .map((p) => ({ ...p, startIndex: p.startIndex + deltaChars })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  nextBody.sectionBreaks = [
    ...(nextBody.sectionBreaks ?? []).filter((s) => s.startIndex < insertPos),
    ...slice.sectionBreaks.map((s) => ({
      ...Tools.deepClone(s),
      startIndex: s.startIndex + insertPos,
    })),
    ...(nextBody.sectionBreaks ?? [])
      .filter((s) => s.startIndex >= insertPos + removedOldLen)
      .map((s) => ({ ...s, startIndex: s.startIndex + deltaChars })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  nextBody.tables = [
    ...(nextBody.tables ?? []).filter((t) => t.endIndex <= insertPos),
    ...slice.tables.map((t) => ({
      ...Tools.deepClone(t),
      startIndex: t.startIndex + insertPos,
      endIndex: t.endIndex + insertPos,
    })),
    ...(nextBody.tables ?? [])
      .filter((t) => t.startIndex >= insertPos + removedOldLen)
      .map((t) => ({
        ...t,
        startIndex: t.startIndex + deltaChars,
        endIndex: t.endIndex + deltaChars,
      })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (slice.tableSourceEntries) {
    nextSnapshot.tableSource = {
      ...(nextSnapshot.tableSource ?? {}),
      ...Tools.deepClone(slice.tableSourceEntries),
    };
  }

  nextBody.customBlocks = [
    ...(nextBody.customBlocks ?? []).filter((b) => b.startIndex < insertPos),
    ...slice.customBlocks.map((b) => ({
      ...Tools.deepClone(b),
      startIndex: b.startIndex + insertPos,
    })),
    ...(nextBody.customBlocks ?? [])
      .filter((b) => b.startIndex >= insertPos + removedOldLen)
      .map((b) => ({ ...b, startIndex: b.startIndex + deltaChars })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (slice.drawingEntries) {
    nextSnapshot.drawings = {
      ...((nextSnapshot.drawings as Record<string, any>) ?? {}),
      ...Tools.deepClone(slice.drawingEntries),
    };
    const existingOrder = new Set(nextSnapshot.drawingsOrder ?? []);
    for (const dId of Object.keys(slice.drawingEntries)) {
      existingOrder.add(dId);
    }
    nextSnapshot.drawingsOrder = Array.from(existingOrder);
  }

  nextBody.customRanges = [
    ...(nextBody.customRanges ?? []).filter((r) => r.endIndex < insertPos),
    ...slice.customRanges.map((r) => ({
      ...Tools.deepClone(r),
      startIndex: r.startIndex + insertPos,
      endIndex: r.endIndex + insertPos,
    })),
    ...(nextBody.customRanges ?? [])
      .filter((r) => r.startIndex >= insertPos + removedOldLen)
      .map((r) => ({
        ...r,
        startIndex: r.startIndex + deltaChars,
        endIndex: r.endIndex + deltaChars,
      })),
  ].sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  const restoredRuns: ITextRun[] = [];
  for (const r of nextBody.textRuns ?? []) {
    if (r.ed <= insertPos) {
      restoredRuns.push(r);
    } else if (r.st >= insertPos + removedOldLen) {
      restoredRuns.push({ ...r, st: r.st + deltaChars, ed: r.ed + deltaChars });
    } else {
      if (r.st < insertPos) restoredRuns.push({ ...r, ed: insertPos });
      if (r.ed > insertPos + removedOldLen) {
        restoredRuns.push({
          ...r,
          st: insertPos + slice.dataStream.length,
          ed: r.ed + deltaChars,
        });
      }
    }
  }
  for (const sr of slice.textRuns) {
    restoredRuns.push({
      ...Tools.deepClone(sr),
      st: sr.st + insertPos,
      ed: sr.ed + insertPos,
    });
  }
  restoredRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  nextBody.textRuns = restoredRuns.filter((r) => r.ed > r.st);

  sortedParas = getSortedParagraphs(nextBody);
  const newEndParaIdx = restoreParaIdx + slice.paragraphCount - 1;
  const unhiddenArea: IDocAreaRegion = {
    ...Tools.deepClone(targetArea),
    hide: false,
    startParagraphIndex: restoreParaIdx,
    endParagraphIndex: newEndParaIdx,
    startParagraphId: sortedParas[restoreParaIdx]?.paragraphId,
    endParagraphId: sortedParas[newEndParaIdx]?.paragraphId,
    startIndex: insertPos,
    endIndex: insertPos + slice.dataStream.length - 1,
  };
  delete unhiddenArea.cachedHiddenSlice;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextAreas = (meta.docAreas ?? []).map((a) => {
    if (a.id === targetArea.id) return unhiddenArea;
    if (a.startParagraphIndex >= restoreParaIdx) {
      return {
        ...a,
        startParagraphIndex: a.startParagraphIndex + deltaParas,
        endParagraphIndex: a.endParagraphIndex + deltaParas,
        ...(a.startIndex !== undefined ? { startIndex: a.startIndex + deltaChars } : {}),
        ...(a.endIndex !== undefined ? { endIndex: a.endIndex + deltaChars } : {}),
      };
    }
    return a;
  });

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    docAreas: nextAreas,
  });

  const resolvedAfter = resolveLiveDocAreaSpan(nextSnapshot, unhiddenArea)?.area ?? unhiddenArea;
  return { snapshot: nextSnapshot, area: resolvedAfter };
}

/**
 * Updates properties (`name`, `mode`, `backgroundColor`, `borderColor`, `placeholder`, `deletable`, `hide`)
 * on an `IDocAreaRegion`, supporting lossless `hide: true` / `hide: false` hide & restore!
 */
export function setDocAreaPropertiesInSnapshot(
  sourceSnapshot: IDocumentData,
  areaId: string,
  patch: Partial<Omit<IDocAreaRegion, 'id' | 'startParagraphIndex' | 'endParagraphIndex'>>
): { snapshot: IDocumentData; area: IDocAreaRegion } | null {
  if (!sourceSnapshot.body || !areaId || !patch) return null;
  const areas = getDocAreasFromSnapshot(sourceSnapshot);
  const existing = areas.find((a) => a.id === areaId);
  if (!existing) return null;

  let workingSnapshot = Tools.deepClone(sourceSnapshot);
  let mergedArea: IDocAreaRegion = {
    ...existing,
    ...(patch.name !== undefined ? { name: patch.name } : {}),
    ...(patch.mode !== undefined ? { mode: patch.mode } : {}),
    ...(patch.backgroundColor !== undefined ? { backgroundColor: patch.backgroundColor } : {}),
    ...(patch.borderColor !== undefined ? { borderColor: patch.borderColor } : {}),
    ...(patch.placeholder !== undefined ? { placeholder: patch.placeholder } : {}),
    ...(patch.deletable !== undefined ? { deletable: patch.deletable } : {}),
    ...(patch.badge !== undefined ? { badge: patch.badge } : {}),
  };

  // Persist non-hide metadata patches first
  const baseMeta = readDocTemplateMetadataFromSnapshot(workingSnapshot);
  writeDocTemplateMetadataToSnapshot(workingSnapshot, {
    ...baseMeta,
    docAreas: (baseMeta.docAreas ?? []).map((a) => (a.id === areaId ? mergedArea : a)),
  });

  // Update paragraph styles if currently visible
  if (!existing.hide && workingSnapshot.body?.paragraphs) {
    const bdrShading = buildAreaParagraphBorderShading(
      mergedArea.backgroundColor,
      mergedArea.borderColor
    );
    const nextParaBorders = { ...(baseMeta.paragraphBorders ?? {}) };
    workingSnapshot.body.paragraphs = workingSnapshot.body.paragraphs.map((p) => {
      if ((p.paragraphStyle as any)?.yudaoAreaId !== areaId) return p;
      if (p.paragraphId) {
        nextParaBorders[p.paragraphId] = Tools.deepClone(bdrShading);
      }
      return {
        ...p,
        paragraphStyle: {
          ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
          yudaoAreaId: areaId,
          yudaoAreaMode: mergedArea.mode,
          yudaoBorderShading: Tools.deepClone(bdrShading),
        } as any,
      };
    });
    const curMeta = readDocTemplateMetadataFromSnapshot(workingSnapshot);
    writeDocTemplateMetadataToSnapshot(workingSnapshot, {
      ...curMeta,
      paragraphBorders: nextParaBorders,
    });
  }

  // Handle lossless hide / restore toggle
  if (patch.hide === true && !existing.hide) {
    return hideDocAreaSliceInSnapshot(workingSnapshot, mergedArea);
  }
  if (patch.hide === false && existing.hide) {
    return restoreHiddenDocAreaSliceInSnapshot(workingSnapshot, mergedArea);
  }

  const finalArea =
    mergedArea.hide
      ? mergedArea
      : (resolveLiveDocAreaSpan(workingSnapshot, mergedArea)?.area ?? mergedArea);
  return {
    snapshot: workingSnapshot,
    area: finalArea,
  };
}

export { setDocAreaPropertiesInSnapshot as setDocAreaProperties };

export function deleteDocAreaFromSnapshot(
  sourceSnapshot: IDocumentData,
  areaId: string,
  options?: { force?: boolean; keepContent?: boolean }
): IDocumentData | null {
  if (!sourceSnapshot.body || !areaId) return null;
  const areas = getDocAreasFromSnapshot(sourceSnapshot);
  const existing = areas.find((a) => a.id === areaId);
  if (!existing) return null;

  if (existing.deletable === false && !options?.force) {
    return null;
  }

  if (existing.hide) {
    const nextSnapshot = Tools.deepClone(sourceSnapshot);
    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      docAreas: (meta.docAreas ?? []).filter((a) => a.id !== areaId),
    });
    return nextSnapshot;
  }

  if (options?.keepContent) {
    const nextSnapshot = Tools.deepClone(sourceSnapshot);
    if (nextSnapshot.body?.paragraphs) {
      nextSnapshot.body.paragraphs = nextSnapshot.body.paragraphs.map((p) => {
        if ((p.paragraphStyle as any)?.yudaoAreaId !== areaId) return p;
        const cleanedStyle = { ...((p.paragraphStyle as Record<string, unknown>) ?? {}) };
        delete cleanedStyle.yudaoAreaId;
        delete cleanedStyle.yudaoAreaMode;
        delete cleanedStyle.yudaoBorderShading;
        return { ...p, paragraphStyle: cleanedStyle as any };
      });
    }
    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      docAreas: (meta.docAreas ?? []).filter((a) => a.id !== areaId),
    });
    return nextSnapshot;
  }

  // Reuse `hideDocAreaSliceInSnapshot` to cleanly excise the region & shift all downstream items, then drop the area entry
  const excised = hideDocAreaSliceInSnapshot(sourceSnapshot, existing);
  if (!excised) return null;
  const meta = readDocTemplateMetadataFromSnapshot(excised.snapshot);
  writeDocTemplateMetadataToSnapshot(excised.snapshot, {
    ...meta,
    docAreas: (meta.docAreas ?? []).filter((a) => a.id !== areaId),
  });
  return excised.snapshot;
}

export { deleteDocAreaFromSnapshot as deleteDocArea };

/**
 * Enforces per-area `mode` at `offset`:
 * - `globalMode === 'view'`: always read-only (`true`)
 * - `area.mode === 'readonly'`: blocks ALL edits inside the area (`true`)
 * - `area.mode === 'form'`: allows edits ONLY inside unlocked SDT controls within that area (`false` inside SDT, `true` outside)
 * - `area.mode === 'edit'`: allows full editing (`false`)
 */
export function isOffsetReadonlyByArea(
  snapshot: Partial<IDocumentData> | null | undefined,
  offset: number,
  globalMode: DocWorkMode = 'design'
): boolean {
  if (globalMode === 'view') return true;
  const body = snapshot?.body;
  if (!body) return false;

  const areas = getDocAreasFromSnapshot(snapshot);
  for (const area of areas) {
    if (area.hide) continue;
    const span = resolveLiveDocAreaSpan(snapshot, area);
    if (!span) continue;
    if (offset >= span.charStart && offset <= span.charEndInclusive) {
      if (area.mode === 'readonly') {
        return true;
      }
      if (area.mode === 'edit') {
        return false;
      }
      if (area.mode === 'form') {
        const hitSdt = (body.customRanges ?? []).find(
          (r) =>
            r.rangeType === CustomRangeType.SDT &&
            offset >= r.startIndex &&
            offset <= r.endIndex
        );
        if (!hitSdt) return true;
        const resolved = parseSdtRangeToResolved(body, hitSdt);
        if (
          resolved &&
          (resolved.lock === 'contentLocked' || resolved.lock === 'sdtContentLocked')
        ) {
          return true;
        }
        return false;
      }
    }
  }

  return false;
}

// ============================================================================
// 2. Document/Area Corner Badges (`IDocCornerBadge`) & Inline Pill Labels (`IDocLabelBadge`)
// ============================================================================

export function setDocMainBadgeInSnapshot(
  sourceSnapshot: IDocumentData,
  badge: IDocCornerBadge | null
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextMeta = { ...meta };
  if (badge) {
    nextMeta.mainBadge = Tools.deepClone(badge);
  } else {
    delete nextMeta.mainBadge;
  }
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return nextSnapshot;
}

export { setDocMainBadgeInSnapshot as setDocMainBadge };

export function getDocMainBadgeFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCornerBadge | null {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return meta.mainBadge ? Tools.deepClone(meta.mainBadge) : null;
}

export { getDocMainBadgeFromSnapshot as getDocMainBadge };

export function setDocAreaBadgeInSnapshot(
  sourceSnapshot: IDocumentData,
  areaId: string,
  badge: IDocCornerBadge | null
): IDocumentData | null {
  const outcome = setDocAreaPropertiesInSnapshot(sourceSnapshot, areaId, {
    badge: badge ? Tools.deepClone(badge) : null,
  });
  return outcome ? outcome.snapshot : null;
}

export { setDocAreaBadgeInSnapshot as setDocAreaBadge };

export function getDocAreaBadgeFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  areaId: string
): IDocCornerBadge | null {
  const hit = getDocAreasFromSnapshot(snapshot).find((a) => a.id === areaId);
  return hit?.badge ? Tools.deepClone(hit.badge) : null;
}

export { getDocAreaBadgeFromSnapshot as getDocAreaBadge };

export function resolveLabelBadgePalette(
  tone: DocLabelBadgeTone = 'primary',
  colorOverride?: string,
  bgOverride?: string
): { color: string; backgroundColor: string; borderColor: string } {
  const map: Record<
    DocLabelBadgeTone,
    { color: string; backgroundColor: string; borderColor: string }
  > = {
    primary: { color: '#2C53F1', backgroundColor: '#F3F5FF', borderColor: '#D2DAFA' },
    neutral: { color: '#31363F', backgroundColor: '#EEEFF1', borderColor: '#E3E5EA' },
    success: { color: '#1B1C1F', backgroundColor: '#E9EDFF', borderColor: '#2C53F1' },
    warning: { color: '#31363F', backgroundColor: '#F9FAFB', borderColor: '#7D8698' },
    danger: { color: '#1B1C1F', backgroundColor: '#F3F5FF', borderColor: '#31363F' },
  };
  const base = map[tone] ?? map.primary;
  return {
    color: colorOverride || base.color,
    backgroundColor: bgOverride || base.backgroundColor,
    borderColor: colorOverride || base.borderColor,
  };
}

function estimateBadgeTextWidthPt(text: string, fontSizePt = 9.5): number {
  let w = 0;
  for (const ch of text) {
    w += ch.charCodeAt(0) > 0x7f ? fontSizePt * 1.02 : fontSizePt * 0.58;
  }
  return w;
}

export function renderDocLabelBadgeSvg(
  spec: Pick<IDocLabelBadge, 'text' | 'color' | 'backgroundColor' | 'borderColor'> & {
    widthPt?: number;
    heightPt?: number;
  }
): { svg: string; dataUri: string; widthPt: number; heightPt: number } {
  const cleanText = (spec.text || '状态').replace(/[\r\n]/g, ' ').trim() || '状态';
  const widthPt = Math.max(36, Math.round(spec.widthPt ?? estimateBadgeTextWidthPt(cleanText, 9.5) + 16));
  const heightPt = Math.max(16, Math.round(spec.heightPt ?? 18));
  const rx = Math.round((heightPt - 2) / 2);

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPt}" height="${heightPt}" viewBox="0 0 ${widthPt} ${heightPt}">
  <rect x="0.75" y="0.75" width="${widthPt - 1.5}" height="${heightPt - 1.5}" rx="${rx}" ry="${rx}" fill="${escapeXmlAttr(spec.backgroundColor)}" stroke="${escapeXmlAttr(spec.borderColor)}" stroke-width="1"/>
  <text x="${(widthPt / 2).toFixed(1)}" y="${(heightPt / 2 + 3.3).toFixed(1)}" text-anchor="middle" fill="${escapeXmlAttr(spec.color)}" font-family="PingFang SC, Microsoft YaHei, sans-serif" font-size="9.5" font-weight="600">${escapeXmlAttr(cleanText)}</text>
</svg>`;

  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt,
    heightPt,
  };
}

export function insertDocLabelBadgeInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertLabelBadgeSpec,
  offset?: number
): { snapshot: IDocumentData; badge: IDocLabelBadge; endOffset: number } | null {
  if (!sourceSnapshot.body || !spec?.text?.trim()) return null;

  const id = spec.id?.trim() || `lbl_${generateRandomId(6)}`;
  const tone: DocLabelBadgeTone = spec.tone ?? 'primary';
  const palette = resolveLabelBadgePalette(tone, spec.color, spec.backgroundColor);
  const rendered = renderDocLabelBadgeSvg({
    text: spec.text,
    ...palette,
  });

  const badge: IDocLabelBadge = {
    id,
    text: spec.text.trim(),
    tone,
    color: palette.color,
    backgroundColor: palette.backgroundColor,
    borderColor: palette.borderColor,
    widthPt: rendered.widthPt,
    heightPt: rendered.heightPt,
  };

  const inserted = insertInlineDrawingIntoSnapshot(sourceSnapshot, {
    offset,
    blockId: id,
    dataUri: rendered.dataUri,
    widthPt: rendered.widthPt,
    heightPt: rendered.heightPt,
    title: badge.text,
  });

  attachDrawingMetaRangeOnBody(
    inserted.snapshot.body!,
    id,
    inserted.insertOffset,
    'labelBadge',
    badge
  );

  const meta = readDocTemplateMetadataFromSnapshot(inserted.snapshot);
  if (meta.revisions?.length) {
    meta.revisions = shiftTrackRevisions(meta.revisions, inserted.insertOffset, 0, 1);
  }
  writeDocTemplateMetadataToSnapshot(inserted.snapshot, {
    ...meta,
    labelBadges: {
      ...(meta.labelBadges ?? {}),
      [id]: badge,
    },
  });

  return {
    snapshot: inserted.snapshot,
    badge,
    endOffset: inserted.endOffset,
  };
}

export { insertDocLabelBadgeInSnapshot as insertDocLabelBadge };

export function getDocLabelBadgesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocLabelBadge[] {
  const body = snapshot?.body;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const metaMap = meta.labelBadges ?? {};
  if (!body?.customBlocks?.length) return [];

  const liveBlockIds = new Set(body.customBlocks.map((b) => b.blockId));
  const byId = new Map<string, IDocLabelBadge>();

  for (const r of body.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'labelBadge' && props.blockId && liveBlockIds.has(props.blockId)) {
      byId.set(String(props.blockId), Tools.deepClone(props.spec as IDocLabelBadge));
    }
  }
  for (const [id, b] of Object.entries(metaMap)) {
    if (liveBlockIds.has(id) && !byId.has(id)) {
      byId.set(id, Tools.deepClone(b));
    }
  }

  return [...body.customBlocks]
    .sort((a, b) => a.startIndex - b.startIndex)
    .map((blk) => byId.get(blk.blockId))
    .filter((b): b is IDocLabelBadge => Boolean(b));
}

export { getDocLabelBadgesFromSnapshot as getDocLabelBadges };

export function removeDocLabelBadgeFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  if (!sourceSnapshot.body || !id) return null;
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = removeInlineDrawingBlockFromBody(nextSnapshot.body!, id);
  if (!nextBody) return null;

  nextSnapshot.body = nextBody;
  if (nextSnapshot.drawings) {
    delete (nextSnapshot.drawings as Record<string, unknown>)[id];
  }
  if (nextSnapshot.drawingsOrder) {
    nextSnapshot.drawingsOrder = nextSnapshot.drawingsOrder.filter((d) => d !== id);
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextMap = { ...(meta.labelBadges ?? {}) };
  delete nextMap[id];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    labelBadges: nextMap,
  });

  return nextSnapshot;
}

export { removeDocLabelBadgeFromSnapshot as removeDocLabelBadge };
