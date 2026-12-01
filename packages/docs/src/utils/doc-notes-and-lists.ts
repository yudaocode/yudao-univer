import {
  BaselineOffset,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  Tools,
} from '@univerjs/core';
import type {
  DocListGlyphType,
  DocNoteNumberFormat,
  DocNoteRestartRule,
  DocNoteType,
  IDocListInsertSpec,
  IDocListParagraphInfo,
  IDocNoteEntry,
  IDocNoteSettings,
} from '../types/doc-sdt';
import {
  readDocTemplateMetadataFromSnapshot,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';

export const DEFAULT_FOOTNOTE_SETTINGS: IDocNoteSettings = {
  numberFormat: 'decimal',
  startAt: 1,
  restartRule: 'continuous',
};

export const DEFAULT_ENDNOTE_SETTINGS: IDocNoteSettings = {
  numberFormat: 'decimal',
  startAt: 1,
  restartRule: 'continuous',
};

function toRoman(num: number, upper = false): string {
  const n = Math.max(1, Math.floor(num));
  const pairs: Array<[number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let rem = n;
  let out = '';
  for (const [val, sym] of pairs) {
    while (rem >= val) {
      out += sym;
      rem -= val;
    }
  }
  return upper ? out : out.toLowerCase();
}

function toLowerLetter(num: number): string {
  let n = Math.max(1, Math.floor(num));
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(97 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

const CN_DIGITS = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];

function toChineseCounting(num: number): string {
  const n = Math.max(1, Math.floor(num));
  if (n < 10) return CN_DIGITS[n];
  if (n < 20) return `十${n % 10 === 0 ? '' : CN_DIGITS[n % 10]}`;
  if (n < 100) {
    const tens = Math.floor(n / 10);
    const ones = n % 10;
    return `${CN_DIGITS[tens]}十${ones === 0 ? '' : CN_DIGITS[ones]}`;
  }
  return String(n);
}

export function formatDocNoteNumber(num: number, format: DocNoteNumberFormat = 'decimal'): string {
  const safe = Math.max(1, Math.floor(num));
  if (format === 'lowerRoman') {
    return toRoman(safe, false);
  }
  if (format === 'circled') {
    if (safe >= 1 && safe <= 20) {
      return String.fromCodePoint(0x2460 + safe - 1);
    }
    return `(${safe})`;
  }
  return String(safe);
}

function buildNoteStoryBody(text: string): IDocumentBody {
  const clean = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = clean.split('\n');
  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  for (const ln of lines) {
    dataStream += ln;
    const pIdx = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    paragraphs.push({
      startIndex: pIdx,
      paragraphId: `p_note_${generateRandomId(5)}`,
    });
  }
  const sIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;
  return {
    dataStream,
    paragraphs,
    sectionBreaks: [{ startIndex: sIdx, sectionId: `s_note_${generateRandomId(5)}` }],
    textRuns:
      dataStream.length > 2
        ? [{ st: 0, ed: dataStream.length - 2, ts: { fs: 9, cl: { rgb: '#31363F' } } }]
        : [],
  };
}

function extractNoteBodyPlainText(noteBody: IDocumentBody | undefined): string {
  if (!noteBody?.dataStream) return '';
  return noteBody.dataStream
    .replace(/\r\n$/, '')
    .replace(/\n$/, '')
    .replace(/\r$/g, '')
    .replace(/\r/g, '\n')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .trim();
}

export function getDocNoteSettingsFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  noteType: DocNoteType = 'footnote'
): IDocNoteSettings {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const stored = meta.noteSettings?.[noteType];
  const defaults = noteType === 'endnote' ? DEFAULT_ENDNOTE_SETTINGS : DEFAULT_FOOTNOTE_SETTINGS;
  return {
    numberFormat: stored?.numberFormat ?? defaults.numberFormat,
    startAt: typeof stored?.startAt === 'number' && stored.startAt >= 1 ? Math.floor(stored.startAt) : defaults.startAt,
    restartRule: stored?.restartRule ?? defaults.restartRule,
  };
}

/**
 * Automatically renumbers all footnote & endnote superscript references in `snapshot.body`
 * (`1, 2, 3...` or configured `numberFormat` / `startAt` / `restartRule`) and syncs `snapshot.notes` + metadata.
 */
export function renumberDocNotesInPlace(snapshot: IDocumentData): IDocNoteEntry[] {
  if (!snapshot.body) return [];
  const fnSettings = getDocNoteSettingsFromSnapshot(snapshot, 'footnote');
  const enSettings = getDocNoteSettingsFromSnapshot(snapshot, 'endnote');
  const notesBag = ((snapshot as Record<string, any>).notes ?? {}) as Record<
    string,
    { noteId: string; type: DocNoteType; body: IDocumentBody }
  >;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const prevDocNotes = meta.docNotes ?? [];

  // Locate page break offsets (`\f`) and section breaks (`paragraphStyle.yudaoSectionBreak`) for restart rules
  const computePageBucket = (offset: number): number => {
    const slice = snapshot.body!.dataStream.slice(0, offset);
    let pages = 0;
    for (let i = 0; i < slice.length; i++) {
      if (slice[i] === DataStreamTreeTokenType.PAGE_BREAK) pages++;
    }
    // Approximate natural page overflow every ~1800 characters if no explicit `\f`
    const approxNatural = Math.floor(offset / 1800);
    return pages + approxNatural;
  };

  const computeSectionBucket = (offset: number): number => {
    let sec = 0;
    for (const p of snapshot.body!.paragraphs ?? []) {
      if (p.startIndex < offset && (p.paragraphStyle as Record<string, unknown> | undefined)?.yudaoSectionBreak) {
        sec++;
      }
    }
    return sec;
  };

  const noteRanges = [...(snapshot.body.customRanges ?? [])]
    .filter(
      (r) => r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE
    )
    .sort((a, b) => a.startIndex - b.startIndex);

  let fnCounter = fnSettings.startAt;
  let enCounter = enSettings.startAt;
  let lastFnBucket = -1;
  let lastEnBucket = -1;

  // Plan updates first in forward document order, then splice in reverse order if mark lengths changed
  const planned: Array<{
    rangeId: string;
    noteId: string;
    noteType: DocNoteType;
    number: number;
    formattedMark: string;
    text: string;
  }> = [];

  for (const r of noteRanges) {
    const noteType: DocNoteType =
      r.rangeType === CustomRangeType.ENDNOTE ? 'endnote' : 'footnote';
    const settings = noteType === 'endnote' ? enSettings : fnSettings;
    const noteId = String((r.properties as Record<string, unknown> | undefined)?.noteId || r.rangeId);

    let bucket = 0;
    if (settings.restartRule === 'eachPage') {
      bucket = computePageBucket(r.startIndex);
    } else if (settings.restartRule === 'eachSection') {
      bucket = computeSectionBucket(r.startIndex);
    }

    let assignedNum: number;
    if (noteType === 'endnote') {
      if (settings.restartRule !== 'continuous' && bucket !== lastEnBucket) {
        enCounter = enSettings.startAt;
        lastEnBucket = bucket;
      }
      assignedNum = enCounter++;
    } else {
      if (settings.restartRule !== 'continuous' && bucket !== lastFnBucket) {
        fnCounter = fnSettings.startAt;
        lastFnBucket = bucket;
      }
      assignedNum = fnCounter++;
    }

    const formattedMark = formatDocNoteNumber(assignedNum, settings.numberFormat);
    const bagEntry = notesBag[noteId];
    const metaEntry = prevDocNotes.find((n) => n.id === noteId);
    const resolvedText =
      (bagEntry ? extractNoteBodyPlainText(bagEntry.body) : '') ||
      metaEntry?.text ||
      String((r.properties as Record<string, unknown> | undefined)?.noteText || '');

    if (!notesBag[noteId]) {
      notesBag[noteId] = {
        noteId,
        type: noteType,
        body: buildNoteStoryBody(resolvedText),
      };
    }

    planned.push({
      rangeId: r.rangeId,
      noteId,
      noteType,
      number: assignedNum,
      formattedMark,
      text: resolvedText,
    });
  }

  // Apply mark text & superscript style updates from back to front so earlier indices stay valid
  let workingBody = snapshot.body;
  for (let i = planned.length - 1; i >= 0; i--) {
    const item = planned[i];
    const liveRange = workingBody.customRanges?.find((cr) => cr.rangeId === item.rangeId);
    if (!liveRange) continue;
    workingBody = spliceDocumentBodySpan(
      workingBody,
      liveRange.startIndex,
      liveRange.endIndex,
      item.formattedMark,
      {
        targetRangeId: item.rangeId,
        updatedRangeProperties: {
          ...(liveRange.properties ?? {}),
          noteId: item.noteId,
          noteType: item.noteType,
          number: item.number,
          formattedMark: item.formattedMark,
          noteText: item.text,
        },
        textStyle: {
          fs: 9,
          va: BaselineOffset.SUPERSCRIPT,
          cl: { rgb: '#2C53F1' },
        },
      }
    );
  }
  snapshot.body = workingBody;
  if (Object.keys(notesBag).length > 0) {
    (snapshot as Record<string, any>).notes = notesBag;
  }

  // Collect final resolved entries with updated `startIndex` / `endIndex`
  const finalEntries: IDocNoteEntry[] = [];
  for (const item of planned) {
    const finalRange = snapshot.body.customRanges?.find((cr) => cr.rangeId === item.rangeId);
    if (!finalRange) continue;
    finalEntries.push({
      id: item.noteId,
      noteType: item.noteType,
      number: item.number,
      formattedMark: item.formattedMark,
      text: item.text,
      startIndex: finalRange.startIndex,
      endIndex: finalRange.endIndex,
    });
  }

  const nextMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  writeDocTemplateMetadataToSnapshot(snapshot, {
    ...nextMeta,
    docNotes: finalEntries,
  });

  return finalEntries;
}

export function listDocNotesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  noteType?: DocNoteType
): IDocNoteEntry[] {
  if (!snapshot?.body) return [];
  const notesBag = ((snapshot as Record<string, any>).notes ?? {}) as Record<
    string,
    { noteId: string; type: DocNoteType; body: IDocumentBody }
  >;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const cachedNotes = meta.docNotes ?? [];
  const fnSettings = getDocNoteSettingsFromSnapshot(snapshot, 'footnote');
  const enSettings = getDocNoteSettingsFromSnapshot(snapshot, 'endnote');

  const ranges = [...(snapshot.body.customRanges ?? [])]
    .filter(
      (r) => r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE
    )
    .sort((a, b) => a.startIndex - b.startIndex);

  let fnSeq = fnSettings.startAt;
  let enSeq = enSettings.startAt;
  const out: IDocNoteEntry[] = [];

  for (const r of ranges) {
    const rType: DocNoteType = r.rangeType === CustomRangeType.ENDNOTE ? 'endnote' : 'footnote';
    const props = (r.properties ?? {}) as Record<string, unknown>;
    const id = String(props.noteId || r.rangeId);
    const num =
      typeof props.number === 'number'
        ? props.number
        : rType === 'endnote'
          ? enSeq++
          : fnSeq++;
    if (typeof props.number === 'number') {
      if (rType === 'endnote') enSeq = Math.max(enSeq, props.number + 1);
      else fnSeq = Math.max(fnSeq, props.number + 1);
    }
    const fmt = rType === 'endnote' ? enSettings.numberFormat : fnSettings.numberFormat;
    const formattedMark =
      (typeof props.formattedMark === 'string' && props.formattedMark) ||
      snapshot.body.dataStream.slice(r.startIndex, r.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '') ||
      formatDocNoteNumber(num, fmt);
    const bag = notesBag[id];
    const cached = cachedNotes.find((n) => n.id === id);
    const text =
      (bag ? extractNoteBodyPlainText(bag.body) : '') ||
      cached?.text ||
      (typeof props.noteText === 'string' ? props.noteText : '');

    if (!noteType || rType === noteType) {
      out.push({
        id,
        noteType: rType,
        number: num,
        formattedMark,
        text,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }

  return out;
}

export function insertDocNoteIntoSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    noteType: DocNoteType;
    text: string;
    offset?: number;
    id?: string;
  }
): { snapshot: IDocumentData; note: IDocNoteEntry } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) {
    throw new Error('Document body is empty');
  }
  const body = nextSnapshot.body;
  const maxOffset = Math.max(0, body.dataStream.length - 2);
  const insertAt =
    typeof params.offset === 'number'
      ? Math.min(Math.max(0, params.offset), maxOffset)
      : maxOffset;

  const noteId = params.id || `${params.noteType === 'endnote' ? 'en' : 'fn'}_${generateRandomId(6)}`;
  const rangeId = `note_ref_${noteId}`;
  const tempMark = '1';

  const splicedBody = spliceDocumentBodySpan(body, insertAt, insertAt - 1, tempMark, {
    textStyle: {
      fs: 9,
      va: BaselineOffset.SUPERSCRIPT,
      cl: { rgb: '#2C53F1' },
    },
  });
  if (!splicedBody.customRanges) splicedBody.customRanges = [];
  splicedBody.customRanges.push({
    rangeId,
    rangeType: params.noteType === 'endnote' ? CustomRangeType.ENDNOTE : CustomRangeType.FOOTNOTE,
    startIndex: insertAt,
    endIndex: insertAt + tempMark.length - 1,
    wholeEntity: true,
    properties: {
      noteId,
      noteType: params.noteType,
      noteText: params.text,
    },
  });
  splicedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = splicedBody;

  const notesBag = { ...(((nextSnapshot as Record<string, any>).notes as Record<string, any>) ?? {}) };
  notesBag[noteId] = {
    noteId,
    type: params.noteType,
    body: buildNoteStoryBody(params.text),
  };
  (nextSnapshot as Record<string, any>).notes = notesBag;

  const allNotes = renumberDocNotesInPlace(nextSnapshot);
  const created = allNotes.find((n) => n.id === noteId) ?? {
    id: noteId,
    noteType: params.noteType,
    number: 1,
    formattedMark: '1',
    text: params.text,
    startIndex: insertAt,
    endIndex: insertAt,
  };
  return { snapshot: nextSnapshot, note: created };
}

export function updateDocNoteInSnapshot(
  sourceSnapshot: IDocumentData,
  noteId: string,
  nextText: string
): { snapshot: IDocumentData; updated: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, updated: false };

  const targetRange = nextSnapshot.body.customRanges?.find(
    (r) =>
      (r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE) &&
      ((r.properties as Record<string, unknown> | undefined)?.noteId === noteId || r.rangeId === noteId)
  );
  const notesBag = { ...(((nextSnapshot as Record<string, any>).notes as Record<string, any>) ?? {}) };
  if (!targetRange && !notesBag[noteId]) {
    return { snapshot: nextSnapshot, updated: false };
  }

  const effectiveId = String(
    (targetRange?.properties as Record<string, unknown> | undefined)?.noteId || noteId
  );
  const noteType: DocNoteType =
    targetRange?.rangeType === CustomRangeType.ENDNOTE || notesBag[effectiveId]?.type === 'endnote'
      ? 'endnote'
      : 'footnote';

  notesBag[effectiveId] = {
    noteId: effectiveId,
    type: noteType,
    body: buildNoteStoryBody(nextText),
  };
  (nextSnapshot as Record<string, any>).notes = notesBag;

  if (targetRange) {
    targetRange.properties = {
      ...(targetRange.properties ?? {}),
      noteText: nextText,
    };
  }

  renumberDocNotesInPlace(nextSnapshot);
  return { snapshot: nextSnapshot, updated: true };
}

export function deleteDocNoteFromSnapshot(
  sourceSnapshot: IDocumentData,
  noteId: string
): { snapshot: IDocumentData; deleted: boolean } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) return { snapshot: nextSnapshot, deleted: false };

  const targetRange = nextSnapshot.body.customRanges?.find(
    (r) =>
      (r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE) &&
      ((r.properties as Record<string, unknown> | undefined)?.noteId === noteId || r.rangeId === noteId)
  );
  const notesBag = { ...(((nextSnapshot as Record<string, any>).notes as Record<string, any>) ?? {}) };
  const effectiveId = String(
    (targetRange?.properties as Record<string, unknown> | undefined)?.noteId || noteId
  );

  if (!targetRange && !notesBag[effectiveId]) {
    return { snapshot: nextSnapshot, deleted: false };
  }

  if (targetRange) {
    const spliced = spliceDocumentBodySpan(
      nextSnapshot.body,
      targetRange.startIndex,
      targetRange.endIndex,
      ''
    );
    spliced.customRanges = (spliced.customRanges ?? []).filter(
      (r) => r.rangeId !== targetRange.rangeId
    );
    nextSnapshot.body = spliced;
  }

  delete notesBag[effectiveId];
  (nextSnapshot as Record<string, any>).notes = notesBag;

  renumberDocNotesInPlace(nextSnapshot);
  return { snapshot: nextSnapshot, deleted: true };
}

export function setDocNoteSettingsInSnapshot(
  sourceSnapshot: IDocumentData,
  noteType: DocNoteType,
  patch: Partial<IDocNoteSettings>
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const current = getDocNoteSettingsFromSnapshot(nextSnapshot, noteType);
  const merged: IDocNoteSettings = {
    numberFormat: patch.numberFormat ?? current.numberFormat,
    startAt:
      typeof patch.startAt === 'number' && patch.startAt >= 1
        ? Math.floor(patch.startAt)
        : current.startAt,
    restartRule: patch.restartRule ?? current.restartRule,
  };
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    noteSettings: {
      ...(meta.noteSettings ?? {}),
      [noteType]: merged,
    },
  });
  renumberDocNotesInPlace(nextSnapshot);
  return nextSnapshot;
}

// ============================================================================
// Multi-Level Lists (`bullet | decimal | lowerLetter | upperRoman | chineseCounting | checkbox`)
// ============================================================================

const BULLET_GLYPHS = ['\u2022', '\u25E6', '-'];

export function formatDocListMarker(
  glyphType: DocListGlyphType,
  level: number,
  countersAtLevels: number[],
  checked?: boolean
): string {
  const safeLvl = Math.max(0, Math.min(8, Math.floor(level)));
  const seq = Math.max(1, countersAtLevels[safeLvl] || 1);

  if (glyphType === 'checkbox') {
    return checked ? '[x]' : '[ ]';
  }
  if (glyphType === 'bullet') {
    return BULLET_GLYPHS[safeLvl % BULLET_GLYPHS.length];
  }
  if (glyphType === 'lowerLetter') {
    return `${toLowerLetter(seq)}.`;
  }
  if (glyphType === 'upperRoman') {
    return `${toRoman(seq, true)}.`;
  }
  if (glyphType === 'chineseCounting') {
    return `${toChineseCounting(seq)}、`;
  }
  // `'decimal'`: hierarchical `1.`, `1.1.`, `1.1.1.` for nested levels > 0
  if (safeLvl > 0) {
    const chain: number[] = [];
    for (let l = 0; l <= safeLvl; l++) {
      chain.push(Math.max(1, countersAtLevels[l] || 1));
    }
    return `${chain.join('.')}.`;
  }
  return `${seq}.`;
}

function buildUniverListTableEntry(listId: string, glyphType: DocListGlyphType): Record<string, unknown> {
  const nestingLevel = Array.from({ length: 9 }, (_, lvl) => ({
    startNumber: glyphType === 'bullet' || glyphType === 'checkbox' ? 0 : 1,
    glyphType: glyphType === 'bullet' || glyphType === 'checkbox' ? undefined : 2,
    glyphSymbol:
      glyphType === 'checkbox'
        ? '\u2610'
        : glyphType === 'bullet'
          ? BULLET_GLYPHS[lvl % BULLET_GLYPHS.length]
          : undefined,
    glyphFormat: glyphType === 'bullet' || glyphType === 'checkbox' ? ' %1' : ' %1.',
    hanging: { v: 18 },
    indentStart: { v: (lvl + 1) * 18 },
    paragraphProperties: {},
  }));
  return {
    listType: listId,
    nestingLevel,
  };
}

export function resolveListIdGlyphType(
  listId: string,
  nestingLevel: number,
  metaListDefs?: Record<string, { glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }>,
  bulletListType?: string
): DocListGlyphType {
  const def = metaListDefs?.[listId];
  if (def) {
    return def.levels?.[nestingLevel] ?? def.glyphType;
  }
  const hint = `${bulletListType || ''} ${listId}`.toLowerCase();
  if (hint.includes('check') || hint.includes('task')) return 'checkbox';
  if (hint.includes('lowerletter') || hint.includes('alpha')) return 'lowerLetter';
  if (hint.includes('roman')) return 'upperRoman';
  if (hint.includes('chinese') || hint.includes('ideograph')) return 'chineseCounting';
  if (hint.includes('order') || hint.includes('decimal') || hint.includes('num')) return 'decimal';
  return 'bullet';
}

export function insertDocListInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocListInsertSpec
): { snapshot: IDocumentData; listId: string; affectedParagraphIds: string[] } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, listId: '', affectedParagraphIds: [] };
  }

  const glyphType: DocListGlyphType = spec.glyphType ?? 'bullet';
  const nestingLevel = Math.max(0, Math.min(8, Math.floor(spec.nestingLevel ?? 0)));
  const listId =
    spec.listId ||
    `list_${glyphType === 'decimal' ? 'order' : glyphType}_${generateRandomId(5)}`;

  // Optionally insert new paragraph text when `spec.text` is supplied
  let startOff = spec.startOffset;
  let endOff = spec.endOffset;
  let explicitInsertedParaId: string | undefined;
  if (typeof spec.text === 'string') {
    const body = nextSnapshot.body;
    const appendBoundary = Math.max(0, body.dataStream.length - 1);
    const maxBodyOff = Math.max(0, body.dataStream.length - 2);
    const insAt =
      typeof startOff !== 'number' || startOff >= maxBodyOff
        ? appendBoundary
        : Math.max(0, startOff);
    const inserted = `${spec.text}\r`;
    const spliced = spliceDocumentBodySpan(body, insAt, insAt - 1, inserted);
    explicitInsertedParaId = `p_lst_${generateRandomId(5)}`;
    spliced.paragraphs = [
      ...(spliced.paragraphs ?? []),
      { startIndex: insAt + spec.text.length, paragraphId: explicitInsertedParaId },
    ].sort((a, b) => a.startIndex - b.startIndex);
    nextSnapshot.body = spliced;
    startOff = insAt;
    endOff = insAt + spec.text.length;
  }

  const sortedParas = [...(nextSnapshot.body.paragraphs ?? [])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  if (sortedParas.length === 0) {
    return { snapshot: nextSnapshot, listId, affectedParagraphIds: [] };
  }

  const effStart = typeof startOff === 'number' ? startOff : 0;
  const effEnd = typeof endOff === 'number' ? Math.max(effStart, endOff) : effStart;

  const affectedIds: string[] = [];
  for (let i = 0; i < sortedParas.length; i++) {
    const p = sortedParas[i];
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const pEnd = p.startIndex;
    const overlaps = explicitInsertedParaId
      ? p.paragraphId === explicitInsertedParaId
      : effStart === effEnd
        ? effStart >= pStart && effStart <= pEnd
        : pEnd >= effStart && pStart <= effEnd;
    if (!overlaps) continue;
    if (!p.paragraphId) {
      p.paragraphId = `p_${generateRandomId(6)}`;
    }
    p.bullet = {
      listId,
      listType: glyphType,
      nestingLevel,
      textStyle: {},
    };
    p.paragraphStyle = {
      ...(p.paragraphStyle ?? {}),
      indentStart: { v: (nestingLevel + 1) * 18 },
    } as any;
    affectedIds.push(p.paragraphId);
  }

  // Fallback to last paragraph if cursor was past last paragraph
  if (affectedIds.length === 0) {
    const last = sortedParas[sortedParas.length - 1];
    if (!last.paragraphId) last.paragraphId = `p_${generateRandomId(6)}`;
    last.bullet = {
      listId,
      listType: glyphType,
      nestingLevel,
      textStyle: {},
    };
    last.paragraphStyle = {
      ...(last.paragraphStyle ?? {}),
      indentStart: { v: (nestingLevel + 1) * 18 },
    } as any;
    affectedIds.push(last.paragraphId);
  }

  nextSnapshot.body.paragraphs = sortedParas;
  nextSnapshot.lists = {
    ...(nextSnapshot.lists ?? {}),
    [listId]: buildUniverListTableEntry(listId, glyphType) as any,
  };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const listDefs = { ...(meta.listDefinitions ?? {}) };
  listDefs[listId] = {
    glyphType: listDefs[listId]?.glyphType ?? glyphType,
    levels: {
      ...(listDefs[listId]?.levels ?? {}),
      [nestingLevel]: glyphType,
    },
  };
  const listChecks = { ...(meta.listParagraphChecks ?? {}) };
  if (glyphType === 'checkbox') {
    for (const pid of affectedIds) {
      listChecks[pid] = Boolean(spec.checked);
    }
  }
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    listDefinitions: listDefs,
    ...(Object.keys(listChecks).length > 0 ? { listParagraphChecks: listChecks } : {}),
  });

  return { snapshot: nextSnapshot, listId, affectedParagraphIds: affectedIds };
}

export function setDocListGlyphTypeInSnapshot(
  sourceSnapshot: IDocumentData,
  listIdOrParagraphId: string,
  glyphType: DocListGlyphType,
  level?: number
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body?.paragraphs) return nextSnapshot;

  let resolvedListId = listIdOrParagraphId;
  const hitByPara = nextSnapshot.body.paragraphs.find(
    (p) => p.paragraphId === listIdOrParagraphId && p.bullet?.listId
  );
  if (hitByPara?.bullet?.listId) {
    resolvedListId = hitByPara.bullet.listId;
  }

  for (const p of nextSnapshot.body.paragraphs) {
    if (p.bullet?.listId === resolvedListId) {
      if (level === undefined || (p.bullet.nestingLevel ?? 0) === level) {
        p.bullet = {
          ...p.bullet,
          listType: glyphType,
        };
      }
    }
  }

  nextSnapshot.lists = {
    ...(nextSnapshot.lists ?? {}),
    [resolvedListId]: buildUniverListTableEntry(resolvedListId, glyphType) as any,
  };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const listDefs = { ...(meta.listDefinitions ?? {}) };
  const prev = listDefs[resolvedListId];
  listDefs[resolvedListId] = {
    glyphType: level === undefined ? glyphType : (prev?.glyphType ?? glyphType),
    levels: {
      ...(prev?.levels ?? {}),
      ...(level !== undefined ? { [level]: glyphType } : {}),
    },
  };
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    listDefinitions: listDefs,
  });

  return nextSnapshot;
}

export function setDocListLevelInSnapshot(
  sourceSnapshot: IDocumentData,
  paragraphIdOrOffset: string | number,
  nestingLevel: number
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body?.paragraphs) return nextSnapshot;
  const clamped = Math.max(0, Math.min(8, Math.floor(nestingLevel)));
  const sortedParas = [...nextSnapshot.body.paragraphs].sort(
    (a, b) => a.startIndex - b.startIndex
  );

  for (let i = 0; i < sortedParas.length; i++) {
    const p = sortedParas[i];
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const match =
      typeof paragraphIdOrOffset === 'string'
        ? p.paragraphId === paragraphIdOrOffset
        : paragraphIdOrOffset >= pStart && paragraphIdOrOffset <= p.startIndex;
    if (!match) continue;
    if (p.bullet?.listId) {
      p.bullet = {
        ...p.bullet,
        nestingLevel: clamped,
      };
      p.paragraphStyle = {
        ...(p.paragraphStyle ?? {}),
        indentStart: { v: (clamped + 1) * 18 },
      } as any;
    }
    break;
  }

  nextSnapshot.body.paragraphs = sortedParas;
  return nextSnapshot;
}

export function toggleDocListCheckboxInSnapshot(
  sourceSnapshot: IDocumentData,
  paragraphId: string,
  checked?: boolean
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const checks = { ...(meta.listParagraphChecks ?? {}) };
  checks[paragraphId] = checked !== undefined ? checked : !checks[paragraphId];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    listParagraphChecks: checks,
  });
  return nextSnapshot;
}

export function getDocListsFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocListParagraphInfo[] {
  if (!snapshot?.body?.paragraphs?.length) return [];
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const sortedParas = [...snapshot.body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
  const countersByList = new Map<string, number[]>();
  const out: IDocListParagraphInfo[] = [];

  for (let idx = 0; idx < sortedParas.length; idx++) {
    const p = sortedParas[idx];
    if (!p.bullet?.listId) continue;

    const listId = p.bullet.listId;
    const lvl = Math.max(0, Math.min(8, Number(p.bullet.nestingLevel ?? 0)));
    const glyphType = resolveListIdGlyphType(
      listId,
      lvl,
      meta.listDefinitions,
      p.bullet.listType
    );

    let counters = countersByList.get(listId);
    if (!counters) {
      counters = new Array<number>(9).fill(0);
      countersByList.set(listId, counters);
    }
    counters[lvl] = (counters[lvl] || 0) + 1;
    for (let deeper = lvl + 1; deeper < 9; deeper++) {
      counters[deeper] = 0;
    }

    const pId = p.paragraphId || `p_${idx}`;
    const checked =
      glyphType === 'checkbox' ? Boolean(meta.listParagraphChecks?.[pId]) : undefined;
    const marker = formatDocListMarker(glyphType, lvl, counters, checked);
    const pStart = idx === 0 ? 0 : sortedParas[idx - 1].startIndex + 1;
    const text = snapshot.body.dataStream
      .slice(pStart, p.startIndex)
      .replace(/[\r\n\u0000-\u001F]/g, '');

    out.push({
      paragraphId: pId,
      paragraphIndex: idx,
      startIndex: pStart,
      listId,
      nestingLevel: lvl,
      glyphType,
      marker,
      ...(checked !== undefined ? { checked } : {}),
      text,
    });
  }

  return out;
}
