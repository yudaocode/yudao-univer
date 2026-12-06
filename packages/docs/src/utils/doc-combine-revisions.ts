import {
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentData,
  type IParagraph,
  type ITextRun,
  Tools,
} from '@univerjs/core';
import { exportDocxBytes, parseDocxBytesToDocData } from '../exporter/docx-exporter';
import {
  type IDocReviewerCopyInput,
  type IDocReviewerDocxInput,
  type IDocTrackRevision,
  YUDAO_DOCS_REVISIONS,
} from '../types/doc-sdt';
import {
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';

const AUTHOR_INSERT_PALETTE: ReadonlyArray<{ fg: string; bg: string }> = [
  { fg: '#2C53F1', bg: '#F3F5FF' },
  { fg: '#059669', bg: '#ECFDF5' },
  { fg: '#7C3AED', bg: '#F5F3FF' },
  { fg: '#D97706', bg: '#FFFBEB' },
  { fg: '#0284C7', bg: '#F0F9FF' },
];

const AUTHOR_DELETE_PALETTE: ReadonlyArray<{ fg: string; bg: string }> = [
  { fg: '#DC2626', bg: '#FEE2E2' },
  { fg: '#BE123C', bg: '#FFE4E6' },
  { fg: '#C2410C', bg: '#FFEDD5' },
  { fg: '#B91C1C', bg: '#FEF2F2' },
  { fg: '#9F1239', bg: '#FCE7F3' },
];

/**
 * Extracts the effective accepted body text stream of `doc` (stripping trailing `\r\n` and any
 * already-pending `<w:del>` deletion spans so both clean edited copies and Track-Changes copies
 * compare accurately against `baseDoc`).
 */
function extractEffectiveComparableStream(doc: Partial<IDocumentData>): string {
  const raw = doc?.body?.dataStream ?? '';
  if (!raw) return '';

  const meta = readDocTemplateMetadataFromSnapshot(doc);
  const pendingDeletes = (meta.revisions ?? [])
    .filter((r) => r.status === 'pending' && r.type === 'delete' && r.endIndex > r.startIndex)
    .sort((a, b) => a.startIndex - b.startIndex);

  let effective = '';
  if (pendingDeletes.length === 0) {
    effective = raw;
  } else {
    let cursor = 0;
    for (const del of pendingDeletes) {
      const st = Math.max(cursor, Math.min(del.startIndex, raw.length));
      const ed = Math.max(st, Math.min(del.endIndex, raw.length));
      if (st > cursor) {
        effective += raw.slice(cursor, st);
      }
      cursor = ed;
    }
    if (cursor < raw.length) {
      effective += raw.slice(cursor);
    }
  }

  return effective
    .replace(/\r\n$/, '')
    .replace(/\n$/, '')
    .replace(/\r$/, '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

function splitParagraphStrings(stream: string): string[] {
  return stream.split('\r');
}

function tokenizeIntraParagraph(line: string): string[] {
  if (!line) return [];
  const out: string[] = [];
  const re = /[A-Za-z0-9_]+|[ \t]+|[\u4E00-\u9FFF\u3400-\u4DBF]|./gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(line)) !== null) {
    out.push(m[0]);
  }
  return out;
}

function computeParagraphSimilarity(a: string, b: string): number {
  if (a === b) return 1;
  const ta = a.trim();
  const tb = b.trim();
  if (!ta && !tb) return 1;
  if (!ta || !tb) return 0;

  if (ta.length === 1 || tb.length === 1) {
    return ta === tb ? 1 : tb.includes(ta) || ta.includes(tb) ? 0.5 : 0;
  }

  const getBigrams = (s: string): Map<string, number> => {
    const map = new Map<string, number>();
    for (let i = 0; i < s.length - 1; i++) {
      const bg = s.slice(i, i + 2);
      map.set(bg, (map.get(bg) ?? 0) + 1);
    }
    return map;
  };

  const bgA = getBigrams(ta);
  const bgB = getBigrams(tb);
  let overlap = 0;
  for (const [k, cntA] of bgA.entries()) {
    const cntB = bgB.get(k) ?? 0;
    if (cntB > 0) overlap += Math.min(cntA, cntB);
  }
  return (2 * overlap) / Math.max(1, ta.length - 1 + (tb.length - 1));
}

/**
 * Aligns `baseParas` (`0..B-1`) with `revParas` (`0..R-1`) using similarity-weighted DP so
 * inserted/deleted paragraphs never misalign edited paragraphs.
 */
function alignParagraphSequences(
  baseParas: string[],
  revParas: string[]
): Array<{ baseIdx: number; revIdx: number }> {
  const B = baseParas.length;
  const R = revParas.length;
  if (B === 0 || R === 0) return [];

  if (B * R > 250_000) {
    // Linear exact/index fallback for huge documents
    const pairs: Array<{ baseIdx: number; revIdx: number }> = [];
    const len = Math.min(B, R);
    for (let i = 0; i < len; i++) {
      pairs.push({ baseIdx: i, revIdx: i });
    }
    return pairs;
  }

  const MIN_SIM = 0.3;
  const simMatrix: Float32Array[] = Array.from({ length: B }, () => new Float32Array(R));
  for (let i = 0; i < B; i++) {
    for (let j = 0; j < R; j++) {
      const sim = computeParagraphSimilarity(baseParas[i], revParas[j]);
      simMatrix[i][j] = sim >= MIN_SIM ? sim : -1;
    }
  }

  const dp: Float32Array[] = Array.from({ length: B + 1 }, () => new Float32Array(R + 1));
  for (let i = B - 1; i >= 0; i--) {
    for (let j = R - 1; j >= 0; j--) {
      let best = Math.max(dp[i + 1][j], dp[i][j + 1]);
      const sim = simMatrix[i][j];
      if (sim >= MIN_SIM) {
        const cand = sim + dp[i + 1][j + 1];
        if (cand >= best) best = cand;
      }
      dp[i][j] = best;
    }
  }

  const matched: Array<{ baseIdx: number; revIdx: number }> = [];
  let i = 0;
  let j = 0;
  while (i < B && j < R) {
    const sim = simMatrix[i][j];
    if (
      sim >= MIN_SIM &&
      Math.abs(dp[i][j] - (sim + dp[i + 1][j + 1])) <= 1e-4
    ) {
      matched.push({ baseIdx: i, revIdx: j });
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      i++;
    } else {
      j++;
    }
  }

  return matched;
}

/**
 * Computes matched `(baseTokIdx, revTokIdx)` pairs within a single paragraph via token-level LCS.
 */
function alignTokensLcs(
  aTokens: string[],
  bTokens: string[]
): Array<{ aIdx: number; bIdx: number }> {
  let pfx = 0;
  while (pfx < aTokens.length && pfx < bTokens.length && aTokens[pfx] === bTokens[pfx]) {
    pfx++;
  }
  let sfx = 0;
  while (
    sfx < aTokens.length - pfx &&
    sfx < bTokens.length - pfx &&
    aTokens[aTokens.length - 1 - sfx] === bTokens[bTokens.length - 1 - sfx]
  ) {
    sfx++;
  }

  const pairs: Array<{ aIdx: number; bIdx: number }> = [];
  for (let k = 0; k < pfx; k++) {
    pairs.push({ aIdx: k, bIdx: k });
  }

  const midA = aTokens.slice(pfx, aTokens.length - sfx);
  const midB = bTokens.slice(pfx, bTokens.length - sfx);
  const n = midA.length;
  const m = midB.length;

  if (n > 0 && m > 0 && n * m <= 2_500_000) {
    const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        if (midA[i] === midB[j]) {
          dp[i][j] = dp[i + 1][j + 1] + 1;
        } else {
          dp[i][j] = dp[i + 1][j] >= dp[i][j + 1] ? dp[i + 1][j] : dp[i][j + 1];
        }
      }
    }
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (midA[i] === midB[j]) {
        pairs.push({ aIdx: pfx + i, bIdx: pfx + j });
        i++;
        j++;
      } else if (dp[i + 1][j] >= dp[i][j + 1]) {
        i++;
      } else {
        j++;
      }
    }
  }

  for (let k = 0; k < sfx; k++) {
    pairs.push({
      aIdx: aTokens.length - sfx + k,
      bIdx: bTokens.length - sfx + k,
    });
  }

  return pairs;
}

interface IReviewerInsertionChunk {
  reviewerIdx: number;
  author: string;
  date: string;
  text: string;
}

interface IPreparedBaseParagraph {
  tokens: string[];
  deletedByToken: Array<number[]>; // indices of reviewers who deleted tokens[t]
  insertionsAtSlot: Array<IReviewerInsertionChunk[]>; // length = tokens.length + 1
}

export function getDocRevisionsFromSnapshot(
  docData: Partial<IDocumentData> | null | undefined
): IDocTrackRevision[] {
  if (!docData) return [];
  const meta = readDocTemplateMetadataFromSnapshot(docData);
  if (meta.revisions?.length) {
    return Tools.deepClone(meta.revisions);
  }
  const resEntry = (docData.resources ?? []).find((r) => r.name === YUDAO_DOCS_REVISIONS);
  if (resEntry?.data) {
    try {
      const parsed = JSON.parse(resEntry.data);
      if (Array.isArray(parsed)) return parsed as IDocTrackRevision[];
    } catch {
      // Ignore malformed JSON
    }
  }
  return [];
}

/**
 * Multi-Reviewer Document Revisions Combine (`多审阅副本合并 · Combine Revisions`):
 * - Computes paragraph-level + intra-paragraph token-level diffs of every reviewer copy against `baseDoc`;
 * - Synthesizes a single combined `IDocumentData` containing the merged text stream AND distinct per-author
 *   `insert` (`<w:ins>`) and `delete` (`<w:del>`) revision entries in `YUDAO_DOCS_REVISIONS`, preserving
 *   conflicting edits on the same paragraph from multiple reviewers for human accept/reject.
 */
export function combineReviewedDocuments(
  baseDoc: IDocumentData,
  reviewerCopies: IDocReviewerCopyInput[]
): IDocumentData {
  const nowIso = new Date().toISOString();
  const baseStream = extractEffectiveComparableStream(baseDoc);
  const baseParaStrings = splitParagraphStrings(baseStream);

  const preparedParas: IPreparedBaseParagraph[] = baseParaStrings.map((pStr) => {
    const tokens = tokenizeIntraParagraph(pStr);
    return {
      tokens,
      deletedByToken: Array.from({ length: tokens.length }, () => []),
      insertionsAtSlot: Array.from({ length: tokens.length + 1 }, () => []),
    };
  });

  // Paragraph-level new paragraphs inserted before `baseParas[pSlot]` (`0 <= pSlot <= baseParaStrings.length`)
  const insertedParasAtBoundary: Array<
    Array<{ reviewerIdx: number; author: string; date: string; text: string }>
  > = Array.from({ length: baseParaStrings.length + 1 }, () => []);

  // Whole-paragraph deletions where `tokens.length === 0` (blank paragraph removed) — text paragraphs mark all tokens deleted
  reviewerCopies.forEach((copy, revIdx) => {
    if (!copy?.doc) return;
    const author = (copy.author || `审阅人${revIdx + 1}`).trim();
    const copyMeta = readDocTemplateMetadataFromSnapshot(copy.doc);
    const fallbackDate = copyMeta.revisions?.[0]?.createdAt || nowIso;
    const date = copy.date || fallbackDate;

    const revStream = extractEffectiveComparableStream(copy.doc);
    const revParaStrings = splitParagraphStrings(revStream);
    const aligned = alignParagraphSequences(baseParaStrings, revParaStrings);

    // Add sentinel at the end to process trailing unmatched paragraphs uniformly
    const anchors = [...aligned, { baseIdx: baseParaStrings.length, revIdx: revParaStrings.length }];
    let prevBase = -1;
    let prevRev = -1;

    for (const anchor of anchors) {
      const unBStart = prevBase + 1;
      const unBEnd = anchor.baseIdx;
      const unRStart = prevRev + 1;
      const unREnd = anchor.revIdx;

      const pairCount = Math.min(unBEnd - unBStart, unREnd - unRStart);

      // Pair modified paragraphs that fell below MIN_SIM in sequential order before treating excess as pure add/del
      for (let k = 0; k < pairCount; k++) {
        const bIdx = unBStart + k;
        const rIdx = unRStart + k;
        diffParagraphIntoPrepared(
          preparedParas[bIdx]!,
          revParaStrings[rIdx]!,
          revIdx,
          author,
          date
        );
      }

      // Purely deleted base paragraphs
      for (let bIdx = unBStart + pairCount; bIdx < unBEnd; bIdx++) {
        const prep = preparedParas[bIdx]!;
        for (let t = 0; t < prep.tokens.length; t++) {
          prep.deletedByToken[t]!.push(revIdx);
        }
      }

      // Purely inserted reviewer paragraphs
      for (let rIdx = unRStart + pairCount; rIdx < unREnd; rIdx++) {
        const newParaText = revParaStrings[rIdx] ?? '';
        insertedParasAtBoundary[unBEnd]!.push({
          reviewerIdx: revIdx,
          author,
          date,
          text: newParaText,
        });
      }

      // Matched anchor paragraph: run token-level diff if modified
      if (anchor.baseIdx < baseParaStrings.length && anchor.revIdx < revParaStrings.length) {
        if (baseParaStrings[anchor.baseIdx] !== revParaStrings[anchor.revIdx]) {
          diffParagraphIntoPrepared(
            preparedParas[anchor.baseIdx]!,
            revParaStrings[anchor.revIdx]!,
            revIdx,
            author,
            date
          );
        }
      }

      prevBase = anchor.baseIdx;
      prevRev = anchor.revIdx;
    }
  });

  // Synthesize merged dataStream, paragraphs, textRuns, and per-author IDocTrackRevision entries
  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  const textRuns: ITextRun[] = [];
  const revisions: IDocTrackRevision[] = [];

  const reviewerMetaByIdx = reviewerCopies.map((c, idx) => {
    const copyMeta = c?.doc ? readDocTemplateMetadataFromSnapshot(c.doc) : {};
    return {
      author: (c?.author || `审阅人${idx + 1}`).trim(),
      date: c?.date || copyMeta.revisions?.[0]?.createdAt || nowIso,
    };
  });

  const emitPlainSpan = (txt: string) => {
    if (!txt) return;
    const st = dataStream.length;
    dataStream += txt;
    const ed = dataStream.length;
    textRuns.push({
      st,
      ed,
      ts: { cl: { rgb: '#1B1C1F' } },
    });
  };

  const emitRevisionSpan = (
    type: 'insert' | 'delete',
    reviewerIdx: number,
    txt: string,
    overrideAuthor?: string,
    overrideDate?: string
  ) => {
    if (!txt) return;
    const info = reviewerMetaByIdx[reviewerIdx] ?? {
      author: overrideAuthor || '审阅人',
      date: overrideDate || nowIso,
    };
    const author = overrideAuthor || info.author;
    const createdAt = overrideDate || info.date;
    const st = dataStream.length;
    dataStream += txt;
    const ed = dataStream.length;

    if (type === 'delete') {
      const palette = AUTHOR_DELETE_PALETTE[reviewerIdx % AUTHOR_DELETE_PALETTE.length]!;
      textRuns.push({
        st,
        ed,
        ts: {
          cl: { rgb: palette.fg },
          st: { s: 1 },
          bg: { rgb: palette.bg },
        },
      });
      revisions.push({
        id: `rev_del_${generateRandomId(6)}`,
        type: 'delete',
        author,
        createdAt,
        startIndex: st,
        endIndex: ed,
        text: txt,
        status: 'pending',
      });
    } else {
      const palette = AUTHOR_INSERT_PALETTE[reviewerIdx % AUTHOR_INSERT_PALETTE.length]!;
      textRuns.push({
        st,
        ed,
        ts: {
          cl: { rgb: palette.fg },
          ul: { s: 1 },
          bg: { rgb: palette.bg },
        },
      });
      revisions.push({
        id: `rev_ins_${generateRandomId(6)}`,
        type: 'insert',
        author,
        createdAt,
        startIndex: st,
        endIndex: ed,
        text: txt,
        status: 'pending',
      });
    }
  };

  const emitParagraphEnd = (sourcePara?: IParagraph) => {
    const pPos = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    paragraphs.push({
      ...(sourcePara?.paragraphStyle
        ? { paragraphStyle: Tools.deepClone(sourcePara.paragraphStyle) }
        : {}),
      ...(sourcePara?.bullet ? { bullet: Tools.deepClone(sourcePara.bullet) } : {}),
      startIndex: pPos,
      paragraphId: `p_cmb_${generateRandomId(5)}`,
    });
  };

  const baseSortedParas = [...(baseDoc.body?.paragraphs ?? [])].sort(
    (a, b) => a.startIndex - b.startIndex
  );

  for (let pIdx = 0; pIdx <= preparedParas.length; pIdx++) {
    // 1. Emit any whole inserted paragraphs before `pIdx`
    for (const insPara of insertedParasAtBoundary[pIdx]!) {
      if (insPara.text) {
        emitRevisionSpan('insert', insPara.reviewerIdx, insPara.text, insPara.author, insPara.date);
      }
      emitParagraphEnd();
    }

    if (pIdx >= preparedParas.length) break;

    const prep = preparedParas[pIdx]!;
    const srcPara = baseSortedParas[pIdx];

    // 2. Walk tokens and slots within `prep`, coalescing contiguous runs of same `(status, primaryDeletingReviewer)`
    const flushSlotInsertions = (slot: number) => {
      for (const ins of prep.insertionsAtSlot[slot]!) {
        const subLines = ins.text.split('\r');
        subLines.forEach((sub, sIdx) => {
          if (sub) {
            emitRevisionSpan('insert', ins.reviewerIdx, sub, ins.author, ins.date);
          }
          if (sIdx < subLines.length - 1) {
            emitParagraphEnd();
          }
        });
      }
    };

    flushSlotInsertions(0);

    let t = 0;
    while (t < prep.tokens.length) {
      const delReviewers = prep.deletedByToken[t]!;
      if (delReviewers.length === 0) {
        // Equal run up to next deletion or non-empty insertion slot
        let buf = prep.tokens[t]!;
        t++;
        while (
          t < prep.tokens.length &&
          prep.deletedByToken[t]!.length === 0 &&
          prep.insertionsAtSlot[t]!.length === 0
        ) {
          buf += prep.tokens[t]!;
          t++;
        }
        emitPlainSpan(buf);
        flushSlotInsertions(t);
      } else {
        // Deleted run attributed to primary deleting reviewer (`delReviewers[0]`)
        // Note: If a second reviewer deleted the exact same token span without deleting any other token in this hunk,
        // and only deleted (without inserting), we keep each base character once in `dataStream` so rejecting all
        // revisions restores `baseDoc` cleanly, while attributing contiguous deletion sub-spans accurately!
        const primaryReviewer = delReviewers[0]!;
        let delBuf = prep.tokens[t]!;
        t++;
        while (
          t < prep.tokens.length &&
          prep.deletedByToken[t]!.length > 0 &&
          prep.deletedByToken[t]![0] === primaryReviewer &&
          prep.insertionsAtSlot[t]!.length === 0
        ) {
          delBuf += prep.tokens[t]!;
          t++;
        }
        emitRevisionSpan('delete', primaryReviewer, delBuf);
        flushSlotInsertions(t);
      }
    }

    emitParagraphEnd(srcPara);
  }

  // Ensure at least 1 paragraph + trailing `\n` section break
  if (paragraphs.length === 0) {
    emitParagraphEnd();
  }
  const secPos = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;

  const baseMeta = readDocTemplateMetadataFromSnapshot(baseDoc);
  const leadAuthor = reviewerMetaByIdx[0]?.author || baseMeta.trackAuthor || '合并审阅';

  const combinedDoc: IDocumentData = {
    id: `doc_combine_${generateRandomId(6)}`,
    title: `${baseDoc.title || '文档'} (多方审阅合并)`,
    body: {
      dataStream,
      paragraphs,
      sectionBreaks: [{ startIndex: secPos, sectionId: `s_cmb_${generateRandomId(5)}` }],
      textRuns,
      customRanges: [],
    },
    documentStyle: Tools.deepClone(
      baseDoc.documentStyle ?? {
        pageSize: { width: 595.28, height: 841.89 },
        marginTop: 56,
        marginBottom: 56,
        marginLeft: 64,
        marginRight: 64,
      }
    ),
    ...(baseDoc.styles ? { styles: Tools.deepClone(baseDoc.styles) } : {}),
    ...(baseDoc.headers ? { headers: Tools.deepClone(baseDoc.headers) } : {}),
    ...(baseDoc.footers ? { footers: Tools.deepClone(baseDoc.footers) } : {}),
  };

  writeDocTemplateMetadataToSnapshot(combinedDoc, {
    ...baseMeta,
    trackChangesEnabled: true,
    trackAuthor: leadAuthor,
    revisions,
  });

  return combinedDoc;
}

function diffParagraphIntoPrepared(
  prep: IPreparedBaseParagraph,
  revParaStr: string,
  reviewerIdx: number,
  author: string,
  date: string
): void {
  const revTokens = tokenizeIntraParagraph(revParaStr);
  const matches = alignTokensLcs(prep.tokens, revTokens);
  const anchors = [...matches, { aIdx: prep.tokens.length, bIdx: revTokens.length }];

  let prevA = -1;
  let prevB = -1;
  for (const anc of anchors) {
    for (let a = prevA + 1; a < anc.aIdx; a++) {
      prep.deletedByToken[a]!.push(reviewerIdx);
    }
    if (anc.bIdx > prevB + 1) {
      const insText = revTokens.slice(prevB + 1, anc.bIdx).join('');
      if (insText) {
        prep.insertionsAtSlot[anc.aIdx]!.push({
          reviewerIdx,
          author,
          date,
          text: insText,
        });
      }
    }
    prevA = anc.aIdx;
    prevB = anc.bIdx;
  }
}

/**
 * Imports `baseDocxBytes` and every reviewer `.docx` input, runs `combineReviewedDocuments`,
 * and exports a combined `.docx` preserving multi-author `<w:ins w:author="..."/>` and `<w:del w:author="..."/>` OOXML markup.
 */
export async function combineReviewedDocxBytes(
  baseDocxBytes: Uint8Array,
  reviewerDocxInputs: IDocReviewerDocxInput[]
): Promise<Uint8Array> {
  const baseDoc = await parseDocxBytesToDocData(baseDocxBytes, '审阅基准原稿');
  const reviewerCopies: IDocReviewerCopyInput[] = [];
  for (let i = 0; i < reviewerDocxInputs.length; i++) {
    const item = reviewerDocxInputs[i]!;
    const parsedDoc = await parseDocxBytesToDocData(
      item.bytes,
      `${item.author || `审阅人${i + 1}`}审阅稿`
    );
    reviewerCopies.push({
      author: item.author,
      date: item.date,
      doc: parsedDoc,
    });
  }
  const combinedDoc = combineReviewedDocuments(baseDoc, reviewerCopies);
  return exportDocxBytes(combinedDoc);
}
