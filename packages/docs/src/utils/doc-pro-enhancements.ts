import {
  BooleanNumber,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentData,
  type IParagraph,
  type ISectionBreak,
  type ITable,
  type ITableCell,
  type ITableRow,
  type ITextRun,
  NamedStyleType,
  NumberUnitType,
  TableAlignmentType,
  TableRowHeightRule,
  TableTextWrapType,
  Tools,
} from '@univerjs/core';
import type {
  DocCalloutPreset,
  IDocDelimitedTableData,
  IDocEmbeddedCodeBlockEntry,
  IDocInsertMiniSheetSpec,
  IDocMarkdownShortcutMatch,
  IDocMiniSheet,
  IDocMiniSheetCell,
} from '../types/doc-sdt';
import { insertHorizontalDividerInSnapshot } from './doc-layout-and-typography';
import {
  insertSyntaxCodeBlockIntoSnapshot,
  tokenizeCodeLineForHighlight,
} from './doc-medical-and-blocks';
import { insertDocListInSnapshot } from './doc-notes-and-lists';
import {
  evaluateDocTableFormulasInPlace,
  evaluateSingleTableFormula,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';
import {
  clampSafeInsertOffset,
  convertTextToDocTableInSnapshot,
  insertCalloutIntoSnapshot,
  insertQuoteIntoSnapshot,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

// ============================================================================
// 1. Supported Code Block Languages & Live Code Block CRUD
// ============================================================================

export const DOC_SUPPORTED_CODE_LANGUAGES: ReadonlyArray<{ value: string; label: string }> = [
  { value: 'typescript', label: 'TypeScript' },
  { value: 'javascript', label: 'JavaScript' },
  { value: 'python', label: 'Python' },
  { value: 'java', label: 'Java' },
  { value: 'sql', label: 'SQL' },
  { value: 'json', label: 'JSON' },
  { value: 'html/css', label: 'HTML/CSS' },
  { value: 'bash', label: 'Bash' },
  { value: 'go', label: 'Go' },
  { value: 'rust', label: 'Rust' },
];

export function normalizeDocCodeLanguageLabel(rawLang?: string): string {
  const clean = (rawLang || 'typescript').trim().toLowerCase();
  const aliasMap: Record<string, string> = {
    ts: 'typescript',
    tsx: 'typescript',
    js: 'javascript',
    jsx: 'javascript',
    py: 'python',
    sh: 'bash',
    shell: 'bash',
    zsh: 'bash',
    golang: 'go',
    rs: 'rust',
    html: 'html/css',
    css: 'html/css',
  };
  return aliasMap[clean] || clean || 'typescript';
}

export function listDocCodeBlocks(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocEmbeddedCodeBlockEntry[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const stored = meta.codeBlocks ?? [];
  if (stored.length === 0) return [];
  const stream = snapshot?.body?.dataStream ?? '';
  if (!stream) {
    return stored.map((cb) => Tools.deepClone(cb));
  }

  const maxLen = Math.max(0, stream.length - 2);
  const out: IDocEmbeddedCodeBlockEntry[] = [];
  for (const cb of stored) {
    const st = Math.max(0, Math.min(cb.startIndex, maxLen));
    const ed = Math.max(st, Math.min(cb.endIndex, maxLen));
    const rawSlice = stream.slice(st, ed);
    if (rawSlice.startsWith('// [')) {
      const lines = rawSlice.split(DataStreamTreeTokenType.PARAGRAPH);
      const headerMatch = lines[0]?.match(/^\/\/\s*\[([^\]]+)\]/);
      const liveCode = lines.slice(1).join('\n');
      out.push({
        id: cb.id,
        language: cb.language || (headerMatch ? headerMatch[1].toLowerCase() : 'typescript'),
        code: liveCode || cb.code,
        startIndex: st,
        endIndex: ed,
      });
    } else {
      out.push(Tools.deepClone(cb));
    }
  }
  return out;
}

export function updateSyntaxCodeBlockInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: { code?: string; language?: string }
): { snapshot: IDocumentData; entry: IDocEmbeddedCodeBlockEntry } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const codeBlocks = [...(meta.codeBlocks ?? [])];
  const idx = codeBlocks.findIndex((cb) => cb.id === id);
  if (idx < 0) return null;

  const current = codeBlocks[idx];
  const nextLang = (patch.language ?? current.language ?? 'typescript').trim().toLowerCase();
  const nextCode = (patch.code ?? current.code ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const codeLines = nextCode.split('\n');
  const headerLine = `// [${nextLang.toUpperCase()}]`;
  const allLines = [headerLine, ...codeLines];
  const replacementStream = allLines.join(DataStreamTreeTokenType.PARAGRAPH);

  const maxStreamPos = Math.max(0, body.dataStream.length - 2);
  const oldStart = Math.max(0, Math.min(current.startIndex, maxStreamPos));
  const oldEndExclusive = Math.max(oldStart, Math.min(current.endIndex, maxStreamPos));
  const oldLen = oldEndExclusive - oldStart;
  const newLen = replacementStream.length;
  const delta = newLen - oldLen;

  const splicedBody = spliceMultiParagraphBodySpan(
    body,
    oldStart,
    oldEndExclusive - 1,
    replacementStream
  );

  // Apply syntax-highlighted monospace runs to the updated block span
  const keptRuns = (splicedBody.textRuns ?? []).filter(
    (r) => r.ed <= oldStart || r.st >= oldStart + newLen
  );
  const syntaxRuns: ITextRun[] = [];
  let cursor = oldStart;
  allLines.forEach((lineText, lineIdx) => {
    const lineStart = cursor;
    const lineEnd = lineStart + lineText.length;
    if (lineIdx === 0 && lineEnd > lineStart) {
      syntaxRuns.push({
        st: lineStart,
        ed: lineEnd,
        ts: {
          ff: 'Consolas',
          fs: 9,
          bl: 1,
          cl: { rgb: '#475569' },
          bg: { rgb: '#e2e8f0' },
        },
      });
    } else if (lineEnd > lineStart) {
      let tokPos = lineStart;
      for (const tok of tokenizeCodeLineForHighlight(lineText, nextLang)) {
        const tokEnd = tokPos + tok.text.length;
        if (tokEnd > tokPos) {
          syntaxRuns.push({
            st: tokPos,
            ed: tokEnd,
            ts: {
              ff: 'Consolas',
              fs: 9.5,
              bl: tok.bold ? 1 : 0,
              it: tok.italic ? 1 : 0,
              cl: { rgb: tok.color },
              bg: { rgb: '#f1f5f9' },
            },
          });
        }
        tokPos = tokEnd;
      }
    }
    cursor = lineIdx < allLines.length - 1 ? lineEnd + 1 : lineEnd;
  });

  splicedBody.textRuns = [...keptRuns, ...syntaxRuns]
    .sort((a, b) => a.st - b.st || a.ed - b.ed)
    .filter((r) => r.ed > r.st);
  nextSnapshot.body = splicedBody;

  const updatedEntry: IDocEmbeddedCodeBlockEntry = {
    id,
    language: nextLang,
    code: nextCode,
    startIndex: oldStart,
    endIndex: oldStart + newLen,
  };

  const nextCodeBlocks = codeBlocks.map((cb, i) => {
    if (i === idx) return updatedEntry;
    if (cb.startIndex >= oldEndExclusive) {
      return {
        ...cb,
        startIndex: cb.startIndex + delta,
        endIndex: cb.endIndex + delta,
      };
    }
    return cb;
  });

  const nextRevisions =
    meta.revisions?.length && delta !== 0
      ? shiftTrackRevisions(meta.revisions, oldStart, oldLen, newLen)
      : meta.revisions;

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    codeBlocks: nextCodeBlocks,
    ...(nextRevisions ? { revisions: nextRevisions } : {}),
  });

  return { snapshot: nextSnapshot, entry: updatedEntry };
}

export function removeSyntaxCodeBlockFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body) return null;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const target = (meta.codeBlocks ?? []).find((cb) => cb.id === id);
  if (!target) return null;

  const maxStreamPos = Math.max(0, body.dataStream.length - 2);
  const rmStart = Math.max(0, Math.min(target.startIndex, maxStreamPos));
  let rmEndInclusive = Math.max(rmStart, Math.min(target.endIndex, maxStreamPos)) - 1;
  if (
    rmEndInclusive + 1 < maxStreamPos &&
    body.dataStream[rmEndInclusive + 1] === DataStreamTreeTokenType.PARAGRAPH &&
    (body.paragraphs?.length ?? 0) > 1
  ) {
    rmEndInclusive += 1;
  }
  const removedLen = rmEndInclusive >= rmStart ? rmEndInclusive - rmStart + 1 : 0;
  if (removedLen > 0) {
    nextSnapshot.body = spliceMultiParagraphBodySpan(body, rmStart, rmEndInclusive, '');
  }

  const nextCodeBlocks = (meta.codeBlocks ?? [])
    .filter((cb) => cb.id !== id)
    .map((cb) =>
      cb.startIndex > rmStart
        ? {
            ...cb,
            startIndex: Math.max(0, cb.startIndex - removedLen),
            endIndex: Math.max(0, cb.endIndex - removedLen),
          }
        : cb
    );

  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    codeBlocks: nextCodeBlocks,
  });
  return nextSnapshot;
}

// ============================================================================
// 2. Markdown Auto-Shortcuts Parser & Snapshot Executor
// ============================================================================

/**
 * Pure deterministic parser for Markdown block auto-shortcuts at paragraph start:
 * - `# `, `## `, `### ` (up to `###### `) -> Heading 1..6
 * - `> ` -> Blockquote
 * - ```` ```lang ```` -> Code Block (`language = lang`)
 * - `:::info` / `:::warning` / `:::success` / `:::danger` -> Callout Block
 * - `- [ ] ` / `- [x] ` -> Interactive Checklist item
 * - `---` -> Horizontal Divider
 */
export function applyDocMarkdownShortcut(lineText: string): IDocMarkdownShortcutMatch | null {
  if (typeof lineText !== 'string') return null;
  const cleaned = lineText.replace(/[\r\n]/g, '');

  // 1. Headings: `# `, `## `, `### `, ..., `###### `
  const headingMatch = cleaned.match(/^(#{1,6})\s+(.*)$/);
  if (headingMatch) {
    const level = Math.min(6, Math.max(1, headingMatch[1].length)) as 1 | 2 | 3 | 4 | 5 | 6;
    return {
      kind: 'heading',
      trigger: `${headingMatch[1]} `,
      headingLevel: level,
      remainingText: headingMatch[2] ?? '',
    };
  }

  // 2. Blockquote: `> `
  const quoteMatch = cleaned.match(/^>\s+(.*)$/);
  if (quoteMatch) {
    return {
      kind: 'blockquote',
      trigger: '> ',
      remainingText: quoteMatch[1] ?? '',
    };
  }

  // 3. Fenced Code Block: ```lang or ```
  const codeMatch = cleaned.match(/^```([A-Za-z0-9_+#/-]*)(?:\s+(.*))?$/);
  if (codeMatch) {
    const rawLang = (codeMatch[1] || '').trim().toLowerCase();
    return {
      kind: 'codeBlock',
      trigger: `\`\`\`${codeMatch[1] || ''}`,
      language: rawLang || 'typescript',
      remainingText: codeMatch[2] ?? '',
    };
  }

  // 4. Callout Block: `:::info` / `:::warning` / `:::success` / `:::danger`
  const calloutMatch = cleaned.match(/^:::(info|warning|success|danger)(?:\s+(.*))?$/i);
  if (calloutMatch) {
    const preset = calloutMatch[1].toLowerCase() as DocCalloutPreset;
    return {
      kind: 'callout',
      trigger: `:::${preset}`,
      calloutPreset: preset,
      remainingText: calloutMatch[2] ?? '',
    };
  }

  // 5. Interactive Checklist: `- [ ] ` / `- [x] ` / `* [ ] `
  const checkMatch = cleaned.match(/^[-*]\s+\[([ xX])\]\s+(.*)$/);
  if (checkMatch) {
    const isChecked = checkMatch[1].toLowerCase() === 'x';
    return {
      kind: 'checklist',
      trigger: isChecked ? '- [x] ' : '- [ ] ',
      checked: isChecked,
      remainingText: checkMatch[2] ?? '',
    };
  }

  // 6. Horizontal Divider: `---`
  if (/^---\s*$/.test(cleaned)) {
    return {
      kind: 'divider',
      trigger: '---',
      remainingText: '',
    };
  }

  return null;
}

export function setDocParagraphHeadingInSnapshot(
  sourceSnapshot: IDocumentData,
  level: 0 | 1 | 2 | 3 | 4 | 5 | 6,
  offset?: number,
  textOverride?: string
): { snapshot: IDocumentData; cursorOffset: number } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  if (!body?.paragraphs?.length) return null;

  const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
  const targetOff =
    typeof offset === 'number'
      ? Math.max(0, Math.min(offset, Math.max(0, body.dataStream.length - 2)))
      : Math.max(0, body.dataStream.length - 2);
  let pIdx = sortedParas.findIndex((p) => p.startIndex >= targetOff);
  if (pIdx < 0) pIdx = sortedParas.length - 1;

  const para = sortedParas[pIdx];
  const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1].startIndex + 1;
  const pEndExclusive = para.startIndex;

  let workingBody = body;
  let finalEndOffset = pEndExclusive;
  if (typeof textOverride === 'string') {
    workingBody = spliceDocumentBodySpan(body, pStart, pEndExclusive - 1, textOverride);
    finalEndOffset = pStart + textOverride.length;
  }

  const fontSizeByLevel: Record<number, number> = {
    0: 11,
    1: 18,
    2: 15,
    3: 13,
    4: 12,
    5: 11,
    6: 10.5,
  };
  const fs = fontSizeByLevel[level] ?? 11;
  const isHeading = level >= 1 && level <= 6;

  const headingStyleMap: Record<number, NamedStyleType> = {
    0: NamedStyleType.NORMAL_TEXT,
    1: NamedStyleType.HEADING_1,
    2: NamedStyleType.HEADING_2,
    3: NamedStyleType.HEADING_3,
    4: NamedStyleType.HEADING_4,
    5: NamedStyleType.HEADING_5,
    6: (NamedStyleType.HEADING_5 + 1) as NamedStyleType,
  };

  workingBody.paragraphs = (workingBody.paragraphs ?? []).map((p) => {
    if (p.startIndex !== finalEndOffset) return p;
    return {
      ...p,
      paragraphStyle: {
        ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
        namedStyleType: headingStyleMap[level] ?? NamedStyleType.NORMAL_TEXT,
        spaceAbove: { v: isHeading ? 8 : 0 },
        spaceBelow: { v: isHeading ? 4 : 2 },
      } as any,
    };
  });

  if (finalEndOffset > pStart) {
    const filteredRuns = (workingBody.textRuns ?? []).filter(
      (r) => r.ed <= pStart || r.st >= finalEndOffset
    );
    filteredRuns.push({
      st: pStart,
      ed: finalEndOffset,
      ts: {
        fs,
        bl: isHeading ? 1 : 0,
        cl: { rgb: '#1B1C1F' },
      },
    });
    workingBody.textRuns = filteredRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  }

  nextSnapshot.body = workingBody;
  return { snapshot: nextSnapshot, cursorOffset: finalEndOffset };
}

export function applyDocMarkdownShortcutInSnapshot(
  sourceSnapshot: IDocumentData,
  offset?: number
): {
  snapshot: IDocumentData;
  match: IDocMarkdownShortcutMatch;
  cursorOffset: number;
} | null {
  const body = sourceSnapshot.body;
  if (!body?.paragraphs?.length) return null;

  const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
  const targetOff =
    typeof offset === 'number'
      ? Math.max(0, Math.min(offset, Math.max(0, body.dataStream.length - 2)))
      : Math.max(0, body.dataStream.length - 2);
  let pIdx = sortedParas.findIndex((p) => p.startIndex >= targetOff);
  if (pIdx < 0) pIdx = sortedParas.length - 1;

  const para = sortedParas[pIdx];
  const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1].startIndex + 1;
  const pEndExclusive = para.startIndex;
  const rawLine = body.dataStream.slice(pStart, pEndExclusive);
  const match = applyDocMarkdownShortcut(rawLine);
  if (!match) return null;

  if (match.kind === 'heading' && match.headingLevel) {
    const updated = setDocParagraphHeadingInSnapshot(
      sourceSnapshot,
      match.headingLevel,
      pStart,
      match.remainingText
    );
    if (!updated) return null;
    return { snapshot: updated.snapshot, match, cursorOffset: updated.cursorOffset };
  }

  // Strip the Markdown trigger text from the current paragraph first
  const baseSnap = Tools.deepClone(sourceSnapshot);
  baseSnap.body = spliceDocumentBodySpan(baseSnap.body!, pStart, pEndExclusive - 1, '');

  if (match.kind === 'checklist') {
    if (match.remainingText) {
      baseSnap.body = spliceDocumentBodySpan(baseSnap.body, pStart, pStart - 1, match.remainingText);
    }
    const listed = insertDocListInSnapshot(baseSnap, {
      glyphType: 'checkbox',
      checked: Boolean(match.checked),
      startOffset: pStart,
      endOffset: pStart + match.remainingText.length,
    });
    return {
      snapshot: listed.snapshot,
      match,
      cursorOffset: pStart + match.remainingText.length,
    };
  }

  if (match.kind === 'blockquote') {
    const quoted = insertQuoteIntoSnapshot(
      baseSnap,
      { text: match.remainingText || '引用内容' },
      pStart
    );
    return { snapshot: quoted.snapshot, match, cursorOffset: quoted.endOffset };
  }

  if (match.kind === 'callout') {
    const called = insertCalloutIntoSnapshot(
      baseSnap,
      {
        preset: match.calloutPreset ?? 'info',
        text: match.remainingText || '在此输入提示内容',
      },
      pStart
    );
    return { snapshot: called.snapshot, match, cursorOffset: called.endOffset };
  }

  if (match.kind === 'codeBlock') {
    const coded = insertSyntaxCodeBlockIntoSnapshot(
      baseSnap,
      {
        language: match.language || 'typescript',
        code: match.remainingText || '',
      },
      pStart
    );
    const meta = readDocTemplateMetadataFromSnapshot(coded.snapshot);
    const insertedLen = coded.entry.endIndex - coded.entry.startIndex;
    const shifted = (meta.codeBlocks ?? []).map((cb) =>
      cb.startIndex >= coded.entry.startIndex
        ? { ...cb, startIndex: cb.startIndex + insertedLen, endIndex: cb.endIndex + insertedLen }
        : cb
    );
    writeDocTemplateMetadataToSnapshot(coded.snapshot, {
      ...meta,
      codeBlocks: [...shifted, coded.entry],
    });
    return { snapshot: coded.snapshot, match, cursorOffset: coded.endOffset };
  }

  if (match.kind === 'divider') {
    const divided = insertHorizontalDividerInSnapshot(baseSnap, 'single', pStart);
    if (!divided) return null;
    return {
      snapshot: divided.snapshot,
      match,
      cursorOffset: divided.endOffset,
    };
  }

  return null;
}

// ============================================================================
// 3. Embedded Live Calculable Mini-Spreadsheet (`IDocMiniSheet`)
// ============================================================================

export function miniSheetColIndexToLetters(colIdx: number): string {
  let n = Math.max(0, Math.floor(colIdx)) + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function miniSheetLettersToColIndex(letters: string): number {
  let idx = 0;
  const upper = letters.trim().toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function miniSheetCellKey(rowIdx: number, colIdx: number): string {
  return `${miniSheetColIndexToLetters(colIdx)}${rowIdx + 1}`;
}

export function parseMiniSheetCellKey(cellRef: string): { row: number; col: number } | null {
  const m = cellRef.trim().toUpperCase().match(/^([A-Z]{1,2})(\d{1,3})$/);
  if (!m) return null;
  const col = miniSheetLettersToColIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (row < 0 || col < 0) return null;
  return { row, col };
}

function splitTopArgs(raw: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuotes: string | null = null;
  let cur = '';
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (inQuotes) {
      cur += ch;
      if (ch === inQuotes && raw[i - 1] !== '\\') {
        inQuotes = null;
      }
      continue;
    }
    if (ch === '"' || ch === "'") {
      inQuotes = ch;
      cur += ch;
      continue;
    }
    if (ch === '(') {
      depth++;
      cur += ch;
    } else if (ch === ')') {
      depth = Math.max(0, depth - 1);
      cur += ch;
    } else if (ch === ',' && depth === 0) {
      args.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim() || args.length > 0) {
    args.push(cur.trim());
  }
  return args;
}

function evalMiniSheetArithmetic(expr: string): number | null {
  const s = expr.replace(/\s+/g, '');
  if (!s || /[^0-9.+\-*/()]/.test(s)) return null;
  let pos = 0;

  const parseFactor = (): number | null => {
    if (s[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (s[pos] === '-') {
      pos++;
      const v = parseFactor();
      return v === null ? null : -v;
    }
    if (s[pos] === '(') {
      pos++;
      const inner = parseAddSub();
      if (inner === null || s[pos] !== ')') return null;
      pos++;
      return inner;
    }
    const start = pos;
    while (pos < s.length && ((s[pos] >= '0' && s[pos] <= '9') || s[pos] === '.')) pos++;
    if (pos === start) return null;
    const n = Number(s.slice(start, pos));
    return Number.isFinite(n) ? n : null;
  };

  const parseMulDiv = (): number | null => {
    let left = parseFactor();
    if (left === null) return null;
    while (pos < s.length && (s[pos] === '*' || s[pos] === '/')) {
      const op = s[pos++];
      const right = parseFactor();
      if (right === null) return null;
      if (op === '*') left *= right;
      else {
        if (right === 0) return 0;
        left /= right;
      }
    }
    return left;
  };

  const parseAddSub = (): number | null => {
    let left = parseMulDiv();
    if (left === null) return null;
    while (pos < s.length && (s[pos] === '+' || s[pos] === '-')) {
      const op = s[pos++];
      const right = parseMulDiv();
      if (right === null) return null;
      left = op === '+' ? left + right : left - right;
    }
    return left;
  };

  const out = parseAddSub();
  if (out === null || pos !== s.length || !Number.isFinite(out)) return null;
  return Math.round((out + Number.EPSILON) * 1e6) / 1e6;
}

function coerceMiniSheetNumber(val: string | number | undefined): number | null {
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  if (typeof val === 'string') {
    const cleaned = val.replace(/[¥￥$,，\s]/g, '').trim();
    if (!cleaned) return null;
    if (cleaned.endsWith('%')) {
      const p = Number(cleaned.slice(0, -1));
      return Number.isFinite(p) ? p / 100 : null;
    }
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

/**
 * Evaluates all formulas (`=SUM`, `=AVERAGE`, `=MIN`, `=MAX`, `=COUNT`, `=IF`, `=ROUND`, and `+ - * / ()` across cells)
 * inside an `IDocMiniSheet`, returning a new `IDocMiniSheet` with every cell's computed `value` populated.
 */
export function evaluateDocMiniSheet(sheet: IDocMiniSheet): IDocMiniSheet {
  const cloned = Tools.deepClone(sheet);
  cloned.rows = Math.max(1, Math.floor(cloned.rows || 4));
  cloned.cols = Math.max(1, Math.floor(cloned.cols || 4));
  if (!cloned.cells) cloned.cells = {};

  const normalizedCells: Record<string, IDocMiniSheetCell> = {};
  for (const [k, cell] of Object.entries(cloned.cells)) {
    normalizedCells[k.trim().toUpperCase()] = {
      ...cell,
      raw: String(cell?.raw ?? ''),
    };
  }
  cloned.cells = normalizedCells;

  const memo = new Map<string, string | number>();
  const visiting = new Set<string>();

  const evalCell = (key: string): string | number => {
    const upperKey = key.trim().toUpperCase();
    if (memo.has(upperKey)) return memo.get(upperKey)!;
    if (visiting.has(upperKey)) return '#CYCLE!';

    const cell = normalizedCells[upperKey];
    if (!cell || cell.raw === undefined || cell.raw === '') {
      memo.set(upperKey, '');
      return '';
    }
    const raw = String(cell.raw).trim();
    if (!raw.startsWith('=')) {
      const maybeNum = coerceMiniSheetNumber(raw);
      const isStrictNumeric = /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(raw);
      const val: string | number = isStrictNumeric && maybeNum !== null ? maybeNum : raw;
      cell.value = val;
      memo.set(upperKey, val);
      return val;
    }

    visiting.add(upperKey);
    const computed = evalExpr(raw.slice(1).trim());
    visiting.delete(upperKey);
    cell.value = computed;
    memo.set(upperKey, computed);
    return computed;
  };

  const collectRangeValues = (rangeToken: string): number[] => {
    const m = rangeToken.trim().toUpperCase().match(/^([A-Z]{1,2})(\d{1,3}):([A-Z]{1,2})(\d{1,3})$/);
    if (!m) return [];
    const c1 = miniSheetLettersToColIndex(m[1]);
    const r1 = Number(m[2]) - 1;
    const c2 = miniSheetLettersToColIndex(m[3]);
    const r2 = Number(m[4]) - 1;
    const nums: number[] = [];
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
      for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
        const v = evalCell(miniSheetCellKey(r, c));
        const n = coerceMiniSheetNumber(v);
        if (n !== null) nums.push(n);
      }
    }
    return nums;
  };

  const evalCondition = (condRaw: string): boolean => {
    const m = condRaw.match(/^([\s\S]+?)(>=|<=|<>|!=|==|=|>|<)([\s\S]+)$/);
    if (!m) {
      const v = evalExpr(condRaw);
      return Boolean(v && v !== 0 && v !== '0' && v !== 'FALSE');
    }
    const leftVal = evalExpr(m[1].trim());
    const op = m[2];
    const rightVal = evalExpr(m[3].trim());
    const leftNum = coerceMiniSheetNumber(leftVal);
    const rightNum = coerceMiniSheetNumber(rightVal);

    if (leftNum !== null && rightNum !== null) {
      if (op === '>') return leftNum > rightNum;
      if (op === '<') return leftNum < rightNum;
      if (op === '>=') return leftNum >= rightNum;
      if (op === '<=') return leftNum <= rightNum;
      if (op === '!=' || op === '<>') return leftNum !== rightNum;
      return leftNum === rightNum;
    }

    const ls = String(leftVal).trim();
    const rs = String(rightVal).trim();
    if (op === '!=' || op === '<>') return ls !== rs;
    if (op === '=' || op === '==') return ls === rs;
    return ls.localeCompare(rs) > 0 ? op === '>' || op === '>=' : op === '<' || op === '<=';
  };

  const evalFunctionCall = (fnName: string, innerStr: string): string | number => {
    const fn = fnName.toUpperCase();
    const args = splitTopArgs(innerStr);

    if (fn === 'IF') {
      const condOk = evalCondition(args[0] ?? '0');
      const branch = condOk ? (args[1] ?? '0') : (args[2] ?? '0');
      return evalExpr(branch);
    }

    if (fn === 'ROUND') {
      const base = coerceMiniSheetNumber(evalExpr(args[0] ?? '0')) ?? 0;
      const digits = Math.max(0, Math.min(8, Math.round(coerceMiniSheetNumber(evalExpr(args[1] ?? '0')) ?? 0)));
      const factor = 10 ** digits;
      return Math.round((base + Number.EPSILON) * factor) / factor;
    }

    const nums: number[] = [];
    for (const arg of args) {
      if (!arg) continue;
      if (/^[A-Za-z]{1,2}\d{1,3}:[A-Za-z]{1,2}\d{1,3}$/.test(arg.trim())) {
        nums.push(...collectRangeValues(arg));
      } else {
        const v = evalExpr(arg);
        const n = coerceMiniSheetNumber(v);
        if (n !== null) nums.push(n);
      }
    }

    if (fn === 'COUNT') return nums.length;
    if (nums.length === 0) return 0;
    if (fn === 'SUM') return Math.round((nums.reduce((a, b) => a + b, 0) + Number.EPSILON) * 1e6) / 1e6;
    if (fn === 'AVERAGE' || fn === 'AVG') {
      return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length + Number.EPSILON) * 1e6) / 1e6;
    }
    if (fn === 'MIN') return Math.min(...nums);
    if (fn === 'MAX') return Math.max(...nums);
    return 0;
  };

  const evalExpr = (exprRaw: string): string | number => {
    const trimmed = exprRaw.trim();
    if (!trimmed) return 0;
    if (
      (trimmed.startsWith('"') && trimmed.endsWith('"')) ||
      (trimmed.startsWith("'") && trimmed.endsWith("'"))
    ) {
      return trimmed.slice(1, -1);
    }

    // Direct top-level function call (necessary for `IF(...)` returning string literals)
    const topFn = trimmed.match(/^([A-Za-z_]+)\s*\(([\s\S]*)\)$/);
    if (topFn) {
      // Verify the outer parens match each other (not `SUM(A1:A2) + SUM(B1:B2)`)
      let depth = 0;
      let balanced = true;
      const openIdx = trimmed.indexOf('(');
      for (let i = openIdx; i < trimmed.length - 1; i++) {
        if (trimmed[i] === '(') depth++;
        else if (trimmed[i] === ')') depth--;
        if (depth === 0) {
          balanced = false;
          break;
        }
      }
      if (balanced) {
        return evalFunctionCall(topFn[1], topFn[2]);
      }
    }

    // Substitute nested / inline function calls first (`SUM(...)`, `AVERAGE(...)`, `ROUND(...)`, etc.)
    let working = trimmed;
    let guard = 0;
    while (/[A-Za-z_]+\s*\([^()]*\)/.test(working) && guard < 24) {
      guard++;
      working = working.replace(/([A-Za-z_]+)\s*\(([^()]*)\)/g, (_m, fn: string, inner: string) => {
        const res = evalFunctionCall(fn, inner);
        const n = coerceMiniSheetNumber(res) ?? 0;
        return n < 0 ? `(${n})` : String(n);
      });
    }

    // Direct single cell ref (`=A1`) that might evaluate to a string
    if (/^[A-Za-z]{1,2}\d{1,3}$/.test(working.trim())) {
      return evalCell(working.trim());
    }

    // Substitute remaining cell references (`A1`, `B4`) for arithmetic
    const arithStr = working.replace(/\b([A-Za-z]{1,2}\d{1,3})\b/g, (_m, ref: string) => {
      const v = evalCell(ref);
      const n = coerceMiniSheetNumber(v) ?? 0;
      return n < 0 ? `(${n})` : String(n);
    });

    const numRes = evalMiniSheetArithmetic(arithStr);
    return numRes !== null ? numRes : '#VALUE!';
  };

  for (const key of Object.keys(normalizedCells)) {
    evalCell(key);
  }

  return cloned;
}

export function formatMiniSheetCellDisplay(cell?: IDocMiniSheetCell): string {
  if (!cell) return '';
  const val = cell.value !== undefined ? cell.value : cell.raw ?? '';
  if (val === '' || val === undefined || val === null) return '';
  if (typeof val === 'number' && Number.isFinite(val)) {
    if (cell.numFmt === 'currency') return `¥${val.toFixed(2)}`;
    if (cell.numFmt === 'percent') return `${(val * 100).toFixed(1)}%`;
    if (cell.numFmt === '0.00') return val.toFixed(2);
    return String(Math.round((val + Number.EPSILON) * 10000) / 10000);
  }
  return String(val);
}

function buildMiniSheetTableBlockInBody(
  sourceSnapshot: IDocumentData,
  evaluatedSheet: IDocMiniSheet,
  rawOffset?: number
): { snapshot: IDocumentData; tableId: string; insertOffset: number; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const insertAt = clampSafeInsertOffset(body, rawOffset ?? evaluatedSheet.anchorIndex);
  const tableId = evaluatedSheet.tableId || `tbl_ms_${evaluatedSheet.id}`;
  const rowCount = Math.max(1, evaluatedSheet.rows);
  const colCount = Math.max(1, evaluatedSheet.cols);
  const colW = Math.floor(460 / colCount);

  let tblStream: string = DataStreamTreeTokenType.TABLE_START;
  const newParas: IParagraph[] = [];
  const newSections: ISectionBreak[] = [];
  const newRuns: ITextRun[] = [];
  const tableRows: ITableRow[] = [];
  const border = {
    color: { rgb: '#CBD5E1' },
    width: { v: 1, u: NumberUnitType.POINT },
  };

  for (let rIdx = 0; rIdx < rowCount; rIdx++) {
    tblStream += DataStreamTreeTokenType.TABLE_ROW_START;
    const cellDefs: ITableCell[] = [];
    for (let cIdx = 0; cIdx < colCount; cIdx++) {
      const cellKey = miniSheetCellKey(rIdx, cIdx);
      const cellSpec = evaluatedSheet.cells[cellKey];
      const cellText = formatMiniSheetCellDisplay(cellSpec);

      tblStream += DataStreamTreeTokenType.TABLE_CELL_START;
      const st = insertAt + tblStream.length;
      tblStream += cellText;
      const ed = insertAt + tblStream.length;
      if (ed > st && (rIdx === 0 || cellSpec?.bold)) {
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
        paragraphId: `p_ms_${generateRandomId(5)}`,
      });
      const sPos = insertAt + tblStream.length;
      tblStream += DataStreamTreeTokenType.SECTION_BREAK;
      newSections.push({
        startIndex: sPos,
        sectionId: `s_ms_${generateRandomId(5)}`,
      });
      tblStream += DataStreamTreeTokenType.TABLE_CELL_END;

      const bgColor = cellSpec?.bg || (rIdx === 0 ? '#F3F5FF' : undefined);
      cellDefs.push({
        margin: {
          start: { v: 8, u: NumberUnitType.POINT },
          end: { v: 8, u: NumberUnitType.POINT },
          top: { v: 4, u: NumberUnitType.POINT },
          bottom: { v: 4, u: NumberUnitType.POINT },
        },
        rowSpan: 1,
        columnSpan: 1,
        ...(bgColor ? { backgroundColor: { rgb: bgColor } } : {}),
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
  }

  tblStream += DataStreamTreeTokenType.TABLE_END;
  const delta = tblStream.length;

  body.dataStream = body.dataStream.slice(0, insertAt) + tblStream + body.dataStream.slice(insertAt);

  body.paragraphs = [
    ...(body.paragraphs ?? []).filter((p) => p.startIndex < insertAt),
    ...newParas,
    ...(body.paragraphs ?? [])
      .filter((p) => p.startIndex >= insertAt)
      .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  body.sectionBreaks = [
    ...(body.sectionBreaks ?? []).filter((s) => s.startIndex < insertAt),
    ...newSections,
    ...(body.sectionBreaks ?? [])
      .filter((s) => s.startIndex >= insertAt)
      .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (body.customBlocks) {
    body.customBlocks = body.customBlocks.map((b) => ({
      ...b,
      startIndex: b.startIndex >= insertAt ? b.startIndex + delta : b.startIndex,
    }));
  }

  if (body.customRanges) {
    body.customRanges = body.customRanges.map((r) => {
      if (r.startIndex >= insertAt) {
        return { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta };
      }
      if (insertAt > r.startIndex && insertAt <= r.endIndex) {
        return { ...r, endIndex: r.endIndex + delta };
      }
      return r;
    });
  }

  const shiftedTables = (body.tables ?? []).map((t) => ({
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
  body.tables = shiftedTables;

  const shiftedRuns: ITextRun[] = [];
  for (const run of body.textRuns ?? []) {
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
  body.textRuns = shiftedRuns.filter((r) => r.ed > r.st);

  if (!nextSnapshot.tableSource) nextSnapshot.tableSource = {};
  const tblDef: ITable & Record<string, unknown> = {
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
    yudaoMiniSheetId: evaluatedSheet.id,
  };
  nextSnapshot.tableSource[tableId] = tblDef;

  return {
    snapshot: nextSnapshot,
    tableId,
    insertOffset: insertAt,
    endOffset: insertAt + delta,
  };
}

function removeTableBlockFromSnapshotById(
  sourceSnapshot: IDocumentData,
  tableId: string
): { snapshot: IDocumentData; oldStartIndex: number } | null {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body;
  const tblRef = body?.tables?.find((t) => t.tableId === tableId);
  if (!body || !tblRef) return null;

  const tStart = tblRef.startIndex;
  const tEndExclusive = tblRef.endIndex;
  const removedLen = tEndExclusive - tStart;

  body.dataStream = body.dataStream.slice(0, tStart) + body.dataStream.slice(tEndExclusive);
  body.paragraphs = (body.paragraphs ?? [])
    .filter((p) => p.startIndex < tStart || p.startIndex >= tEndExclusive)
    .map((p) => (p.startIndex >= tEndExclusive ? { ...p, startIndex: p.startIndex - removedLen } : p));
  body.sectionBreaks = (body.sectionBreaks ?? [])
    .filter((s) => s.startIndex < tStart || s.startIndex >= tEndExclusive)
    .map((s) => (s.startIndex >= tEndExclusive ? { ...s, startIndex: s.startIndex - removedLen } : s));
  if (body.customBlocks) {
    body.customBlocks = body.customBlocks
      .filter((b) => b.startIndex < tStart || b.startIndex >= tEndExclusive)
      .map((b) => (b.startIndex >= tEndExclusive ? { ...b, startIndex: b.startIndex - removedLen } : b));
  }
  if (body.customRanges) {
    body.customRanges = body.customRanges
      .filter((r) => r.endIndex < tStart || r.startIndex >= tEndExclusive)
      .map((r) =>
        r.startIndex >= tEndExclusive
          ? { ...r, startIndex: r.startIndex - removedLen, endIndex: r.endIndex - removedLen }
          : r
      );
  }
  if (body.textRuns) {
    const nextRuns: ITextRun[] = [];
    for (const tr of body.textRuns) {
      if (tr.ed <= tStart) nextRuns.push(tr);
      else if (tr.st >= tEndExclusive) {
        nextRuns.push({ ...tr, st: tr.st - removedLen, ed: tr.ed - removedLen });
      } else {
        if (tr.st < tStart) nextRuns.push({ ...tr, ed: tStart });
        if (tr.ed > tEndExclusive) {
          nextRuns.push({ ...tr, st: tStart, ed: tr.ed - removedLen });
        }
      }
    }
    body.textRuns = nextRuns.filter((r) => r.ed > r.st);
  }
  body.tables = (body.tables ?? [])
    .filter((t) => t.tableId !== tableId)
    .map((t) =>
      t.startIndex >= tEndExclusive
        ? { ...t, startIndex: t.startIndex - removedLen, endIndex: t.endIndex - removedLen }
        : t
    );
  if (nextSnapshot.tableSource) {
    delete nextSnapshot.tableSource[tableId];
  }
  return { snapshot: nextSnapshot, oldStartIndex: tStart };
}

export function insertDocMiniSheetInSnapshot(
  sourceSnapshot: IDocumentData,
  spec?: IDocInsertMiniSheetSpec,
  offset?: number
): { snapshot: IDocumentData; miniSheet: IDocMiniSheet; endOffset: number } {
  const id = spec?.id || `ms_${generateRandomId(6)}`;
  const defaultCells: Record<string, IDocMiniSheetCell> = {
    A1: { raw: '项目', bold: true, bg: '#F3F5FF' },
    B1: { raw: '数量', bold: true, bg: '#F3F5FF' },
    C1: { raw: '单价', bold: true, bg: '#F3F5FF' },
    D1: { raw: '小计', bold: true, bg: '#F3F5FF' },
    A2: { raw: '软件许可' },
    B2: { raw: '5' },
    C2: { raw: '1200' },
    D2: { raw: '=B2*C2' },
    A3: { raw: '实施服务' },
    B3: { raw: '2' },
    C3: { raw: '3000' },
    D3: { raw: '=B3*C3' },
    A4: { raw: '合计', bold: true },
    B4: { raw: '=SUM(B2:B3)', bold: true },
    C4: { raw: '' },
    D4: { raw: '=SUM(D2:D3)', bold: true },
  };

  const rawSheet: IDocMiniSheet = {
    id,
    title: spec?.title || '内嵌计算表',
    rows: Math.max(1, spec?.rows ?? 4),
    cols: Math.max(1, spec?.cols ?? 4),
    cells: spec?.cells ? Tools.deepClone(spec.cells) : defaultCells,
    anchorIndex: offset ?? spec?.anchorIndex,
    tableId: spec?.tableId || `tbl_ms_${id}`,
  };
  const evaluated = evaluateDocMiniSheet(rawSheet);
  const built = buildMiniSheetTableBlockInBody(sourceSnapshot, evaluated, offset);
  evaluated.anchorIndex = built.insertOffset;
  evaluated.tableId = built.tableId;

  const meta = readDocTemplateMetadataFromSnapshot(built.snapshot);
  writeDocTemplateMetadataToSnapshot(built.snapshot, {
    ...meta,
    miniSheets: {
      ...(meta.miniSheets ?? {}),
      [id]: evaluated,
    },
  });

  return {
    snapshot: built.snapshot,
    miniSheet: evaluated,
    endOffset: built.endOffset,
  };
}

export function updateDocMiniSheetInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: Partial<Omit<IDocMiniSheet, 'id'>>
): { snapshot: IDocumentData; miniSheet: IDocMiniSheet } | null {
  const existingList = listDocMiniSheets(sourceSnapshot);
  const existing = existingList.find((m) => m.id === id);
  if (!existing) return null;

  const merged: IDocMiniSheet = evaluateDocMiniSheet({
    ...existing,
    ...Tools.deepClone(patch),
    id,
    cells: patch.cells ? Tools.deepClone(patch.cells) : Tools.deepClone(existing.cells),
  });

  let workingSnap = Tools.deepClone(sourceSnapshot);
  let anchor = merged.anchorIndex;
  const oldTableId = existing.tableId || `tbl_ms_${id}`;
  const removed = removeTableBlockFromSnapshotById(workingSnap, oldTableId);
  if (removed) {
    workingSnap = removed.snapshot;
    anchor = removed.oldStartIndex;
  }

  const built = buildMiniSheetTableBlockInBody(workingSnap, merged, anchor);
  merged.anchorIndex = built.insertOffset;
  merged.tableId = built.tableId;

  const meta = readDocTemplateMetadataFromSnapshot(built.snapshot);
  writeDocTemplateMetadataToSnapshot(built.snapshot, {
    ...meta,
    miniSheets: {
      ...(meta.miniSheets ?? {}),
      [id]: merged,
    },
  });

  return { snapshot: built.snapshot, miniSheet: merged };
}

export function removeDocMiniSheetFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  const existing = listDocMiniSheets(sourceSnapshot).find((m) => m.id === id);
  if (!existing) return null;

  let workingSnap = Tools.deepClone(sourceSnapshot);
  const tableId = existing.tableId || `tbl_ms_${id}`;
  const removed = removeTableBlockFromSnapshotById(workingSnap, tableId);
  if (removed) {
    workingSnap = removed.snapshot;
  }

  const meta = readDocTemplateMetadataFromSnapshot(workingSnap);
  const nextSheets = { ...(meta.miniSheets ?? {}) };
  delete nextSheets[id];
  writeDocTemplateMetadataToSnapshot(workingSnap, {
    ...meta,
    miniSheets: Object.keys(nextSheets).length > 0 ? nextSheets : undefined,
  });
  return workingSnap;
}

export function listDocMiniSheets(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocMiniSheet[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const map = meta.miniSheets ?? {};
  const liveTableIds = new Set((snapshot?.body?.tables ?? []).map((t) => t.tableId));
  const out: IDocMiniSheet[] = [];

  for (const sheet of Object.values(map)) {
    if (!sheet) continue;
    // If the mini-sheet had a bound body table that was undone/deleted from a live body with tables array, reconcile
    if (sheet.tableId && snapshot?.body?.tables !== undefined && !liveTableIds.has(sheet.tableId)) {
      continue;
    }
    const evaluated = evaluateDocMiniSheet(sheet);
    if (sheet.tableId) {
      const tblRef = snapshot?.body?.tables?.find((t) => t.tableId === sheet.tableId);
      if (tblRef) evaluated.anchorIndex = tblRef.startIndex;
    }
    out.push(evaluated);
  }
  return out.sort((a, b) => (a.anchorIndex ?? 0) - (b.anchorIndex ?? 0));
}

// ============================================================================
// 4. Text <-> Table Delimiter Conversion (`\t`, `,`, `;`, `|`, custom)
// ============================================================================

export function convertDelimitedTextToTableData(
  text: string,
  delimiter?: string
): IDocDelimitedTableData {
  const normalized = (text ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const rawLines = normalized.split('\n');
  while (rawLines.length > 1 && rawLines[rawLines.length - 1].trim() === '') {
    rawLines.pop();
  }
  if (rawLines.length === 0 || (rawLines.length === 1 && rawLines[0].trim() === '')) {
    return { rows: [], rowCount: 0, colCount: 0, delimiter: delimiter || '\t' };
  }

  const effectiveDelim =
    delimiter !== undefined && delimiter !== ''
      ? delimiter
      : normalized.includes('\t')
        ? '\t'
        : normalized.includes('|')
          ? '|'
          : normalized.includes(';')
            ? ';'
            : normalized.includes(',')
              ? ','
              : '\t';

  const stripOuterPipes =
    effectiveDelim === '|' &&
    rawLines.every((ln) => ln.trim().startsWith('|') && ln.trim().endsWith('|') && ln.trim().length > 1);

  const filteredLines =
    effectiveDelim === '|'
      ? rawLines.filter((ln) => !/^\|?\s*:?-{2,}:?(?:\s*\|\s*:?-{2,}:?)+\s*\|?$/.test(ln.trim()))
      : rawLines;

  const splitDelimitedLine = (line: string, delim: string): string[] => {
    const out: string[] = [];
    let cur = '';
    let inQuotes = false;
    let i = 0;
    while (i < line.length) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          cur += '"';
          i += 2;
          continue;
        }
        inQuotes = !inQuotes;
        i++;
        continue;
      }
      if (!inQuotes && line.startsWith(delim, i)) {
        out.push(cur.trim());
        cur = '';
        i += delim.length;
        continue;
      }
      cur += ch;
      i++;
    }
    out.push(cur.trim());
    return out;
  };

  const matrix = filteredLines.map((ln) => {
    const lineBody = stripOuterPipes ? ln.trim().slice(1, -1) : ln;
    return splitDelimitedLine(lineBody, effectiveDelim);
  });

  const colCount = Math.max(1, ...matrix.map((r) => r.length));
  const rows = matrix.map((r) => Array.from({ length: colCount }, (_, c) => r[c] ?? ''));
  return {
    rows,
    rowCount: rows.length,
    colCount,
    delimiter: effectiveDelim,
  };
}

function escapeCellForDelimiter(raw: string, delimiter: string): string {
  const cleaned = String(raw ?? '').replace(/[\r\n]/g, ' ').trim();
  if (delimiter !== '\t' && (cleaned.includes(delimiter) || cleaned.includes('"'))) {
    return `"${cleaned.replace(/"/g, '""')}"`;
  }
  return cleaned;
}

export function convertTableDataToDelimitedText(
  tableDataOrSnapshot: string[][] | Partial<IDocumentData> | null | undefined,
  delimiter = '\t',
  tableIndex = 0
): string {
  if (!tableDataOrSnapshot) return '';
  if (Array.isArray(tableDataOrSnapshot)) {
    return tableDataOrSnapshot
      .map((row) => row.map((cell) => escapeCellForDelimiter(cell, delimiter)).join(delimiter))
      .join('\n');
  }
  const body = tableDataOrSnapshot.body;
  const tblRef = body?.tables?.[tableIndex];
  if (!body || !tblRef) return '';
  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  return parsedRows
    .map((r) =>
      r.cells
        .map((c) => escapeCellForDelimiter(c.rawText.replace(/[\r\n\u0000-\u001F]/g, ''), delimiter))
        .join(delimiter)
    )
    .join('\n');
}

export function convertDocTableToTextInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndexOrId: number | string = 0,
  delimiter = '\t'
): { snapshot: IDocumentData; text: string; insertOffset: number } | null {
  const body = sourceSnapshot.body;
  if (!body?.tables?.length) return null;

  const tblIdx =
    typeof tableIndexOrId === 'string'
      ? body.tables.findIndex((t) => t.tableId === tableIndexOrId)
      : tableIndexOrId;
  const tblRef = body.tables[tblIdx];
  if (!tblRef) return null;

  const text = convertTableDataToDelimitedText(sourceSnapshot, delimiter, tblIdx);
  const removed = removeTableBlockFromSnapshotById(sourceSnapshot, tblRef.tableId);
  if (!removed) return null;

  const insertAt = clampSafeInsertOffset(removed.snapshot.body!, removed.oldStartIndex);
  const streamLines = text.split('\n').join(DataStreamTreeTokenType.PARAGRAPH);
  removed.snapshot.body = spliceMultiParagraphBodySpan(
    removed.snapshot.body!,
    insertAt,
    insertAt - 1,
    `${streamLines}${DataStreamTreeTokenType.PARAGRAPH}`
  );

  return {
    snapshot: removed.snapshot,
    text,
    insertOffset: insertAt,
  };
}

export function convertSelectedTextToTableInSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    text?: string;
    delimiter?: string;
    startOffset?: number;
    endOffset?: number;
  }
): { snapshot: IDocumentData; tableId: string; endOffset: number } | null {
  let workingSnap = Tools.deepClone(sourceSnapshot);
  const body = workingSnap.body;
  if (!body) return null;

  let rawText = params.text;
  let insertOffset = params.startOffset;

  if (
    rawText === undefined &&
    typeof params.startOffset === 'number' &&
    typeof params.endOffset === 'number' &&
    params.endOffset > params.startOffset
  ) {
    const st = Math.max(0, params.startOffset);
    const ed = Math.min(Math.max(0, body.dataStream.length - 2), params.endOffset);
    rawText = body.dataStream.slice(st, ed).replace(/\r/g, '\n');
    workingSnap.body = spliceMultiParagraphBodySpan(body, st, ed - 1, '');
    insertOffset = st;
  }

  if (!rawText?.trim()) return null;
  const parsed = convertDelimitedTextToTableData(rawText, params.delimiter);
  if (parsed.rowCount === 0) return null;
  const normalizedText = parsed.rows.map((r) => r.join('\t')).join('\n');
  return convertTextToDocTableInSnapshot(workingSnap, normalizedText, '\t', insertOffset);
}

// ============================================================================
// 5. Word Positional Table Formulas (`ABOVE`, `BELOW`, `LEFT`, `RIGHT`)
// ============================================================================

/**
 * Evaluates a Word positional or cell-reference table formula (`=SUM(ABOVE)`, `=SUM(LEFT)`, `=SUM(RIGHT)`,
 * `=SUM(BELOW)`, `=AVERAGE(ABOVE)`, `=COUNT(ABOVE)`, `=MAX(LEFT)`, `=MIN(LEFT)`, `=A2*B2`, `=ROUND(...)`)
 * against a 2D `tableGrid`.
 */
export function evaluateDocTableFormula(
  tableGrid: Array<Array<string | number>>,
  rowIdx: number,
  colIdx: number,
  formulaExpr: string
): number | string {
  const stringGrid: string[][] = (tableGrid ?? []).map((row) =>
    (row ?? []).map((cell) => (cell === null || cell === undefined ? '' : String(cell)))
  );
  const normalized = formulaExpr.trim().startsWith('=')
    ? formulaExpr.trim()
    : `=${formulaExpr.trim()}`;
  const rawResult = evaluateSingleTableFormula(normalized, rowIdx, colIdx, stringGrid);
  if (rawResult === null) return 0;
  const maybeNum = Number(rawResult);
  if (rawResult.trim() !== '' && Number.isFinite(maybeNum)) {
    return maybeNum;
  }
  return rawResult;
}

/**
 * Recalculates all Word positional & cell-reference formulas across all tables in `docData`,
 * preserving `<w:fldSimple w:instr=" =... ">` customRanges and cell formula metadata.
 */
export function recalculateDocTableFormulas(docData: IDocumentData): IDocumentData {
  const cloned = Tools.deepClone(docData);
  evaluateDocTableFormulasInPlace(cloned);
  return cloned;
}

export function setDocTableCellFormulaInSnapshot(
  sourceSnapshot: IDocumentData,
  tableIndexOrId: number | string,
  rowIndex: number,
  colIndex: number,
  formulaExpr: string
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body?.tables?.length) return null;
  const tblRef =
    typeof tableIndexOrId === 'string'
      ? body.tables.find((t) => t.tableId === tableIndexOrId)
      : body.tables[tableIndexOrId];
  if (!tblRef) return null;

  const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
  const targetCell = parsedRows[rowIndex]?.cells?.[colIndex];
  if (!targetCell) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const trimmed = formulaExpr.trim();
  const normalizedFormula = trimmed
    ? trimmed.startsWith('=')
      ? trimmed
      : `=${trimmed}`
    : '';

  const cellKey = `${tblRef.tableId}:${rowIndex}:${colIndex}`;
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextCellProps = { ...(meta.tableCellProperties ?? {}) };

  if (!normalizedFormula) {
    if (nextCellProps[cellKey]) {
      const rest = { ...nextCellProps[cellKey] };
      delete rest.formula;
      nextCellProps[cellKey] = rest;
    }
    nextSnapshot.body!.customRanges = (nextSnapshot.body!.customRanges ?? []).filter((cr) => {
      if (cr.startIndex < targetCell.contentStart || cr.endIndex >= targetCell.textEndExclusive) {
        return true;
      }
      return (cr.properties as any)?.yudaoBlockKind !== 'tableFormulaField';
    });
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      tableCellProperties: nextCellProps,
    });
    return nextSnapshot;
  }

  nextCellProps[cellKey] = {
    ...(nextCellProps[cellKey] ?? {}),
    formula: normalizedFormula,
  };
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    tableCellProperties: nextCellProps,
  });

  // Put raw formula into cell span and evaluate immediately so both display value and `tableFormulaField` range are set
  nextSnapshot.body = spliceDocumentBodySpan(
    nextSnapshot.body!,
    targetCell.contentStart,
    targetCell.textEndExclusive - 1,
    normalizedFormula
  );
  evaluateDocTableFormulasInPlace(nextSnapshot);
  return nextSnapshot;
}
