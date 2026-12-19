import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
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
  DocListGlyphType,
  IDocCalloutBlock,
  IDocEmbeddedCodeBlockEntry,
  IDocLatexFormulaSpec,
  IDocQuoteBlock,
} from '../types/doc-sdt';
import { layoutLatexFormulaWidget } from '../utils/doc-latex-engine';
import {
  encodeUtf8Base64DataUri,
  tokenizeCodeLineForHighlight,
} from '../utils/doc-medical-and-blocks';
import {
  getDocListsFromSnapshot,
  listDocNotesFromSnapshot,
} from '../utils/doc-notes-and-lists';
import {
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';
import {
  attachDrawingMetaRangeOnBody,
  listDocCallouts,
  listDocQuotes,
  listLiveLatexFormulas,
} from '../utils/doc-v204-enhancements';

export type DocMarkdownAlign = 'left' | 'center' | 'right' | 'none';

const GFM_CALLOUT_PRESETS: Record<
  string,
  { preset: DocCalloutPreset; bg: string; border: string; text: string }
> = {
  NOTE: { preset: 'info', bg: '#F3F5FF', border: '#2C53F1', text: '#1B1C1F' },
  TIP: { preset: 'success', bg: '#ECFDF5', border: '#10B981', text: '#065F46' },
  IMPORTANT: { preset: 'info', bg: '#EEF2FF', border: '#4F46E5', text: '#1E1B4B' },
  WARNING: { preset: 'warning', bg: '#FFFBEB', border: '#F59E0B', text: '#92400E' },
  CAUTION: { preset: 'danger', bg: '#FEF2F2', border: '#DC2626', text: '#991B1B' },
};

function escapeSvgXml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildPlaceholderImageDataUri(alt: string, url: string): string {
  const safeAlt = escapeSvgXml((alt || 'Image').slice(0, 36));
  const safeUrl = escapeSvgXml(url.slice(0, 48));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="240" height="72" viewBox="0 0 240 72"><rect x="1" y="1" width="238" height="70" rx="6" fill="#F9FAFB" stroke="#E3E5EA"/><text x="14" y="30" fill="#1B1C1F" font-size="12" font-weight="600" font-family="sans-serif">${safeAlt}</text><text x="14" y="50" fill="#7D8698" font-size="10" font-family="monospace">${safeUrl}</text></svg>`;
  return encodeUtf8Base64DataUri('image/svg+xml', svg);
}

interface IMdInlineContext {
  getOffset: () => number;
  appendStream: (s: string) => void;
  pushRun: (run: ITextRun) => void;
  pushRange: (range: ICustomRange) => void;
  pushCustomBlock: (startIndex: number, blockId: string) => void;
  registerDrawing: (blockId: string, drawing: Record<string, unknown>) => void;
  registerLatex: (id: string, spec: IDocLatexFormulaSpec) => void;
  unitId: string;
}

function emitMarkdownInlineSegments(
  rawLine: string,
  baseStyle: ITextStyle | undefined,
  ctx: IMdInlineContext
): void {
  let i = 0;
  const n = rawLine.length;

  const pushStyledText = (txt: string, extraStyle?: ITextStyle) => {
    if (!txt) return;
    const st = ctx.getOffset();
    ctx.appendStream(txt);
    const ed = ctx.getOffset();
    const merged: ITextStyle = {
      ...(baseStyle ?? {}),
      ...(extraStyle ?? {}),
    };
    if (Object.keys(merged).length > 0 && ed > st) {
      ctx.pushRun({ st, ed, ts: merged });
    }
  };

  while (i < n) {
    // Escaped character `\*`, `\_`, `\$`, etc.
    if (rawLine[i] === '\\' && i + 1 < n && /[\\`*_{}[\]()#+\-.!|$~]/.test(rawLine[i + 1])) {
      pushStyledText(rawLine[i + 1]);
      i += 2;
      continue;
    }

    // Image `![alt](url)`
    if (rawLine[i] === '!' && rawLine[i + 1] === '[') {
      const imgMatch = rawLine.slice(i).match(/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"[^"]*")?\)/);
      if (imgMatch) {
        const alt = imgMatch[1] || '';
        const src = imgMatch[2] || '';
        const blockId = `md_img_${generateRandomId(6)}`;
        const st = ctx.getOffset();
        ctx.appendStream(DataStreamTreeTokenType.CUSTOM_BLOCK);
        ctx.pushCustomBlock(st, blockId);
        const dataUri = src.startsWith('data:image/')
          ? src
          : buildPlaceholderImageDataUri(alt, src);
        ctx.registerDrawing(blockId, {
          unitId: ctx.unitId,
          subUnitId: ctx.unitId,
          drawingId: blockId,
          drawingType: 0,
          layoutType: 0,
          behindDoc: 0,
          wrapText: 0,
          distT: 0,
          distB: 0,
          distL: 0,
          distR: 0,
          imageSourceType: 'BASE64',
          title: alt,
          description: src,
          markdownImageUrl: src,
          markdownImageAlt: alt,
          source: dataUri,
          transform: { width: 180, height: 90, left: 0, top: 0, angle: 0 },
          docTransform: {
            size: { width: 180, height: 90 },
            positionH: { relativeFrom: 0, posOffset: 0 },
            positionV: { relativeFrom: 0, posOffset: 0 },
            angle: 0,
          },
        });
        i += imgMatch[0].length;
        continue;
      }
    }

    // Link `[label](url)`
    if (rawLine[i] === '[') {
      const linkMatch = rawLine.slice(i).match(/^\[([^\]]+)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)/);
      if (linkMatch) {
        const label = linkMatch[1];
        const rawUrl = linkMatch[2];
        const tooltip = linkMatch[3];
        const url = /^(?:javascript|vbscript|jscript|file):/i.test(rawUrl.replace(/[\u0000-\u0020]+/g, ''))
          ? 'about:blank'
          : rawUrl;
        const st = ctx.getOffset();
        emitMarkdownInlineSegments(
          label,
          { ...(baseStyle ?? {}), cl: { rgb: '#2563eb' }, ul: { s: 1 } },
          ctx
        );
        const ed = ctx.getOffset();
        if (ed > st) {
          ctx.pushRange({
            rangeId: `lnk_${generateRandomId(6)}`,
            rangeType: CustomRangeType.HYPERLINK,
            startIndex: st,
            endIndex: ed - 1,
            properties: {
              url,
              ...(tooltip ? { tooltip } : {}),
            },
          });
        }
        i += linkMatch[0].length;
        continue;
      }
    }

    // Inline HTML `<sup>...</sup>` and `<sub>...</sub>`
    if (rawLine[i] === '<') {
      const supSubMatch = rawLine.slice(i).match(/^<(sup|sub)\b[^>]*>([\s\S]*?)<\/\1>/i);
      if (supSubMatch) {
        const isSup = supSubMatch[1].toLowerCase() === 'sup';
        emitMarkdownInlineSegments(
          supSubMatch[2],
          { ...(baseStyle ?? {}), va: isSup ? 3 : 2 },
          ctx
        );
        i += supSubMatch[0].length;
        continue;
      }
    }

    // Inline code `` `...` ``
    if (rawLine[i] === '`') {
      const endTick = rawLine.indexOf('`', i + 1);
      if (endTick > i) {
        const codeTxt = rawLine.slice(i + 1, endTick);
        pushStyledText(codeTxt, {
          ff: 'Consolas',
          fs: 10,
          cl: { rgb: '#0F172A' },
          bg: { rgb: '#F1F5F9' },
        });
        i = endTick + 1;
        continue;
      }
    }

    // Inline or display math `$...$` / `$$...$$`
    if (rawLine[i] === '$') {
      const isDouble = rawLine[i + 1] === '$';
      const delim = isDouble ? '$$' : '$';
      const searchFrom = i + delim.length;
      const closeIdx = rawLine.indexOf(delim, searchFrom);
      if (closeIdx > searchFrom) {
        const latex = rawLine.slice(searchFrom, closeIdx).trim();
        if (latex) {
          const id = `ltx_${generateRandomId(6)}`;
          const rendered = layoutLatexFormulaWidget(latex, { displayMode: isDouble });
          const st = ctx.getOffset();
          ctx.appendStream(DataStreamTreeTokenType.CUSTOM_BLOCK);
          ctx.pushCustomBlock(st, id);
          const spec: IDocLatexFormulaSpec = {
            id,
            latex,
            displayMode: isDouble,
            widthPt: rendered.widthPt,
            heightPt: rendered.heightPt,
          };
          ctx.registerLatex(id, spec);
          ctx.registerDrawing(id, {
            unitId: ctx.unitId,
            subUnitId: ctx.unitId,
            drawingId: id,
            drawingType: 0,
            layoutType: 0,
            behindDoc: 0,
            wrapText: 0,
            distT: 0,
            distB: 0,
            distL: 0,
            distR: 0,
            imageSourceType: 'BASE64',
            title: '',
            description: latex,
            source: rendered.dataUri,
            transform: { width: rendered.widthPt, height: rendered.heightPt, left: 0, top: 0, angle: 0 },
            docTransform: {
              size: { width: rendered.widthPt, height: rendered.heightPt },
              positionH: { relativeFrom: 0, posOffset: 0 },
              positionV: { relativeFrom: 0, posOffset: 0 },
              angle: 0,
            },
          });
          ctx.pushRange({
            rangeId: `drw_meta_${id}`,
            rangeType: CustomRangeType.CUSTOM,
            startIndex: st,
            endIndex: st,
            wholeEntity: true,
            properties: {
              yudaoBlockKind: 'latexFormula',
              blockId: id,
              spec: Tools.deepClone(spec),
            },
          });
          i = closeIdx + delim.length;
          continue;
        }
      }
    }

    // Bold+Italic `***...***`
    if (rawLine.startsWith('***', i)) {
      const close = rawLine.indexOf('***', i + 3);
      if (close > i + 3) {
        emitMarkdownInlineSegments(
          rawLine.slice(i + 3, close),
          { ...(baseStyle ?? {}), bl: 1, it: 1 },
          ctx
        );
        i = close + 3;
        continue;
      }
    }

    // Bold `**...**` or `__...__`
    if (rawLine.startsWith('**', i) || rawLine.startsWith('__', i)) {
      const marker = rawLine.slice(i, i + 2);
      const close = rawLine.indexOf(marker, i + 2);
      if (close > i + 2) {
        emitMarkdownInlineSegments(
          rawLine.slice(i + 2, close),
          { ...(baseStyle ?? {}), bl: 1 },
          ctx
        );
        i = close + 2;
        continue;
      }
    }

    // Strikethrough `~~...~~`
    if (rawLine.startsWith('~~', i)) {
      const close = rawLine.indexOf('~~', i + 2);
      if (close > i + 2) {
        emitMarkdownInlineSegments(
          rawLine.slice(i + 2, close),
          { ...(baseStyle ?? {}), st: { s: 1 } },
          ctx
        );
        i = close + 2;
        continue;
      }
    }

    // Italic `*...*` or `_..._`
    if (rawLine[i] === '*' || rawLine[i] === '_') {
      const marker = rawLine[i];
      const close = rawLine.indexOf(marker, i + 1);
      if (close > i + 1 && rawLine[i + 1] !== ' ') {
        emitMarkdownInlineSegments(
          rawLine.slice(i + 1, close),
          { ...(baseStyle ?? {}), it: 1 },
          ctx
        );
        i = close + 1;
        continue;
      }
    }

    // Accumulate plain characters up to next potential markdown token
    const startPlain = i;
    i++;
    while (i < n && !/[\\![`*$~_<]/.test(rawLine[i])) {
      i++;
    }
    pushStyledText(rawLine.slice(startPlain, i));
  }
}

function splitGfmTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|') && !trimmed.endsWith('\\|')) trimmed = trimmed.slice(0, -1);
  const cells: string[] = [];
  let buf = '';
  for (let i = 0; i < trimmed.length; i++) {
    if (trimmed[i] === '\\' && trimmed[i + 1] === '|') {
      buf += '|';
      i++;
    } else if (trimmed[i] === '|') {
      cells.push(buf.trim());
      buf = '';
    } else {
      buf += trimmed[i];
    }
  }
  cells.push(buf.trim());
  return cells;
}

function isGfmSeparatorRow(line: string): DocMarkdownAlign[] | null {
  if (!line.includes('|') && !/^:?-{3,}:?$/.test(line.trim())) return null;
  const cells = splitGfmTableRow(line);
  if (cells.length === 0) return null;
  const aligns: DocMarkdownAlign[] = [];
  for (const c of cells) {
    if (!/^:?-{2,}:?$/.test(c)) return null;
    const left = c.startsWith(':');
    const right = c.endsWith(':');
    aligns.push(left && right ? 'center' : right ? 'right' : left ? 'left' : 'none');
  }
  return aligns;
}

/**
 * Parses a GitHub-Flavored Markdown (`.md`) document into a complete Univer `IDocumentData` snapshot.
 * Supports `H1..H6`, bold/italic/strike/inline-code, fenced code blocks, blockquotes, GFM Callouts
 * (`> [!NOTE|TIP|WARNING|IMPORTANT|CAUTION]`), ordered/unordered/task lists (`- [x]`), GFM tables
 * with column alignment, links, images, horizontal rules `---`, and `$...$` / `$$...$$` LaTeX math.
 */
export function importMarkdownToDocData(
  markdown: string,
  title = 'Markdown Document'
): IDocumentData {
  const unitId = `doc_${generateRandomId(6)}`;
  const rawLines = (markdown ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');

  let resolvedTitle = title;
  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  const sectionBreaks: NonNullable<IDocumentBody['sectionBreaks']> = [];
  const textRuns: ITextRun[] = [];
  const customRanges: ICustomRange[] = [];
  const customBlocks: NonNullable<IDocumentBody['customBlocks']> = [];
  const tables: NonNullable<IDocumentBody['tables']> = [];
  const tableSource: Record<string, ITable> = {};
  const drawings: Record<string, unknown> = {};
  const drawingsOrder: string[] = [];

  const codeBlocksMeta: IDocEmbeddedCodeBlockEntry[] = [];
  const calloutsMeta: IDocCalloutBlock[] = [];
  const quotesMeta: IDocQuoteBlock[] = [];
  const latexMeta: Record<string, IDocLatexFormulaSpec> = {};
  const listDefinitions: Record<string, { glyphType: DocListGlyphType; levels?: Record<number, DocListGlyphType> }> = {};
  const listParagraphChecks: Record<string, boolean> = {};
  const mdTableAligns: Record<string, DocMarkdownAlign[]> = {};

  const inlineCtx: IMdInlineContext = {
    getOffset: () => dataStream.length,
    appendStream: (s) => {
      dataStream += s;
    },
    pushRun: (r) => textRuns.push(r),
    pushRange: (r) => customRanges.push(r),
    pushCustomBlock: (startIndex, blockId) => {
      customBlocks.push({ startIndex, blockId, blockType: 0 });
    },
    registerDrawing: (blockId, drw) => {
      drawings[blockId] = drw;
      if (!drawingsOrder.includes(blockId)) drawingsOrder.push(blockId);
    },
    registerLatex: (id, spec) => {
      latexMeta[id] = spec;
    },
    unitId,
  };

  const finishParagraph = (paragraphStyle?: Record<string, unknown>, bullet?: IParagraph['bullet']): string => {
    const pIdx = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    const pId = `p_${generateRandomId(6)}`;
    paragraphs.push({
      startIndex: pIdx,
      paragraphId: pId,
      ...(paragraphStyle ? { paragraphStyle: paragraphStyle as any } : {}),
      ...(bullet ? { bullet } : {}),
    });
    return pId;
  };

  let activeListId = '';
  let activeListRootGlyph: DocListGlyphType | null = null;
  let firstH1Seen = false;

  let lineIdx = 0;
  while (lineIdx < rawLines.length) {
    const line = rawLines[lineIdx];
    const trimmed = line.trim();

    // Skip blank lines between blocks while resetting list group continuity
    if (!trimmed) {
      activeListId = '';
      activeListRootGlyph = null;
      lineIdx++;
      continue;
    }

    // 1. Multi-line or single-line block LaTeX math `$$...$$`
    if (trimmed.startsWith('$$')) {
      let mathContent = '';
      if (trimmed.endsWith('$$') && trimmed.length > 4) {
        mathContent = trimmed.slice(2, -2).trim();
        lineIdx++;
      } else {
        const mathLines: string[] = [];
        const firstRest = trimmed.slice(2).trim();
        if (firstRest) mathLines.push(firstRest);
        lineIdx++;
        while (lineIdx < rawLines.length) {
          const cur = rawLines[lineIdx];
          if (cur.trim().endsWith('$$')) {
            const beforeClose = cur.trim().slice(0, -2).trim();
            if (beforeClose) mathLines.push(beforeClose);
            lineIdx++;
            break;
          }
          mathLines.push(cur);
          lineIdx++;
        }
        mathContent = mathLines.join('\n').trim();
      }
      if (mathContent) {
        const id = `ltx_${generateRandomId(6)}`;
        const rendered = layoutLatexFormulaWidget(mathContent, { displayMode: true });
        const st = dataStream.length;
        dataStream += DataStreamTreeTokenType.CUSTOM_BLOCK;
        customBlocks.push({ startIndex: st, blockId: id, blockType: 0 });
        const spec: IDocLatexFormulaSpec = {
          id,
          latex: mathContent,
          displayMode: true,
          widthPt: rendered.widthPt,
          heightPt: rendered.heightPt,
        };
        latexMeta[id] = spec;
        inlineCtx.registerDrawing(id, {
          unitId,
          subUnitId: unitId,
          drawingId: id,
          drawingType: 0,
          layoutType: 0,
          behindDoc: 0,
          wrapText: 0,
          distT: 0,
          distB: 0,
          distL: 0,
          distR: 0,
          imageSourceType: 'BASE64',
          title: '',
          description: mathContent,
          source: rendered.dataUri,
          transform: { width: rendered.widthPt, height: rendered.heightPt, left: 0, top: 0, angle: 0 },
          docTransform: {
            size: { width: rendered.widthPt, height: rendered.heightPt },
            positionH: { relativeFrom: 0, posOffset: 0 },
            positionV: { relativeFrom: 0, posOffset: 0 },
            angle: 0,
          },
        });
        attachDrawingMetaRangeOnBody(
          { dataStream, customRanges } as IDocumentBody,
          id,
          st,
          'latexFormula',
          spec
        );
        finishParagraph({ horizontalAlign: 2 });
        continue;
      }
    }

    // 2. Fenced code block ```lang ... ```
    const fenceMatch = trimmed.match(/^(`{3,}|~{3,})([^\s`~]*)/);
    if (fenceMatch) {
      const fence = fenceMatch[1];
      const lang = (fenceMatch[2] || 'text').toLowerCase();
      lineIdx++;
      const codeLines: string[] = [];
      while (lineIdx < rawLines.length && !rawLines[lineIdx].trim().startsWith(fence)) {
        codeLines.push(rawLines[lineIdx]);
        lineIdx++;
      }
      if (lineIdx < rawLines.length) lineIdx++; // skip closing fence

      const blockStart = dataStream.length;
      const headerLine = `// [${lang.toUpperCase()}]`;
      const allCodeLines = [headerLine, ...(codeLines.length > 0 ? codeLines : [''])];
      allCodeLines.forEach((cLine, idx) => {
        const lStart = dataStream.length;
        dataStream += cLine;
        const lEnd = dataStream.length;
        if (idx === 0 && lEnd > lStart) {
          textRuns.push({
            st: lStart,
            ed: lEnd,
            ts: { ff: 'Consolas', fs: 9, bl: 1, cl: { rgb: '#4E5565' }, bg: { rgb: '#E3E5EA' } },
          });
        } else if (lEnd > lStart) {
          let tokPos = lStart;
          for (const tok of tokenizeCodeLineForHighlight(cLine)) {
            const tokEnd = tokPos + tok.text.length;
            if (tokEnd > tokPos) {
              textRuns.push({
                st: tokPos,
                ed: tokEnd,
                ts: {
                  ff: 'Consolas',
                  fs: 9.5,
                  bl: tok.bold ? 1 : 0,
                  it: tok.italic ? 1 : 0,
                  cl: { rgb: tok.color },
                  bg: { rgb: '#F9FAFB' },
                },
              });
            }
            tokPos = tokEnd;
          }
        }
        finishParagraph({ spaceAbove: { v: idx === 0 ? 4 : 0 }, spaceBelow: { v: 0 } });
      });
      codeBlocksMeta.push({
        id: `code_${generateRandomId(6)}`,
        language: lang,
        code: codeLines.join('\n'),
        startIndex: blockStart,
        endIndex: Math.max(blockStart, dataStream.length - 1),
      });
      continue;
    }

    // 3. Horizontal rule `---`, `***`, `___`
    if (/^(?:-\s*){3,}$|^(?:\*\s*){3,}$|^(?:_\s*){3,}$/.test(trimmed)) {
      const hrStart = dataStream.length;
      dataStream += '\u200B';
      finishParagraph({
        yudaoDividerStyle: 'single',
        yudaoBorderShading: { bottomBorder: '#E3E5EA' },
      });
      void hrStart;
      lineIdx++;
      continue;
    }

    // 4. Headings `# H1` .. `###### H6`
    const headingMatch = line.match(/^(#{1,6})\s+(.+?)\s*#*\s*$/);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const headingText = headingMatch[2];
      if (level === 1 && !firstH1Seen && title === 'Markdown Document') {
        resolvedTitle = headingText.replace(/[*_`~]/g, '').trim() || title;
        firstH1Seen = true;
      }
      const fs = level === 1 ? 20 : level === 2 ? 17 : level === 3 ? 14.5 : level === 4 ? 13 : 11.5;
      emitMarkdownInlineSegments(headingText, { bl: 1, fs, cl: { rgb: '#1B1C1F' } }, inlineCtx);
      finishParagraph({
        namedStyleType: level,
        spaceAbove: { v: level <= 2 ? 8 : 5 },
        spaceBelow: { v: 4 },
      });
      lineIdx++;
      continue;
    }

    // 5. Blockquotes & GFM Callouts (`> [!NOTE|TIP|IMPORTANT|WARNING|CAUTION]`)
    if (trimmed.startsWith('>')) {
      const quoteLines: string[] = [];
      while (lineIdx < rawLines.length && rawLines[lineIdx].trim().startsWith('>')) {
        quoteLines.push(rawLines[lineIdx].trim().replace(/^>\s?/, ''));
        lineIdx++;
      }
      const calloutHeader = quoteLines[0]?.match(/^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$/i);
      if (calloutHeader) {
        const gfmKind = calloutHeader[1].toUpperCase();
        const cfg = GFM_CALLOUT_PRESETS[gfmKind] ?? GFM_CALLOUT_PRESETS.NOTE;
        const customTitle = calloutHeader[2]?.trim() || gfmKind;
        const bodyText = quoteLines.slice(1).join(' ').trim();
        const fullText = bodyText ? `${customTitle}：${bodyText}` : customTitle;
        const cStart = dataStream.length;
        emitMarkdownInlineSegments(fullText, { cl: { rgb: cfg.text }, fs: 10.5 }, inlineCtx);
        const cEnd = Math.max(cStart, dataStream.length - 1);
        const cId = `callout_${generateRandomId(6)}`;
        const entry: IDocCalloutBlock & { gfmType?: string } = {
          id: cId,
          preset: cfg.preset,
          title: customTitle,
          text: bodyText || customTitle,
          backgroundColor: cfg.bg,
          borderColor: cfg.border,
          textColor: cfg.text,
          startIndex: cStart,
          endIndex: cEnd,
          gfmType: gfmKind,
        };
        customRanges.push({
          rangeId: cId,
          rangeType: CustomRangeType.CUSTOM,
          startIndex: cStart,
          endIndex: cEnd,
          properties: {
            yudaoBlockKind: 'callout',
            gfmType: gfmKind,
            callout: Tools.deepClone(entry),
          },
        });
        calloutsMeta.push(entry);
        finishParagraph({
          indentStart: { v: 12 },
          yudaoBorderShading: {
            leftBorder: cfg.border,
            shadingFill: cfg.bg,
            paddingPt: 6,
          },
        });
      } else {
        const qText = quoteLines.join(' ').trim();
        const qStart = dataStream.length;
        emitMarkdownInlineSegments(qText, { it: 1, cl: { rgb: '#4E5565' } }, inlineCtx);
        const qEnd = Math.max(qStart, dataStream.length - 1);
        const qId = `quote_${generateRandomId(6)}`;
        const qEntry: IDocQuoteBlock = {
          id: qId,
          text: qText,
          lineColor: '#2C53F1',
          textColor: '#4E5565',
          startIndex: qStart,
          endIndex: qEnd,
        };
        customRanges.push({
          rangeId: qId,
          rangeType: CustomRangeType.CUSTOM,
          startIndex: qStart,
          endIndex: qEnd,
          properties: {
            yudaoBlockKind: 'quote',
            quote: Tools.deepClone(qEntry),
          },
        });
        quotesMeta.push(qEntry);
        finishParagraph({ indentStart: { v: 18 } });
      }
      continue;
    }

    // 6. GFM Tables (`| H1 | H2 |` + `| --- | :---: |`)
    if (
      line.includes('|') &&
      lineIdx + 1 < rawLines.length &&
      isGfmSeparatorRow(rawLines[lineIdx + 1]) !== null
    ) {
      const headerCells = splitGfmTableRow(rawLines[lineIdx]);
      const aligns = isGfmSeparatorRow(rawLines[lineIdx + 1])!;
      lineIdx += 2;
      const bodyRows: string[][] = [];
      while (
        lineIdx < rawLines.length &&
        rawLines[lineIdx].trim().length > 0 &&
        rawLines[lineIdx].includes('|')
      ) {
        bodyRows.push(splitGfmTableRow(rawLines[lineIdx]));
        lineIdx++;
      }

      const colCount = Math.max(1, headerCells.length, aligns.length, ...bodyRows.map((r) => r.length));
      const allRows = [headerCells, ...bodyRows];
      const tableId = `tbl_${generateRandomId(6)}`;
      mdTableAligns[tableId] = Array.from({ length: colCount }, (_, c) => aligns[c] ?? 'none');

      const tblStart = dataStream.length;
      dataStream += DataStreamTreeTokenType.TABLE_START;
      const tableRows: ITableRow[] = [];
      const colW = Math.floor(460 / colCount);
      const cellBorder = {
        color: { rgb: '#CBD5E1' },
        width: { v: 1, u: NumberUnitType.POINT },
      };

      allRows.forEach((rowCells, rIdx) => {
        dataStream += DataStreamTreeTokenType.TABLE_ROW_START;
        const cellDefs: ITableCell[] = [];
        for (let cIdx = 0; cIdx < colCount; cIdx++) {
          const cellRaw = rowCells[cIdx] ?? '';
          const colAlign = aligns[cIdx] ?? 'none';
          const hAlign = colAlign === 'center' ? 2 : colAlign === 'right' ? 3 : 1;
          dataStream += DataStreamTreeTokenType.TABLE_CELL_START;
          emitMarkdownInlineSegments(
            cellRaw,
            rIdx === 0 ? { bl: 1, cl: { rgb: '#1B1C1F' } } : undefined,
            inlineCtx
          );
          const pPos = dataStream.length;
          dataStream += DataStreamTreeTokenType.PARAGRAPH;
          paragraphs.push({
            startIndex: pPos,
            paragraphId: `p_tc_${generateRandomId(6)}`,
            paragraphStyle: { horizontalAlign: hAlign } as any,
          });
          const sPos = dataStream.length;
          dataStream += DataStreamTreeTokenType.SECTION_BREAK;
          sectionBreaks.push({
            startIndex: sPos,
            sectionId: `s_tc_${generateRandomId(6)}`,
          });
          dataStream += DataStreamTreeTokenType.TABLE_CELL_END;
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
            borderTop: cellBorder,
            borderBottom: cellBorder,
            borderLeft: cellBorder,
            borderRight: cellBorder,
          });
        }
        dataStream += DataStreamTreeTokenType.TABLE_ROW_END;
        tableRows.push({
          tableCells: cellDefs,
          trHeight: { val: { v: 24, u: NumberUnitType.POINT }, hRule: TableRowHeightRule.AT_LEAST },
          isFirstRow: rIdx === 0 ? 1 : 0,
          repeatHeaderRow: rIdx === 0 ? 1 : 0,
        });
      });

      dataStream += DataStreamTreeTokenType.TABLE_END;
      tables.push({
        tableId,
        startIndex: tblStart,
        endIndex: dataStream.length,
      });
      tableSource[tableId] = {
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
        size: { width: { v: colW * colCount, u: NumberUnitType.POINT }, type: 0 as any },
      };
      continue;
    }

    // 7. Task list (`- [x] ...` / `- [ ] ...`), Unordered list (`- ...`), Ordered list (`1. ...`)
    const taskMatch = line.match(/^(\s*)[-*+]\s+\[([ xX])\]\s+(.*)$/);
    const ulMatch = !taskMatch ? line.match(/^(\s*)[-*+]\s+(.*)$/) : null;
    const olMatch = !taskMatch && !ulMatch ? line.match(/^(\s*)(\d+)[.)]\s+(.*)$/) : null;

    if (taskMatch || ulMatch || olMatch) {
      const indentSpaces = (taskMatch?.[1] ?? ulMatch?.[1] ?? olMatch?.[1] ?? '').replace(
        /\t/g,
        '  '
      ).length;
      const nestingLevel = Math.max(0, Math.min(8, Math.floor(indentSpaces / 2)));
      const glyphType: DocListGlyphType = taskMatch
        ? 'checkbox'
        : olMatch
          ? 'decimal'
          : 'bullet';
      const itemContent = taskMatch ? taskMatch[3] : ulMatch ? ulMatch[2] : olMatch![3];

      if (!activeListId || activeListRootGlyph !== glyphType) {
        activeListId = `list_${glyphType === 'decimal' ? 'order' : glyphType}_${generateRandomId(5)}`;
        activeListRootGlyph = glyphType;
      }

      emitMarkdownInlineSegments(itemContent, undefined, inlineCtx);
      const pId = finishParagraph(
        { indentStart: { v: (nestingLevel + 1) * 18 } },
        {
          listId: activeListId,
          listType: glyphType,
          nestingLevel,
          textStyle: {},
        }
      );

      listDefinitions[activeListId] = {
        glyphType: listDefinitions[activeListId]?.glyphType ?? glyphType,
        levels: {
          ...(listDefinitions[activeListId]?.levels ?? {}),
          [nestingLevel]: glyphType,
        },
      };
      if (taskMatch) {
        listParagraphChecks[pId] = taskMatch[2].toLowerCase() === 'x';
      }
      lineIdx++;
      continue;
    }

    // 8. Normal paragraph (coalesce consecutive plain lines unless next line starts a special block)
    activeListId = '';
    activeListRootGlyph = null;
    emitMarkdownInlineSegments(line, undefined, inlineCtx);
    finishParagraph();
    lineIdx++;
  }

  // Ensure at least one top-level paragraph before trailing section break
  if (
    paragraphs.length === 0 ||
    (tables.length > 0 && tables[tables.length - 1].endIndex === dataStream.length)
  ) {
    finishParagraph();
  }

  const secIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;
  sectionBreaks.push({
    startIndex: secIdx,
    sectionId: `s_${generateRandomId(6)}`,
  });

  const docData: IDocumentData = {
    id: unitId,
    title: resolvedTitle,
    ...(Object.keys(tableSource).length > 0 ? { tableSource } : {}),
    ...(Object.keys(drawings).length > 0 ? { drawings: drawings as any, drawingsOrder } : {}),
    body: {
      dataStream,
      paragraphs,
      sectionBreaks,
      textRuns,
      customRanges,
      ...(customBlocks.length > 0 ? { customBlocks } : {}),
      ...(tables.length > 0 ? { tables } : {}),
    },
    documentStyle: {
      pageSize: { width: 595.28, height: 841.89 },
      marginTop: 56,
      marginBottom: 56,
      marginLeft: 64,
      marginRight: 64,
    },
  };

  writeDocTemplateMetadataToSnapshot(docData, {
    ...(codeBlocksMeta.length > 0 ? { codeBlocks: codeBlocksMeta } : {}),
    ...(calloutsMeta.length > 0 ? { callouts: calloutsMeta } : {}),
    ...(quotesMeta.length > 0 ? { quotes: quotesMeta } : {}),
    ...(Object.keys(latexMeta).length > 0 ? { latexFormulas: latexMeta } : {}),
    ...(Object.keys(listDefinitions).length > 0 ? { listDefinitions } : {}),
    ...(Object.keys(listParagraphChecks).length > 0 ? { listParagraphChecks } : {}),
    ...(Object.keys(mdTableAligns).length > 0
      ? { customProperties: { __mdTableAligns: JSON.stringify(mdTableAligns) } }
      : {}),
  });

  return docData;
}

function serializeSpanToMarkdownInline(
  snapshot: IDocumentData,
  body: IDocumentBody,
  start: number,
  endExclusive: number,
  latexById: Map<string, IDocLatexFormulaSpec>
): string {
  const stream = body.dataStream;
  if (endExclusive <= start) return '';

  const linkRanges = (body.customRanges ?? []).filter(
    (r) =>
      r.rangeType === CustomRangeType.HYPERLINK &&
      r.startIndex >= start &&
      r.endIndex < endExclusive
  );
  const noteRanges = (body.customRanges ?? []).filter(
    (r) =>
      (r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE) &&
      r.startIndex >= start &&
      r.endIndex < endExclusive
  );
  const inlineLatexRanges = (body.customRanges ?? []).filter((r) => {
    const props = r.properties as Record<string, any> | undefined;
    return (
      props?.inlineRichTextLatex === true &&
      typeof props.latex === 'string' &&
      r.startIndex >= start &&
      r.endIndex < endExclusive &&
      stream[r.startIndex] !== DataStreamTreeTokenType.CUSTOM_BLOCK
    );
  });
  const blocks = body.customBlocks ?? [];
  const drawings = (snapshot.drawings ?? {}) as Record<string, any>;

  const findStyle = (pos: number): ITextStyle | undefined =>
    body.textRuns?.find((r) => r.st <= pos && r.ed > pos)?.ts;

  const formatStyledChunk = (raw: string, ts?: ITextStyle): string => {
    const clean = raw.replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, '');
    if (!clean) return '';
    if (!ts) return clean;
    if (ts.ff && /consolas|courier|mono/i.test(ts.ff)) {
      return `\`${clean}\``;
    }
    let out = clean;
    const isBold = Boolean(ts.bl);
    const isItalic = Boolean(ts.it);
    const isStrike = Boolean(ts.st?.s);
    if (isBold && isItalic) {
      out = `***${out}***`;
    } else if (isBold) {
      out = `**${out}**`;
    } else if (isItalic) {
      out = `*${out}*`;
    }
    if (isStrike) {
      out = `~~${out}~~`;
    }
    if (ts.va === 3) {
      out = `<sup>${out}</sup>`;
    } else if (ts.va === 2) {
      out = `<sub>${out}</sub>`;
    }
    return out;
  };

  let out = '';
  let cursor = start;

  while (cursor < endExclusive) {
    // 1. Footnote / Endnote reference -> `[^1]`
    const noteRange = noteRanges.find((r) => r.startIndex === cursor);
    if (noteRange) {
      const mark =
        String((noteRange.properties as any)?.number ?? '') ||
        stream.slice(noteRange.startIndex, noteRange.endIndex + 1).replace(/\D/g, '') ||
        '1';
      const prefix = noteRange.rangeType === CustomRangeType.ENDNOTE ? 'en' : '';
      out += `[^${prefix}${mark}]`;
      cursor = noteRange.endIndex + 1;
      continue;
    }

    // 2. Hyperlink -> `[label](url)`
    const linkRange = linkRanges.find((r) => r.startIndex === cursor);
    if (linkRange) {
      const url = String((linkRange.properties as any)?.url || '');
      const label = stream
        .slice(linkRange.startIndex, linkRange.endIndex + 1)
        .replace(/[\r\n\u0000-\u001F]/g, '');
      out += url ? `[${label}](${url})` : label;
      cursor = linkRange.endIndex + 1;
      continue;
    }

    // 2.5. Inline RichTextBuilder LaTeX custom range -> `$...$`
    const inlineLatexRange = inlineLatexRanges.find((r) => r.startIndex === cursor);
    if (inlineLatexRange) {
      const ltxExpr = String((inlineLatexRange.properties as any)?.latex || '').trim();
      if (ltxExpr) {
        out += `$${ltxExpr}$`;
      }
      cursor = inlineLatexRange.endIndex + 1;
      continue;
    }

    // 3. Inline custom block (`\b`) -> LaTeX `$...$` / `$$...$$` or Image `![alt](src)`
    if (stream[cursor] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
      const blk = blocks.find((b) => b.startIndex === cursor);
      if (blk) {
        const ltx = latexById.get(blk.blockId);
        if (ltx) {
          out += ltx.displayMode ? `$$\n${ltx.latex}\n$$` : `$${ltx.latex}$`;
          cursor++;
          continue;
        }
        const drw = drawings[blk.blockId];
        if (drw) {
          const url = drw.markdownImageUrl || drw.source || '';
          const alt = drw.markdownImageAlt ?? drw.title ?? '';
          if (url) {
            out += `![${alt}](${url})`;
            cursor++;
            continue;
          }
        }
      }
      cursor++;
      continue;
    }

    // 4. Plain / formatted run up to next special token
    const nextSpecial = Math.min(
      endExclusive,
      ...linkRanges.filter((r) => r.startIndex > cursor).map((r) => r.startIndex),
      ...noteRanges.filter((r) => r.startIndex > cursor).map((r) => r.startIndex),
      ...inlineLatexRanges.filter((r) => r.startIndex > cursor).map((r) => r.startIndex)
    );
    const ts = findStyle(cursor);
    let runEnd = cursor + 1;
    while (
      runEnd < nextSpecial &&
      stream[runEnd] !== DataStreamTreeTokenType.CUSTOM_BLOCK &&
      findStyle(runEnd) === ts
    ) {
      runEnd++;
    }
    out += formatStyledChunk(stream.slice(cursor, runEnd), ts);
    cursor = runEnd;
  }

  return out;
}

/**
 * Exports a Univer `IDocumentData` snapshot (with optional dataset fill `data`) into clean GitHub-Flavored Markdown (`.md`).
 */
export function exportDocToMarkdown(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): string {
  const snapshot = evaluateDocTableFormulas(
    data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot
  );
  const body = snapshot.body;
  if (!body?.dataStream) return '';

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const callouts = listDocCallouts(snapshot);
  const quotes = listDocQuotes(snapshot);
  const latexList = listLiveLatexFormulas(snapshot);
  const latexById = new Map<string, IDocLatexFormulaSpec>(latexList.map((l) => [l.id, l]));
  const listInfos = getDocListsFromSnapshot(snapshot);
  const listByParaIdx = new Map(listInfos.map((li) => [li.paragraphIndex, li]));
  const codeBlocks = meta.codeBlocks ?? [];

  let parsedTableAligns: Record<string, DocMarkdownAlign[]> = {};
  if (typeof meta.customProperties?.__mdTableAligns === 'string') {
    try {
      parsedTableAligns = JSON.parse(meta.customProperties.__mdTableAligns);
    } catch {
      parsedTableAligns = {};
    }
  }

  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const sortedTables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const emittedTables = new Set<string>();
  const emittedCodeIds = new Set<string>();
  const mdBlocks: string[] = [];

  for (let pIdx = 0; pIdx < sortedParas.length; pIdx++) {
    const para = sortedParas[pIdx];
    const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1].startIndex + 1;
    const pEnd = para.startIndex;

    // Check if this paragraph is inside a table
    const hostTable = sortedTables.find(
      (t) => pStart >= t.startIndex && pEnd < t.endIndex
    );
    if (hostTable) {
      if (!emittedTables.has(hostTable.tableId)) {
        emittedTables.add(hostTable.tableId);
        const rows = parseTableRowsInStream(
          body.dataStream,
          hostTable.startIndex,
          hostTable.endIndex
        );
        if (rows.length > 0) {
          const colCount = Math.max(1, ...rows.map((r) => r.cells.length));
          const aligns = parsedTableAligns[hostTable.tableId] ?? [];
          const renderRow = (rIdx: number): string => {
            const rSpan = rows[rIdx];
            const cells = Array.from({ length: colCount }, (_, cIdx) => {
              const cell = rSpan.cells[cIdx];
              if (!cell) return '';
              const mdCell = serializeSpanToMarkdownInline(
                snapshot,
                body,
                cell.contentStart,
                cell.textEndExclusive,
                latexById
              )
                .replace(/\r/g, '<br/>')
                .replace(/\|/g, '\\|')
                .trim();
              return rIdx === 0 ? mdCell.replace(/^\*\*([^*\n]+)\*\*$/, '$1') : mdCell;
            });
            return `| ${cells.join(' | ')} |`;
          };

          const sepCells = Array.from({ length: colCount }, (_, cIdx) => {
            const al = aligns[cIdx];
            if (al === 'center') return ':---:';
            if (al === 'right') return '---:';
            if (al === 'left') return ':---';
            // Infer alignment from header cell paragraph style if not cached
            const cellSpan = rows[0].cells[cIdx];
            const cellPara = cellSpan
              ? sortedParas.find(
                  (cp) => cp.startIndex >= cellSpan.contentStart && cp.startIndex < cellSpan.cellEndInclusive
                )
              : undefined;
            const ha = (cellPara?.paragraphStyle as any)?.horizontalAlign;
            if (ha === 2) return ':---:';
            if (ha === 3) return '---:';
            return '---';
          });

          const tableLines: string[] = [
            renderRow(0),
            `| ${sepCells.join(' | ')} |`,
            ...rows.slice(1).map((_, idx) => renderRow(idx + 1)),
          ];
          mdBlocks.push(tableLines.join('\n'));
        }
      }
      continue;
    }

    // Check if paragraph belongs to an embedded code block
    const hostCode = codeBlocks.find((cb) => pEnd >= cb.startIndex && pStart <= cb.endIndex);
    if (hostCode) {
      if (!emittedCodeIds.has(hostCode.id)) {
        emittedCodeIds.add(hostCode.id);
        mdBlocks.push(`\`\`\`${hostCode.language || ''}\n${hostCode.code}\n\`\`\``);
      }
      continue;
    }

    const pStyle = (para.paragraphStyle ?? {}) as Record<string, any>;

    // Horizontal divider / styled separator
    if (pStyle.yudaoDividerStyle || pStyle.yudaoStyledSeparator) {
      mdBlocks.push('---');
      continue;
    }

    // Callout block (`> [!NOTE|TIP|WARNING|IMPORTANT|CAUTION]`)
    const hitCallout = callouts.find(
      (c) => (c.startIndex ?? -1) >= pStart && (c.startIndex ?? -1) <= pEnd
    );
    if (hitCallout) {
      const rangeMatch = (body.customRanges ?? []).find((r) => r.rangeId === hitCallout.id);
      const explicitGfm = (rangeMatch?.properties as any)?.gfmType as string | undefined;
      const gfmTag =
        explicitGfm ||
        (hitCallout.preset === 'success'
          ? 'TIP'
          : hitCallout.preset === 'warning'
            ? 'WARNING'
            : hitCallout.preset === 'danger'
              ? 'CAUTION'
              : 'NOTE');
      const rawBodyText = hitCallout.text || '';
      const titleSuffix =
        hitCallout.title && hitCallout.title.toUpperCase() !== gfmTag
          ? ` ${hitCallout.title}`
          : '';
      if (rawBodyText && rawBodyText !== hitCallout.title) {
        mdBlocks.push(`> [!${gfmTag}]${titleSuffix}\n> ${rawBodyText}`);
      } else {
        mdBlocks.push(`> [!${gfmTag}]${titleSuffix}`);
      }
      continue;
    }

    // Quote block (`> ...`)
    const hitQuote = quotes.find(
      (q) => (q.startIndex ?? -1) >= pStart && (q.startIndex ?? -1) <= pEnd
    );
    if (hitQuote) {
      const qInline =
        serializeSpanToMarkdownInline(snapshot, body, pStart, pEnd, latexById).trim() ||
        hitQuote.text;
      const citeSuffix = hitQuote.citation ? `\n> — ${hitQuote.citation}` : '';
      mdBlocks.push(`> ${qInline}${citeSuffix}`);
      continue;
    }

    const inlineMd = serializeSpanToMarkdownInline(snapshot, body, pStart, pEnd, latexById);

    // List item (`- `, `1. `, `- [x] `)
    const listInfo = listByParaIdx.get(pIdx);
    if (listInfo) {
      const indent = '  '.repeat(listInfo.nestingLevel);
      const prefix =
        listInfo.glyphType === 'checkbox'
          ? listInfo.checked
            ? '- [x] '
            : '- [ ] '
          : listInfo.glyphType === 'bullet'
            ? '- '
            : `${listInfo.marker.replace(/、$/, '.')} `;
      mdBlocks.push(`${indent}${prefix}${inlineMd}`);
      continue;
    }

    // Heading `H1..H6`
    const namedStyle = Number(pStyle.namedStyleType ?? 0);
    if (namedStyle >= 1 && namedStyle <= 6) {
      const plainHeading = inlineMd.replace(/^\*\*([\s\S]+)\*\*$/, '$1').trim();
      mdBlocks.push(`${'#'.repeat(namedStyle)} ${plainHeading}`);
      continue;
    }

    if (inlineMd.trim()) {
      mdBlocks.push(inlineMd);
    }
  }

  // Append footnotes / endnotes definitions at end of Markdown if present
  const notes = listDocNotesFromSnapshot(snapshot);
  for (const note of notes) {
    const prefix = note.noteType === 'endnote' ? 'en' : '';
    mdBlocks.push(`[^${prefix}${note.number}]: ${note.text}`);
  }

  // Merge consecutive list items with `\n` instead of `\n\n` for idiomatic GFM output
  const outLines: string[] = [];
  for (let i = 0; i < mdBlocks.length; i++) {
    const cur = mdBlocks[i];
    const prev = i > 0 ? mdBlocks[i - 1] : '';
    const isCurList = /^\s*(?:[-*+]|\d+[.)])\s/.test(cur) && !cur.includes('\n');
    const isPrevList = /^\s*(?:[-*+]|\d+[.)])\s/.test(prev) && !prev.includes('\n');
    if (i > 0) {
      outLines.push(isCurList && isPrevList ? '\n' : '\n\n');
    }
    outLines.push(cur);
  }

  return outLines.join('');
}
