import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  type ITextStyle,
} from '@univerjs/core';
import {
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
} from '../utils/doc-sdt-utils';

export interface IDocPdfExportOptions {
  /** Optional business dataset filled prior to pagination */
  data?: Record<string, unknown>;
  /** Government Red-Header Banner (`公文红头版头`) rendered on page 1 with double red vector lines */
  redHeaderText?: string;
  /** Alias for `redHeaderText` */
  redHeaderTitle?: string;
  /** Render legal left-gutter line numbers (`1, 2, 3...`) */
  showLineNumbers?: boolean;
  /** Render tiled diagonal anti-counterfeit watermark across every page */
  watermarkText?: string;
  /** Render cross-page vector straddle seal (`跨页骑缝章`) sliced `[i/N, (i+1)/N]` on right page edge */
  straddleSealText?: string;
  /** Render page footer with page numbers (`Page i / N`). Default: `true` */
  showPageFooter?: boolean;
}

interface IRgbTriplet {
  r: number;
  g: number;
  b: number;
}

interface IPdfStyledSegment {
  text: string;
  fontSize: number;
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  strikethrough?: boolean;
}

interface IPdfWrappedToken {
  text: string;
  widthPt: number;
  fontSize: number;
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  strikethrough?: boolean;
}

interface IPdfWrappedLine {
  tokens: IPdfWrappedToken[];
  totalWidthPt: number;
  lineHeightPt: number;
  maxFontSize: number;
  align: 'left' | 'center' | 'right';
}

function fmtNum(n: number): string {
  return (Math.round(n * 100) / 100).toFixed(2).replace(/\.00$/, '');
}

function parseHexToPdfRgb(
  hex?: string | null | void,
  fallback: IRgbTriplet = { r: 0.06, g: 0.09, b: 0.16 }
): IRgbTriplet {
  if (!hex) return fallback;
  const clean = hex.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    return {
      r: parseInt(clean.slice(0, 2), 16) / 255,
      g: parseInt(clean.slice(2, 4), 16) / 255,
      b: parseInt(clean.slice(4, 6), 16) / 255,
    };
  }
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return {
      r: parseInt(clean[0] + clean[0], 16) / 255,
      g: parseInt(clean[1] + clean[1], 16) / 255,
      b: parseInt(clean[2] + clean[2], 16) / 255,
    };
  }
  return fallback;
}

function escapePdfAsciiLiteral(str: string): string {
  return str
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)')
    .replace(/[\r\n]/g, ' ');
}

function encodeUtf16BeHexWithBom(str: string): string {
  let hex = 'FEFF';
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    hex += code.toString(16).toUpperCase().padStart(4, '0');
  }
  return `<${hex}>`;
}

function isPrintableAsciiChar(code: number): boolean {
  return code >= 0x20 && code <= 0x7e;
}

function measureCharWidthPt(ch: string, fontSize: number): number {
  const code = ch.charCodeAt(0);
  if (code >= 0x20 && code <= 0x7e) {
    if ('il.,:;!|\' '.includes(ch)) return fontSize * 0.3;
    if ('mwMW@%'.includes(ch)) return fontSize * 0.75;
    return fontSize * 0.54;
  }
  return fontSize * 1.0;
}

function measureTextWidthPt(str: string, fontSize: number): number {
  let w = 0;
  for (let i = 0; i < str.length; i++) {
    w += measureCharWidthPt(str[i], fontSize);
  }
  return w;
}

/**
 * Emits PDF 1.4 text operators switching cleanly between `/F1` | `/F2` (`/Helvetica` | `/Helvetica-Bold`)
 * for ASCII runs and `/F3` (`Type0 /STSong-Light /UniGB-UTF16-H` `<FEFF...>`) for CJK / Unicode runs.
 */
function emitPdfMixedTextOps(
  ops: string[],
  text: string,
  x: number,
  y: number,
  fontSize: number,
  bold: boolean,
  color: IRgbTriplet
): number {
  if (!text) return 0;
  ops.push(`${fmtNum(color.r)} ${fmtNum(color.g)} ${fmtNum(color.b)} rg`);

  let curX = x;
  let idx = 0;
  while (idx < text.length) {
    const isAscii = isPrintableAsciiChar(text.charCodeAt(idx));
    let end = idx + 1;
    while (end < text.length && isPrintableAsciiChar(text.charCodeAt(end)) === isAscii) {
      end++;
    }
    const chunk = text.slice(idx, end);
    const chunkW = measureTextWidthPt(chunk, fontSize);
    if (isAscii) {
      const fontName = bold ? '/F2' : '/F1';
      ops.push(
        `BT ${fontName} ${fmtNum(fontSize)} Tf ${fmtNum(curX)} ${fmtNum(y)} Td (${escapePdfAsciiLiteral(chunk)}) Tj ET`
      );
    } else {
      ops.push(
        `BT /F3 ${fmtNum(fontSize)} Tf ${fmtNum(curX)} ${fmtNum(y)} Td ${encodeUtf16BeHexWithBom(chunk)} Tj ET`
      );
    }
    curX += chunkW;
    idx = end;
  }

  return curX - x;
}

function emitBezierCirclePath(ops: string[], cx: number, cy: number, r: number): void {
  const k = 0.55228475 * r;
  ops.push(`${fmtNum(cx + r)} ${fmtNum(cy)} m`);
  ops.push(`${fmtNum(cx + r)} ${fmtNum(cy + k)} ${fmtNum(cx + k)} ${fmtNum(cy + r)} ${fmtNum(cx)} ${fmtNum(cy + r)} c`);
  ops.push(`${fmtNum(cx - k)} ${fmtNum(cy + r)} ${fmtNum(cx - r)} ${fmtNum(cy + k)} ${fmtNum(cx - r)} ${fmtNum(cy)} c`);
  ops.push(`${fmtNum(cx - r)} ${fmtNum(cy - k)} ${fmtNum(cx - k)} ${fmtNum(cy - r)} ${fmtNum(cx)} ${fmtNum(cy - r)} c`);
  ops.push(`${fmtNum(cx + k)} ${fmtNum(cy - r)} ${fmtNum(cx + r)} ${fmtNum(cy - k)} ${fmtNum(cx + r)} ${fmtNum(cy)} c`);
}

function emitFivePointStarFill(ops: string[], cx: number, cy: number, outerR: number, innerR: number): void {
  for (let i = 0; i < 10; i++) {
    const angle = Math.PI / 2 + (i * Math.PI) / 5;
    const radius = i % 2 === 0 ? outerR : innerR;
    const vx = cx + radius * Math.cos(angle);
    const vy = cy + radius * Math.sin(angle);
    ops.push(`${fmtNum(vx)} ${fmtNum(vy)} ${i === 0 ? 'm' : 'l'}`);
  }
  ops.push('h f');
}

function findBodyRunStyle(body: IDocumentBody, offset: number): ITextStyle | undefined {
  for (const run of body.textRuns ?? []) {
    if (offset >= run.st && offset < run.ed) {
      return run.ts;
    }
  }
  return undefined;
}

function buildStyledSegmentsForSpan(
  body: IDocumentBody,
  spanStart: number,
  spanEndExclusive: number,
  defaultFontSize = 11
): Array<IPdfStyledSegment | { pageBreak: true }> {
  const stream = body.dataStream || '';
  const sdtRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.SDT && r.startIndex >= spanStart && r.endIndex < spanEndExclusive
  );
  const out: Array<IPdfStyledSegment | { pageBreak: true }> = [];
  let cursor = spanStart;

  while (cursor < spanEndExclusive) {
    if (stream[cursor] === DataStreamTreeTokenType.PAGE_BREAK) {
      out.push({ pageBreak: true });
      cursor++;
      continue;
    }

    const sdt = sdtRanges.find((r) => r.startIndex === cursor);
    if (sdt) {
      const resolved = parseSdtRangeToResolved(body, sdt);
      const rawText = stream.slice(sdt.startIndex, sdt.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
      if (rawText) {
        const hitRule = resolved?.matchedHighlight;
        if (hitRule) {
          const isWarn = hitRule.level === 'warning';
          out.push({
            text: rawText,
            fontSize: defaultFontSize,
            bold: true,
            color: parseHexToPdfRgb(hitRule.textColor || (isWarn ? '#b45309' : '#b91c1c')),
            bgColor: parseHexToPdfRgb(hitRule.backgroundColor || (isWarn ? '#fef3c7' : '#fee2e2')),
            borderColor: parseHexToPdfRgb(isWarn ? '#f59e0b' : '#ef4444'),
          });
        } else {
          out.push({
            text: rawText,
            fontSize: defaultFontSize,
            bold: false,
            color: resolved?.showingPlaceholder
              ? { r: 0.39, g: 0.45, b: 0.55 }
              : { r: 0.06, g: 0.14, b: 0.32 },
            bgColor: { r: 0.94, g: 0.96, b: 1.0 },
            underline: true,
          });
        }
      }
      cursor = sdt.endIndex + 1;
      continue;
    }

    const nextSdtStart =
      sdtRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;

    const ts = findBodyRunStyle(body, cursor);
    let endRun = cursor + 1;
    while (
      endRun < nextSdtStart &&
      stream[endRun] !== DataStreamTreeTokenType.PAGE_BREAK &&
      findBodyRunStyle(body, endRun) === ts
    ) {
      endRun++;
    }

    const chunk = stream.slice(cursor, endRun).replace(/[\r\n\u0000-\u001F]/g, '');
    if (chunk) {
      out.push({
        text: chunk,
        fontSize: ts?.fs ? Math.max(8, ts.fs) : defaultFontSize,
        bold: ts?.bl === 1,
        color: parseHexToPdfRgb(ts?.cl?.rgb),
        bgColor: ts?.bg?.rgb ? parseHexToPdfRgb(ts.bg.rgb) : undefined,
        underline: ts?.ul?.s === 1,
        strikethrough: ts?.st?.s === 1,
      });
    }
    cursor = endRun;
  }

  return out;
}

function wrapSegmentsToLines(
  segments: IPdfStyledSegment[],
  maxWidthPt: number,
  align: 'left' | 'center' | 'right' = 'left'
): IPdfWrappedLine[] {
  if (segments.length === 0) {
    return [
      {
        tokens: [],
        totalWidthPt: 0,
        lineHeightPt: 18,
        maxFontSize: 11,
        align,
      },
    ];
  }

  const lines: IPdfWrappedLine[] = [];
  let curTokens: IPdfWrappedToken[] = [];
  let curWidth = 0;
  let curMaxFs = 11;

  const flushLine = () => {
    lines.push({
      tokens: curTokens,
      totalWidthPt: curWidth,
      lineHeightPt: Math.max(17, Math.round(curMaxFs * 1.62)),
      maxFontSize: curMaxFs,
      align,
    });
    curTokens = [];
    curWidth = 0;
    curMaxFs = 11;
  };

  for (const seg of segments) {
    let buf = '';
    let bufW = 0;

    const pushBuf = () => {
      if (!buf) return;
      curTokens.push({
        text: buf,
        widthPt: bufW,
        fontSize: seg.fontSize,
        bold: seg.bold,
        color: seg.color,
        bgColor: seg.bgColor,
        borderColor: seg.borderColor,
        underline: seg.underline,
        strikethrough: seg.strikethrough,
      });
      curWidth += bufW;
      curMaxFs = Math.max(curMaxFs, seg.fontSize);
      buf = '';
      bufW = 0;
    };

    for (let i = 0; i < seg.text.length; i++) {
      const ch = seg.text[i];
      const cw = measureCharWidthPt(ch, seg.fontSize);
      if (curWidth + bufW + cw > maxWidthPt && (curTokens.length > 0 || buf.length > 0)) {
        pushBuf();
        flushLine();
      }
      buf += ch;
      bufW += cw;
    }
    pushBuf();
  }

  if (curTokens.length > 0 || lines.length === 0) {
    flushLine();
  }

  return lines;
}

/**
 * 100% zero-dependency pure-TS PDF 1.4 binary compiler (`Uint8Array`).
 * Paginates Univer `IDocumentData` onto A4 pages (`595.28 x 841.89 pt`) with selectable ASCII (`/Helvetica`)
 * + CJK (`Type0 /STSong-Light /UniGB-UTF16-H` `<FEFF...>`) text, tables, SDT risk highlights,
 * Government Red-Header banner, legal line numbers, diagonal watermark, and `[i/N, (i+1)/N]` sliced cross-page straddle seal!
 */
export function exportDocToPdfBytes(
  rawSnapshot: IDocumentData,
  options?: IDocPdfExportOptions
): Uint8Array {
  const snapshot = evaluateDocTableFormulas(
    options?.data ? fillDatasetIntoDocSnapshot(rawSnapshot, options.data) : rawSnapshot
  );
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const pageW = snapshot.documentStyle?.pageSize?.width ?? 595.28;
  const pageH = snapshot.documentStyle?.pageSize?.height ?? 841.89;
  const marginTop = 58;
  const marginBottom = 56;
  const marginLeft = options?.showLineNumbers ? 76 : 58;
  const marginRight = 58;
  const contentWidth = Math.max(160, pageW - marginLeft - marginRight);

  const redHeader = (options?.redHeaderText || options?.redHeaderTitle || '').trim();
  const watermark = (options?.watermarkText || '').trim();
  const straddleSeal = (options?.straddleSealText || '').trim();

  const pageStreams: string[][] = [[]];
  let cursorY = pageH - marginTop;
  let globalLineNo = 1;

  const currentOps = () => pageStreams[pageStreams.length - 1];
  const startNewPage = () => {
    pageStreams.push([]);
    cursorY = pageH - marginTop;
  };

  // Optional Page 1 Government Red-Header Banner + Double Red Vector Lines
  if (redHeader) {
    const ops = currentOps();
    const titleFs = 21;
    const titleW = measureTextWidthPt(redHeader, titleFs);
    const titleX = Math.max(marginLeft, (pageW - titleW) / 2);
    const titleY = cursorY - titleFs;
    emitPdfMixedTextOps(ops, redHeader, titleX, titleY, titleFs, true, {
      r: 0.86,
      g: 0.15,
      b: 0.15,
    });
    const line1Y = titleY - 10;
    const line2Y = line1Y - 3.2;
    ops.push('0.86 0.15 0.15 RG');
    ops.push(`2.2 w ${fmtNum(marginLeft)} ${fmtNum(line1Y)} m ${fmtNum(pageW - marginRight)} ${fmtNum(line1Y)} l S`);
    ops.push(`0.8 w ${fmtNum(marginLeft)} ${fmtNum(line2Y)} m ${fmtNum(pageW - marginRight)} ${fmtNum(line2Y)} l S`);
    cursorY = line2Y - 18;
  }

  const renderWrappedLineAt = (line: IPdfWrappedLine, xBase: number, availW: number, countLineNumber: boolean) => {
    if (cursorY - line.lineHeightPt < marginBottom) {
      startNewPage();
    }
    const ops = currentOps();
    const baselineY = cursorY - line.maxFontSize;

    if (countLineNumber && options?.showLineNumbers) {
      const lnStr = String(globalLineNo++);
      const lnW = measureTextWidthPt(lnStr, 8.5);
      emitPdfMixedTextOps(
        ops,
        lnStr,
        marginLeft - 10 - lnW,
        baselineY + 1,
        8.5,
        false,
        { r: 0.58, g: 0.64, b: 0.72 }
      );
    }

    let lineX = xBase;
    if (line.align === 'center') {
      lineX = xBase + Math.max(0, (availW - line.totalWidthPt) / 2);
    } else if (line.align === 'right') {
      lineX = xBase + Math.max(0, availW - line.totalWidthPt);
    }

    let tokX = lineX;
    for (const tok of line.tokens) {
      if (tok.bgColor) {
        ops.push(`${fmtNum(tok.bgColor.r)} ${fmtNum(tok.bgColor.g)} ${fmtNum(tok.bgColor.b)} rg`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(baselineY - 3)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 4)} re f`
        );
      }
      if (tok.borderColor) {
        ops.push(`${fmtNum(tok.borderColor.r)} ${fmtNum(tok.borderColor.g)} ${fmtNum(tok.borderColor.b)} RG 0.7 w`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(baselineY - 3)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 4)} re S`
        );
      }

      emitPdfMixedTextOps(ops, tok.text, tokX, baselineY, tok.fontSize, tok.bold, tok.color);

      if (tok.underline) {
        ops.push(`${fmtNum(tok.color.r)} ${fmtNum(tok.color.g)} ${fmtNum(tok.color.b)} RG 0.6 w`);
        ops.push(
          `${fmtNum(tokX)} ${fmtNum(baselineY - 2)} m ${fmtNum(tokX + tok.widthPt)} ${fmtNum(baselineY - 2)} l S`
        );
      }
      if (tok.strikethrough) {
        const strikeY = baselineY + tok.fontSize * 0.34;
        ops.push(`${fmtNum(tok.color.r)} ${fmtNum(tok.color.g)} ${fmtNum(tok.color.b)} RG 0.8 w`);
        ops.push(
          `${fmtNum(tokX)} ${fmtNum(strikeY)} m ${fmtNum(tokX + tok.widthPt)} ${fmtNum(strikeY)} l S`
        );
      }

      tokX += tok.widthPt;
    }

    cursorY -= line.lineHeightPt;
  };

  const renderParagraphBlock = (p: any, spanStart: number, spanEnd: number) => {
    const namedType = Number(p?.paragraphStyle?.namedStyleType ?? 0);
    const baseFs =
      namedType === 1
        ? 18
        : namedType === 2
          ? 15
          : namedType >= 3 && namedType <= 5
            ? 13
            : 11;
    const hAlign = p?.paragraphStyle?.horizontalAlign;
    const align: 'left' | 'center' | 'right' =
      hAlign === 2 ? 'center' : hAlign === 3 ? 'right' : 'left';

    const rawItems = buildStyledSegmentsForSpan(body, spanStart, spanEnd, baseFs);
    let pendingSegs: IPdfStyledSegment[] = [];

    const flushPending = () => {
      const wrapped = wrapSegmentsToLines(
        pendingSegs.map((s) =>
          namedType >= 1 && namedType <= 5 ? { ...s, bold: true } : s
        ),
        contentWidth,
        align
      );
      for (const ln of wrapped) {
        renderWrappedLineAt(ln, marginLeft, contentWidth, true);
      }
      pendingSegs = [];
    };

    if (rawItems.length === 0) {
      flushPending();
    } else {
      for (const item of rawItems) {
        if ('pageBreak' in item && item.pageBreak) {
          if (pendingSegs.length > 0) {
            flushPending();
          }
          startNewPage();
        } else if ('text' in item) {
          pendingSegs.push(item);
        }
      }
      if (pendingSegs.length > 0) {
        flushPending();
      }
    }

    cursorY -= 4;
  };

  const paragraphs = [...(body.paragraphs ?? [{ startIndex: Math.max(0, stream.length - 2), paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  let cursor = 0;
  let tIdx = 0;
  let pIdx = 0;

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pIdx++];
        renderParagraphBlock(p, cursor, p.startIndex);
        cursor = p.startIndex + 1;
      }
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }

      // Render Table with cell borders & multi-page header repeat
      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const colCount = Math.max(
        1,
        tblDef?.tableColumns?.length || 0,
        ...parsedRows.map((r) => r.cells.length)
      );
      const rawColWidths = Array.from(
        { length: colCount },
        (_, cIdx) => tblDef?.tableColumns?.[cIdx]?.size?.width?.v ?? contentWidth / colCount
      );
      const sumRawW = rawColWidths.reduce((a, b) => a + b, 0) || contentWidth;
      const colWidths = rawColWidths.map((w) => (w / sumRawW) * contentWidth);
      const repeatHeader = tblDef?.tableRows?.[0]?.repeatHeaderRow === BooleanNumber.TRUE;

      const drawTableRow = (rSpan: (typeof parsedRows)[number], rIndex: number, isHeaderFill: boolean) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const cellWrapped = rSpan.cells.map((cSpan, cIdx) => {
          const segs = buildStyledSegmentsForSpan(
            body,
            cSpan.contentStart,
            cSpan.textEndExclusive,
            10
          ).filter((s): s is IPdfStyledSegment => 'text' in s);
          const cellW = Math.max(24, (colWidths[cIdx] ?? contentWidth / colCount) - 10);
          return wrapSegmentsToLines(
            isHeaderFill ? segs.map((s) => ({ ...s, bold: true })) : segs,
            cellW,
            'left'
          );
        });
        const maxLines = Math.max(1, ...cellWrapped.map((lines) => lines.length));
        const rowHeight = Math.max(22, maxLines * 15 + 8);

        if (cursorY - rowHeight < marginBottom) {
          startNewPage();
          if (repeatHeader && rIndex > 0 && parsedRows[0]) {
            drawTableRow(parsedRows[0], 0, true);
          }
        }

        const ops = currentOps();
        const rowTop = cursorY;
        const rowBottom = cursorY - rowHeight;
        let cellLeft = marginLeft;

        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const spanCols = Math.max(1, cellDef?.columnSpan ?? 1);
          let cellW = 0;
          for (let k = 0; k < spanCols && cIdx + k < colWidths.length; k++) {
            cellW += colWidths[cIdx + k];
          }
          if (cellW <= 0) cellW = contentWidth / colCount;

          const bgHex = cellDef?.backgroundColor?.rgb || (isHeaderFill ? '#f1f5f9' : undefined);
          if (bgHex) {
            const bgRgb = parseHexToPdfRgb(bgHex);
            ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
            ops.push(`${fmtNum(cellLeft)} ${fmtNum(rowBottom)} ${fmtNum(cellW)} ${fmtNum(rowHeight)} re f`);
          }

          ops.push('0.78 0.82 0.87 RG 0.6 w');
          ops.push(`${fmtNum(cellLeft)} ${fmtNum(rowBottom)} ${fmtNum(cellW)} ${fmtNum(rowHeight)} re S`);

          const lines = cellWrapped[cIdx] ?? [];
          let textY = rowTop - 13;
          for (const ln of lines) {
            let tx = cellLeft + 5;
            for (const tok of ln.tokens) {
              emitPdfMixedTextOps(ops, tok.text, tx, textY, tok.fontSize, tok.bold, tok.color);
              tx += tok.widthPt;
            }
            textY -= 15;
          }

          cellLeft += cellW;
        });

        cursorY -= rowHeight;
      };

      parsedRows.forEach((rSpan, rIndex) => {
        drawTableRow(rSpan, rIndex, rIndex === 0 && repeatHeader);
      });
      cursorY -= 8;

      cursor = nextTbl.endIndex;
      tIdx++;
      continue;
    }

    if (nextPara) {
      pIdx++;
      renderParagraphBlock(nextPara, Math.max(0, cursor), nextPara.startIndex);
      cursor = nextPara.startIndex + 1;
    }
  }

  // Render footnotes summary at bottom of last page if present
  const notesList = Object.values(snapshot.notes ?? {});
  if (notesList.length > 0) {
    cursorY -= 6;
    if (cursorY < marginBottom + 36) startNewPage();
    const ops = currentOps();
    ops.push('0.75 0.79 0.85 RG 0.5 w');
    ops.push(`${fmtNum(marginLeft)} ${fmtNum(cursorY)} m ${fmtNum(marginLeft + 160)} ${fmtNum(cursorY)} l S`);
    cursorY -= 4;
    notesList.forEach((note, idx) => {
      const noteText = (note.body?.dataStream || '').replace(/[\r\n\u0000-\u001F]/g, '').trim();
      if (!noteText) return;
      const wrapped = wrapSegmentsToLines(
        [
          {
            text: `[${idx + 1}] ${noteText}`,
            fontSize: 9,
            bold: false,
            color: { r: 0.35, g: 0.41, b: 0.49 },
          },
        ],
        contentWidth,
        'left'
      );
      for (const ln of wrapped) {
        renderWrappedLineAt(ln, marginLeft, contentWidth, false);
      }
    });
  }

  // Decorate every finalized page with Header/Footer, Diagonal Watermark, and Sliced Straddle Seal `[i/N, (i+1)/N]`!
  const totalPages = pageStreams.length;
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  void templateMeta;

  for (let pageIdx = 0; pageIdx < totalPages; pageIdx++) {
    const preOps: string[] = [];
    const postOps: string[] = [];

    // 1. Tiled Diagonal Anti-Counterfeit Watermark (`watermarkText`)
    if (watermark) {
      preOps.push('q');
      preOps.push('0.86 0.89 0.92 rg');
      const rowsY = [190, 420, 650];
      const colsX = [95, 315];
      for (const wy of rowsY) {
        for (const wx of colsX) {
          preOps.push(
            `BT /F3 18 Tf 0.866 0.5 -0.5 0.866 ${fmtNum(wx)} ${fmtNum(wy)} Tm ${encodeUtf16BeHexWithBom(watermark)} Tj ET`
          );
        }
      }
      preOps.push('Q');
    }

    // 2. Cross-Page Vector Straddle Seal (`straddleSealText`) sliced `[i/N, (i+1)/N]` on right margin!
    if (straddleSeal) {
      const sealRadius = 56;
      const sealDiameter = sealRadius * 2;
      const sliceWidth = sealDiameter / totalPages;
      const clipX = pageW - sliceWidth;
      const sealCy = pageH * 0.48;
      const clipY = sealCy - sealRadius - 4;
      // Map seal local slice `[-R + i * sliceW, -R + (i+1) * sliceW]` flush to `[pageW - sliceW, pageW]`
      const sealCx = pageW + sealRadius - (pageIdx + 1) * sliceWidth;

      postOps.push('q');
      postOps.push(`% StraddleSeal slice [${pageIdx}/${totalPages}, ${pageIdx + 1}/${totalPages}]`);
      postOps.push(
        `${fmtNum(clipX)} ${fmtNum(clipY)} ${fmtNum(sliceWidth)} ${fmtNum(sealDiameter + 8)} re W n`
      );
      postOps.push('0.86 0.15 0.15 RG');
      postOps.push('0.86 0.15 0.15 rg');
      postOps.push('2.6 w');
      emitBezierCirclePath(postOps, sealCx, sealCy, 54);
      postOps.push('S');
      postOps.push('0.9 w');
      emitBezierCirclePath(postOps, sealCx, sealCy, 49);
      postOps.push('S');
      emitFivePointStarFill(postOps, sealCx, sealCy + 2, 16, 6.5);

      const topLabel = straddleSeal.slice(0, 10);
      const topLabelW = measureTextWidthPt(topLabel, 9.5);
      emitPdfMixedTextOps(
        postOps,
        topLabel,
        sealCx - topLabelW / 2,
        sealCy + 24,
        9.5,
        true,
        { r: 0.86, g: 0.15, b: 0.15 }
      );
      const subLabel = '合同骑缝专用章';
      const subLabelW = measureTextWidthPt(subLabel, 8.5);
      emitPdfMixedTextOps(
        postOps,
        subLabel,
        sealCx - subLabelW / 2,
        sealCy - 32,
        8.5,
        true,
        { r: 0.86, g: 0.15, b: 0.15 }
      );
      postOps.push('Q');
    }

    // 3. Page Footer (`第 i / N 页`)
    if (options?.showPageFooter !== false) {
      const footerLabel = `Page ${pageIdx + 1} / ${totalPages}`;
      const fw = measureTextWidthPt(footerLabel, 9);
      emitPdfMixedTextOps(
        postOps,
        footerLabel,
        (pageW - fw) / 2,
        26,
        9,
        false,
        { r: 0.45, g: 0.51, b: 0.59 }
      );
    }

    pageStreams[pageIdx] = [...preOps, ...pageStreams[pageIdx], ...postOps];
  }

  // Assemble PDF 1.4 object graph with byte-exact `xref` table
  // Object IDs:
  // 1: Catalog
  // 2: Pages
  // 3: Font /F1 (/Helvetica)
  // 4: Font /F2 (/Helvetica-Bold)
  // 5: FontDescriptor (/STSong-Light)
  // 6: CIDFontType0 (/STSong-Light)
  // 7: Font /F3 (Type0 /STSong-Light /UniGB-UTF16-H)
  // 8: Info dictionary
  // 9 + 2*k: Page k
  // 10 + 2*k: Contents stream k
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const objOffsets: number[] = [0]; // index 0 unused (free entry)
  let byteOffset = 0;

  const appendRaw = (str: string) => {
    const encoded = encoder.encode(str);
    chunks.push(encoded);
    byteOffset += encoded.byteLength;
  };

  const writeObj = (id: number, bodyStr: string) => {
    objOffsets[id] = byteOffset;
    appendRaw(`${id} 0 obj\n${bodyStr}\nendobj\n`);
  };

  appendRaw('%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n');

  const pageObjIds = Array.from({ length: totalPages }, (_, k) => 9 + k * 2);

  writeObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  writeObj(
    2,
    `<< /Type /Pages /Count ${totalPages} /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] >>`
  );
  writeObj(3, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  writeObj(4, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  writeObj(
    5,
    '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [-250 -143 600 857] /ItalicAngle 0 /Ascent 857 /Descent -143 /CapHeight 857 /StemV 91 >>'
  );
  writeObj(
    6,
    '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /FontDescriptor 5 0 R /DW 1000 >>'
  );
  writeObj(
    7,
    '<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UTF16-H /DescendantFonts [6 0 R] >>'
  );
  writeObj(
    8,
    `<< /Title ${encodeUtf16BeHexWithBom(snapshot.title || 'Contract Document')} /Producer (Yudao Univer Docs Pure-TS PDF 1.4 Compiler) >>`
  );

  for (let k = 0; k < totalPages; k++) {
    const pageObjId = 9 + k * 2;
    const streamObjId = 10 + k * 2;
    const streamContent = pageStreams[k].join('\n');
    const streamByteLen = encoder.encode(streamContent).byteLength;

    writeObj(
      pageObjId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(pageW)} ${fmtNum(pageH)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 7 0 R >> >> /Contents ${streamObjId} 0 R >>`
    );
    writeObj(streamObjId, `<< /Length ${streamByteLen} >>\nstream\n${streamContent}\nendstream`);
  }

  const totalObjCount = 9 + totalPages * 2;
  const xrefOffset = byteOffset;
  let xrefStr = `xref\n0 ${totalObjCount}\n0000000000 65535 f \n`;
  for (let id = 1; id < totalObjCount; id++) {
    xrefStr += `${String(objOffsets[id] ?? 0).padStart(10, '0')} 00000 n \n`;
  }
  appendRaw(xrefStr);
  appendRaw(
    `trailer\n<< /Size ${totalObjCount} /Root 1 0 R /Info 8 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  );

  const out = new Uint8Array(byteOffset);
  let pos = 0;
  for (const chunk of chunks) {
    out.set(chunk, pos);
    pos += chunk.byteLength;
  }
  return out;
}
