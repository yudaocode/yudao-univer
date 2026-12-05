import crypto from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import zlib from 'node:zlib';
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFStream,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  buildMinimalTestTrueTypeFont,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  computeFontUrlCacheKey,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  exportPdfBytes,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfRenderWarning,
  type IPdfTableElement,
  paginatePdfTableRows,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  PdfElementType,
  PdfRenderError,
  resolveDynamicTableRawRows,
  wrapMixedCjkAndLatinLines,
} from '../index';

function sha256HexNode(bytes: Uint8Array): string {
  return crypto.createHash('sha256').update(bytes).digest('hex');
}

function sha256SriNode(bytes: Uint8Array): string {
  return `sha256-${crypto.createHash('sha256').update(bytes).digest('base64')}`;
}

function decodePdfStreamBytes(stream: PDFStream | undefined): string {
  if (!stream) return '';
  if (stream instanceof PDFRawStream) {
    const raw = Buffer.from(stream.contents);
    const filter = stream.dict.get(PDFName.of('Filter'));
    if (filter && filter.toString().includes('FlateDecode')) {
      try {
        return zlib.inflateSync(raw).toString('latin1');
      } catch {
        return raw.toString('latin1');
      }
    }
    return raw.toString('latin1');
  }
  const unencoded = (stream as any).getUnencodedContents?.();
  if (unencoded instanceof Uint8Array) {
    return Buffer.from(unencoded).toString('latin1');
  }
  return '';
}

function readPageContentStreamText(doc: PDFDocument, pageIndex: number): string {
  const page = doc.getPage(pageIndex);
  const contentsObj = page.node.Contents();
  if (!contentsObj) return '';
  if (contentsObj instanceof PDFArray) {
    const parts: string[] = [];
    for (let i = 0; i < contentsObj.size(); i++) {
      const s = contentsObj.lookupMaybe(i, PDFStream);
      parts.push(decodePdfStreamBytes(s));
    }
    return parts.join('\n');
  }
  if (contentsObj instanceof PDFStream) {
    return decodePdfStreamBytes(contentsObj);
  }
  return '';
}

function inspectPageResources(doc: PDFDocument, pageIndex: number) {
  const page = doc.getPage(pageIndex);
  const resources = page.node.Resources();
  const fonts: Array<{
    key: string;
    subtype: string;
    baseFont: string;
    descendantSubtype?: string;
    hasFontFile2: boolean;
    hasToUnicode: boolean;
    toUnicodeText: string;
  }> = [];
  let imageXObjectCount = 0;

  if (resources) {
    const fontDict = resources.lookupMaybe(PDFName.of('Font'), PDFDict);
    if (fontDict) {
      for (const [k, v] of fontDict.entries()) {
        const fd = doc.context.lookupMaybe(v, PDFDict);
        if (!fd) continue;
        const subtype = fd.get(PDFName.of('Subtype'))?.toString() ?? '';
        const baseFont = fd.get(PDFName.of('BaseFont'))?.toString() ?? '';
        const toUniStream = fd.lookupMaybe(PDFName.of('ToUnicode'), PDFStream);
        const toUnicodeText = decodePdfStreamBytes(toUniStream);
        let descendantSubtype: string | undefined;
        let hasFontFile2 = false;
        const descArr = fd.lookupMaybe(PDFName.of('DescendantFonts'), PDFArray);
        if (descArr && descArr.size() > 0) {
          const cidDict = descArr.lookupMaybe(0, PDFDict);
          descendantSubtype = cidDict?.get(PDFName.of('Subtype'))?.toString();
          const fontDesc = cidDict?.lookupMaybe(PDFName.of('FontDescriptor'), PDFDict);
          hasFontFile2 = Boolean(fontDesc?.get(PDFName.of('FontFile2')));
        }
        fonts.push({
          key: k.toString(),
          subtype,
          baseFont,
          descendantSubtype,
          hasFontFile2,
          hasToUnicode: Boolean(toUniStream),
          toUnicodeText,
        });
      }
    }

    const xObjDict = resources.lookupMaybe(PDFName.of('XObject'), PDFDict);
    if (xObjDict) {
      for (const [, v] of xObjDict.entries()) {
        const xo = doc.context.lookupMaybe(v, PDFStream);
        const st = xo?.dict.get(PDFName.of('Subtype'))?.toString();
        if (st === '/Image') {
          imageXObjectCount++;
        }
      }
    }
  }

  return { fonts, imageXObjectCount };
}

function parseToUnicodeBfCharMap(toUnicodeText: string): Map<string, string> {
  const map = new Map<string, string>();
  const pairRe = /<([0-9A-Fa-f]{4})>\s*<([0-9A-Fa-f]+)>/g;
  let match: RegExpExecArray | null;
  while ((match = pairRe.exec(toUnicodeText)) !== null) {
    const gidHex = match[1].toUpperCase();
    const uniHex = match[2].toUpperCase();
    if (gidHex === '0000' && uniHex === 'FFFF') continue;
    const codeUnits: number[] = [];
    for (let i = 0; i + 4 <= uniHex.length; i += 4) {
      codeUnits.push(Number.parseInt(uniHex.slice(i, i + 4), 16));
    }
    if (codeUnits.length > 0) {
      map.set(gidHex, String.fromCharCode(...codeUnits));
    }
  }
  return map;
}

function extractDecodedSubsetTextOnPage(doc: PDFDocument, pageIndex: number): string {
  const { fonts } = inspectPageResources(doc, pageIndex);
  const gidToChar = new Map<string, string>();
  for (const f of fonts) {
    if (f.subtype === '/Type0' && f.toUnicodeText) {
      const parsed = parseToUnicodeBfCharMap(f.toUnicodeText);
      for (const [k, v] of parsed.entries()) {
        gidToChar.set(k, v);
      }
    }
  }
  const stream = readPageContentStreamText(doc, pageIndex);
  const lines: string[] = [];
  const tjRe = /<([0-9A-Fa-f]+)>\s*Tj/g;
  let m: RegExpExecArray | null;
  while ((m = tjRe.exec(stream)) !== null) {
    const hex = m[1].toUpperCase();
    let decoded = '';
    for (let i = 0; i + 4 <= hex.length; i += 4) {
      const gid = hex.slice(i, i + 4);
      decoded += gidToChar.get(gid) ?? '\uFFFD';
    }
    lines.push(decoded);
  }
  return lines.join('\n');
}

const MINIMAL_1X1_PNG_DATA_URI =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('PDF browser preview & export fidelity suite (S1–S7, A1–A4, T1–T11, F1–F6)', () => {
  const testFontBytes = buildMinimalTestTrueTypeFont();
  const testBoldFontBytes = buildMinimalTestTrueTypeFont([0x2460]);

  it('S1 + A3 + A4 + F1 + F2 + F6: embeds subset TrueType with ToUnicode, zero PNG text images, neutral metadata, snapshot immutability, and bold/italic support', async () => {
    const { s1ShortCjk } = createPdfBrowserFidelitySamples();
    const beforeJson = JSON.stringify(s1ShortCjk);
    const warnings: IPdfRenderWarning[] = [];

    // 1) Synthetic bold + synthetic italic when single normal font is supplied
    const bytesA = await exportPdfBytes(s1ShortCjk, undefined, {
      render: {
        cjkTextMode: 'subset-ttf',
        fonts: [{ family: 'UniverTestSans', weight: 'normal', bytes: testFontBytes }],
        onWarning: (w) => warnings.push(w),
        creationDate: '2026-01-31T08:00:00.000Z',
      },
    });
    const bytesA2 = await exportPdfBytes(s1ShortCjk, undefined, {
      render: {
        cjkTextMode: 'subset-ttf',
        fonts: [{ family: 'UniverTestSans', weight: 'normal', bytes: testFontBytes }],
        creationDate: '2026-01-31T08:00:00.000Z',
      },
    });

    // A4: snapshot is never mutated and font bytes never enter snapshot
    expect(JSON.stringify(s1ShortCjk)).toBe(beforeJson);
    expect(Object.keys(s1ShortCjk.resourceBindings ?? {})).toHaveLength(0);
    expect(warnings).toHaveLength(0);
    // Deterministic creationDate yields identical SHA-256
    expect(sha256HexNode(bytesA)).toBe(sha256HexNode(bytesA2));

    const doc = await PDFDocument.load(bytesA, { updateMetadata: false });
    expect(doc.getPageCount()).toBe(1);
    expect(doc.getProducer()).toBe('Univer PDF Engine (@yudaocode/univer-pdfs)');
    expect(doc.getCreator()).toBe('Univer PDF Engine (@yudaocode/univer-pdfs)');

    const { fonts, imageXObjectCount } = inspectPageResources(doc, 0);
    expect(imageXObjectCount).toBe(0);
    const type0Fonts = fonts.filter((f) => f.subtype === '/Type0');
    expect(type0Fonts).toHaveLength(1);
    expect(type0Fonts[0].descendantSubtype).toBe('/CIDFontType2');
    expect(type0Fonts[0].hasFontFile2).toBe(true);
    expect(type0Fonts[0].hasToUnicode).toBe(true);
    // ToUnicode maps Chinese + fullwidth punctuation ('一', '月', '（', '）', '％')
    expect(type0Fonts[0].toUnicodeText).toContain('<4E00>'); // 一
    expect(type0Fonts[0].toUnicodeText).toContain('<6708>'); // 月
    expect(type0Fonts[0].toUnicodeText).toContain('<FF08>'); // （
    expect(type0Fonts[0].toUnicodeText).toContain('<FF05>'); // ％

    const contentStream = readPageContentStreamText(doc, 0);
    // Synthetic bold stroke-thickening (`2 Tr`) & synthetic italic skew (`0.2126`)
    expect(contentStream).toContain('2 Tr');
    expect(contentStream).toContain('0.2126');

    // 2) Dedicated bold font (`weight: 'bold'`) embeds two distinct Type0 fonts without synthetic `2 Tr`
    const bytesDedicatedBold = await exportPdfBytes(s1ShortCjk, undefined, {
      render: {
        fonts: [
          { family: 'UniverTestSans', weight: 'normal', bytes: testFontBytes },
          { family: 'UniverTestSans', weight: 'bold', bytes: testBoldFontBytes },
        ],
      },
    });
    const docBold = await PDFDocument.load(bytesDedicatedBold);
    const boldRes = inspectPageResources(docBold, 0);
    expect(boldRes.fonts.filter((f) => f.subtype === '/Type0')).toHaveLength(2);
    expect(readPageContentStreamText(docBold, 0)).not.toContain('2 Tr');
  });

  it('S2 + T4 + T5: enforces unified mixed CJK/Latin line-breaking across all 3 modes and clips overflowing lines inside box bounds', async () => {
    // T4 pure line-breaking contract verification
    const sampleLine =
      '华东园区 Monthly Summary Report Supercalifragilisticexpialidocious2026 已核验！';
    const measureUniform = (segment: string) =>
      Array.from(segment).reduce((sum, ch) => sum + ((ch.codePointAt(0) ?? 0) > 0xff ? 10 : 5.5), 0);
    const wrapped = wrapMixedCjkAndLatinLines(sampleLine, 95, measureUniform);
    expect(wrapped.length).toBeGreaterThanOrEqual(4);
    // Whole short English words stay intact ('Monthly', 'Summary', 'Report') while overlong token breaks cleanly
    expect(wrapped.some((l) => l.text.includes('Monthly'))).toBe(true);
    expect(
      wrapped.every((l) => measureUniform(l.text) <= 95.01 || Array.from(l.text).length === 1)
    ).toBe(true);

    const { s2LongTextBox } = createPdfBrowserFidelitySamples();
    const bytesSubset = await exportPdfBytes(s2LongTextBox, undefined, {
      render: { cjkTextMode: 'subset-ttf', fonts: [{ bytes: testFontBytes }] },
    });
    const bytesCid = await exportPdfBytes(s2LongTextBox, undefined, {
      render: { cjkTextMode: 'cid-vector' },
    });
    const docSubset = await PDFDocument.load(bytesSubset);
    const docCid = await PDFDocument.load(bytesCid);
    expect(docSubset.getPageCount()).toBe(1);
    expect(docCid.getPageCount()).toBe(1);

    const streamSubset = readPageContentStreamText(docSubset, 0);
    const streamCid = readPageContentStreamText(docCid, 0);
    // T5: Rectangular clipping path (`re` + `W` + `n`) wraps text boxes in both vector modes
    expect(streamSubset).toMatch(/re[\s\r\n]+W[\s\r\n]+n/);
    expect(streamCid).toMatch(/re[\s\r\n]+W[\s\r\n]+n/);

    // Auto-fit shrink box ('s2-autofit-shrink') shrinks font size below initial 12pt (>= minFontSize 7pt)
    const tfSizes = Array.from(streamSubset.matchAll(/\/[A-Za-z0-9_-]+\s+([\d.]+)\s+Tf/g)).map((m) =>
      Number(m[1])
    );
    expect(tfSizes.some((sz) => sz >= 7 && sz < 12)).toBe(true);
  });

  it('S3 + T1–T3: renders single-page 5-column (1:2:1:1:1) table with number/currency/percent formatting and preserved zebra stripes', async () => {
    const { s3SinglePageTable } = createPdfBrowserFidelitySamples();
    const bytes = await exportPdfBytes(s3SinglePageTable, undefined, {
      render: { fonts: [{ bytes: testFontBytes }] },
    });
    const doc = await PDFDocument.load(bytes);
    expect(doc.getPageCount()).toBe(1);
    const { fonts, imageXObjectCount } = inspectPageResources(doc, 0);
    expect(imageXObjectCount).toBe(0);
    const toUni = fonts.find((f) => f.subtype === '/Type0')?.toUnicodeText ?? '';
    // Currency symbol '¥' (U+00A5) and CJK cell glyphs are embedded in ToUnicode
    expect(toUni).toContain('<00A5>');
    expect(toUni).toContain('<5DE5>'); // 工

    // Verify zebra stripe fill color (#f1f5f9 -> 0.945, 0.961, 0.976) appears in content stream for odd rows
    const stream = readPageContentStreamText(doc, 0);
    expect(stream).toMatch(/0\.945\d*\s+0\.96\d*\s+0\.976\d*\s+rg/);
  });

  it('S4 + T4 + T5 + T6: clips overflowing narrow cells strictly inside cell bounds and supports table/column autoFitFontSize', async () => {
    const { s4CellOverflow } = createPdfBrowserFidelitySamples();
    const bytes = await exportPdfBytes(s4CellOverflow, undefined, {
      render: { fonts: [{ bytes: testFontBytes }] },
    });
    const doc = await PDFDocument.load(bytes);
    expect(doc.getPageCount()).toBe(1);

    const stream = readPageContentStreamText(doc, 0);
    // Clipping operators present for every cell
    const clipMatches = Array.from(stream.matchAll(/re[\s\r\n]+W[\s\r\n]+n/g));
    expect(clipMatches.length).toBeGreaterThanOrEqual(16);

    // Table A keeps 9.5pt while Table B (`autoFitFontSize: true, minFontSize: 6.5`) shrinks overflowing cells to >= 6.5pt and < 9.5pt
    const tfSizes = Array.from(stream.matchAll(/\/[A-Za-z0-9_-]+\s+([\d.]+)\s+Tf/g)).map((m) =>
      Number(m[1])
    );
    expect(tfSizes.some((sz) => Math.abs(sz - 9.5) < 0.01)).toBe(true);
    expect(tfSizes.some((sz) => sz >= 6.5 && sz < 9.0)).toBe(true);
  });

  it('S5 + T8–T11: paginates 35-row (2.5x capacity) table cleanly with header repetition, continuous zebra parity, non-overlapping trailing elements, and pagination="none" overflow diagnostics', async () => {
    const { s5MultiPageTable } = createPdfBrowserFidelitySamples();
    const tableEl = s5MultiPageTable.editState.elementsByPage['page-1']['s5-table'] as IPdfTableElement;

    // Row capacity helper check: floor((362 - 26) / 24) === 14
    const cap = calculatePdfTableRowCapacity(tableEl, 841.89, { top: 40, bottom: 40 });
    expect(cap.capacityRows).toBe(14);
    expect(cap.firstPageRows).toBe(14);
    expect(tableEl.rows).toHaveLength(35);

    // 1) Default auto pagination: 14 rows on Page 1 + 14 rows on Page 2 + 7 rows on Page 3 -> 3 pages
    const bytesAuto = await exportPdfBytes(s5MultiPageTable, undefined, {
      render: { fonts: [{ bytes: testFontBytes }] },
    });
    const docAuto = await PDFDocument.load(bytesAuto, { updateMetadata: false });
    expect(docAuto.getPageCount()).toBe(3);

    const p1Stream = readPageContentStreamText(docAuto, 0);
    const p2Stream = readPageContentStreamText(docAuto, 1);
    const p3Stream = readPageContentStreamText(docAuto, 2);

    // Header dark background (#1e293b -> ~0.1176 0.1608 0.2314) appears on ALL 3 pages (T10)
    expect(p1Stream).toMatch(/0\.117\d*\s+0\.160\d*\s+0\.231\d*\s+rg/);
    expect(p2Stream).toMatch(/0\.117\d*\s+0\.160\d*\s+0\.231\d*\s+rg/);
    expect(p3Stream).toMatch(/0\.117\d*\s+0\.160\d*\s+0\.231\d*\s+rg/);

    // Trailing footer ('s5-below-footer', background #f0fdfa -> ~0.941 0.992 0.980) appears ONLY on final page (Page 3), NOT Page 1 or Page 2 (T8)
    expect(p1Stream).not.toMatch(/0\.941\d*\s+0\.992\d*\s+0\.980\d*\s+rg/);
    expect(p2Stream).not.toMatch(/0\.941\d*\s+0\.992\d*\s+0\.980\d*\s+rg/);
    expect(p3Stream).toMatch(/0\.941\d*\s+0\.992\d*\s+0\.980\d*\s+rg/);

    // Above-table metadata bar (#f8fafc -> ~0.9725 0.9804 0.9882) appears ONLY on Page 1, NOT Page 2 or Page 3 (T8)
    expect(p1Stream).toMatch(/0\.972\d*\s+0\.980\d*\s+0\.988\d*\s+rg/);
    expect(p2Stream).not.toMatch(/0\.972\d*\s+0\.980\d*\s+0\.988\d*\s+rg/);
    expect(p3Stream).not.toMatch(/0\.972\d*\s+0\.980\d*\s+0\.988\d*\s+rg/);

    // T11: Verify odd-capacity boundary (13 rows on Page 1 -> Page 2 row 0 is global index 13 = ODD):
    // Under default `zebraParity: 'continuous'`, Page 2 (7 rows: global 13..19) has 4 zebra stripes (13,15,17,19),
    // whereas under `zebraParity: 'chunk'`, Page 2 (local 0..6) has 3 zebra stripes (1,3,5)!
    const oddCapSnap = JSON.parse(JSON.stringify(s5MultiPageTable));
    oddCapSnap.editState.elementsByPage['page-1']['s5-table'].transform.height = 338; // floor((338-26)/24) = 13
    oddCapSnap.editState.elementsByPage['page-1']['s5-table'].rows = tableEl.rows!.slice(0, 20);
    const oddContDoc = await PDFDocument.load(
      await exportPdfBytes(oddCapSnap, undefined, {
        render: { fonts: [{ bytes: testFontBytes }], zebraParity: 'continuous' },
      })
    );
    const oddChunkDoc = await PDFDocument.load(
      await exportPdfBytes(oddCapSnap, undefined, {
        render: { fonts: [{ bytes: testFontBytes }], zebraParity: 'chunk' },
      })
    );
    const zebraRe = /0\.945\d*\s+0\.960\d*\s+0\.976\d*\s+rg/g;
    // 4 striped rows × 5 columns = 20 cells under 'continuous', vs 3 striped rows × 5 columns = 15 cells under 'chunk'
    expect(Array.from(readPageContentStreamText(oddContDoc, 1).matchAll(zebraRe))).toHaveLength(20);
    expect(Array.from(readPageContentStreamText(oddChunkDoc, 1).matchAll(zebraRe))).toHaveLength(15);

    // T10: repeatHeader: false omits dark header bar on Page 2
    const bytesNoRepeat = await exportPdfBytes(s5MultiPageTable, undefined, {
      render: { fonts: [{ bytes: testFontBytes }], repeatHeader: false },
    });
    const docNoRepeat = await PDFDocument.load(bytesNoRepeat);
    expect(readPageContentStreamText(docNoRepeat, 1)).not.toMatch(/0\.117\d*\s+0\.160\d*\s+0\.231\d*\s+rg/);

    // T9: tablePagination: 'none' keeps 1 page and emits structured TABLE_OVERFLOW warning
    const overflowWarnings: IPdfRenderWarning[] = [];
    const bytesNoPage = await exportPdfBytes(s5MultiPageTable, undefined, {
      render: {
        fonts: [{ bytes: testFontBytes }],
        tablePagination: 'none',
        onWarning: (w) => overflowWarnings.push(w),
      },
    });
    const docNoPage = await PDFDocument.load(bytesNoPage);
    expect(docNoPage.getPageCount()).toBe(1);
    expect(overflowWarnings).toHaveLength(1);
    expect(overflowWarnings[0]).toMatchObject({
      code: 'TABLE_OVERFLOW',
      pageId: 'page-1',
      elementId: 's5-table',
      details: {
        capacityRows: 14,
        actualRows: 35,
        overflowRows: 21,
      },
    });
  });

  it('S6 + F3–F5: enforces deterministic font fallback order, FONT_UNAVAILABLE error codes (network/SRI/corrupt), explicit fallback warnings, and MISSING_GLYPH diagnostics', async () => {
    clearPdfFontUrlCache();
    const { s1ShortCjk, s6MissingGlyphs } = createPdfBrowserFidelitySamples();
    const corruptBytes = new Uint8Array([0x00, 0x01, 0x00, 0x00, 0xff, 0xfe, 0x12, 0x34]);

    // 1) F3: First candidate fails (corrupt bytes), second candidate succeeds with valid SRI -> succeeds!
    const validSri = sha256SriNode(testFontBytes);
    const bytesFromSecondFont = await exportPdfBytes(s1ShortCjk, undefined, {
      render: {
        fonts: [
          { family: 'BrokenPrimary', bytes: corruptBytes },
          { family: 'ValidBackup', bytes: testFontBytes, integrity: validSri },
        ],
        fallback: 'error',
      },
    });
    expect((await PDFDocument.load(bytesFromSecondFont)).getPageCount()).toBe(1);

    // 2) F4: All candidate fonts fail (network error + SRI mismatch + corrupt bytes) -> throws PdfRenderError('FONT_UNAVAILABLE')
    const prevFetch = globalThis.fetch;
    globalThis.fetch = (async (input: any) => {
      throw new Error(`ECONNREFUSED ${String(input)}`);
    }) as typeof fetch;
    try {
      let caughtErr: unknown;
      try {
        await exportPdfBytes(s1ShortCjk, undefined, {
          render: {
            fonts: [
              { family: 'UnreachableCDN', url: 'https://fonts.invalid.example/cjk.ttf' },
              { family: 'TamperedFont', bytes: testFontBytes, integrity: 'sha256-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=' },
              { family: 'CorruptTtf', bytes: corruptBytes },
            ],
            fallback: 'error',
          },
        });
      } catch (err) {
        caughtErr = err;
      }
      expect(caughtErr).toBeInstanceOf(PdfRenderError);
      const renderErr = caughtErr as PdfRenderError;
      expect(renderErr.code).toBe('FONT_UNAVAILABLE');
      expect(renderErr.failedFonts).toHaveLength(3);
      expect(renderErr.failedFonts?.[0].url).toBe('https://fonts.invalid.example/cjk.ttf');
      expect(renderErr.failedFonts?.[1].reason).toMatch(/integrity mismatch/i);
      expect(renderErr.failedFonts?.[2].family).toBe('CorruptTtf');

      // 3) F3: Explicit fallback ('cid-vector') activates ONLY when configured and emits FONT_FALLBACK_ACTIVATED warning
      const fallbackWarnings: IPdfRenderWarning[] = [];
      const fallbackBytes = await exportPdfBytes(s1ShortCjk, undefined, {
        render: {
          fonts: [{ family: 'UnreachableCDN', url: 'https://fonts.invalid.example/cjk.ttf' }],
          fallback: 'cid-vector',
          onWarning: (w) => fallbackWarnings.push(w),
        },
      });
      expect((await PDFDocument.load(fallbackBytes)).getPageCount()).toBe(1);
      expect(fallbackWarnings).toHaveLength(1);
      expect(fallbackWarnings[0].code).toBe('FONT_FALLBACK_ACTIVATED');
    } finally {
      globalThis.fetch = prevFetch;
    }

    // 4) F5: Missing glyphs ('龘' U+9F98 & '🚀' U+1F680) in s6MissingGlyphs
    let missingErr: unknown;
    try {
      await exportPdfBytes(s6MissingGlyphs, undefined, {
        render: {
          fonts: [{ family: 'UniverTestSans', bytes: testFontBytes }],
          missingGlyph: 'error',
        },
      });
    } catch (err) {
      missingErr = err;
    }
    expect(missingErr).toBeInstanceOf(PdfRenderError);
    const mgErr = missingErr as PdfRenderError;
    expect(mgErr.code).toBe('MISSING_GLYPH');
    expect(mgErr.missingGlyphs).toHaveLength(1);
    expect(mgErr.missingGlyphs?.[0]).toMatchObject({
      pageId: 'page-1',
      elementId: 's6-missing-note',
      chars: ['龘', '🚀'],
      codePoints: ['U+9F98', 'U+1F680'],
    });

    // missingGlyph: 'warn' emits structured warning and completes generation
    const mgWarnings: IPdfRenderWarning[] = [];
    const s6WarnBytes = await exportPdfBytes(s6MissingGlyphs, undefined, {
      render: {
        fonts: [{ family: 'UniverTestSans', bytes: testFontBytes }],
        missingGlyph: 'warn',
        onWarning: (w) => mgWarnings.push(w),
      },
    });
    expect((await PDFDocument.load(s6WarnBytes)).getPageCount()).toBe(1);
    expect(mgWarnings).toHaveLength(1);
    expect(mgWarnings[0]).toMatchObject({
      code: 'MISSING_GLYPH',
      pageId: 'page-1',
      elementId: 's6-missing-note',
    });
  });

  it('S7: preserves default raster-hd behavior without requiring fonts when render options are omitted', async () => {
    const { s7DefaultNoFont } = createPdfBrowserFidelitySamples();
    const bytes = await exportPdfBytes(s7DefaultNoFont);
    const doc = await PDFDocument.load(bytes);
    expect(doc.getPageCount()).toBe(1);
    const { fonts } = inspectPageResources(doc, 0);
    // No Type0 subset font embedded when no font/mode is passed
    expect(fonts.filter((f) => f.subtype === '/Type0')).toHaveLength(0);
  });

  it('Acceptance 1–4: strict explicit render.fonts isolation (never falls back to snapshot font), default MISSING_GLYPH error, createPdfCjkFontSources on-demand weight requests, and BOM-free cid-vector + ToUnicode', async () => {
    clearPdfFontUrlCache();
    const { s1ShortCjk, s5MultiPageTable, s6MissingGlyphs } = createPdfBrowserFidelitySamples();
    const corruptBytes = new Uint8Array([0x00, 0x01, 0x00, 0x00, 0xde, 0xad, 0xbe, 0xef]);
    const embeddedFontDataUri = `data:font/ttf;base64,${Buffer.from(testFontBytes).toString('base64')}`;

    // Snapshot carrying an embedded font resource
    const snapWithEmbeddedFont = JSON.parse(JSON.stringify(s1ShortCjk));
    snapWithEmbeddedFont.resourceBindings = {
      'embedded-cjk': {
        id: 'embedded-cjk',
        type: 'font',
        name: 'SnapshotEmbeddedFont',
        dataUri: embeddedFontDataUri,
      },
    };

    // Baseline: when `render.fonts` is NOT explicitly passed, snapshot embedded font continues to work
    const snapFontBytes = await exportPdfBytes(snapWithEmbeddedFont, undefined, {
      cjkTextMode: 'subset-ttf',
    });
    const snapFontDoc = await PDFDocument.load(snapFontBytes);
    expect(inspectPageResources(snapFontDoc, 0).fonts.some((f) => f.hasFontFile2)).toBe(true);

    // Acceptance #1: Explicit `render.fonts` fails (404 + SRI mismatch + corrupt) EVEN WHEN snapshot carries a valid font -> MUST throw FONT_UNAVAILABLE and never use snapshot font!
    const prevFetch = globalThis.fetch;
    const requestedUrls: string[] = [];
    globalThis.fetch = (async (input: any) => {
      const url = String(input);
      requestedUrls.push(url);
      if (url.endsWith('/404.ttf')) {
        return new Response('Not Found', { status: 404 });
      }
      if (url.endsWith('/NotoSansSC-Regular.ttf')) {
        return new Response(Buffer.from(testFontBytes), { status: 200 });
      }
      if (url.endsWith('/NotoSansSC-Bold.ttf')) {
        return new Response(Buffer.from(testBoldFontBytes), { status: 200 });
      }
      return new Response('Not Found', { status: 404 });
    }) as typeof fetch;

    try {
      let explicitFailErr: unknown;
      try {
        await exportPdfBytes(snapWithEmbeddedFont, undefined, {
          render: {
            fonts: [
              { family: 'Missing404', url: 'https://host.example/fonts/404.ttf' },
              {
                family: 'SriMismatch',
                url: 'https://host.example/fonts/NotoSansSC-Regular.ttf',
                integrity: 'sha384-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA',
              },
              { family: 'BrokenBytes', bytes: corruptBytes },
            ],
          },
        });
      } catch (err) {
        explicitFailErr = err;
      }
      expect(explicitFailErr).toBeInstanceOf(PdfRenderError);
      const fontErr = explicitFailErr as PdfRenderError;
      expect(fontErr.code).toBe('FONT_UNAVAILABLE');
      expect(fontErr.failedFonts).toHaveLength(3);
      expect(fontErr.failedFonts?.[0].reason).toContain('HTTP 404');
      expect(fontErr.failedFonts?.[1].reason).toMatch(/integrity mismatch/i);
      expect(fontErr.failedFonts?.[2].family).toBe('BrokenBytes');

      // Acceptance #2: Explicit `render.fonts` with missing glyphs throws `MISSING_GLYPH` by default (even without `missingGlyph: 'error'`), pinpointing page, element, and code points
      let defaultMissingErr: unknown;
      try {
        await exportPdfBytes(s6MissingGlyphs, undefined, {
          render: {
            fonts: [{ family: 'UniverTestSans', bytes: testFontBytes }],
          },
        });
      } catch (err) {
        defaultMissingErr = err;
      }
      expect(defaultMissingErr).toBeInstanceOf(PdfRenderError);
      const mgErr = defaultMissingErr as PdfRenderError;
      expect(mgErr.code).toBe('MISSING_GLYPH');
      expect(mgErr.message).toContain('page-1/s6-missing-note');
      expect(mgErr.message).toContain('U+9F98');
      expect(mgErr.message).toContain('U+1F680');
      expect(mgErr.missingGlyphs?.[0]).toMatchObject({
        pageId: 'page-1',
        elementId: 's6-missing-note',
        chars: ['龘', '🚀'],
        codePoints: ['U+9F98', 'U+1F680'],
      });

      // Acceptance #3: `createPdfCjkFontSources` matches hand-written `render.fonts` output & SHA-256, and only fetches required weights
      const defaultSources = createPdfCjkFontSources();
      expect(defaultSources).toEqual([
        {
          url: `https://cdn.jsdmirror.com/npm/${DEFAULT_PDF_CJK_FONT_PACKAGE}@${DEFAULT_PDF_CJK_FONT_VERSION}/fonts/${DEFAULT_PDF_CJK_FONT_FILES.normal.file}`,
          family: DEFAULT_PDF_CJK_FONT_FAMILY,
          weight: 'normal',
          integrity: DEFAULT_PDF_CJK_FONT_FILES.normal.integrity,
        },
      ]);

      const regSri384 = `sha384-${crypto.createHash('sha384').update(testFontBytes).digest('base64')}`;
      const boldSri384 = `sha384-${crypto.createHash('sha384').update(testBoldFontBytes).digest('base64')}`;
      clearPdfFontUrlCache();
      requestedUrls.length = 0;

      const helperEntries = createPdfCjkFontSources({
        version: '1.0.0',
        baseUrl: 'https://host.example/fonts/',
        weights: 'normal',
        integrity: { normal: regSri384 },
      });
      const handwrittenEntries = [
        {
          url: 'https://host.example/fonts/NotoSansSC-Regular.ttf',
          family: 'Noto Sans SC',
          weight: 'normal' as const,
          integrity: regSri384,
        },
      ];
      expect(helperEntries).toEqual(handwrittenEntries);

      const helperPdf = await exportPdfBytes(s1ShortCjk, undefined, {
        render: { fonts: helperEntries, creationDate: '2026-02-01T00:00:00.000Z' },
      });
      const handwrittenPdf = await exportPdfBytes(s1ShortCjk, undefined, {
        render: { fonts: handwrittenEntries, creationDate: '2026-02-01T00:00:00.000Z' },
      });
      expect(sha256HexNode(helperPdf)).toBe(sha256HexNode(handwrittenPdf));
      // Only Regular was requested (0 Bold requests)
      expect(requestedUrls).toEqual(['https://host.example/fonts/NotoSansSC-Regular.ttf']);

      // When `weights: 'bold'` is specified, ONLY Bold is requested
      clearPdfFontUrlCache();
      requestedUrls.length = 0;
      const boldOnlyEntries = createPdfCjkFontSources({
        baseUrl: 'https://host.example/fonts',
        weights: 'bold',
        integrity: { bold: boldSri384 },
      });
      await exportPdfBytes(s1ShortCjk, undefined, { render: { fonts: boldOnlyEntries } });
      expect(requestedUrls).toEqual(['https://host.example/fonts/NotoSansSC-Bold.ttf']);

      // When `weights: 'both'` is passed to a normal-weight-only document, ONLY Regular is fetched (Bold is skipped)
      clearPdfFontUrlCache();
      requestedUrls.length = 0;
      const normalOnlySnap = JSON.parse(JSON.stringify(s1ShortCjk));
      for (const el of Object.values<any>(normalOnlySnap.editState.elementsByPage['page-1'])) {
        if (el?.style?.fontWeight === 'bold') {
          el.style.fontWeight = 'normal';
        }
      }
      const bothEntries = createPdfCjkFontSources({
        baseUrl: 'https://host.example/fonts',
        weights: 'both',
        integrity: { normal: regSri384, bold: boldSri384 },
      });
      await exportPdfBytes(normalOnlySnap, undefined, { render: { fonts: bothEntries } });
      expect(requestedUrls).toEqual(['https://host.example/fonts/NotoSansSC-Regular.ttf']);
    } finally {
      globalThis.fetch = prevFetch;
    }

    // Acceptance #4: Fixed `cid-vector` omits UTF-16BE BOM (`FEFF`) in content streams and attaches valid `/ToUnicode` on both S1 and S5 (35-row 3-page table + trailing footer)
    for (const [sampleSnap, expectedPages] of [
      [s1ShortCjk, 1],
      [s5MultiPageTable, 3],
    ] as const) {
      const cidBytes = await exportPdfBytes(sampleSnap, undefined, { cjkTextMode: 'cid-vector' });
      const cidDoc = await PDFDocument.load(cidBytes, { updateMetadata: false });
      expect(cidDoc.getPageCount()).toBe(expectedPages);
      for (let p = 0; p < expectedPages; p++) {
        const stream = readPageContentStreamText(cidDoc, p);
        expect(stream).not.toContain('<FEFF');
        const pageFonts = inspectPageResources(cidDoc, p).fonts.filter((f) => f.subtype === '/Type0');
        expect(pageFonts).toHaveLength(1);
        expect(pageFonts[0].baseFont).toBe('/STSong-Light');
        expect(pageFonts[0].hasToUnicode).toBe(true);
        expect(pageFonts[0].toUnicodeText).toContain('beginbfchar');
      }
    }
  });

  it('U9: classifies failedFonts[] kinds (network/http/integrity/format/empty) and forwards credentials/fetchInit to fetch while keeping cache key url|integrity', async () => {
    clearPdfFontUrlCache();
    const { s1ShortCjk } = createPdfBrowserFidelitySamples();
    const corruptBytes = new Uint8Array([0x00, 0x01, 0x00, 0x00, 0xba, 0xad, 0xf0, 0x0d]);

    expect(computeFontUrlCacheKey('https://fonts.example/cjk.ttf')).toBe('https://fonts.example/cjk.ttf|');
    expect(computeFontUrlCacheKey('https://fonts.example/cjk.ttf', 'sha256-abc')).toBe(
      'https://fonts.example/cjk.ttf|sha256-abc'
    );

    const prevFetch = globalThis.fetch;
    const fetchCalls: Array<{ url: string; argCount: number; init?: RequestInit }> = [];

    globalThis.fetch = (async (...args: any[]) => {
      const url = String(args[0]);
      fetchCalls.push({ url, argCount: args.length, init: args[1] });

      if (url.endsWith('/network-fail.ttf')) {
        throw new TypeError('Failed to fetch');
      }
      if (url.endsWith('/404.ttf')) {
        return new Response('Not Found', { status: 404 });
      }
      if (url.endsWith('/empty-200.ttf')) {
        return new Response(new Uint8Array(0), { status: 200 });
      }
      if (url.endsWith('/auth-cjk.ttf') || url.endsWith('/NotoSansSC-Regular.ttf')) {
        return new Response(Buffer.from(testFontBytes), { status: 200 });
      }
      return new Response('Internal Server Error', { status: 500 });
    }) as typeof fetch;

    try {
      // 1) Structured failure kinds across all 5 categories
      let caught: unknown;
      try {
        await exportPdfBytes(s1ShortCjk, undefined, {
          render: {
            fonts: [
              { family: 'NetErr', url: 'https://auth.example/network-fail.ttf' },
              { family: 'Http404', url: 'https://auth.example/404.ttf' },
              {
                family: 'BadSri',
                bytes: testFontBytes,
                integrity: 'sha256-BBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBB=',
              },
              { family: 'EmptyHttp', url: 'https://auth.example/empty-200.ttf' },
              { family: 'EmptyInline', bytes: new Uint8Array(0) },
              { family: 'NoSource' },
              { family: 'BadFormat', bytes: corruptBytes },
            ],
            fallback: 'error',
          },
        });
      } catch (err) {
        caught = err;
      }

      expect(caught).toBeInstanceOf(PdfRenderError);
      const fontErr = caught as PdfRenderError;
      expect(fontErr.code).toBe('FONT_UNAVAILABLE');
      expect(fontErr.failedFonts).toHaveLength(7);

      expect(fontErr.failedFonts?.[0]).toMatchObject({
        index: 0,
        family: 'NetErr',
        kind: 'network',
      });
      expect(fontErr.failedFonts?.[0].status).toBeUndefined();

      expect(fontErr.failedFonts?.[1]).toMatchObject({
        index: 1,
        family: 'Http404',
        kind: 'http',
        status: 404,
      });

      expect(fontErr.failedFonts?.[2]).toMatchObject({
        index: 2,
        family: 'BadSri',
        kind: 'integrity',
      });
      expect(fontErr.failedFonts?.[2].status).toBeUndefined();

      expect(fontErr.failedFonts?.[3]).toMatchObject({
        index: 3,
        family: 'EmptyHttp',
        kind: 'empty',
      });
      expect(fontErr.failedFonts?.[4]).toMatchObject({
        index: 4,
        family: 'EmptyInline',
        kind: 'empty',
      });
      expect(fontErr.failedFonts?.[5]).toMatchObject({
        index: 5,
        family: 'NoSource',
        kind: 'empty',
      });
      expect(fontErr.failedFonts?.[6]).toMatchObject({
        index: 6,
        family: 'BadFormat',
        kind: 'format',
      });

      // Zero-init calls invoke single-arg `fetch(url)`
      expect(fetchCalls[0].argCount).toBe(1);
      expect(fetchCalls[0].init).toBeUndefined();

      // 2) `credentials` and `fetchInit` forwarding + `url|integrity` cache key invariance
      clearPdfFontUrlCache();
      fetchCalls.length = 0;
      const validSri = sha256SriNode(testFontBytes);

      await exportPdfBytes(s1ShortCjk, undefined, {
        render: {
          fonts: [
            {
              family: 'AuthSans',
              url: 'https://auth.example/auth-cjk.ttf',
              integrity: validSri,
              credentials: 'include',
              fetchInit: {
                credentials: 'omit',
                headers: { 'X-Font-Token': '1' },
              },
            },
          ],
        },
      });

      expect(fetchCalls).toHaveLength(1);
      expect(fetchCalls[0].argCount).toBe(2);
      expect(fetchCalls[0].init).toEqual({
        credentials: 'include',
        headers: { 'X-Font-Token': '1' },
      });

      // Second call with identical `url` + `integrity` but different `fetchInit` hits `url|integrity` cache (zero extra fetch!)
      await exportPdfBytes(s1ShortCjk, undefined, {
        render: {
          fonts: [
            {
              family: 'AuthSans',
              url: 'https://auth.example/auth-cjk.ttf',
              integrity: validSri,
              fetchInit: { headers: { 'X-Font-Token': '2' } },
            },
          ],
        },
      });
      expect(fetchCalls).toHaveLength(1);

      // 3) `createPdfCjkFontSources` forwards `credentials` and `fetchInit` cleanly
      clearPdfFontUrlCache();
      fetchCalls.length = 0;
      const authHelperSources = createPdfCjkFontSources({
        baseUrl: 'https://auth.example/fonts',
        integrity: false,
        credentials: 'include',
        fetchInit: { headers: { 'X-Font-Token': 'helper-token' } },
      });
      expect(authHelperSources[0]).toMatchObject({
        url: 'https://auth.example/fonts/NotoSansSC-Regular.ttf',
        credentials: 'include',
        fetchInit: { headers: { 'X-Font-Token': 'helper-token' } },
      });
      await exportPdfBytes(s1ShortCjk, undefined, { render: { fonts: authHelperSources } });
      expect(fetchCalls).toHaveLength(1);
      expect(fetchCalls[0].init).toEqual({
        credentials: 'include',
        headers: { 'X-Font-Token': 'helper-token' },
      });
    } finally {
      globalThis.fetch = prevFetch;
    }
  });

  it('U4: verifies fixtures/pdf-s1-s7-fidelity-v1.json matches createPdfBrowserFidelityExpectations() and live exportPdfBytes output 100%', async () => {
    const pkgJson = JSON.parse(readFileSync(resolve(__dirname, '../../package.json'), 'utf8'));
    expect(pkgJson.files).toContain('fixtures');
    expect(pkgJson.exports['./fixtures/pdf-s1-s7-fidelity-v1.json']).toBe(
      './fixtures/pdf-s1-s7-fidelity-v1.json'
    );

    const fixturePath = resolve(__dirname, '../../fixtures/pdf-s1-s7-fidelity-v1.json');
    const fixtureFromDisk = JSON.parse(
      readFileSync(fixturePath, 'utf8')
    ) as IPdfBrowserFidelityExpectationSuite;

    expect(fixtureFromDisk).toEqual(createPdfBrowserFidelityExpectations());
    expect(fixtureFromDisk).toEqual(PDF_S1_S7_FIDELITY_EXPECTATIONS);
    expect(fixtureFromDisk.samples.map((s) => s.id)).toEqual(['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7']);

    const liveSamples = createPdfBrowserFidelitySamples();

    for (const entry of fixtureFromDisk.samples) {
      expect(entry.inputSnapshot).toEqual(
        JSON.parse(JSON.stringify(liveSamples[entry.sampleKey]))
      );

      // Verify strict MISSING_GLYPH error when expected
      if (entry.expected.expectedErrorWhenStrict) {
        let strictErr: unknown;
        try {
          await exportPdfBytes(entry.inputSnapshot, undefined, {
            render: {
              cjkTextMode: entry.renderScenario.cjkTextMode,
              fonts: [{ family: 'UniverTestSans', bytes: testFontBytes }],
              missingGlyph: 'error',
            },
          });
        } catch (err) {
          strictErr = err;
        }
        expect(strictErr).toBeInstanceOf(PdfRenderError);
        const pdfErr = strictErr as PdfRenderError;
        expect(pdfErr.code).toBe(entry.expected.expectedErrorWhenStrict.code);
        const allMissingCps = (pdfErr.missingGlyphs ?? []).flatMap((m) => m.codePoints);
        expect(allMissingCps).toEqual(entry.expected.expectedErrorWhenStrict.missingCodePoints);
      }

      // Verify table row pagination per page matches `expected.tableRowsPerPage`
      const pageId = entry.inputSnapshot.document.pageOrder[0];
      const pageMeta = entry.inputSnapshot.document.pages[pageId];
      const pageHeight = (pageMeta?.pageSize ?? entry.inputSnapshot.document.pageSize).height;
      const margins = entry.inputSnapshot.document.margins;
      const elementsMap = entry.inputSnapshot.editState.elementsByPage[pageId] ?? {};
      const elementOrder = entry.inputSnapshot.editState.elementOrderByPage[pageId] ?? [];
      const primaryTable = elementOrder
        .map((id) => elementsMap[id])
        .find((el): el is IPdfTableElement => Boolean(el && el.type === PdfElementType.TABLE));

      if (!primaryTable) {
        expect(entry.expected.tableRowsPerPage).toEqual([]);
      } else {
        const chunks = paginatePdfTableRows(
          primaryTable,
          resolveDynamicTableRawRows(primaryTable),
          pageHeight,
          {
            marginTopPt: margins?.[0] ?? 0,
            marginBottomPt: margins?.[2] ?? 0,
          }
        );
        expect(chunks.map((c) => c.rows.length)).toEqual(entry.expected.tableRowsPerPage);
      }

      // Run live `exportPdfBytes` under the sample's renderScenario
      const prevDocument = (globalThis as any).document;
      if (entry.renderScenario.omitsRenderOptions && typeof prevDocument === 'undefined') {
        // Provide minimal browser `<canvas>` mock so `raster-hd` exercises real PNG `/Image` XObject embedding
        (globalThis as any).document = {
          createElement: (tag: string) => {
            if (tag !== 'canvas') return {};
            return {
              width: 1,
              height: 1,
              getContext: () => ({
                scale: () => {},
                measureText: (s: string) => ({ width: s.length * 10 }),
                fillText: () => {},
                beginPath: () => {},
                moveTo: () => {},
                lineTo: () => {},
                stroke: () => {},
              }),
              toDataURL: () => MINIMAL_1X1_PNG_DATA_URI,
            };
          },
        };
      }

      let pdfBytes: Uint8Array;
      try {
        pdfBytes = entry.renderScenario.omitsRenderOptions
          ? await exportPdfBytes(entry.inputSnapshot)
          : await exportPdfBytes(entry.inputSnapshot, undefined, {
              render: {
                cjkTextMode: entry.renderScenario.cjkTextMode,
                ...(entry.renderScenario.suppliesSubsetFont
                  ? { fonts: [{ family: 'UniverTestSans', bytes: testFontBytes }] }
                  : {}),
                ...(entry.renderScenario.missingGlyph
                  ? { missingGlyph: entry.renderScenario.missingGlyph }
                  : {}),
              },
            });
      } finally {
        if (prevDocument === undefined) {
          delete (globalThis as any).document;
        } else {
          (globalThis as any).document = prevDocument;
        }
      }

      const doc = await PDFDocument.load(pdfBytes, { updateMetadata: false });
      expect(doc.getPageCount()).toBe(entry.expected.pageCount);

      let anySubsetFont = false;
      let totalRasterImages = 0;
      for (let p = 0; p < doc.getPageCount(); p++) {
        const res = inspectPageResources(doc, p);
        if (res.fonts.some((f) => f.subtype === '/Type0' && f.hasFontFile2 && f.hasToUnicode)) {
          anySubsetFont = true;
        }
        totalRasterImages += res.imageXObjectCount;
      }
      expect(anySubsetFont).toBe(entry.expected.embedsType0SubsetFont);
      expect(totalRasterImages > 0).toBe(entry.expected.usesRasterTextImages);

      for (let p = 0; p < entry.expected.extractableTextSnippetsByPage.length; p++) {
        const extractedPageText = extractDecodedSubsetTextOnPage(doc, p);
        for (const expectedSnippet of entry.expected.extractableTextSnippetsByPage[p]) {
          expect(extractedPageText).toContain(expectedSnippet);
        }
      }
    }
  });
});
