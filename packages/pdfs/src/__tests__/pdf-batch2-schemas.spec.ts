import {
  decodePDFRawStream,
  PDFArray,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFRef,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  ASPECT_RATIO_LOCKED_BARCODE_TYPES,
  BARCODE_TYPES,
  CIRCLE_MARK_BEZIER_KAPPA,
  computeBarcodeLayoutBox,
  computeCircleMarkBezierEllipse,
  computeDynamicLayoutSplitRanges,
  computeExifTransformMatrix,
  computeExpandedTextHeightMm,
  createDefaultElement,
  createDefaultPdfUnitData,
  encodeBarcodeByFormat,
  encodeCodabar,
  encodeGs1DataMatrix,
  encodeJapanPost,
  encodeNw7,
  exportBatchPdfBytes,
  exportPdfBytes,
  exportToPdfmeTemplate,
  extractAcroFormValuesFromPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  extractPdfFormValues,
  fillPdfFormValues,
  formatPdfDateTimeValue,
  importFromPdfmeTemplate,
  type IPdfmeTemplate,
  isAspectRatioLockedBarcodeType,
  isCircleMarkChecked,
  mayBeJson,
  mmToPt,
  PdfElementType,
  type PdfExifOrientation,
  readJpegExifOrientation,
  renderBarcodeSvgDataUrlByFormat,
  resolveMultiVariableText,
  toggleCircleMarkState,
  visitTemplateVariables,
} from '../index';

function decodePageStreamOps(doc: PDFDocument, pageIdx = 0): string {
  const page = doc.getPage(pageIdx);
  const contentsEntry = page.node.get(PDFName.of('Contents'));
  if (!contentsEntry) return '';
  const chunks: string[] = [];

  const appendStream = (entry: unknown) => {
    const resolved = entry instanceof PDFRef ? doc.context.lookup(entry) : entry;
    if (resolved instanceof PDFRawStream) {
      try {
        const bytes = decodePDFRawStream(resolved).decode();
        chunks.push(new TextDecoder('latin1').decode(bytes));
      } catch {
        chunks.push(new TextDecoder('latin1').decode(resolved.contents));
      }
    }
  };

  const top = contentsEntry instanceof PDFRef ? doc.context.lookup(contentsEntry) : contentsEntry;
  if (top instanceof PDFArray) {
    for (let i = 0; i < top.size(); i++) {
      appendStream(top.get(i));
    }
  } else {
    appendStream(top);
  }
  return chunks.join('\n');
}

/**
 * Builds a valid baseline JPEG binary containing an APP1 (`0xFFE1`) `Exif\0\0` TIFF IFD0
 * Orientation (`0x0112`) tag in either little-endian (`II`) or big-endian (`MM`) byte order,
 * followed by a valid `SOF0` + `SOS` + `EOI` frame accepted by `pdf-lib`'s `embedJpg`.
 */
function buildExifTestJpegBytes(
  orientation: PdfExifOrientation,
  endianness: 'II' | 'MM',
  widthPx = 40,
  heightPx = 20
): Uint8Array {
  const isLE = endianness === 'II';
  const writeU16 = (arr: number[], v: number) => {
    if (isLE) arr.push(v & 0xff, (v >> 8) & 0xff);
    else arr.push((v >> 8) & 0xff, v & 0xff);
  };
  const writeU32 = (arr: number[], v: number) => {
    if (isLE) {
      arr.push(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, (v >> 24) & 0xff);
    } else {
      arr.push((v >> 24) & 0xff, (v >> 16) & 0xff, (v >> 8) & 0xff, v & 0xff);
    }
  };

  const tiff: number[] = isLE ? [0x49, 0x49] : [0x4d, 0x4d];
  writeU16(tiff, 0x002a); // TIFF magic 42
  writeU32(tiff, 8); // IFD0 offset = 8
  writeU16(tiff, 1); // 1 IFD entry
  writeU16(tiff, 0x0112); // Tag 0x0112 = Orientation
  writeU16(tiff, 3); // Type 3 = SHORT
  writeU32(tiff, 1); // Count = 1
  writeU16(tiff, orientation); // Value in first 2 bytes of value/offset slot
  writeU16(tiff, 0); // Padding 2 bytes
  writeU32(tiff, 0); // Next IFD offset = 0

  const app1Payload = [0x45, 0x78, 0x69, 0x66, 0x00, 0x00, ...tiff]; // 'Exif\0\0' + TIFF
  const app1SegLen = app1Payload.length + 2;

  // Minimal valid 1-component (Grayscale) baseline JPEG frame for `pdf-lib` `embedJpg`
  const dqt = [
    0xff, 0xdb, 0x00, 0x43, 0x00,
    ...new Array(64).fill(16),
  ];
  const sof0 = [
    0xff, 0xc0,
    0x00, 0x0b, // length 11
    0x08, // 8-bit precision
    (heightPx >> 8) & 0xff, heightPx & 0xff,
    (widthPx >> 8) & 0xff, widthPx & 0xff,
    0x01, // 1 component (Y)
    0x01, 0x11, 0x00,
  ];
  const dhtDc = [
    0xff, 0xc4, 0x00, 0x1f, 0x00,
    0x00, 0x01, 0x05, 0x01, 0x01, 0x01, 0x01, 0x01, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0a, 0x0b,
  ];
  const dhtAc = [
    0xff, 0xc4, 0x00, 0x14, 0x10,
    0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00,
  ];
  const sos = [
    0xff, 0xda, 0x00, 0x08, 0x01, 0x01, 0x00, 0x00, 0x3f, 0x00, 0x7f,
  ];

  return new Uint8Array([
    0xff, 0xd8, // SOI
    0xff, 0xe1, (app1SegLen >> 8) & 0xff, app1SegLen & 0xff, ...app1Payload, // APP1 Exif
    ...dqt,
    ...sof0,
    ...dhtDc,
    ...dhtAc,
    ...sos,
    0xff, 0xd9, // EOI
  ]);
}

function bytesToDataUri(bytes: Uint8Array, mime: string): string {
  return `data:${mime};base64,${Buffer.from(bytes).toString('base64')}`;
}

const ONE_BY_ONE_PNG_URI =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

describe('@yudaocode/univer-pdfs Batch 2 Schemas, Barcodes & Dynamic Template Capabilities', () => {
  it('1. encodes NW7 (Codabar), JapanPost 4-state postal customer codes, GS1 DataMatrix, and all 12 BARCODE_TYPES with aspect-ratio letterboxing', async () => {
    expect(BARCODE_TYPES).toEqual([
      'qrcode',
      'japanpost',
      'ean13',
      'ean8',
      'code39',
      'code128',
      'nw7',
      'itf14',
      'upca',
      'upce',
      'gs1datamatrix',
      'pdf417',
    ]);
    expect(ASPECT_RATIO_LOCKED_BARCODE_TYPES).toEqual([
      'qrcode',
      'datamatrix',
      'gs1datamatrix',
      'pdf417',
    ]);

    // 1A. NW7 / Codabar: automatic A..A framing when omitted + 7-element (4 bars, 3 spaces) widths
    const nw7Auto = encodeNw7('0123456789-$:/.+');
    expect(nw7Auto.framedPayload).toBe('A0123456789-$:/.+A');
    expect(nw7Auto.elementWidthsPerChar).toHaveLength(nw7Auto.framedPayload.length);
    for (let i = 0; i < nw7Auto.elementWidthsPerChar.length; i++) {
      const widths = nw7Auto.elementWidthsPerChar[i];
      expect(widths).toHaveLength(7); // 4 bars, 3 spaces
      const ch = nw7Auto.framedPayload[i];
      const wideBars = [widths[0], widths[2], widths[4], widths[6]].filter((w) => w === 3).length;
      const wideSpaces = [widths[1], widths[3], widths[5]].filter((w) => w === 3).length;
      if (ch === 'A') {
        expect(wideBars).toBe(1);
        expect(wideSpaces).toBe(2);
      } else if (':/.+'.includes(ch)) {
        expect(wideBars).toBe(3);
        expect(wideSpaces).toBe(0);
      } else {
        expect(wideBars).toBe(1);
        expect(wideSpaces).toBe(1);
      }
    }

    // Explicit B..D framing is preserved & `codabar` alias matches `nw7`
    const codabarExplicit = encodeCodabar('B40156D');
    expect(codabarExplicit.framedPayload).toBe('B40156D');
    expect(encodeBarcodeByFormat('codabar', '40156')).toMatchObject({
      kind: '1d',
      format: 'nw7',
    });

    // 1B. JapanPost 4-state customer barcode: 67 bars, 4 distinct bar state geometries, modulo-19 check digit
    const jp1 = encodeJapanPost('100-0001-1-2-3');
    expect(jp1.bars).toHaveLength(67);
    expect(jp1.bars[0]).toMatchObject({ state: 'long', topRatio: 0, heightRatio: 1 });
    expect(jp1.bars[1]).toMatchObject({ state: 'descender', topRatio: 1 / 3, heightRatio: 2 / 3 });
    expect(jp1.bars[65]).toMatchObject({ state: 'descender', topRatio: 1 / 3, heightRatio: 2 / 3 });
    expect(jp1.bars[66]).toMatchObject({ state: 'long', topRatio: 0, heightRatio: 1 });
    expect(jp1.dataSymbols).toHaveLength(20);
    expect(jp1.checkValue).toBeGreaterThanOrEqual(0);
    expect(jp1.checkValue).toBeLessThan(19);
    expect(jp1.checkCode).toMatch(/^CC([1-9]|1[0-9])$/);

    // Alphanumeric address expansion (`B` -> `CC1` + `1`) & modulo-19 invariant across samples
    const jpAlpha = encodeJapanPost('1500001-2-4B');
    expect(jpAlpha.bars).toHaveLength(67);
    expect(jpAlpha.dataSymbols.slice(0, 13)).toEqual([
      '1', '5', '0', '0', '0', '0', '1', '-', '2', '-', '4', 'CC1', '1',
    ]);
    const observedStates = new Set(jpAlpha.bars.map((b) => b.state));
    expect(observedStates).toEqual(new Set(['long', 'ascender', 'descender', 'tracker']));

    // 1C. GS1 DataMatrix: FNC1 (232) leading codeword + variable-length AI FNC1 separator
    const gs1Dm = encodeGs1DataMatrix('(01)04912345678904(10)LOT99(17)261231');
    expect(gs1Dm.dataCodewords[0]).toBe(232); // FNC1 in first position
    // Variable-length AI (10)LOT99 followed by another AI emits FNC1 (232) separator
    expect(gs1Dm.dataCodewords.slice(1).includes(232)).toBe(true);
    expect(gs1Dm.rows).toBe(gs1Dm.cols);

    // 1D. Verify all 12 BARCODE_TYPES + aliases encode cleanly & aspect-ratio letterboxing works
    for (const fmt of [...BARCODE_TYPES, 'codabar', 'datamatrix', 'gs1-128'] as const) {
      const encoded = encodeBarcodeByFormat(fmt, '123456789012');
      expect(encoded.intrinsicWidth).toBeGreaterThan(0);
      expect(encoded.intrinsicHeight).toBeGreaterThan(0);
      const svgUri = renderBarcodeSvgDataUrlByFormat(fmt, '123456789012');
      expect(svgUri.startsWith('data:image/svg+xml;base64,')).toBe(true);
    }

    // Matrix/2D types letterbox centered inside a wide 200x50 container without distorting square modules
    for (const lockedFmt of ASPECT_RATIO_LOCKED_BARCODE_TYPES) {
      expect(isAspectRatioLockedBarcodeType(lockedFmt)).toBe(true);
      const enc = encodeBarcodeByFormat(lockedFmt, 'UNIVER-2026');
      const box = computeBarcodeLayoutBox(
        { x: 30, y: 40, width: 200, height: 50 },
        lockedFmt,
        { width: enc.intrinsicWidth, height: enc.intrinsicHeight }
      );
      expect(box.letterboxed).toBe(true);
      expect(box.scaleX).toBeCloseTo(box.scaleY, 5);
      if (lockedFmt !== 'pdf417') {
        expect(box.width).toBeCloseTo(50, 2);
        expect(box.height).toBeCloseTo(50, 2);
        expect(box.x).toBeCloseTo(30 + (200 - 50) / 2, 2);
      }
    }

    // 1D & postal types stretch across full container width (`letterboxed: false`)
    for (const linearFmt of ['nw7', 'codabar', 'japanpost', 'code128', 'ean13', 'upce']) {
      expect(isAspectRatioLockedBarcodeType(linearFmt)).toBe(false);
      const enc = encodeBarcodeByFormat(linearFmt, '12345678');
      const box = computeBarcodeLayoutBox(
        { x: 30, y: 40, width: 200, height: 50 },
        linearFmt,
        { width: enc.intrinsicWidth, height: enc.intrinsicHeight }
      );
      expect(box.letterboxed).toBe(false);
      expect(box.width).toBe(200);
      expect(box.x).toBe(30);
    }

    // Export vector PDF with NW7, JapanPost, and GS1DataMatrix in headless Node
    const unit = createDefaultPdfUnitData({ name: 'Batch 2 Barcodes Spec' });
    const pid = unit.document.pageOrder[0];
    unit.editState.elementsByPage[pid] = {
      'bc-nw7': createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-nw7',
        barcodeFormat: 'nw7',
        content: '2026-9901$',
        transform: { left: 40, top: 40, width: 180, height: 48 },
      }),
      'bc-jp': createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-jp',
        barcodeFormat: 'japanpost',
        content: '100-0001-1-2',
        transform: { left: 40, top: 110, width: 180, height: 24 },
      }),
      'bc-gs1dm': createDefaultElement(PdfElementType.BARCODE, {
        id: 'bc-gs1dm',
        barcodeFormat: 'gs1datamatrix',
        content: '(01)04912345678904(17)261231(10)L1',
        transform: { left: 40, top: 150, width: 160, height: 54 },
      }),
    };
    unit.editState.elementOrderByPage[pid] = ['bc-nw7', 'bc-jp', 'bc-gs1dm'];

    const pdfBytes = await exportPdfBytes(unit);
    const pdfDoc = await PDFDocument.load(pdfBytes);
    expect(pdfDoc.getPageCount()).toBe(1);
    const ops = decodePageStreamOps(pdfDoc, 0);
    // Vector bar & matrix module fill paths (`m ... l ... h f`) are emitted, with centered 2.7pt square GS1DataMatrix modules
    expect(ops).toMatch(/\bh\s+f\b/);
    expect(ops).toContain('0 2.7 l');
  });

  it('2. toggles CIRCLE_MARK state and exports a true 4-arc cubic Bezier ellipse when checked while emitting nothing when false', async () => {
    const cmDefault = createDefaultElement(PdfElementType.CIRCLE_MARK, {
      id: 'cm-1',
      fieldKey: 'hasTax',
      checked: true,
      strokeColor: '#1B1C1F',
      strokeWidthMm: 0.8,
      transform: { left: 80, top: 100, width: 40, height: 24 },
    });
    expect(cmDefault.type).toBe(PdfElementType.CIRCLE_MARK);
    expect(isCircleMarkChecked(cmDefault as any)).toBe(true);

    const toggledOff = toggleCircleMarkState(cmDefault as any);
    expect(toggledOff).toEqual({ checked: false, content: 'false' });
    const toggledOn = toggleCircleMarkState(toggledOff);
    expect(toggledOn).toEqual({ checked: true, content: 'true' });

    // Verify 4-arc Bezier geometry (`kappa = 0.5522847498`, inset by `strokeWidthPt / 2`)
    const swPt = mmToPt(0.8);
    const ellipse = computeCircleMarkBezierEllipse({ x: 80, y: 700, width: 40, height: 24 }, 0.8);
    expect(CIRCLE_MARK_BEZIER_KAPPA).toBeCloseTo(0.5522847498, 9);
    expect(ellipse.strokeWidthPt).toBeCloseTo(swPt, 2);
    expect(ellipse.rx).toBeCloseTo(20 - swPt / 2, 2);
    expect(ellipse.ry).toBeCloseTo(12 - swPt / 2, 2);
    expect(ellipse.segments).toHaveLength(4);

    // Export 2-page PDF: Page 1 has checked=true (emits Bezier `m ... c ... h S`), Page 2 has checked=false (blank)
    const unit = createDefaultPdfUnitData({ name: 'CircleMark Print Spec' });
    const page1Id = unit.document.pageOrder[0];
    const page2Id = 'page-unchecked';
    unit.document.pages[page2Id] = { id: page2Id, title: 'Page 2', backgroundColor: '#ffffff' };
    unit.document.pageOrder.push(page2Id);

    unit.editState.elementsByPage[page1Id] = {
      'cm-checked': {
        ...(cmDefault as any),
        id: 'cm-checked',
        checked: true,
        content: 'true',
      },
    };
    unit.editState.elementOrderByPage[page1Id] = ['cm-checked'];

    unit.editState.elementsByPage[page2Id] = {
      'cm-unchecked': {
        ...(cmDefault as any),
        id: 'cm-unchecked',
        fieldKey: 'isExempt',
        checked: false,
        content: 'false',
      },
    };
    unit.editState.elementOrderByPage[page2Id] = ['cm-unchecked'];

    expect(extractPdfFormValues(unit)).toEqual({
      hasTax: true,
      isExempt: false,
    });

    const exportedBytes = await exportPdfBytes(unit);
    const loadedDoc = await PDFDocument.load(exportedBytes);
    expect(loadedDoc.getPageCount()).toBe(2);

    const page1Stream = decodePageStreamOps(loadedDoc, 0);
    const bezierCurveCount = (page1Stream.match(/\sc[\r\n\s]/g) ?? []).length;
    expect(page1Stream).toContain(' m');
    expect(bezierCurveCount).toBe(4);
    expect(page1Stream).toMatch(/\bh\s+S\b/);

    const page2Stream = decodePageStreamOps(loadedDoc, 1);
    expect(page2Stream.trim()).toBe('');

    // Verify fillPdfFormValues flips both markers cleanly
    const filled = fillPdfFormValues(unit, { hasTax: false, isExempt: 'true' });
    expect(extractPdfFormValues(filled)).toEqual({
      hasTax: false,
      isExempt: true,
    });
  });

  it('3. resolves multiVariableText JSON & record variables safely in O(n) time without prototype pollution, and expands/splits overflow: expand layouts', async () => {
    // 3A. Linear O(n) non-backtracking variable scanner
    const vars = visitTemplateVariables('Order {orderNo} for ${customer.name} at #{warehouse} (Page {{page}}/{{totalPages}})');
    expect(vars.map((v) => ({ name: v.name, syntax: v.syntax }))).toEqual([
      { name: 'orderNo', syntax: 'brace' },
      { name: 'customer.name', syntax: 'dollar' },
      { name: 'warehouse', syntax: 'hash' },
    ]);

    // Adversarial unclosed braces input completes in O(n) without catastrophic regex backtracking
    const adversarial = `${'${'.repeat(20000)}${'{'.repeat(20000)}Tail:{finalCode}`;
    const t0 = performance.now();
    const advMatches = visitTemplateVariables(adversarial);
    const elapsedMs = performance.now() - t0;
    expect(advMatches.map((m) => m.name)).toEqual(['finalCode']);
    expect(elapsedMs).toBeLessThan(100);

    // 3B. `mayBeJson` & `resolveMultiVariableText` with JSON string, object, and prototype-pollution guard
    expect(mayBeJson('  {"a": 1} ')).toBe(true);
    expect(mayBeJson('[1, 2, 3]')).toBe(false);
    expect(mayBeJson('plain string')).toBe(false);

    const tpl = 'Client: {company} | Amount: ${amount} | Ref: #{refCode}';
    expect(
      resolveMultiVariableText(tpl, '{"company":"Starlight Logistics","amount":"USD 4,800","refCode":"SL-902"}')
    ).toBe('Client: Starlight Logistics | Amount: USD 4,800 | Ref: SL-902');
    expect(
      resolveMultiVariableText(tpl, { company: 'Northwind', amount: 'USD 950', refCode: 'NW-11' })
    ).toBe('Client: Northwind | Amount: USD 950 | Ref: NW-11');

    // Malicious prototype-pollution payload must NOT pollute Object.prototype
    const maliciousJson =
      '{"__proto__":{"pollutedBatch2":true},"constructor":{"prototype":{"pollutedCtorBatch2":true}},"safeKey":"VERIFIED_SAFE"}';
    const safeOut = resolveMultiVariableText('Result={safeKey}{__proto__}{constructor}', maliciousJson);
    expect(safeOut).toBe('Result=VERIFIED_SAFE');
    expect(({} as Record<string, unknown>).pollutedBatch2).toBeUndefined();
    expect(({} as Record<string, unknown>).pollutedCtorBatch2).toBeUndefined();

    // 3C. `overflow: 'expand'` dynamic height (`computeExpandedTextHeightMm`) & split ranges
    const baseExpandEl = createDefaultElement(PdfElementType.TEXT, {
      id: 'txt-expand',
      name: 'remarks',
      fieldKey: 'remarks',
      bindingField: 'remarks',
      overflow: 'expand',
      content: 'Clause: {body}',
      style: { fontSize: 12, lineHeight: 1.5, padding: 4 },
      transform: { left: 40, top: mmToPt(20), width: mmToPt(80), height: mmToPt(10) },
    }) as any;

    const shortHeightMm = computeExpandedTextHeightMm(baseExpandEl, 'Short note');
    const longParagraph = Array.from({ length: 36 }, (_, idx) => `Section ${idx + 1}: Standard delivery inspection terms apply.`).join('\n');
    const expandedHeightMm = computeExpandedTextHeightMm(baseExpandEl, longParagraph);
    expect(shortHeightMm).toBeCloseTo(10, 0);
    expect(expandedHeightMm).toBeGreaterThan(180);

    const footerEl = createDefaultElement(PdfElementType.TEXT, {
      id: 'txt-footer-sig',
      content: 'SIGN_BELOW_MARKER',
      transform: { left: 40, top: mmToPt(35), width: mmToPt(80), height: mmToPt(10) },
    });

    // On a 120mm tall page, 36 lines (>200mm) splits cleanly across multiple pages & shifts footer down
    const splitRanges = computeDynamicLayoutSplitRanges(
      [baseExpandEl, footerEl],
      120,
      {
        marginTopMm: 10,
        marginBottomMm: 10,
        resolvedTextsById: { 'txt-expand': longParagraph },
      }
    );
    expect(splitRanges.length).toBeGreaterThanOrEqual(3);
    const finalRange = splitRanges[splitRanges.length - 1];
    expect(finalRange.elementIds).toContain('txt-footer-sig');
    const footerPlacement = finalRange.placements.find((p) => p.id === 'txt-footer-sig')!;
    expect(footerPlacement.shiftYMm).toBeCloseTo(expandedHeightMm - 10, 1);

    // Verify `exportPdfBytes` & `exportBatchPdfBytes` expand onto multiple physical PDF pages with JSON substitution
    const dynUnit = createDefaultPdfUnitData({
      name: 'Dynamic Overflow Spec',
      document: {
        pageSize: { width: mmToPt(140), height: mmToPt(120), preset: 'CUSTOM' },
        margins: [mmToPt(10), mmToPt(10), mmToPt(10), mmToPt(10)],
        pages: { 'p-1': { id: 'p-1', title: 'Page 1', backgroundColor: '#ffffff' } },
        pageOrder: ['p-1'],
      },
      editState: {
        elementsByPage: {
          'p-1': {
            'txt-expand': baseExpandEl,
            'txt-footer-sig': footerEl,
          },
        },
        elementOrderByPage: { 'p-1': ['txt-expand', 'txt-footer-sig'] },
      },
    });

    const singleDynamicPdf = await exportPdfBytes(dynUnit, {
      remarks: JSON.stringify({ body: longParagraph }),
    });
    const singleLoaded = await PDFDocument.load(singleDynamicPdf);
    expect(singleLoaded.getPageCount()).toBe(splitRanges.length);

    const batchPdf = await exportBatchPdfBytes(dynUnit, [
      { remarks: JSON.stringify({ body: 'Brief single-page remark' }) },
      { remarks: JSON.stringify({ body: longParagraph }) },
    ]);
    const batchLoaded = await PDFDocument.load(batchPdf);
    expect(batchLoaded.getPageCount()).toBe(1 + splitRanges.length);
  });

  it('4. formats DATE/TIME/DATE_TIME elements (including AcroForm /Tx), normalizes II & MM EXIF orientations 1..8, and losslessly round-trips all schemas via pdfme-adapter', async () => {
    // 4A. `formatPdfDateTimeValue` across ISO dates, timestamps, HH:mm, and CJK patterns
    expect(formatPdfDateTimeValue('2026-12-01', 'YYYY/MM/DD', 'date')).toBe('2026/12/01');
    expect(formatPdfDateTimeValue('2026-12-01', 'YYYY年MM月DD日', 'date', 'zh-CN')).toBe('2026年12月01日');
    expect(formatPdfDateTimeValue('2026-12-01T14:08:09Z', 'YYYY/MM/DD HH:mm', 'dateTime')).toBe('2026/12/01 14:08');
    expect(formatPdfDateTimeValue('2026-12-01T14:08:09Z', 'HH:mm:ss', 'time')).toBe('14:08:09');
    expect(formatPdfDateTimeValue('09:30', 'HH:mm:ss', 'time')).toBe('09:30:00');
    expect(formatPdfDateTimeValue('15:20', 'A hh:mm', 'time', 'zh-CN')).toBe('下午 03:20');

    // Export DATE_TIME with `{ exportAcroForm: true }` and verify `/Tx` field value + flattened text
    const dtUnit = createDefaultPdfUnitData({ name: 'DateTime & EXIF Spec' });
    const dtPageId = dtUnit.document.pageOrder[0];
    dtUnit.editState.elementsByPage[dtPageId] = {
      'dt-issue': createDefaultElement(PdfElementType.DATE_TIME, {
        id: 'dt-issue',
        formFieldName: 'issueDate',
        fieldKey: 'issueDate',
        dateKind: 'date',
        format: 'YYYY-MM-DD',
        value: '2026/12/01',
        transform: { left: 48, top: 60, width: 120, height: 24 },
      }),
    };
    dtUnit.editState.elementOrderByPage[dtPageId] = ['dt-issue'];

    const acroPdfBytes = await exportPdfBytes(dtUnit, undefined, { exportAcroForm: true });
    const acroValues = await extractAcroFormValuesFromPdfBytes(acroPdfBytes);
    expect(acroValues.issueDate).toBe('2026-12-01');

    const flatPdfBytes = await exportPdfBytes(dtUnit);
    const flatSpans = await extractNativeTextSpansFromPdfBytes(flatPdfBytes, ['p-check']);
    expect(flatSpans['p-check'].some((s) => s.text.includes('2026-12-01'))).toBe(true);

    // 4B. `readJpegExifOrientation` & `computeExifTransformMatrix` for both `II` and `MM` across orientations 1..8
    for (const endian of ['II', 'MM'] as const) {
      for (let orient = 1 as PdfExifOrientation; orient <= 8; orient = (orient + 1) as PdfExifOrientation) {
        const jpegBytes = buildExifTestJpegBytes(orient, endian);
        expect(readJpegExifOrientation(jpegBytes)).toBe(orient);
      }
    }
    // Non-JPEG bytes safely return 1
    expect(readJpegExifOrientation(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBe(1);

    // Check upright affine transform matrices on `(x=50, y=100, w=120, h=80)`
    expect(computeExifTransformMatrix(1, 50, 100, 120, 80)).toEqual([120, 0, 0, 80, 50, 100]);
    expect(computeExifTransformMatrix(3, 50, 100, 120, 80)).toEqual([-120, 0, 0, -80, 170, 180]);
    expect(computeExifTransformMatrix(6, 50, 100, 120, 80)).toEqual([0, -80, 120, 0, 50, 180]);
    expect(computeExifTransformMatrix(8, 50, 100, 120, 80)).toEqual([0, 80, -120, 0, 170, 100]);

    // Embed rotated camera JPEG (Orientation 6 = 90 CW, big-endian MM) into `exportPdfBytes`
    const rotatedCameraJpeg = buildExifTestJpegBytes(6, 'MM', 40, 20);
    const exifUnit = createDefaultPdfUnitData({ name: 'EXIF Camera Upright Export' });
    const exifPid = exifUnit.document.pageOrder[0]; // A4 height = 841.89
    exifUnit.editState.elementsByPage[exifPid] = {
      'img-exif6': createDefaultElement(PdfElementType.IMAGE, {
        id: 'img-exif6',
        src: bytesToDataUri(rotatedCameraJpeg, 'image/jpeg'),
        fit: 'fill',
        transform: { left: 50, top: 100, width: 120, height: 80 },
      }),
    };
    exifUnit.editState.elementOrderByPage[exifPid] = ['img-exif6'];

    const exifPdfBytes = await exportPdfBytes(exifUnit);
    const exifDoc = await PDFDocument.load(exifPdfBytes);
    const exifStream = decodePageStreamOps(exifDoc, 0);
    // pdfY = 841.89 - 100 - 80 = 661.89; Orientation 6 matrix: `0 -80 120 0 50 741.89 cm`
    expect(exifStream).toContain('0 -80 120 0 50 741.89 cm');

    // 4C. 100% Bidirectional `importFromPdfmeTemplate` & `exportToPdfmeTemplate` round-trip
    const sourceTemplate: IPdfmeTemplate = {
      basePdf: { width: 210, height: 297, padding: [10, 10, 10, 10] },
      schemas: [
        [
          {
            name: 'genderMale',
            type: 'circleMark',
            content: 'true',
            checked: true,
            strokeColor: '#1B1C1F',
            strokeWidthMm: 0.7,
            position: { x: 20, y: 25 },
            width: 12,
            height: 8,
          },
          {
            name: 'contractHeader',
            type: 'multiVariableText',
            text: 'Party A: {partyA} / Dept: {dept}',
            variables: ['partyA', 'dept'],
            content: JSON.stringify({ partyA: 'Univer Corp', dept: 'Supply Chain' }),
            overflow: 'expand',
            fontSize: 11,
            fontColor: '#1B1C1F',
            position: { x: 20, y: 40 },
            width: 120,
            height: 12,
          },
          {
            name: 'birthDate',
            type: 'date',
            content: '2026-12-01',
            format: 'YYYY年MM月DD日',
            locale: 'zh-CN',
            position: { x: 20, y: 60 },
            width: 45,
            height: 8,
          },
          {
            name: 'arrivalTime',
            type: 'time',
            content: '14:30',
            format: 'HH:mm',
            locale: 'ja-JP',
            position: { x: 70, y: 60 },
            width: 30,
            height: 8,
          },
          {
            name: 'stampedAt',
            type: 'dateTime',
            content: '2026-12-01T14:30',
            format: 'YYYY/MM/DD HH:mm',
            locale: 'en-US',
            characterSpacing: 0.5,
            position: { x: 105, y: 60 },
            width: 60,
            height: 8,
          },
          {
            name: 'clientSignature',
            type: 'signature',
            content: ONE_BY_ONE_PNG_URI,
            label: 'Client Signature',
            signerName: 'Kenji Sato',
            signedAt: '2026-12-01',
            position: { x: 20, y: 80 },
            width: 55,
            height: 18,
          },
          {
            name: 'slipCodabar',
            type: 'nw7',
            content: 'A4901234A',
            position: { x: 20, y: 110 },
            width: 60,
            height: 16,
          },
          {
            name: 'postalJapan',
            type: 'japanpost',
            content: '100-0001-1-2',
            position: { x: 90, y: 110 },
            width: 65,
            height: 10,
          },
          {
            name: 'udiMatrix',
            type: 'gs1datamatrix',
            content: '(01)04912345678904(17)261231',
            position: { x: 165, y: 110 },
            width: 24,
            height: 24,
          },
        ],
      ],
    };

    const importedUnit = importFromPdfmeTemplate(sourceTemplate, { name: 'Batch 2 RoundTrip' });
    const impPid = importedUnit.document.pageOrder[0];
    const impEls = importedUnit.editState.elementOrderByPage[impPid].map(
      (id) => importedUnit.editState.elementsByPage[impPid][id]
    );

    expect(impEls[0]).toMatchObject({
      type: PdfElementType.CIRCLE_MARK,
      checked: true,
      strokeColor: '#1B1C1F',
      strokeWidthMm: 0.7,
    });
    expect(impEls[1]).toMatchObject({
      type: PdfElementType.TEXT,
      variables: ['partyA', 'dept'],
      overflow: 'expand',
    });
    expect(impEls[2]).toMatchObject({
      type: PdfElementType.DATE_TIME,
      dateKind: 'date',
      format: 'YYYY年MM月DD日',
      locale: 'zh-CN',
    });
    expect(impEls[3]).toMatchObject({
      type: PdfElementType.DATE_TIME,
      dateKind: 'time',
      format: 'HH:mm',
      locale: 'ja-JP',
    });
    expect(impEls[4]).toMatchObject({
      type: PdfElementType.DATE_TIME,
      dateKind: 'dateTime',
      format: 'YYYY/MM/DD HH:mm',
      locale: 'en-US',
      characterSpacing: 0.5,
    });
    expect(impEls[5]).toMatchObject({
      type: PdfElementType.SIGNATURE,
      signatureDataUri: ONE_BY_ONE_PNG_URI,
      signerName: 'Kenji Sato',
    });
    expect(impEls[6]).toMatchObject({ type: PdfElementType.BARCODE, barcodeFormat: 'nw7' });
    expect(impEls[7]).toMatchObject({ type: PdfElementType.BARCODE, barcodeFormat: 'japanpost' });
    expect(impEls[8]).toMatchObject({ type: PdfElementType.BARCODE, barcodeFormat: 'gs1datamatrix' });

    const reExported = exportToPdfmeTemplate(importedUnit);
    expect(reExported.schemas[0].map((s) => s.type)).toEqual([
      'circleMark',
      'multiVariableText',
      'date',
      'time',
      'dateTime',
      'signature',
      'nw7',
      'japanpost',
      'gs1datamatrix',
    ]);
    expect(reExported.schemas[0][0]).toMatchObject({
      type: 'circleMark',
      content: 'true',
      strokeColor: '#1B1C1F',
      strokeWidthMm: 0.7,
    });
    expect(reExported.schemas[0][1]).toMatchObject({
      type: 'multiVariableText',
      variables: ['partyA', 'dept'],
      overflow: 'expand',
    });
    expect(reExported.schemas[0][2]).toMatchObject({
      type: 'date',
      format: 'YYYY年MM月DD日',
      locale: 'zh-CN',
    });
    expect(reExported.schemas[0][4]).toMatchObject({
      type: 'dateTime',
      format: 'YYYY/MM/DD HH:mm',
      locale: 'en-US',
      characterSpacing: 0.5,
    });
    expect(reExported.schemas[0][5]).toMatchObject({
      type: 'signature',
      content: ONE_BY_ONE_PNG_URI,
      signerName: 'Kenji Sato',
    });
  });
});
