import { deflateSync } from 'node:zlib';
import { ICommandService, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFRef,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import { FPdfTextBox } from '../facade';
import {
  Absolute,
  Barcode,
  Box,
  buildMinimalTestTrueTypeFont,
  collectPdfInputContractHints,
  computeElementCenterTransformMatrix,
  computeImageFitPlacement,
  computePdfPayloadDigest,
  convertImagesToPdfBytes,
  convertMarkdownToPdfBytes,
  convertMarkdownToPdfUnit,
  createDefaultPdfUnitData,
  detectCJKCharacters,
  detectCJKInPdfInputs,
  detectCJKInPdfTemplate,
  detectPaperSizePreset,
  diagnosePdfFonts,
  Document,
  Ellipse,
  exportJsxToPdfBytes,
  exportPdfBytes,
  Footer,
  Fragment,
  fromPdfmeTemplate,
  Header,
  Image,
  IPdfSelectionService,
  importPdfSource,
  insertPdfPagesBytes,
  inspectPdfBytePageSizes,
  isFontUrlSafeToFetch,
  jsx,
  jsxs,
  Line,
  List,
  mmToPt,
  movePdfPageBytes,
  MultiVariableText,
  organizePdfBytes,
  overlayDiagnosticGridOnPdfBytes,
  PAGE_SIZE_PRESETS_MM,
  Page,
  PageBreak,
  parseInlineMarkdownToSpans,
  parsePdfColorWithAlpha,
  parsePdfPageRange,
  PdfAnnotationType,
  PdfElementType,
  PdfImportError,
  PdfListKind,
  PdfListPresetId,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
  PdfUnitModel,
  QrCode,
  Rectangle,
  removePdfPagesBytes,
  renderJsxToPdfmeTemplate,
  renderJsxToPdfUnit,
  renderPdfBytesToImages,
  resolvePageSizeMm,
  Row,
  rotatePdfPagesBytes,
  SetPdfNativeTextSpansCommand,
  Spacer,
  Stack,
  Static,
  Svg,
  Table,
  Text,
  toPdfmeTemplate,
  UniverPdfsPlugin,
  UpdatePdfUnitPropsCommand,
  UpdatePdfUnitPropsMutation,
  validatePdfInputContract,
  validatePdfTemplateSchema,
} from '../index';

/** Builds a valid deflated RGB PNG Data URI of arbitrary dimensions `(w, h)` for deterministic fit/crop tests. */
function makeSolidRgbPngDataUri(w: number, h: number, r = 44, g = 83, b = 241): string {
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array): number => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  };
  const makeChunk = (type: string, data: Uint8Array): Uint8Array => {
    const out = new Uint8Array(12 + data.length);
    const dv = new DataView(out.buffer);
    dv.setUint32(0, data.length, false);
    for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
    out.set(data, 8);
    dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
    return out;
  };

  const ihdr = new Uint8Array(13);
  const ihdrDv = new DataView(ihdr.buffer);
  ihdrDv.setUint32(0, w, false);
  ihdrDv.setUint32(4, h, false);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // color type: truecolor RGB

  const rowStride = 1 + w * 3;
  const raw = new Uint8Array(rowStride * h);
  for (let y = 0; y < h; y++) {
    const rowOff = y * rowStride;
    raw[rowOff] = 0; // filter None
    for (let x = 0; x < w; x++) {
      raw[rowOff + 1 + x * 3] = r;
      raw[rowOff + 2 + x * 3] = g;
      raw[rowOff + 3 + x * 3] = b;
    }
  }
  const idatData = new Uint8Array(deflateSync(raw));
  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const cIhdr = makeChunk('IHDR', ihdr);
  const cIdat = makeChunk('IDAT', idatData);
  const cIend = makeChunk('IEND', new Uint8Array(0));

  const png = new Uint8Array(sig.length + cIhdr.length + cIdat.length + cIend.length);
  png.set(sig, 0);
  png.set(cIhdr, sig.length);
  png.set(cIdat, sig.length + cIhdr.length);
  png.set(cIend, sig.length + cIhdr.length + cIdat.length);
  return `data:image/png;base64,${Buffer.from(png).toString('base64')}`;
}

function decodePageContentStreamText(doc: PDFDocument, pageIdx = 0): string {
  const page = doc.getPage(pageIdx);
  const contentsEntry = page.node.get(PDFName.of('Contents'));
  const parts: string[] = [];

  const readSingle = (entry: unknown) => {
    const resolved = entry instanceof PDFRef ? doc.context.lookup(entry) : entry;
    if (resolved instanceof PDFRawStream) {
      try {
        const decoded = decodePDFRawStream(resolved).decode();
        parts.push(new TextDecoder('latin1').decode(decoded));
      } catch {
        parts.push(new TextDecoder('latin1').decode(resolved.contents));
      }
    }
  };

  const top = contentsEntry instanceof PDFRef ? doc.context.lookup(contentsEntry) : contentsEntry;
  if (top instanceof PDFArray) {
    for (let i = 0; i < top.size(); i++) readSingle(top.get(i));
  } else {
    readSingle(top);
  }
  return parts.join('\n');
}

describe('@yudaocode/univer-pdfs Round 1 Deep Audit comprehensive verification suite', () => {
  it('1. hardens __updateUnitProps & UpdatePdfUnitPropsCommand undo/redo, completes BehaviorSubjects on dispose, prevents cache-key collisions, and strictly validates PDF imports', async () => {
    const model = new PdfUnitModel(createDefaultPdfUnitData({ id: 'u-guard', name: 'Initial Name' }));
    expect(model.__updateUnitProps(undefined as any)).toBe(false);
    expect(model.__updateUnitProps(null as any)).toBe(false);
    expect(model.__updateUnitProps('bad' as any)).toBe(false);
    expect(model.getName()).toBe('Initial Name');

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const pdf = univerAPI.createPdf({
      id: 'u-cmd',
      name: 'Original Contract',
      sourceDocumentRef: {
        id: 'src-base-1',
        fileName: 'base.pdf',
        mimeType: 'application/pdf',
        dataUri: 'data:application/pdf;base64,JVBERi0xLjc=',
        pageCount: 1,
      },
    });
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);

    // Legacy caller passing `props` instead of `patch` directly to UpdatePdfUnitPropsMutation
    expect(
      commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
        unitId: 'u-cmd',
      } as any)
    ).toBe(false);
    expect(
      commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
        unitId: 'u-cmd',
        props: { name: 'Legacy Updated' },
      } as any)
    ).toBe(true);
    expect(pdf.getModel().getName()).toBe('Legacy Updated');

    // Undoable rename & base PDF removal via UpdatePdfUnitPropsCommand
    expect(
      commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
        unitId: 'u-cmd',
        patch: { name: 'Renamed Via Command', sourceDocumentRef: null },
      })
    ).toBe(true);
    expect(pdf.getModel().getName()).toBe('Renamed Via Command');
    expect(pdf.getModel().save().sourceDocumentRef).toBeUndefined();

    await univerAPI.undo();
    expect(pdf.getModel().getName()).toBe('Legacy Updated');
    expect(pdf.getModel().save().sourceDocumentRef?.fileName).toBe('base.pdf');

    await univerAPI.redo();
    expect(pdf.getModel().getName()).toBe('Renamed Via Command');
    expect(pdf.getModel().save().sourceDocumentRef).toBeUndefined();

    // PdfSelectionService.dispose() completes ALL BehaviorSubjects when Univer disposes
    const sel = injector.get(IPdfSelectionService);
    let completedCount = 0;
    for (const obs of [
      sel.state$,
      sel.zoom$,
      sel.displayUnit$,
      sel.showRuler$,
      sel.showGrid$,
      sel.showCalibrationGrid$,
      sel.showMargins$,
      sel.snapEnabled$,
      sel.interactionMode$,
      sel.inkColor$,
      sel.viewportRatio$,
      sel.previewOpen$,
      sel.clipboard$,
      sel.versionsChange$,
    ]) {
      (obs as { subscribe: (o: { complete: () => void }) => unknown }).subscribe({
        complete: () => completedCount++,
      });
    }
    univer.dispose();
    expect(completedCount).toBe(14);

    // Full-payload FNV-1a digest never collides on equal-length payloads sharing identical 64-byte prefixes
    const bufA = new Uint8Array(256).fill(65);
    const bufB = new Uint8Array(256).fill(65);
    bufB[255] = 66;
    expect(computePdfPayloadDigest(bufA)).not.toBe(computePdfPayloadDigest(bufB));

    // Strict importPdfSource validation
    await expect(importPdfSource(new TextEncoder().encode('NOT_A_PDF_FILE'))).rejects.toMatchObject({
      name: 'PdfImportError',
      code: 'INVALID_PDF_HEADER',
    });
    const corruptBytes = new TextEncoder().encode('%PDF-1.7\nCORRUPT_TRAILER_WITHOUT_XREF');
    await expect(importPdfSource(corruptBytes)).rejects.toBeInstanceOf(PdfImportError);
    await expect(importPdfSource(corruptBytes)).rejects.toMatchObject({
      code: 'CORRUPT_PDF',
    });

    const validDoc = await PDFDocument.create();
    validDoc.addPage([400, 600]);
    const validBytes = await validDoc.save();
    const imported = await importPdfSource(validBytes, { fileName: 'invoice.pdf' });
    expect(imported.pageSizes).toMatchObject([{ width: 400, height: 600 }]);
    expect(imported.sourceDocumentRef.pageCount).toBe(1);
  });

  it('2. exports element rotation & flipX/flipY matrices, accurate IMAGE fit (contain/cover/fill) + 9-way objectPosition, and real Clean-Room SVG vector operators', async () => {
    const widePngUri = makeSolidRgbPngDataUri(8, 2); // 4:1 aspect ratio image in a 100x100 square box

    const rotMat = computeElementCenterTransformMatrix(
      { x: 50, y: 100, width: 80, height: 40 },
      90,
      false,
      false
    )!;
    expect(rotMat).not.toBeNull();
    expect(rotMat[0]).toBeCloseTo(0, 5);
    expect(rotMat[1]).toBeCloseTo(-1, 5);
    expect(rotMat[2]).toBeCloseTo(1, 5);
    expect(rotMat[3]).toBeCloseTo(0, 5);

    const containTopLeft = computeImageFitPlacement(
      { x: 10, y: 20, width: 100, height: 100 },
      8,
      2,
      'contain',
      'top left'
    );
    expect(containTopLeft.drawWidth).toBeCloseTo(100, 4);
    expect(containTopLeft.drawHeight).toBeCloseTo(25, 4);
    expect(containTopLeft.drawX).toBeCloseTo(10, 4);
    expect(containTopLeft.drawY).toBeCloseTo(95, 4);
    expect(containTopLeft.needsClip).toBe(false);

    const coverBottomRight = computeImageFitPlacement(
      { x: 10, y: 20, width: 100, height: 100 },
      8,
      2,
      'cover',
      'bottom right'
    );
    expect(coverBottomRight.drawHeight).toBeCloseTo(100, 4);
    expect(coverBottomRight.drawWidth).toBeCloseTo(400, 4);
    expect(coverBottomRight.drawX).toBeCloseTo(10 + (100 - 400), 4);
    expect(coverBottomRight.drawY).toBeCloseTo(20, 4);
    expect(coverBottomRight.needsClip).toBe(true);

    const unit = createDefaultPdfUnitData({ id: 'u-vec', name: 'Vector & Transform Spec' });
    const pid = unit.document.pageOrder[0];
    unit.editState.elementsByPage[pid] = {
      'txt-rot': {
        id: 'txt-rot',
        type: PdfElementType.TEXT,
        content: 'ROTATED_TEXT_45',
        transform: { left: 60, top: 60, width: 140, height: 30, angle: 45, flipX: true },
        style: { fontSize: 12, color: '#1B1C1F' },
      },
      'img-cover': {
        id: 'img-cover',
        type: PdfElementType.IMAGE,
        src: widePngUri,
        fit: 'cover',
        objectPosition: 'bottom right',
        transform: { left: 60, top: 130, width: 100, height: 100, angle: 0 },
      },
      'svg-vec': {
        id: 'svg-vec',
        type: PdfElementType.SVG,
        svgContent: `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
          <g transform="translate(5, 5) scale(0.9)">
            <rect x="4" y="4" width="40" height="24" rx="4" fill="#F3F5FF" stroke="#2C53F1" stroke-width="2" />
            <circle cx="70" cy="20" r="12" fill="#2C53F1" opacity="0.8" />
            <ellipse cx="30" cy="60" rx="20" ry="10" fill="none" stroke="#31363F" stroke-width="1.5" />
            <line x1="10" y1="85" x2="90" y2="85" stroke="#1B1C1F" stroke-width="2" />
            <polyline points="10,92 30,78 50,92" fill="none" stroke="#2C53F1" stroke-width="1.5" />
            <polygon points="75,55 92,80 58,80" fill="#EEEFF1" stroke="#31363F" stroke-width="1" />
            <path d="M 10 40 L 45 40 Q 55 40 55 50 Z" fill="#2C53F1" />
          </g>
        </svg>`,
        transform: { left: 200, top: 130, width: 120, height: 120, angle: 0 },
      },
    };
    unit.editState.elementOrderByPage[pid] = ['txt-rot', 'img-cover', 'svg-vec'];

    const pdfBytes = await exportPdfBytes(unit);
    const parsedDoc = await PDFDocument.load(pdfBytes);
    const streamText = decodePageContentStreamText(parsedDoc, 0);

    expect(streamText).toContain('cm');
    expect(streamText).toMatch(/W\s+n/);
    expect(streamText).toMatch(/\bc\b/);
    expect(streamText).toMatch(/\bl\b/);
  });

  it('3. diagnoses paper presets, 7-block CJK scripts, template schema issues, strict input contracts, and SSRF-safe font health', () => {
    expect(PAGE_SIZE_PRESETS_MM.A4).toEqual({ width: 210, height: 297 });
    expect(detectPaperSizePreset(210, 297)).toMatchObject({ preset: 'A4', orientation: 'portrait' });
    expect(detectPaperSizePreset(297, 210)).toMatchObject({ preset: 'A4', orientation: 'landscape' });
    expect(resolvePageSizeMm('LETTER', 'landscape')).toMatchObject({ width: 279.4, height: 215.9 });

    const cjkSample = '汉字かなカナ한글、【全角Ａ】';
    const cjkSummary = detectCJKCharacters(cjkSample);
    expect(cjkSummary.hasCJK).toBe(true);
    expect(cjkSummary.scripts).toEqual(
      expect.arrayContaining(['han', 'hiragana', 'katakana', 'hangul', 'cjkPunctuation', 'fullwidth'])
    );

    const badTemplate = {
      basePdf: { width: 210, height: 297, padding: [10, 10, 10, 10] as [number, number, number, number] },
      schemas: [
        [
          { name: 'dupField', type: 'txet', position: { x: 10, y: 10 }, width: 50, height: 10, content: '发票抬头' },
          { name: 'dupField', type: 'text', position: { x: 200, y: 10 }, width: 40, height: -5, content: 'Item' },
          {
            name: 'summaryLine',
            type: 'multiVariableText',
            position: { x: 10, y: 30 },
            width: 120,
            height: 15,
            text: 'Order {orderNo} Total {amount}',
            variables: ['orderNo', 'amount'],
          },
          { name: 'lineItems', type: 'table', position: { x: 10, y: 50 }, width: 150, height: 40 },
          { name: 'payA', type: 'radioGroup', group: 'pay', position: { x: 10, y: 100 }, width: 20, height: 10 },
          { name: 'payB', type: 'radioGroup', group: 'pay', position: { x: 40, y: 100 }, width: 20, height: 10 },
          { name: 'shipDate', type: 'date', format: 'YYYY-MM-DD', position: { x: 10, y: 120 }, width: 40, height: 10 },
          { name: 'eanCode', type: 'ean13', position: { x: 10, y: 140 }, width: 50, height: 15 },
          { name: 'assetCode', type: 'code39', position: { x: 70, y: 140 }, width: 50, height: 15 },
        ],
      ],
    };

    expect(detectCJKInPdfTemplate(badTemplate as any).hasCJK).toBe(true);
    expect(detectCJKInPdfInputs([{ dupField: '深圳市科技' }]).hasCJK).toBe(true);

    const schemaRes = validatePdfTemplateSchema(badTemplate as any);
    expect(schemaRes.valid).toBe(false);
    expect(schemaRes.issues.some((i) => i.code === 'UNKNOWN_ELEMENT_TYPE' && i.suggestion === 'text')).toBe(true);
    expect(schemaRes.issues.some((i) => i.code === 'DUPLICATE_FIELD_NAME')).toBe(true);
    expect(schemaRes.issues.some((i) => i.code === 'INVALID_DIMENSIONS')).toBe(true);
    expect(schemaRes.issues.some((i) => i.code === 'OUT_OF_BOUNDS')).toBe(true);

    const validContractTemplate = {
      ...badTemplate,
      schemas: [badTemplate.schemas[0].slice(2)],
    };
    const hints = collectPdfInputContractHints(validContractTemplate as any);
    expect(hints.find((h) => h.fieldName === 'summaryLine')?.variables).toEqual(['orderNo', 'amount']);

    const badInputsRes = validatePdfInputContract(validContractTemplate as any, [
      {
        summaryLine: JSON.stringify({ orderNo: 'SO-1' }), // missing `amount`
        lineItems: 'not-a-json-2d-array',
        payA: 'true',
        payB: 'true', // mutual exclusion violation in group 'pay'
        shipDate: '2026-02-30', // non-existent Gregorian calendar date!
        eanCode: '4901234567890', // wrong EAN-13 check digit (expected 4)
        assetCode: 'lowercase_invalid', // invalid CODE39 lowercase/underscore
      },
    ]);
    expect(badInputsRes.valid).toBe(false);
    const codes = badInputsRes.violations.map((v) => v.code);
    expect(codes).toEqual(
      expect.arrayContaining([
        'MISSING_MULTI_VARIABLE_KEY',
        'INVALID_TABLE_INPUT',
        'RADIO_GROUP_MUTUAL_EXCLUSION',
        'INVALID_CALENDAR_DATE',
        'INVALID_BARCODE_CHECK_DIGIT',
        'INVALID_BARCODE_PAYLOAD',
      ])
    );

    const goodInputsRes = validatePdfInputContract(validContractTemplate as any, [
      {
        summaryLine: JSON.stringify({ orderNo: 'SO-1', amount: '99.00' }),
        lineItems: JSON.stringify([['SKU-1', '2']]),
        payA: 'true',
        payB: 'false',
        shipDate: '2024-02-29',
        eanCode: '4901234567894',
        assetCode: 'ASSET-2026',
      },
    ]);
    expect(goodInputsRes.valid).toBe(true);

    // SSRF-safe URL guard & font doctor
    expect(isFontUrlSafeToFetch('http://127.0.0.1:8080/font.ttf')).toBe(false);
    expect(isFontUrlSafeToFetch('http://169.254.169.254/latest/meta-data')).toBe(false);
    expect(isFontUrlSafeToFetch('https://10.1.2.3/internal.ttf')).toBe(false);
    expect(isFontUrlSafeToFetch('https://192.168.1.1/font.ttf')).toBe(false);
    expect(isFontUrlSafeToFetch('http://[::1]/font.ttf')).toBe(false);
    expect(isFontUrlSafeToFetch('file:///etc/passwd')).toBe(false);
    expect(isFontUrlSafeToFetch('http://2130706433/font.ttf')).toBe(false);
    expect(isFontUrlSafeToFetch('https://cdn.example.com/fonts/Inter.ttf')).toBe(true);

    const minimalTtf = buildMinimalTestTrueTypeFont();
    const otfHeader = new Uint8Array([0x4f, 0x54, 0x54, 0x4f, 0, 0, 0, 0, 0, 0, 0, 0]);
    const ttcHeader = new Uint8Array([0x74, 0x74, 0x63, 0x66, 0, 1, 0, 0, 0, 0, 0, 1]);
    const fontDocTemplate = {
      basePdf: { width: 210, height: 297, padding: [10, 10, 10, 10] as [number, number, number, number] },
      schemas: [
        [
          { name: 'f1', type: 'text', fontName: 'MissingCorpFont', content: 'Hello', position: { x: 10, y: 10 }, width: 60, height: 10 },
          { name: 'f2', type: 'text', fontName: 'GoogleCssFont', content: 'Test', position: { x: 10, y: 25 }, width: 60, height: 10 },
          { name: 'f3', type: 'text', fontName: 'MiniTtf', content: 'AB中文龘', position: { x: 10, y: 40 }, width: 60, height: 10 },
          { name: 'f4', type: 'text', fontName: 'OtfFont', content: 'AB', position: { x: 10, y: 55 }, width: 60, height: 10 },
          { name: 'f5', type: 'text', fontName: 'TtcFont', content: 'AB', position: { x: 10, y: 70 }, width: 60, height: 10 },
        ],
      ],
    };

    const fontReport = diagnosePdfFonts(fontDocTemplate as any, {
      fonts: {
        GoogleCssFont: { data: 'https://fonts.googleapis.com/css2?family=Noto+Sans+SC' },
        MiniTtf: { data: minimalTtf, fallback: true },
        OtfFont: { data: otfHeader },
        TtcFont: { data: ttcHeader },
      },
    });
    const fontIssueCodes = fontReport.issues.map((i) => i.code);
    expect(fontIssueCodes).toEqual(
      expect.arrayContaining([
        'MISSING_FONT',
        'GOOGLE_FONTS_CSS_URL',
        'MISSING_GLYPH_COVERAGE',
        'OTF_CFF_FONT_DETECTED',
        'TTC_COLLECTION_FONT_DETECTED',
      ])
    );
  });

  it('4. compiles zero-React JSX layout DSL (Stack, Row, Box, Static/Header/Footer, CJK wrapping, and PageBreak ancestor splitting) into IPdfUnitData & PDF bytes', async () => {
    const pngUri = makeSolidRgbPngDataUri(4, 4);
    const docTree = jsx(Document, {
      title: 'JSX Invoice Layout',
      children: jsxs(Page, {
        size: 'A4',
        padding: 15,
        children: [
          jsx(Header, {
            children: jsx(Text, {
              style: { fontSize: 9, color: '#4E5565' },
              children: 'HEADER · Page {currentPage}/{totalPages}',
            }),
          }),
          jsx(Footer, {
            children: jsx(Text, {
              style: { fontSize: 9, textAlign: 'center', color: '#7D8698' },
              children: 'FOOTER · Confidential',
            }),
          }),
          jsx(Static, {
            children: jsx(Absolute, {
              x: 170,
              y: 8,
              width: 25,
              height: 8,
              children: jsx(Text, { style: { fontSize: 8 }, children: 'STAMP' }),
            }),
          }),
          jsxs(Stack, {
            gap: 6,
            children: [
              jsxs(Row, {
                gap: 6,
                children: [
                  jsx(Box, {
                    flex: 2,
                    padding: 4,
                    backgroundColor: '#F9FAFB',
                    borderColor: '#E3E5EA',
                    borderWidth: 1,
                    children: jsx(Text, {
                      style: { fontSize: 12, fontWeight: 'bold' },
                      children: '中文标题自动折行与弹性宽度测算 Verification',
                    }),
                  }),
                  jsx(Box, {
                    flex: 1,
                    padding: 4,
                    children: jsx(MultiVariableText, {
                      name: 'orderSummary',
                      variables: ['orderNo'],
                      children: 'No: {orderNo}',
                    }),
                  }),
                ],
              }),
              jsxs(Fragment, {
                children: [
                  jsx(Line, { height: 2, strokeColor: '#E3E5EA' }),
                  jsx(Spacer, { size: 4 }),
                  jsxs(Row, {
                    gap: 8,
                    children: [
                      jsx(Image, { src: pngUri, width: 24, height: 24 }),
                      jsx(Svg, {
                        width: 24,
                        height: 24,
                        content: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="#2C53F1"/></svg>',
                      }),
                      jsx(Rectangle, { width: 24, height: 16, fillColor: '#F3F5FF', strokeColor: '#2C53F1' }),
                      jsx(Ellipse, { width: 24, height: 16, fillColor: '#EEEFF1', strokeColor: '#31363F' }),
                      jsx(Barcode, { value: 'SN20261201', format: 'CODE128', width: 45, height: 16 }),
                      jsx(QrCode, { value: 'https://univer.ai', size: 22 }),
                    ],
                  }),
                  jsx(List, { items: ['Clause One', 'Clause Two'], ordered: true }),
                  jsx(Table, {
                    headers: ['Item', 'Amount'],
                    rows: [
                      ['Cloud License', '1200.00'],
                      ['Support', '300.00'],
                    ],
                  }),
                ],
              }),
              // Nested Box containing a PageBreak must split ancestor container across Page 1 & Page 2!
              jsxs(Box, {
                padding: 5,
                backgroundColor: '#F9FAFB',
                borderColor: '#2C53F1',
                borderWidth: 1,
                children: [
                  jsx(Text, { children: 'BEFORE_PAGE_BREAK_SECTION' }),
                  jsx(PageBreak, {}),
                  jsx(Text, { children: 'AFTER_PAGE_BREAK_SECTION' }),
                ],
              }),
            ],
          }),
        ],
      }),
    });

    const unit = renderJsxToPdfUnit(docTree);
    expect(unit.document.pageOrder.length).toBe(2);

    const [p1Id, p2Id] = unit.document.pageOrder;
    const p1Texts = Object.values(unit.editState.elementsByPage[p1Id])
      .filter((e) => e.type === PdfElementType.TEXT)
      .map((e: any) => e.content);
    const p2Texts = Object.values(unit.editState.elementsByPage[p2Id])
      .filter((e) => e.type === PdfElementType.TEXT)
      .map((e: any) => e.content);

    expect(p1Texts.some((t) => t.includes('BEFORE_PAGE_BREAK_SECTION'))).toBe(true);
    expect(p1Texts.some((t) => t.includes('AFTER_PAGE_BREAK_SECTION'))).toBe(false);
    expect(p2Texts.some((t) => t.includes('AFTER_PAGE_BREAK_SECTION'))).toBe(true);
    expect(p1Texts.some((t) => t.includes('HEADER'))).toBe(true);
    expect(p2Texts.some((t) => t.includes('HEADER'))).toBe(true);

    const pdfmeTmpl = renderJsxToPdfmeTemplate(docTree);
    expect(pdfmeTmpl.schemas.length).toBe(2);

    const compiledBytes = await exportJsxToPdfBytes(docTree, { orderNo: 'JSX-9001' });
    const loaded = await PDFDocument.load(compiledBytes);
    expect(loaded.getPageCount()).toBe(2);
  });

  it('5. overlays diagnostic coordinate grids, converts images & Markdown to PDF, and manipulates PDF pages at byte level', async () => {
    // parsePdfPageRange returns 1-based page numbers
    expect(parsePdfPageRange('1, 3-4, 2', 5)).toEqual([1, 3, 4, 2]);

    const imgA = makeSolidRgbPngDataUri(20, 10, 44, 83, 241);
    const imgB = makeSolidRgbPngDataUri(10, 20, 49, 54, 63);
    const imgPdfBytes = await convertImagesToPdfBytes([imgA, imgB], { pageSize: 'A4', marginMm: 10 });
    const sizes = await inspectPdfBytePageSizes(imgPdfBytes);
    expect(sizes).toHaveLength(2);
    expect(sizes[0].preset).toBe('A4');

    const pageImages = await renderPdfBytesToImages(imgPdfBytes, { pageRange: '1-2', scale: 1 });
    expect(pageImages).toHaveLength(2);
    expect(pageImages[0].dataUri.startsWith('data:image/png;base64,')).toBe(true);

    const md = `# Engineering Specification\n\nParagraph with **bold**, *italic*, \`code\`, and [Univer](https://univer.ai).\n\n> Clean-room note\n\n- [x] Task A\n- [ ] Task B\n\n| Module | Status |\n| --- | --- |\n| PDFs | Ready |\n\n---\n\n\`\`\`ts\nconst ok = true;\n\`\`\``;
    const mdUnit = convertMarkdownToPdfUnit(md, { name: 'Spec Doc' });
    expect(mdUnit.document.pageOrder.length).toBeGreaterThanOrEqual(1);
    const mdPdfBytes = await convertMarkdownToPdfBytes(md, { name: 'Spec Doc' });
    const mdDoc = await PDFDocument.load(mdPdfBytes);
    expect(mdDoc.getPageCount()).toBeGreaterThanOrEqual(1);

    const griddedBytes = await overlayDiagnosticGridOnPdfBytes(mdPdfBytes, mdUnit, {
      minorStepMm: 5,
      majorStepMm: 10,
      showElementBounds: true,
    });
    const griddedDoc = await PDFDocument.load(griddedBytes);
    expect(griddedDoc.getPageCount()).toBe(mdDoc.getPageCount());
    const gridStream = decodePageContentStreamText(griddedDoc, 0);
    expect(gridStream).toContain('RG');

    // Byte-level manipulators: 3-page base PDF + 1-page insert PDF
    const baseDoc = await PDFDocument.create();
    baseDoc.addPage([300, 400]);
    baseDoc.addPage([400, 500]);
    baseDoc.addPage([500, 600]);
    const base3Bytes = await baseDoc.save();

    const extraDoc = await PDFDocument.create();
    extraDoc.addPage([250, 350]);
    const extra1Bytes = await extraDoc.save();

    const afterRemove = await removePdfPagesBytes(base3Bytes, [2]); // remove 1-based page 2
    const remSizes = await inspectPdfBytePageSizes(afterRemove);
    expect(remSizes.map((s) => s.widthPt)).toEqual([300, 500]);

    const afterInsert = await insertPdfPagesBytes(afterRemove, extra1Bytes, 1); // insert at 0-based index 1
    const insSizes = await inspectPdfBytePageSizes(afterInsert);
    expect(insSizes.map((s) => s.widthPt)).toEqual([300, 250, 500]);

    const afterMove = await movePdfPageBytes(afterInsert, 3, 1); // move 1-based page 3 -> 1
    const movSizes = await inspectPdfBytePageSizes(afterMove);
    expect(movSizes.map((s) => s.widthPt)).toEqual([500, 300, 250]);

    const afterRotate = await rotatePdfPagesBytes(afterMove, 90, [1, 3]);
    const rotSizes = await inspectPdfBytePageSizes(afterRotate);
    expect(rotSizes.map((s) => s.rotation)).toEqual([90, 0, 90]);

    const organized = await organizePdfBytes(base3Bytes, {
      actions: [
        { type: 'rotate', pages: [1], angle: 180 },
        { type: 'duplicate', pageNumber: 2 },
        { type: 'remove', pages: [4] },
        { type: 'move', fromPage: 1, toPage: 3 },
      ],
    });
    const orgSizes = await inspectPdfBytePageSizes(organized);
    expect(orgSizes.map((s) => s.widthPt)).toEqual([400, 400, 300]);
    expect(orgSizes[2].rotation).toBe(180);
  });

  it('6. handles BlankPdf padding/staticSchema, inline-markdown links, #RRGGBBAA/CMYK colors, LIST cross-page splitting, and TABLE avoidOrphanHeader', async () => {
    const hex8 = parsePdfColorWithAlpha('#2C53F180');
    expect(hex8?.a).toBeCloseTo(128 / 255, 2);
    const hex4 = parsePdfColorWithAlpha('#F008');
    expect(hex4?.r).toBeCloseTo(1, 3);
    expect(hex4?.a).toBeCloseTo(0x88 / 255, 2);
    const cmykCol = parsePdfColorWithAlpha('cmyk(0, 100, 100, 0)');
    expect(cmykCol?.sourceSpace).toBe('cmyk');
    expect([cmykCol?.c, cmykCol?.m, cmykCol?.y, cmykCol?.k]).toEqual([0, 1, 1, 0]);

    const mdSpans = parseInlineMarkdownToSpans(
      'Visit **Univer** and *read* ~~old~~ `api` at [Docs](https://univer.ai)'
    );
    expect(mdSpans.some((s) => s.bold && s.text === 'Univer')).toBe(true);
    expect(mdSpans.some((s) => s.italic && s.text === 'read')).toBe(true);
    expect(mdSpans.some((s) => s.strikethrough && s.text === 'old')).toBe(true);
    expect(mdSpans.some((s) => s.code && s.text === 'api')).toBe(true);
    expect(mdSpans.some((s) => s.linkUrl === 'https://univer.ai' && s.text === 'Docs')).toBe(true);

    const templateWithStatic = {
      basePdf: {
        width: 210,
        height: 120,
        padding: [12, 14, 16, 10] as [number, number, number, number],
        staticSchema: [
          {
            name: 'runningFooter',
            type: 'text',
            content: 'Static Page {currentPage} of {totalPages} · {{date}}',
            position: { x: 10, y: 108 },
            width: 180,
            height: 8,
            fontSize: 8,
          },
        ],
      },
      schemas: [
        [
          {
            name: 'mdText',
            type: 'text',
            textFormat: 'inline-markdown',
            content: 'Click **bold** [Portal](https://univer.ai) now',
            color: '#2C53F1CC',
            position: { x: 10, y: 14 },
            width: 160,
            height: 14,
          },
          {
            name: 'cmykRect',
            type: 'rectangle',
            color: '#2C53F180',
            borderColor: '#1B1C1FCC',
            colorType: 'cmyk',
            borderWidth: 1,
            position: { x: 10, y: 30 },
            width: 50,
            height: 12,
          },
        ],
      ],
    };

    const unit = fromPdfmeTemplate(templateWithStatic as any);
    expect(unit.document.margins?.[0]).toBeCloseTo(mmToPt(12), 2);
    expect(unit.document.margins?.[1]).toBeCloseTo(mmToPt(14), 2);
    expect(unit.document.margins?.[2]).toBeCloseTo(mmToPt(16), 2);
    expect(unit.document.margins?.[3]).toBeCloseTo(mmToPt(10), 2);

    const roundTripped = toPdfmeTemplate(unit);
    const rtBase = roundTripped.basePdf as { padding: number[]; staticSchema?: unknown[] };
    expect(rtBase.padding[0]).toBeCloseTo(12, 1);
    expect(rtBase.staticSchema).toHaveLength(1);

    const p1Id = unit.document.pageOrder[0];
    const pageHeightPt = unit.document.pageSize.height;
    unit.editState.elementsByPage[p1Id]['orphan-tbl'] = {
      id: 'orphan-tbl',
      type: PdfElementType.TABLE,
      avoidOrphanHeader: true,
      headerHeight: 24,
      rowHeight: 22,
      columns: [
        { id: 'c1', header: 'Code', field: 'code', widthRatio: 1 },
        { id: 'c2', header: 'Qty', field: 'qty', widthRatio: 1 },
      ],
      rows: [
        ['A-01', '10'],
        ['A-02', '20'],
      ],
      transform: { left: 28, top: pageHeightPt - 68, width: 300, height: 68, angle: 0 },
    };
    unit.editState.elementOrderByPage[p1Id].push('orphan-tbl');

    const p2Id = 'page-list-test';
    unit.document.pages[p2Id] = { id: p2Id, title: 'List Split Page', backgroundColor: '#ffffff' };
    unit.document.pageOrder.push(p2Id);
    unit.editState.elementsByPage[p2Id] = {
      'long-list': {
        id: 'long-list',
        type: PdfElementType.LIST,
        listType: 'ordered',
        overflow: 'expand',
        items: Array.from({ length: 28 }, (_, idx) => `Dynamic Clause Item #${idx + 1}`),
        style: { fontSize: 11, lineHeight: 1.4 },
        transform: { left: 28, top: 36, width: 420, height: 120, angle: 0 },
      },
    };
    unit.editState.elementOrderByPage[p2Id] = ['long-list'];

    const outBytes = await exportPdfBytes(unit, undefined, { colorType: 'cmyk' });
    const outDoc = await PDFDocument.load(outBytes);
    expect(outDoc.getPageCount()).toBeGreaterThanOrEqual(4);

    const firstPageStream = decodePageContentStreamText(outDoc, 0);
    const lastPageStream = decodePageContentStreamText(outDoc, outDoc.getPageCount() - 1);
    const expectedFirstHex = Buffer.from(`Static Page 1 of ${outDoc.getPageCount()}`).toString('hex').toUpperCase();
    const expectedLastHex = Buffer.from(
      `Static Page ${outDoc.getPageCount()} of ${outDoc.getPageCount()}`
    )
      .toString('hex')
      .toUpperCase();
    expect(firstPageStream).toContain(expectedFirstHex);
    expect(lastPageStream).toContain(expectedLastHex);
    // CMYK stroke/fill operators (`k` / `K`) emitted when colorType === 'cmyk'
    expect(firstPageStream).toMatch(/\bk\b/);
    expect(outDoc.getPage(0).node.get(PDFName.of('Annots'))).toBeDefined();
  });

  it('7. exposes complete Object-Oriented Facade Hierarchy (FEnum, FUniver async helpers, FPdfPage, FPdfTextBox, FPdfList, FPdfTable, FPdfImageBuilder, FPdfDivider, FPdfAnnotation, and stale-safe FPdfTextSpan)', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    expect(univerAPI.Enum.PdfAnnotationType.HIGHLIGHT).toBe(PdfAnnotationType.HIGHLIGHT);
    expect(univerAPI.Enum.PdfListKind.CHECK).toBe(PdfListKind.CHECK);
    expect(univerAPI.Enum.PdfListPresetId.UPPER_ROMAN).toBe(PdfListPresetId.UPPER_ROMAN);
    expect(univerAPI.Enum.PdfTextAnchor.CENTER).toBe(PdfTextAnchor.CENTER);
    expect(univerAPI.Enum.PdfTableCellVerticalAlign.BOTTOM).toBe(PdfTableCellVerticalAlign.BOTTOM);

    const presets = univerAPI.getPdfTableThemePresets();
    expect(presets.length).toBeGreaterThanOrEqual(3);

    const pdf = univerAPI.createPdf({ name: 'OO Facade Spec' });
    expect(pdf.getModel()).toBeInstanceOf(PdfUnitModel);
    expect(pdf.getDocument().pageOrder).toHaveLength(1);

    const page1 = pdf.getPageByIndex(0)!;
    expect(page1.getId()).toBe(pdf.getPages()[0].getId());
    expect(pdf.getPageById(page1.getId())?.getPageNumber()).toBe(1);

    const tb = page1
      .insertTextBox('Hello alpha and alpha again\nSecond paragraph', { left: 40, top: 40, width: 260, height: 50 })
      .setBold(true)
      .setAnchor(PdfTextAnchor.CENTER)
      .setTextFormat('inline-markdown');
    expect(tb.getParagraphs()).toHaveLength(2);
    tb.insertParagraph('Inserted middle paragraph', 1);
    expect(tb.getParagraphs()[1].getText()).toBe('Inserted middle paragraph');

    const matches = page1.findText('alpha');
    expect(matches).toHaveLength(2);
    const mutatedTb = matches[0].replaceText('BETA');
    expect(mutatedTb).toBeInstanceOf(FPdfTextBox);
    expect(mutatedTb.getText()).toContain('Hello BETA and alpha again');
    expect(matches[0].isStale()).toBe(true);
    expect(matches[1].isStale()).toBe(true);
    expect(() => matches[0].replaceText('GAMMA')).toThrow(/stale/i);
    expect(() => matches[1].replaceText('GAMMA')).toThrow(/stale/i);

    const commandService = univer.__getInjector().get(ICommandService);
    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: pdf.getId(),
      nativeTextSpansByPage: {
        [page1.getId()]: [
          {
            id: 'native-span-1',
            pageIndex: 0,
            text: 'Invoice Legacy Clauses',
            left: 40,
            top: 110,
            width: 160,
            height: 16,
            fontSize: 11,
          },
        ],
      },
    });
    const nativeMatches = page1.findText('Legacy');
    expect(nativeMatches).toHaveLength(1);
    const promotedTb = nativeMatches[0].replaceText('Modern');
    expect(promotedTb).toBeInstanceOf(FPdfTextBox);
    expect(promotedTb.getText()).toBe('Invoice Modern Clauses');

    const list = page1.insertList(['First', 'Second'], { kind: PdfListKind.ORDERED }).setPreset(PdfListPresetId.UPPER_ALPHA);
    list.addItem('Third');
    expect(list.getItems()).toEqual(['First', 'Second', 'Third']);

    const table = page1.insertTable(
      [
        ['SKU-1', 120],
        ['SKU-2', 280],
      ],
      ['Product', 'Amount'],
      { left: 40, top: 150, width: 320, height: 80 }
    );
    table.applyThemePreset(presets[0].id);
    const cell01 = table.getCell(0, 1).setVerticalAlign(PdfTableCellVerticalAlign.BOTTOM).setValue(150);
    expect(cell01.getValue()).toBe(150);
    expect(cell01.getVerticalAlign()).toBe(PdfTableCellVerticalAlign.BOTTOM);

    const pngUri = makeSolidRgbPngDataUri(4, 4);
    const imgInfo = page1
      .newImage()
      .setSource(pngUri)
      .setPosition(380, 40)
      .setSize(80, 60)
      .setFit('contain')
      .setObjectPosition('top right')
      .setAltText('Company Emblem')
      .build();
    expect(imgInfo.getFit()).toBe('contain');
    expect(imgInfo.getObjectPosition()).toBe('top right');
    const img = page1.insertImage(imgInfo);
    expect(img.getFit()).toBe('contain');
    expect(img.getObjectPosition()).toBe('top right');

    const divider = page1.insertDivider({ top: 250, strokeColor: '#2C53F1', strokeWidth: 1.5 });
    expect(divider.getStrokeWidth()).toBe(1.5);

    const annot = page1.insertAnnotation(PdfAnnotationType.STICKY_NOTE, { left: 380, top: 120 }, {
      author: 'Auditor',
      comment: 'Verified section',
    });
    annot.addReply('Lead', 'Approved');
    expect(annot.getReplies()).toHaveLength(1);

    const page2 = pdf.insertPage(1);
    page2.insertTextBox('Page Two Body');
    expect(pdf.getPages()).toHaveLength(2);

    const validation = pdf.validateTemplate();
    expect(validation.valid).toBe(true);
    const health = await pdf.diagnoseHealth();
    expect(health.schema.pageCount).toBe(2);
    expect(health.schema.fieldCount).toBeGreaterThanOrEqual(7);

    const exportedA = await univerAPI.exportPdfAsync(pdf);
    const exportedB = await univerAPI.exportPdfByUnitIdAsync(pdf.getId());
    const exportedC = await univerAPI.exportPdfBySnapshotAsync(pdf.save());
    expect(exportedA.byteLength).toBeGreaterThan(500);
    expect(exportedB.byteLength).toBeGreaterThan(500);
    expect(exportedC.byteLength).toBeGreaterThan(500);

    const importedSnap = await univerAPI.importPdfToSnapshotAsync(exportedA, {
      fileName: 'reimported.pdf',
      extractNativeText: false,
    });
    expect(importedSnap.document.pageOrder).toHaveLength(2);

    const importedUnitId = await univerAPI.importPdfToUnitIdAsync(exportedA, {
      fileName: 'mounted.pdf',
      extractNativeText: false,
    });
    expect(univerAPI.getPdf(importedUnitId)?.getPages()).toHaveLength(2);

    const appendedPages = await univerAPI.appendPdfAsync(pdf, exportedA);
    expect(appendedPages).toHaveLength(2);
    expect(pdf.getPages()).toHaveLength(4);

    univer.dispose();
  });
});
