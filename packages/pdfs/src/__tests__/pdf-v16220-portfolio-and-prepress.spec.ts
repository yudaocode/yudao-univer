import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFString,
  StandardFonts,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  AddPdfElementCommand,
  applyPdfPrintBoxesAndPdfX,
  createDefaultPdfUnitData,
  createPdfPortfolioBytes,
  exportPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  extractPdfPortfolioEntries,
  inspectPdfPreflight,
  inspectPdfPrintBoxesAndPdfX,
  inspectRasterImageDimensions,
  mmToPt,
  PDF_PAGE_PRESETS,
  PdfElementType,
  type PdfUnitModel,
  UniverPdfsPlugin,
} from '../index';

const TINY_1X1_PNG_DATA_URI =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

function crc32ForPng(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

/**
 * Builds a valid PNG Data URI with arbitrary IHDR pixel dimensions `(widthPx, heightPx)` for DPI testing.
 */
function buildMockDimensionPngDataUri(widthPx: number, heightPx: number): string {
  const sig = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdrChunk = new Uint8Array(25);
  const dv = new DataView(ihdrChunk.buffer);
  dv.setUint32(0, 13, false);
  ihdrChunk.set([0x49, 0x48, 0x44, 0x52], 4); // IHDR
  dv.setUint32(8, widthPx, false);
  dv.setUint32(12, heightPx, false);
  ihdrChunk[16] = 8;
  ihdrChunk[17] = 2;
  dv.setUint32(21, crc32ForPng(ihdrChunk.subarray(4, 21)), false);

  const iendChunk = new Uint8Array([0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82]);
  const out = new Uint8Array(sig.length + ihdrChunk.length + iendChunk.length);
  out.set(sig, 0);
  out.set(ihdrChunk, sig.length);
  out.set(iendChunk, sig.length + ihdrChunk.length);

  let binary = '';
  for (let i = 0; i < out.length; i++) {
    binary += String.fromCharCode(out[i]);
  }
  return `data:image/png;base64,${btoa(binary)}`;
}

function decodePageContentsText(doc: PDFDocument, pageIndex: number): string {
  const page = doc.getPage(pageIndex);
  const contentsEntry = page.node.get(PDFName.of('Contents'));
  const streams: PDFRawStream[] = [];

  const collect = (obj: unknown) => {
    const resolved = obj instanceof PDFRef ? doc.context.lookup(obj) : obj;
    if (resolved instanceof PDFRawStream) {
      streams.push(resolved);
    } else if (resolved instanceof PDFArray) {
      for (let i = 0; i < resolved.size(); i++) {
        collect(resolved.get(i));
      }
    }
  };
  collect(contentsEntry);

  const dec = new TextDecoder('latin1');
  return streams
    .map((st) => {
      const bytes = st.dict.get(PDFName.of('Filter'))
        ? decodePDFRawStream(st).decode()
        : st.contents;
      return dec.decode(bytes);
    })
    .join('\n');
}

describe('Wave 4C: PDF Portfolio (/Collection) Packaging & PDF/X-1a Print Prepress Preflight (v1.6.220)', () => {
  it('packages multi-file binaries into an ISO 32000 /Collection PDF Portfolio and extracts them losslessly', async () => {
    // 1. Nested PDF binary
    const nestedDoc = await PDFDocument.create();
    const helv = await nestedDoc.embedFont(StandardFonts.Helvetica);
    const nestedPage = nestedDoc.addPage([400, 300]);
    nestedPage.drawText('Signed Master Agreement Clause 1', { x: 32, y: 240, size: 12, font: helv });
    const nestedPdfRaw = await nestedDoc.save();
    const nestedPdfBytes = new Uint8Array(
      nestedPdfRaw.buffer,
      nestedPdfRaw.byteOffset,
      nestedPdfRaw.byteLength
    ).slice();

    // 2. UTF-8 + CJK CSV payload
    const csvText = 'SKU,品名,Qty,Amount\nMTR-01,高精度传感器,12,9600.50\n';
    const csvBytes = new TextEncoder().encode(csvText);

    // 3. Full 0x00..0xFF 256-byte binary payload
    const allByteValues = new Uint8Array(256);
    for (let i = 0; i < 256; i++) {
      allByteValues[i] = i;
    }

    const createdIso = '2026-12-06T08:30:00.000Z';
    const portfolioBytes = await createPdfPortfolioBytes(
      [
        {
          name: 'master-agreement.pdf',
          mimeType: 'application/pdf',
          description: 'Executed Master Service Agreement',
          data: nestedPdfBytes,
        },
        {
          name: '结算明细_2026Q4.csv',
          mimeType: 'text/csv',
          description: 'Q4 CJK Settlement Ledger',
          data: csvBytes,
        },
        {
          name: 'calibration-lut.bin',
          mimeType: 'application/octet-stream',
          description: 'Raw 0..255 binary calibration table',
          data: allByteValues,
        },
      ],
      {
        title: '2026 Enterprise Closing Deal Portfolio',
        author: 'Legal Operations',
        createdAt: createdIso,
        view: 'details',
      }
    );

    // Inspect PDF catalog structure directly with PDFDocument.load
    const loadedPortfolio = await PDFDocument.load(portfolioBytes);
    expect(loadedPortfolio.getPageCount()).toBeGreaterThanOrEqual(1);
    expect(loadedPortfolio.getTitle()).toBe('2026 Enterprise Closing Deal Portfolio');

    const collectionDict = loadedPortfolio.context.lookup(
      loadedPortfolio.catalog.get(PDFName.of('Collection')),
      PDFDict
    );
    expect((collectionDict.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('Collection');
    expect((collectionDict.get(PDFName.of('View')) as PDFName).decodeText()).toBe('D');

    const schemaDict = loadedPortfolio.context.lookup(
      collectionDict.get(PDFName.of('Schema')),
      PDFDict
    );
    expect((schemaDict.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('CollectionSchema');
    expect(schemaDict.get(PDFName.of('FileName'))).toBeTruthy();
    expect(schemaDict.get(PDFName.of('Description'))).toBeTruthy();
    expect(schemaDict.get(PDFName.of('Size'))).toBeTruthy();

    const coverSpans = await extractNativeTextSpansFromPdfBytes(portfolioBytes, ['cover-1']);
    const coverText = (coverSpans['cover-1'] ?? []).map((s) => s.text).join(' ');
    expect(coverText).toContain('2026 Enterprise Closing Deal Portfolio');
    expect(coverText).toContain('master-agreement.pdf');
    expect(coverText).toContain('calibration-lut.bin');
    expect(coverText).toContain(createdIso);

    // Round-trip extract via extractPdfPortfolioEntries
    const extracted = await extractPdfPortfolioEntries(portfolioBytes);
    expect(extracted).toHaveLength(3);
    expect(extracted.every((e) => e.isPortfolio === true)).toBe(true);

    expect(extracted[0].name).toBe('master-agreement.pdf');
    expect(extracted[0].description).toBe('Executed Master Service Agreement');
    expect(extracted[0].mimeType).toBe('application/pdf');
    expect(extracted[0].size).toBe(nestedPdfBytes.byteLength);
    expect(extracted[0].data).toEqual(nestedPdfBytes);

    expect(extracted[1].name).toBe('结算明细_2026Q4.csv');
    expect(extracted[1].description).toBe('Q4 CJK Settlement Ledger');
    expect(extracted[1].mimeType).toBe('text/csv');
    expect(extracted[1].size).toBe(csvBytes.byteLength);
    expect(extracted[1].data).toEqual(csvBytes);
    expect(new TextDecoder().decode(extracted[1].data)).toBe(csvText);

    expect(extracted[2].name).toBe('calibration-lut.bin');
    expect(extracted[2].description).toBe('Raw 0..255 binary calibration table');
    expect(extracted[2].mimeType).toBe('application/octet-stream');
    expect(extracted[2].size).toBe(256);
    expect(extracted[2].data).toEqual(allByteValues);
  });

  it('detects low-DPI image, hairline stroke, RGB color warning, bleed safety margin, missing trim/bleed, and unembedded CJK fonts in inspectPdfPreflight', () => {
    const parsed1x1 = inspectRasterImageDimensions(TINY_1X1_PNG_DATA_URI);
    expect(parsed1x1).toEqual({ widthPx: 1, heightPx: 1, format: 'png' });

    const defectiveUnit = createDefaultPdfUnitData({
      id: 'preflight-defective',
      name: 'Brochure Draft',
    });
    const pageId = defectiveUnit.document.pageOrder[0];

    defectiveUnit.editState.elementsByPage[pageId] = {
      // 1. 1x1 px PNG stretched to 144x144 pt (2x2 inches -> 0.5 DPI < 300 DPI)
      'img-low': {
        id: 'img-low',
        type: PdfElementType.IMAGE,
        name: 'Hero Banner Image',
        src: TINY_1X1_PNG_DATA_URI,
        transform: { left: 40, top: 60, width: 144, height: 144 },
      },
      // 2. Ultra-thin hairline stroke (0.1pt < 0.25pt) + RGB stroke color
      'line-hair': {
        id: 'line-hair',
        type: PdfElementType.LINE,
        name: 'Decorative Rule',
        strokeColor: '#FF2200',
        strokeWidth: 0.1,
        transform: { left: 40, top: 230, width: 240, height: 4 },
      },
      // 3. Text sitting 2pt (~0.7mm) from top/left trim edge (< 3mm safety margin) + unembedded CJK
      'txt-edge-cjk': {
        id: 'txt-edge-cjk',
        type: PdfElementType.TEXT,
        name: 'Edge Caption',
        content: '印前出血安全边距告警文本',
        style: { fontSize: 11, color: 'rgb(20, 80, 220)' },
        transform: { left: 2, top: 2, width: 200, height: 20 },
      },
    };
    defectiveUnit.editState.elementOrderByPage[pageId] = ['img-low', 'line-hair', 'txt-edge-cjk'];

    const report = inspectPdfPreflight(defectiveUnit);
    expect(report.compliant).toBe(false);
    expect(report.valid).toBe(false);

    const codes = new Set(report.issues.map((i) => i.code));
    expect(codes.has('IMAGE_LOW_DPI')).toBe(true);
    expect(codes.has('HAIRLINE_STROKE')).toBe(true);
    expect(codes.has('RGB_COLOR_IN_CMYK_WORKFLOW')).toBe(true);
    expect(codes.has('BLEED_SAFETY_MARGIN')).toBe(true);
    expect(codes.has('MISSING_TRIM_OR_BLEED_BOX')).toBe(true);
    expect(codes.has('UNEMBEDDED_CJK_FONT')).toBe(true);

    const dpiIssue = report.issues.find((i) => i.code === 'IMAGE_LOW_DPI')!;
    expect(dpiIssue.actualDpi).toBe(0.5);
    expect(dpiIssue.minDpi).toBe(300);

    const hairlineIssue = report.issues.find((i) => i.code === 'HAIRLINE_STROKE')!;
    expect(hairlineIssue.strokeWidthPt).toBe(0.1);
    expect(hairlineIssue.minStrokeWidthPt).toBe(0.25);

    const rgbWarning = report.warnings.find((i) => i.code === 'RGB_COLOR_IN_CMYK_WORKFLOW')!;
    expect(rgbWarning).toBeTruthy();

    // Now verify a compliant print-ready CMYK + 300 DPI + 3mm bleed unit passes with 0 issues
    const printReadyUnit = createDefaultPdfUnitData({
      id: 'preflight-clean',
      name: 'CMYK Press Sheet',
      metadata: {
        colorType: 'cmyk',
        bleedMm: 3,
        cjkTextMode: 'cid-vector',
      },
    });
    const cleanPageId = printReadyUnit.document.pageOrder[0];
    const pageSz = printReadyUnit.document.pageSize;
    const bleedPt = mmToPt(3);
    const highResPngUri = buildMockDimensionPngDataUri(600, 600); // 600px in 144pt (2in) = 300 DPI

    printReadyUnit.editState.elementsByPage[cleanPageId] = {
      // Full-bleed background extending past -bleedPt on all 4 edges -> safe!
      'bg-bleed': {
        id: 'bg-bleed',
        type: PdfElementType.SHAPE,
        shapeType: 'rect',
        fillColor: '#F4F6FA',
        transform: {
          left: -bleedPt - 1,
          top: -bleedPt - 1,
          width: pageSz.width + (bleedPt + 1) * 2,
          height: pageSz.height + (bleedPt + 1) * 2,
        },
      },
      'img-300dpi': {
        id: 'img-300dpi',
        type: PdfElementType.IMAGE,
        name: 'High-Res Product Photo',
        src: highResPngUri,
        transform: { left: 36, top: 36, width: 144, height: 144 },
      },
      'rule-075': {
        id: 'rule-075',
        type: PdfElementType.LINE,
        strokeColor: '#1B1C1F',
        strokeWidth: 0.75,
        transform: { left: 36, top: 200, width: 300, height: 4 },
      },
      'cjk-safe': {
        id: 'cjk-safe',
        type: PdfElementType.TEXT,
        content: '印刷级四色分色校样通过',
        style: { fontSize: 14, fontWeight: 'bold' },
        transform: { left: 36, top: 220, width: 300, height: 28 },
      },
    };
    printReadyUnit.editState.elementOrderByPage[cleanPageId] = [
      'bg-bleed',
      'img-300dpi',
      'rule-075',
      'cjk-safe',
    ];

    const cleanReport = inspectPdfPreflight(printReadyUnit);
    expect(cleanReport.issues).toEqual([]);
    expect(cleanReport.compliant).toBe(true);
    expect(cleanReport.passed).toBe(true);
    expect(cleanReport.valid).toBe(true);
    expect(cleanReport.score).toBe(100);
  });

  it('applies /TrimBox, /BleedBox, /ArtBox, /Trapped /False, /GTS_PDFXVersion, /OutputIntents & CMYK printer trim marks and wires FPdf facade methods', async () => {
    const baseUnit = createDefaultPdfUnitData({
      id: 'pdfx-source',
      name: 'Press Brochure A4',
    });
    const p1 = baseUnit.document.pageOrder[0];
    const p2 = 'page-2';
    baseUnit.document.pageOrder.push(p2);
    baseUnit.document.pages[p2] = { id: p2, title: 'Back Cover', backgroundColor: '#FFFFFF' };
    baseUnit.editState.elementsByPage[p1] = {
      't-1': {
        id: 't-1',
        type: PdfElementType.TEXT,
        content: 'CMYK Offset Print Master',
        style: { fontSize: 16, fontWeight: 'bold', color: '#1B1C1F' },
        transform: { left: 48, top: 64, width: 360, height: 30 },
      },
    };
    baseUnit.editState.elementOrderByPage[p1] = ['t-1'];
    baseUnit.editState.elementsByPage[p2] = {};
    baseUnit.editState.elementOrderByPage[p2] = [];

    const rawPdfBytes = await exportPdfBytes(baseUnit, undefined, { colorType: 'cmyk' });
    const pdfXBytes = await applyPdfPrintBoxesAndPdfX(rawPdfBytes, {
      bleedMm: 3,
      drawTrimMarks: true,
      outputConditionIdentifier: 'CGATS TR 001',
    });

    // Verify directly via PDFDocument.load
    const pdfXDoc = await PDFDocument.load(pdfXBytes);
    expect(pdfXDoc.getPageCount()).toBe(2);

    const infoDict = pdfXDoc.context.lookup(pdfXDoc.context.trailerInfo.Info!, PDFDict);
    expect((infoDict.get(PDFName.of('GTS_PDFXVersion')) as PDFString).decodeText()).toBe(
      'PDF/X-1:2001'
    );
    expect((infoDict.get(PDFName.of('GTS_PDFXConformance')) as PDFString).decodeText()).toBe(
      'PDF/X-1a:2001'
    );
    expect((infoDict.get(PDFName.of('Trapped')) as PDFName).decodeText()).toBe('False');

    const outputIntents = pdfXDoc.context.lookup(
      pdfXDoc.catalog.get(PDFName.of('OutputIntents')),
      PDFArray
    );
    expect(outputIntents.size()).toBe(1);
    const oiDict = pdfXDoc.context.lookup(outputIntents.get(0), PDFDict);
    expect((oiDict.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('OutputIntent');
    expect((oiDict.get(PDFName.of('S')) as PDFName).decodeText()).toBe('GTS_PDFX');
    expect((oiDict.get(PDFName.of('OutputConditionIdentifier')) as PDFString).decodeText()).toBe(
      'CGATS TR 001'
    );
    expect((oiDict.get(PDFName.of('RegistryName')) as PDFString).decodeText()).toBe(
      'http://www.color.org'
    );

    const expectedBleedPt = mmToPt(3); // 8.5pt
    for (let idx = 0; idx < 2; idx++) {
      const pg = pdfXDoc.getPage(idx);
      expect(pg.node.get(PDFName.of('TrimBox'))).toBeTruthy();
      expect(pg.node.get(PDFName.of('BleedBox'))).toBeTruthy();
      expect(pg.node.get(PDFName.of('ArtBox'))).toBeTruthy();

      const trimBox = pg.getTrimBox();
      const bleedBox = pg.getBleedBox();
      const artBox = pg.getArtBox();
      const mediaBox = pg.getMediaBox();

      expect(trimBox.x).toBeCloseTo(0, 1);
      expect(trimBox.y).toBeCloseTo(0, 1);
      expect(trimBox.width).toBeCloseTo(PDF_PAGE_PRESETS.A4.width, 1);
      expect(trimBox.height).toBeCloseTo(PDF_PAGE_PRESETS.A4.height, 1);

      expect(artBox.width).toBeCloseTo(trimBox.width, 1);
      expect(artBox.height).toBeCloseTo(trimBox.height, 1);

      expect(bleedBox.x).toBeCloseTo(-expectedBleedPt, 1);
      expect(bleedBox.y).toBeCloseTo(-expectedBleedPt, 1);
      expect(bleedBox.width).toBeCloseTo(trimBox.width + expectedBleedPt * 2, 1);
      expect(bleedBox.height).toBeCloseTo(trimBox.height + expectedBleedPt * 2, 1);

      // MediaBox encloses BleedBox and the outer printer trim marks
      expect(mediaBox.x).toBeLessThan(bleedBox.x);
      expect(mediaBox.y).toBeLessThan(bleedBox.y);
      expect(mediaBox.width).toBeGreaterThan(bleedBox.width);
      expect(mediaBox.height).toBeGreaterThan(bleedBox.height);

      // Verify CMYK registration color (1 1 1 1 K) & corner trim mark line operators in page content stream
      const streamOps = decodePageContentsText(pdfXDoc, idx);
      expect(streamOps).toContain('1 1 1 1 K');
      expect(streamOps).toMatch(/-[0-9.]+\s+0\s+m/); // Bottom-left horizontal trim mark outside TrimBox
    }

    const inspected = await inspectPdfPrintBoxesAndPdfX(pdfXBytes);
    expect(inspected.isPdfX1a).toBe(true);
    expect(inspected.outputIntentSubtype).toBe('GTS_PDFX');
    expect(inspected.outputConditionIdentifier).toBe('CGATS TR 001');

    // Verify FPdf facade wiring (`inspectPreflight` and `exportPdfXBytes`)
    const univer = new Univer({ locale: LocaleType.EN_US });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const instanceService = injector.get(IUniverInstanceService);

    const unitModel = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'fpdf-prepress', name: 'Facade Catalog Print' }
    );
    instanceService.focusUnit(unitModel.getUnitId());
    const firstPageId = unitModel.getPageOrder()[0];

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId: firstPageId,
      elementType: PdfElementType.LINE,
      element: {
        id: 'facade-hairline',
        strokeColor: '#E11D48',
        strokeWidth: 0.12,
        transform: { left: 40, top: 50, width: 200, height: 4 },
      },
    });

    const fPdf = univerAPI.getActivePdf()!;
    const facadePreflight = fPdf.inspectPreflight();
    expect(facadePreflight.issues.some((i) => i.code === 'HAIRLINE_STROKE')).toBe(true);
    expect(facadePreflight.issues.some((i) => i.code === 'RGB_COLOR_IN_CMYK_WORKFLOW')).toBe(true);

    const facadePdfXBytes = await fPdf.exportPdfXBytes({
      bleedMm: 5,
      drawTrimMarks: true,
    });
    const facadeInspected = await inspectPdfPrintBoxesAndPdfX(facadePdfXBytes);
    expect(facadeInspected.isPdfX1a).toBe(true);
    expect(facadeInspected.pages[0].bleedBox.width).toBeCloseTo(
      PDF_PAGE_PRESETS.A4.width + mmToPt(5) * 2,
      1
    );

    univer.dispose();
  });
});
