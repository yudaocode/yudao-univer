import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import { FPdfDocument } from '../facade';
import {
  buildMinimalTestTrueTypeFont,
  buildPdfTemplateFromOcrFields,
  collectUsedCodePointsFromPdfUnit,
  createDefaultPdfUnitData,
  createHttpSilentPrintAdapter,
  encodeDataMatrix,
  encodeGs1128,
  encodePdf417,
  exportPdfBytes,
  extractAcroFormValuesFromPdfBytes,
  fromPdfmeTemplate,
  generatePdfTemplateByPrompt,
  inspectTrueTypeFont,
  mmToPt,
  PdfElementType,
  PdfIoTargetError,
  ptToMm,
  renderBarcodeDataUrl,
  subsetTrueTypeFont,
  toPdfmeTemplate,
  UniverPdfsPlugin,
} from '../index';

describe('@yudaocode/univer-pdfs v1.6.202 industrial capabilities', () => {
  it('1. exports interactive AcroForm PDFs (TEXT, CHECKBOX, RADIO_GROUP, SELECT), disambiguates duplicate keys, and round-trips edited values', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Interactive AcroForm Order' });
    expect(pdf).toBeInstanceOf(FPdfDocument);

    // Locked TEXT field -> readOnly AcroForm field
    pdf.addElement(PdfElementType.TEXT, {
      fieldKey: 'orderNo',
      content: 'SO-20261130-99',
      locked: true,
      transform: { left: 40, top: 36, width: 180, height: 24 },
    } as any);

    // Editable TEXT field (including CJK support)
    pdf.addElement(PdfElementType.TEXT, {
      fieldKey: 'remark',
      content: 'Fragile Cargo - Handle With Care',
      transform: { left: 40, top: 72, width: 240, height: 26 },
    } as any);

    // CHECKBOX field
    pdf.addElement(PdfElementType.CHECKBOX, {
      fieldKey: 'needInsurance',
      label: '需要全额保价',
      checked: true,
      transform: { left: 40, top: 112, width: 140, height: 22 },
    } as any);

    // RADIO_GROUP field
    pdf.addElement(PdfElementType.RADIO_GROUP, {
      fieldKey: 'deliveryTier',
      options: ['NextDay', 'Standard', 'Economy'],
      value: 'NextDay',
      direction: 'horizontal',
      transform: { left: 40, top: 148, width: 260, height: 24 },
    } as any);

    // SELECT dropdown field
    pdf.addElement(PdfElementType.SELECT, {
      fieldKey: 'taxRate',
      options: ['VAT_13', 'VAT_6', 'VAT_0'],
      value: 'VAT_13',
      transform: { left: 40, top: 186, width: 160, height: 24 },
    } as any);

    // Add second page with duplicate `remark` fieldKey -> should disambiguate cleanly as `remark_2`
    pdf.addPage({ title: 'Page 2' });
    const page2Id = pdf.getDocument().pageOrder[1];
    pdf.addElement(
      PdfElementType.TEXT,
      {
        fieldKey: 'remark',
        content: 'Page 2 Duplicate Key Note',
        transform: { left: 40, top: 40, width: 220, height: 24 },
      } as any,
      page2Id
    );

    const interactiveBytes = await pdf.exportInteractiveFormPdf();
    expect(interactiveBytes.byteLength).toBeGreaterThan(800);

    // Verify real AcroForm structure & read-only lock flag via pdf-lib
    const loadedDoc = await PDFDocument.load(interactiveBytes);
    const form = loadedDoc.getForm();
    expect(form.getTextField('orderNo').isReadOnly()).toBe(true);
    expect(form.getTextField('remark').isReadOnly()).toBe(false);
    expect(form.getTextField('remark_2').getText()).toBe('Page 2 Duplicate Key Note');

    const initialExtracted = await extractAcroFormValuesFromPdfBytes(interactiveBytes);
    expect(initialExtracted).toEqual({
      orderNo: 'SO-20261130-99',
      remark: 'Fragile Cargo - Handle With Care',
      needInsurance: true,
      deliveryTier: 'NextDay',
      taxRate: 'VAT_13',
      remark_2: 'Page 2 Duplicate Key Note',
    });

    // Simulate external user filling out the PDF in Adobe Acrobat / Chrome PDF Viewer
    form.getTextField('remark').setText('Updated by Warehouse Clerk');
    form.getCheckBox('needInsurance').uncheck();
    form.getRadioGroup('deliveryTier').select('Economy');
    form.getDropdown('taxRate').select('VAT_6');
    const externallyFilledBytes = await loadedDoc.save();

    // Import filled AcroForm values back into FPdfDocument!
    const importedValues = await pdf.importAcroFormValues(externallyFilledBytes);
    expect(importedValues).toMatchObject({
      remark: 'Updated by Warehouse Clerk',
      needInsurance: false,
      deliveryTier: 'Economy',
      taxRate: 'VAT_6',
    });
    expect(pdf.getFormValues()).toMatchObject({
      orderNo: 'SO-20261130-99',
      needInsurance: false,
      deliveryTier: 'Economy',
      taxRate: 'VAT_6',
    });

    univer.dispose();
  });

  it('2. subsets TrueType fonts in pure TS (preserving composite glyph dependencies) and embeds searchable CJK vector text (cid-vector & subset-ttf)', async () => {
    const fullTtfBytes = buildMinimalTestTrueTypeFont();
    const fullInfo = inspectTrueTypeFont(fullTtfBytes);
    expect(fullInfo.sfntVersion).toBe(0x00010000);
    expect(fullInfo.unitsPerEm).toBe(1000);
    expect(fullInfo.numGlyphs).toBeGreaterThan(350);

    const snap = createDefaultPdfUnitData({
      name: 'Searchable CJK Voucher',
      metadata: {
        watermarkText: '芋道内部凭证',
        sampleData: {
          customer: '上海张江智能制造中心',
        },
      },
    });
    const pid = snap.document.pageOrder[0];
    snap.editState.elementsByPage[pid]['t1'] = {
      id: 't1',
      type: PdfElementType.TEXT,
      content: '客户名称：${customer}',
      transform: { left: 40, top: 40, width: 280, height: 28 },
    };
    snap.editState.elementsByPage[pid]['st1'] = {
      id: 'st1',
      type: PdfElementType.STAMP,
      primaryText: '财务专用章',
      secondaryText: '签收有效', // Stamp adds '★' (0x2605 composite glyph!)
      transform: { left: 360, top: 40, width: 100, height: 64 },
    };
    snap.editState.elementOrderByPage[pid] = ['t1', 'st1'];

    const usedCodePoints = collectUsedCodePointsFromPdfUnit(snap);
    expect(usedCodePoints).toContain('客'.codePointAt(0));
    expect(usedCodePoints).toContain('海'.codePointAt(0));
    expect(usedCodePoints).toContain(0x2605); // '★'

    const subset = subsetTrueTypeFont(fullTtfBytes, usedCodePoints);
    expect(subset.subsetByteLength).toBeLessThan(subset.originalByteLength * 0.25);
    // Composite glyph 0x2605 pulls in component glyphs automatically!
    expect(subset.codePointToGid[0x2605]).toBeGreaterThan(0);
    expect(subset.glyphCount).toBeGreaterThan(Object.keys(subset.codePointToGid).length + 1);

    // Re-inspecting the generated subset TTF proves valid sfnt headers, loca, maxp, hhea, hmtx & cmap
    const subsetInfo = inspectTrueTypeFont(subset.subsetBytes);
    expect(subsetInfo.numGlyphs).toBe(subset.glyphCount);
    expect(subsetInfo.unitsPerEm).toBe(1000);

    // Mode A: 'cid-vector' (0KB /STSong-Light + /UniGB-UTF16-H)
    const cidPdfBytes = await exportPdfBytes(snap, undefined, { cjkTextMode: 'cid-vector' });
    const cidDoc = await PDFDocument.load(cidPdfBytes);
    expect(cidDoc.getPageCount()).toBe(1);
    const cidObjectsDump = cidDoc.context
      .enumerateIndirectObjects()
      .map(([, obj]) => obj.toString())
      .join('\n');
    expect(cidObjectsDump).toContain('/STSong-Light');
    expect(cidObjectsDump).toContain('/UniGB-UTF16-H');
    expect(cidObjectsDump).toContain('/CIDFontType2');

    // Mode B: 'subset-ttf' (FontFile2 + CIDFontType2 + Identity-H + ToUnicode CMap)
    const subsetPdfBytes = await exportPdfBytes(snap, undefined, {
      cjkTextMode: 'subset-ttf',
      customFontBytes: fullTtfBytes,
    });
    const subsetDoc = await PDFDocument.load(subsetPdfBytes);
    expect(subsetDoc.getPageCount()).toBe(1);
    const subsetObjectsDump = subsetDoc.context
      .enumerateIndirectObjects()
      .map(([, obj]) => obj.toString())
      .join('\n');
    expect(subsetObjectsDump).toContain('/UNVPDF+SubsetTTF');
    expect(subsetObjectsDump).toContain('/CIDFontType2');
    expect(subsetObjectsDump).toContain('/Identity-H');
    expect(subsetObjectsDump).toContain('/FontFile2');
    expect(subsetObjectsDump).toContain('/ToUnicode');
  });

  it('3. encodes GS1_128, DATAMATRIX (ECC 200), and PDF417 in pure TS, exports vector PDFs in Node, and round-trips via pdfme', async () => {
    // Verify pure-TS encoders directly
    const gs1 = encodeGs1128('(01)06901234567892(17)261231(10)LOT2026A');
    expect(gs1.humanReadable).toBe('(01)06901234567892(17)261231(10)LOT2026A');
    expect(gs1.runs.length).toBeGreaterThan(20);

    const dm = encodeDataMatrix('DM-SF20261130-TRACE-8899');
    expect(dm.rows).toBeGreaterThanOrEqual(16);
    expect(dm.cols).toBe(dm.rows);
    // DataMatrix L-shaped solid finder border: left column & bottom row are 100% dark!
    for (let r = 0; r < dm.rows; r++) {
      expect(dm.matrix[r][0]).toBe(true);
    }
    for (let c = 0; c < dm.cols; c++) {
      expect(dm.matrix[dm.rows - 1][c]).toBe(true);
    }
    // Top clock track alternates dark/light
    expect(dm.matrix[0][0]).toBe(true);
    expect(dm.matrix[0][1]).toBe(false);

    const p417 = encodePdf417('PDF417-WAYBILL-2026-UNIVER-HIGH-DENSITY');
    expect(p417.rows).toBeGreaterThanOrEqual(3);
    expect(p417.rowRuns.length).toBe(p417.rows);

    // Build unit with all three 2D/industrial barcodes
    const snap = createDefaultPdfUnitData({ name: 'Industrial Barcodes' });
    const pid = snap.document.pageOrder[0];
    const formats = [
      { id: 'bc-gs1', fmt: 'GS1_128' as const, content: '(01)06901234567892(17)261231(10)BATCH9', top: 30, w: 220, h: 48 },
      { id: 'bc-dm', fmt: 'DATAMATRIX' as const, content: 'DM-TRACE-2026-0001', top: 100, w: 64, h: 64 },
      { id: 'bc-417', fmt: 'PDF417' as const, content: 'PDF417-CUSTOMS-DECL-8821', top: 180, w: 200, h: 60 },
    ];
    for (const item of formats) {
      const el = {
        id: item.id,
        type: PdfElementType.BARCODE as const,
        name: item.id,
        content: item.content,
        barcodeFormat: item.fmt,
        transform: { left: 40, top: item.top, width: item.w, height: item.h },
      };
      snap.editState.elementsByPage[pid][item.id] = el;
      snap.editState.elementOrderByPage[pid].push(item.id);

      // SVG Data URI works in headless Node without DOM <canvas>!
      const svgUri = renderBarcodeDataUrl(el);
      expect(svgUri).toMatch(/^data:image\/svg\+xml;base64,/);
    }

    // Two-way lossless pdfme adapter round-trip (`gs1code128`, `datamatrix`, `pdf417`)
    const pdfme = toPdfmeTemplate(snap);
    expect(pdfme.schemas[0].map((s) => s.type)).toEqual(['gs1code128', 'datamatrix', 'pdf417']);

    const restored = fromPdfmeTemplate(pdfme);
    const restoredPid = restored.document.pageOrder[0];
    const restoredFormats = restored.editState.elementOrderByPage[restoredPid].map(
      (id) => (restored.editState.elementsByPage[restoredPid][id] as any).barcodeFormat
    );
    expect(restoredFormats).toEqual(['GS1_128', 'DATAMATRIX', 'PDF417']);

    // Export vector PDF in Node (draws crisp vector rectangles directly!)
    const pdfBytes = await exportPdfBytes(restored);
    const doc = await PDFDocument.load(pdfBytes);
    expect(doc.getPageCount()).toBe(1);
    expect(pdfBytes.byteLength).toBeGreaterThan(1200);
  });

  it('4. enforces Silent Print Bridge SPI (PdfIoTargetError when unconfigured + HTTP adapter) and AI Receipt Copilot layout generation', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // 1) Smart Millimeter AI Copilot Template Generation
    const prompt = '生成 240×140mm 顺丰电子面单/三联采购出库套打模板，含 DataMatrix 追溯码、明细表与签收红章';
    const aiPdf = await univerAPI.generateTemplateByAi(prompt);
    const aiSnap = aiPdf.save();

    expect(ptToMm(aiSnap.document.pageSize.width)).toBeCloseTo(240, 0);
    expect(ptToMm(aiSnap.document.pageSize.height)).toBeCloseTo(140, 0);
    expect(aiSnap.metadata?.excludeBasePdfOnExport).toBe(true);

    const pid = aiSnap.document.pageOrder[0];
    const els = aiSnap.editState.elementOrderByPage[pid].map((id) => aiSnap.editState.elementsByPage[pid][id]);
    const types = els.map((e) => e.type);
    expect(types).toEqual(
      expect.arrayContaining([
        PdfElementType.TEXT,
        PdfElementType.BARCODE,
        PdfElementType.TABLE,
        PdfElementType.CHECKBOX,
        PdfElementType.STAMP,
      ])
    );
    expect(els.some((e) => e.type === PdfElementType.BARCODE && e.barcodeFormat === 'DATAMATRIX')).toBe(true);

    // OCR layout reconstruction helper
    const ocrSnap = buildPdfTemplateFromOcrFields(
      [
        { label: '运单号条码', value: 'SF1234567890', bboxMm: [140, 8, 60, 14] },
        { label: '收件人', value: '李工', bboxMm: [10, 10, 80, 8] },
        { label: '已验视签收确认', value: 'true', bboxMm: [10, 110, 70, 8] },
      ],
      { widthMm: 210, heightMm: 140 }
    );
    expect(ocrSnap.document.pageSize.width).toBeCloseTo(mmToPt(210), 1);

    // 2) Unconfigured silentPrint MUST throw PdfIoTargetError (zero silent failure!)
    expect(aiPdf.getIoCapabilities().server.silentPrint).toBe(false);
    await expect(aiPdf.silentPrint({ printerName: 'EPSON-LQ-630K', copies: 2 })).rejects.toThrow(PdfIoTargetError);

    // 3) Configure createHttpSilentPrintAdapter & verify payload routing
    const mockFetch = vi.fn(async (_url: string, init?: RequestInit) => {
      const body = JSON.parse(String(init?.body || '{}'));
      expect(body.driver).toBe('lodop');
      expect(body.printerName).toBe('EPSON-LQ-630K');
      expect(body.copies).toBe(2);
      expect(body.pdfBase64.length).toBeGreaterThan(200);
      return {
        ok: true,
        status: 200,
        statusText: 'OK',
        json: async () => ({ jobId: 'LODOP-JOB-2026-77', printedAt: 1796000000000 }),
      } as unknown as Response;
    });

    univerAPI.setPdfIoAdapter(
      createHttpSilentPrintAdapter({
        endpoint: 'http://127.0.0.1:18000/api/silent-print',
        driver: 'lodop',
        headers: { 'X-Print-Token': 'secret-123' },
        fetchImpl: mockFetch as any,
      })
    );
    expect(aiPdf.getIoCapabilities().server.silentPrint).toBe(true);

    const printRes = await aiPdf.silentPrint({
      printerName: 'EPSON-LQ-630K',
      copies: 2,
      duplex: 'simplex',
      excludeBasePdf: true,
    });
    expect(mockFetch).toHaveBeenCalledTimes(1);
    expect(printRes.jobId).toBe('LODOP-JOB-2026-77');
    expect(printRes.driver).toBe('lodop');
    expect(printRes.byteLength).toBeGreaterThan(800);

    // Verify direct pure function generatePdfTemplateByPrompt as well
    const directTpl = generatePdfTemplateByPrompt('80mm 门店热敏收银小票，含 PDF417 条码');
    expect(ptToMm(directTpl.document.pageSize.width)).toBeCloseTo(80, 0);

    univer.dispose();
  });
});
