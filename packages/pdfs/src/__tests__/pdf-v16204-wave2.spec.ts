import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  decodePDFRawStream,
  PDFArray,
  PDFBool,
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
  autoDetectFormFieldsOnPage,
  comparePdfBytes,
  comparePdfUnits,
  convertPdfBytesToCsv,
  convertPdfBytesToDocxBytes,
  convertPdfToSheetStructure,
  convertPdfToWordStructure,
  exportFormDataToFdf,
  exportFormDataToXfdf,
  exportPdfBytes,
  exportPdfToDocxSnapshot,
  exportPdfToWorkbookSnapshot,
  extractAcroFormValuesFromPdfBytes,
  extractAttachmentsFromPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  importAcroFormPdfToUnit,
  importFormDataFromFdf,
  importFormDataFromXfdf,
  mmToPt,
  optimizePdfUnit,
  PDF_DIFF_COLORS,
  PdfElementType,
  registerOcrAdapter,
  runPdfBatchPipeline,
  sanitizePdfUnit,
  signPdfUnitWithDigest,
  UniverPdfsPlugin,
  verifyPdfUnitSignature,
} from '../index';

// Valid 1x1 solid blue PNG base64 Data URI for headless image crop & deduplication tests
const ONE_BY_ONE_PNG_DATA_URI =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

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

describe('@yudaocode/univer-pdfs v1.6.204 Wave 2 advanced PDF capabilities suite', () => {
  it('1. renders cropped images with PDF clip path operators (re W n ... cm Do Q), manages named OCG layers (/OCProperties) with visibility & locking, and stamps header/footer/watermark configs', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const pdf = univerAPI.createPdf({ name: 'Wave 2 Layers & Image Crop Spec' });
    const page1Id = pdf.getDocument().pageOrder[0];

    // Add cropped IMAGE element (20% left, 10% top, 30% right, 15% bottom -> visW=0.5, visH=0.75)
    pdf.addElement(
      PdfElementType.IMAGE,
      {
        id: 'img-cropped',
        name: 'Product Hero',
        src: ONE_BY_ONE_PNG_DATA_URI,
        crop: { left: 0.2, top: 0.1, right: 0.3, bottom: 0.15 },
        transform: { left: 60, top: 80, width: 100, height: 75, angle: 0 },
      },
      page1Id
    );

    // Create Named PDF Layers (`IPdfLayer`) with Undo/Redo
    const mainLayer = pdf.addLayer({ name: 'Main Content Layer', visible: true, locked: false, printable: true })!;
    const lockedStampLayer = pdf.addLayer({ name: 'Locked Seal Layer', visible: true, locked: true, printable: true })!;
    const draftNotesLayer = pdf.addLayer({ name: 'Internal Draft Layer', visible: false, locked: false, printable: false })!;
    expect(mainLayer.id && lockedStampLayer.id && draftNotesLayer.id).toBeTruthy();
    expect(pdf.getLayers()).toHaveLength(3);

    await univerAPI.undo();
    expect(pdf.getLayers()).toHaveLength(2);
    await univerAPI.redo();
    expect(pdf.getLayers()).toHaveLength(3);

    pdf.addElement(
      PdfElementType.TEXT,
      { id: 'txt-main', content: 'VISIBLE_MAIN_LAYER_TEXT', transform: { left: 60, top: 180, width: 220, height: 24 } },
      page1Id
    );
    pdf.addElement(
      PdfElementType.TEXT,
      { id: 'txt-locked', content: 'LOCKED_SEAL_LAYER_TEXT', transform: { left: 60, top: 220, width: 220, height: 24 } },
      page1Id
    );
    pdf.addElement(
      PdfElementType.TEXT,
      { id: 'txt-hidden-draft', content: 'SECRET_NON_PRINTABLE_DRAFT', transform: { left: 60, top: 260, width: 240, height: 24 } },
      page1Id
    );

    expect(pdf.assignElementLayer('txt-main', mainLayer.id, page1Id)).toBe(true);
    expect(pdf.assignElementLayer('txt-locked', lockedStampLayer.id, page1Id)).toBe(true);
    expect(pdf.assignElementLayer('txt-hidden-draft', draftNotesLayer.id, page1Id)).toBe(true);

    // Elements on a `locked: true` layer cannot be deleted by DeleteSelectedPdfElementsCommand
    expect(pdf.deleteElements(['txt-locked'], page1Id)).toBe(false);
    expect(pdf.save().editState.elementsByPage[page1Id]['txt-locked']).toBeDefined();

    // Unlocking the layer allows normal updates/operations; re-lock for export verification
    expect(pdf.updateLayer(lockedStampLayer.id, { locked: false })).toBe(true);
    expect(pdf.updateLayer(lockedStampLayer.id, { locked: true })).toBe(true);

    // Configure structured Page Header/Footer & Watermark
    expect(
      pdf.setHeaderFooterConfig({
        enabled: true,
        headerCenter: 'Doc: {{title}}',
        footerRight: 'Page {{page}} of {{totalPages}}',
        fontSize: 9,
      })
    ).toBe(true);
    expect(
      pdf.setWatermarkConfig({
        enabled: true,
        text: 'INTERNAL ARCHIVE',
        fontSize: 18,
        opacity: 0.16,
        angle: 30,
      })
    ).toBe(true);

    const exportedBytes = await pdf.exportPdf();
    const doc = await PDFDocument.load(exportedBytes);

    // 1. Verify cropped image clipping path (`60 <clipY> 100 75 re W n`) & scaled matrix (`200 0 0 100 ... cm /ImCrop... Do Q`)
    const streamStr = decodePageContentStreamText(doc, 0);
    // Page height is 841.89 -> clipY = 841.89 - 80 - 75 = 686.89; drawW = 100 / 0.5 = 200; drawH = 75 / 0.75 = 100
    expect(streamStr).toContain('60 686.89 100 75 re');
    expect(streamStr).toContain('W');
    expect(streamStr).toContain('n');
    expect(streamStr).toContain('200 0 0 100 20 671.89 cm');
    expect(streamStr).toMatch(/\/ImCrop[^\s]*\s+Do/);

    // 2. Verify Catalog `/OCProperties` Optional Content Groups (`ON`, `OFF`, `Locked`)
    const ocProps = doc.context.lookup(doc.catalog.get(PDFName.of('OCProperties')), PDFDict);
    expect(ocProps).toBeInstanceOf(PDFDict);
    const ocgsArr = doc.context.lookup(ocProps.get(PDFName.of('OCGs')), PDFArray);
    expect(ocgsArr.size()).toBe(3);
    const defaultCfg = doc.context.lookup(ocProps.get(PDFName.of('D')), PDFDict);
    expect(doc.context.lookup(defaultCfg.get(PDFName.of('ON')), PDFArray).size()).toBe(2);
    expect(doc.context.lookup(defaultCfg.get(PDFName.of('OFF')), PDFArray).size()).toBe(1);
    expect(doc.context.lookup(defaultCfg.get(PDFName.of('Locked')), PDFArray).size()).toBe(1);

    // 3. Verify visible layers & header/footer rendered while hidden non-printable layer was skipped
    const spansByPage = await extractNativeTextSpansFromPdfBytes(exportedBytes, ['p1']);
    const flatText = spansByPage.p1.map((s) => s.text).join(' | ');
    expect(flatText).toContain('VISIBLE_MAIN_LAYER_TEXT');
    expect(flatText).toContain('LOCKED_SEAL_LAYER_TEXT');
    expect(flatText).toContain('Doc: Wave 2 Layers & Image Crop Spec');
    expect(flatText).toContain('Page 1 of 1');
    expect(flatText).not.toContain('SECRET_NON_PRINTABLE_DRAFT');

    // Verify removeLayer clears `layerId` cleanly
    expect(pdf.removeLayer(mainLayer.id)).toBe(true);
    expect(pdf.getLayers()).toHaveLength(2);
    expect(pdf.save().editState.elementsByPage[page1Id]['txt-main'].layerId).toBeUndefined();

    univer.dispose();
  });

  it('2. compares PDF versions, round-trips interactive AcroForm PDFs (/Tx, /Btn, /Ch, /Sig), auto-detects form fields from labels/underlines, evaluates calcExpression & validationPattern, and round-trips XFDF & FDF', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // --- Part A: Two-PDF Version Comparison (`comparePdfUnits` & `comparePdfBytes`) ---
    const pdfV1 = univerAPI.createPdf({ name: 'Contract v1' });
    const p1V1 = pdfV1.getDocument().pageOrder[0];
    pdfV1.addElement(
      PdfElementType.TEXT,
      { id: 'el-title', name: 'Title', content: 'Service Agreement v1.0', transform: { left: 50, top: 40, width: 240, height: 24 } },
      p1V1
    );
    pdfV1.addElement(
      PdfElementType.TEXT,
      { id: 'el-fee', name: 'Fee', content: 'USD 10,000', transform: { left: 50, top: 80, width: 160, height: 22 } },
      p1V1
    );
    pdfV1.addElement(
      PdfElementType.TEXT,
      { id: 'el-legacy', name: 'LegacyClause', content: 'Deprecated Clause', transform: { left: 50, top: 120, width: 160, height: 22 } },
      p1V1
    );
    const snapV1 = pdfV1.save();

    const pdfV2 = univerAPI.createPdf({ ...snapV1, id: 'pdf-v2', name: 'Contract v2' });
    const p1V2 = pdfV2.getDocument().pageOrder[0];
    // Modify el-title, move el-fee, remove el-legacy, add el-new, and add Page 2
    pdfV2.updateElement('el-title', { content: 'Service Agreement v2.0' } as any, p1V2);
    pdfV2.updateElement('el-fee', { transform: { left: 95, top: 80, width: 160, height: 22 } }, p1V2);
    pdfV2.deleteElements(['el-legacy'], p1V2);
    pdfV2.addElement(
      PdfElementType.TEXT,
      { id: 'el-new', name: 'SLA', content: '99.99% Uptime SLA', transform: { left: 50, top: 160, width: 180, height: 22 } },
      p1V2
    );
    pdfV2.addPage({ title: 'Addendum Page 2' });

    const diff = comparePdfUnits(snapV1, pdfV2.save());
    expect(diff.identical).toBe(false);
    expect(diff.pageCountChanged).toBe(true);
    expect(diff.addedPages).toEqual([1]);
    expect(diff.removedPages).toEqual([]);

    const byId = Object.fromEntries(diff.elementDiffs.map((d) => [d.id, d]));
    expect(byId['el-title']).toMatchObject({ status: 'modified', color: PDF_DIFF_COLORS.modified });
    expect(byId['el-fee']).toMatchObject({ status: 'moved', color: PDF_DIFF_COLORS.moved });
    expect(byId['el-legacy']).toMatchObject({ status: 'removed', color: PDF_DIFF_COLORS.removed });
    expect(byId['el-new']).toMatchObject({ status: 'added', color: PDF_DIFF_COLORS.added });
    expect(diff.textDiffs.some((t) => t.before === 'Service Agreement v1.0' && t.after === 'Service Agreement v2.0')).toBe(
      true
    );

    const rawBytesDiff = await comparePdfBytes(await pdfV1.exportPdf(), await pdfV2.exportPdf());
    expect(rawBytesDiff.pageCountChanged).toBe(true);
    expect(rawBytesDiff.textDiffs.length).toBeGreaterThanOrEqual(2);

    // --- Part B: AcroForm Export -> `importAcroFormPdfToUnit` Round-Trip (`/Tx`, `/Btn`, `/Ch`, `/Sig`) ---
    const formPdf = univerAPI.createPdf({ name: 'Interactive Order Form' });
    const formPageId = formPdf.getDocument().pageOrder[0];
    formPdf.addElement(
      PdfElementType.TEXT,
      {
        id: 'f-customer',
        formFieldName: 'customerName',
        fieldKey: 'customerName',
        required: true,
        content: 'Starlight Cloud',
        transform: { left: mmToPt(25), top: mmToPt(30), width: mmToPt(70), height: mmToPt(9) },
      },
      formPageId
    );
    formPdf.addElement(
      PdfElementType.CHECKBOX,
      {
        id: 'f-rush',
        formFieldName: 'rushOrder',
        fieldKey: 'rushOrder',
        label: 'Rush Delivery',
        checked: true,
        transform: { left: mmToPt(25), top: mmToPt(45), width: mmToPt(45), height: mmToPt(8) },
      },
      formPageId
    );
    formPdf.addElement(
      PdfElementType.RADIO_GROUP,
      {
        id: 'f-ship',
        formFieldName: 'shipMethod',
        fieldKey: 'shipMethod',
        options: ['Air', 'Sea', 'Rail'],
        value: 'Air',
        transform: { left: mmToPt(25), top: mmToPt(58), width: mmToPt(90), height: mmToPt(9) },
      },
      formPageId
    );
    formPdf.addElement(
      PdfElementType.SELECT,
      {
        id: 'f-currency',
        formFieldName: 'currency',
        fieldKey: 'currency',
        options: ['CNY', 'USD', 'EUR'],
        value: 'USD',
        transform: { left: mmToPt(25), top: mmToPt(72), width: mmToPt(55), height: mmToPt(9) },
      },
      formPageId
    );
    formPdf.addElement(
      PdfElementType.SIGNATURE,
      {
        id: 'f-sig',
        formFieldName: 'buyerSignature',
        fieldKey: 'buyerSignature',
        required: true,
        label: 'Buyer Signature',
        transform: { left: mmToPt(25), top: mmToPt(90), width: mmToPt(65), height: mmToPt(14) },
      },
      formPageId
    );

    const acroBytes = await formPdf.exportInteractiveFormPdf();
    const importedUnit = await importAcroFormPdfToUnit(acroBytes, { title: 'Re-imported Form' });
    expect(importedUnit.sourceDocumentRef?.dataUri?.startsWith('data:application/pdf;base64,')).toBe(true);

    const impPageId = importedUnit.document.pageOrder[0];
    const impElements = Object.values(importedUnit.editState.elementsByPage[impPageId]);
    const byFieldName = Object.fromEntries(impElements.map((e) => [e.formFieldName, e]));

    expect(byFieldName.customerName?.type).toBe(PdfElementType.TEXT);
    expect((byFieldName.customerName as any).content).toBe('Starlight Cloud');
    expect((byFieldName.customerName?.metadata as any).xMm).toBeCloseTo(25, 0);
    expect((byFieldName.customerName?.metadata as any).yMm).toBeCloseTo(30, 0);

    expect(byFieldName.rushOrder?.type).toBe(PdfElementType.CHECKBOX);
    expect((byFieldName.rushOrder as any).checked).toBe(true);

    expect(byFieldName.shipMethod?.type).toBe(PdfElementType.RADIO_GROUP);
    expect((byFieldName.shipMethod as any).value).toBe('Air');

    expect(byFieldName.currency?.type).toBe(PdfElementType.SELECT);
    expect((byFieldName.currency as any).options).toEqual(expect.arrayContaining(['CNY', 'USD', 'EUR']));
    expect((byFieldName.currency as any).value).toBe('USD');

    expect(byFieldName.buyerSignature?.type).toBe(PdfElementType.SIGNATURE);

    // Re-export modified imported unit and confirm updated AcroForm values without duplicate widgets
    const liveImportedPdf = univerAPI.createPdf(importedUnit);
    liveImportedPdf.fillFormValues({ customerName: 'Horizon Robotics', rushOrder: false, currency: 'CNY' });
    const reExportedAcro = await liveImportedPdf.exportInteractiveFormPdf();
    const extractedVals = await extractAcroFormValuesFromPdfBytes(reExportedAcro);
    expect(extractedVals).toMatchObject({
      customerName: 'Horizon Robotics',
      rushOrder: false,
      currency: 'CNY',
    });

    // --- Part C: Auto-Field Detector (`autoDetectFormFieldsOnPage`) ---
    const rawFormDoc = await PDFDocument.create();
    const helv = await rawFormDoc.embedFont(StandardFonts.Helvetica);
    const rawPage = rawFormDoc.addPage([595.28, 841.89]);
    rawPage.drawText('Applicant Name:', { x: 48, y: 760, size: 12, font: helv });
    rawPage.drawText('Order Code: ____________', { x: 48, y: 724, size: 12, font: helv });
    rawPage.drawText('[ ] Accept Terms', { x: 48, y: 688, size: 12, font: helv });
    rawPage.drawText('Authorized Signature:', { x: 48, y: 648, size: 12, font: helv });
    const rawFormBytes = await rawFormDoc.save();

    const detectPdf = univerAPI.createPdf({ name: 'Auto Detect Spec' });
    await detectPdf.loadBasePdfWithNativeText(rawFormBytes);
    const detectedSnap = autoDetectFormFieldsOnPage(detectPdf.save(), 0);
    const detPageId = detectedSnap.document.pageOrder[0];
    const detEls = Object.values(detectedSnap.editState.elementsByPage[detPageId]);
    expect(detEls.length).toBeGreaterThanOrEqual(4);
    expect(detEls.some((e) => e.type === PdfElementType.TEXT && e.formFieldName?.includes('applicant_name'))).toBe(true);
    expect(detEls.some((e) => e.type === PdfElementType.TEXT && e.formFieldName?.includes('order_code'))).toBe(true);
    expect(detEls.some((e) => e.type === PdfElementType.CHECKBOX)).toBe(true);
    expect(detEls.some((e) => e.type === PdfElementType.SIGNATURE)).toBe(true);

    // --- Part D: Form Field Calculation (`calcExpression`), Validation (`validationPattern`) & XFDF/FDF IO ---
    const calcPdf = univerAPI.createPdf({ name: 'Invoice Calc & XFDF' });
    const cPageId = calcPdf.getDocument().pageOrder[0];
    calcPdf.addElement(
      PdfElementType.TEXT,
      {
        id: 'c-email',
        formFieldName: 'contactEmail',
        fieldKey: 'contactEmail',
        required: true,
        validationPattern: '^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$',
        content: 'invalid-email',
        transform: { left: 40, top: 40, width: 160, height: 22 },
      },
      cPageId
    );
    calcPdf.addElement(
      PdfElementType.TEXT,
      { id: 'c-qty', formFieldName: 'qty', fieldKey: 'qty', content: '4', transform: { left: 40, top: 75, width: 80, height: 22 } },
      cPageId
    );
    calcPdf.addElement(
      PdfElementType.TEXT,
      { id: 'c-price', formFieldName: 'price', fieldKey: 'price', content: '125.5', transform: { left: 130, top: 75, width: 80, height: 22 } },
      cPageId
    );
    calcPdf.addElement(
      PdfElementType.TEXT,
      {
        id: 'c-subtotal',
        formFieldName: 'subtotal',
        fieldKey: 'subtotal',
        calcExpression: '=qty * price',
        content: '0',
        transform: { left: 220, top: 75, width: 90, height: 22 },
      },
      cPageId
    );
    calcPdf.addElement(
      PdfElementType.TEXT,
      {
        id: 'c-total',
        formFieldName: 'grandTotal',
        fieldKey: 'grandTotal',
        calcExpression: '=ROUND(subtotal * 1.13, 2)',
        decimals: 2,
        content: '0',
        transform: { left: 320, top: 75, width: 100, height: 22 },
      },
      cPageId
    );

    // Validation fails on invalid email regex
    const invalidCheck = calcPdf.validateFormFields();
    expect(invalidCheck.valid).toBe(false);
    expect(invalidCheck.issues[0]).toMatchObject({ fieldName: 'contactEmail', reason: 'pattern' });

    // Recalculate chained formulas (`qty * price = 502` -> `502 * 1.13 = 567.26`)
    const recalcVals = calcPdf.recalculateFormFields();
    expect(recalcVals.subtotal).toBe('502');
    expect(recalcVals.grandTotal).toBe('567.26');

    // Export XFDF & import modified XFDF (which updates email + qty and auto-recalculates subtotal & grandTotal!)
    const xfdfXml = exportFormDataToXfdf(calcPdf.save());
    expect(xfdfXml).toContain('<xfdf xmlns="http://ns.adobe.com/xfdf/"');
    expect(xfdfXml).toContain('<field name="subtotal"><value>502</value></field>');

    const modifiedXfdf = [
      '<?xml version="1.0" encoding="UTF-8"?>',
      '<xfdf xmlns="http://ns.adobe.com/xfdf/">',
      '  <fields>',
      '    <field name="contactEmail"><value>billing@univer.ai</value></field>',
      '    <field name="qty"><value>10</value></field>',
      '    <field name="price"><value>80</value></field>',
      '  </fields>',
      '</xfdf>',
    ].join('\n');
    const afterXfdfUnit = importFormDataFromXfdf(calcPdf.save(), modifiedXfdf);
    calcPdf.loadSnapshot(afterXfdfUnit);
    expect(calcPdf.validateFormFields().valid).toBe(true);
    expect(calcPdf.getFormValues()).toMatchObject({
      contactEmail: 'billing@univer.ai',
      qty: '10',
      price: '80',
      subtotal: '800',
      grandTotal: '904.00',
    });

    // FDF 1.2 Round-Trip (including CJK UTF-16BE hex encoding)
    calcPdf.fillFormValues({ contactEmail: '财务部@univer.ai' });
    const fdfData = exportFormDataToFdf(calcPdf.save());
    expect(fdfData).toContain('%FDF-1.2');
    const resetSnap = importFormDataFromFdf(
      calcPdf.save(),
      fdfData.replace(/\(10\)/, '(5)')
    );
    expect(resetSnap.editState.elementsByPage[cPageId]['c-email']).toMatchObject({ content: '财务部@univer.ai' });
    expect(resetSnap.editState.elementsByPage[cPageId]['c-subtotal']).toMatchObject({ content: '400' });

    univer.dispose();
  });

  it('3. converts PDF to Word/Sheet snapshots & pure-TS .docx/.csv, executes OCR SPI (searchable & editable), runs batch Action Wizard, sanitizes metadata, embeds /EmbeddedFiles, verifies SHA-256 signatures, and emits PDF/A-1b + PDF/UA tagged trees', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // --- Part A: PDF -> Word/Sheet Structure + `.docx` ZIP & `.csv` ---
    const reportPdf = univerAPI.createPdf({ name: 'Q4 Revenue Report' });
    const rpId = reportPdf.getDocument().pageOrder[0];
    reportPdf.addElement(
      PdfElementType.TEXT,
      {
        content: 'Executive Quarterly Summary',
        style: { fontSize: 18, fontWeight: 'bold' },
        transform: { left: 48, top: 36, width: 320, height: 28 },
      },
      rpId
    );
    reportPdf.addElement(
      PdfElementType.TEXT,
      {
        content: 'Cloud subscription ARR grew 42% year-over-year across enterprise accounts.',
        style: { fontSize: 11 },
        transform: { left: 48, top: 74, width: 420, height: 24 },
      },
      rpId
    );
    reportPdf.addElement(
      PdfElementType.TABLE,
      {
        columns: [
          { id: 'c1', header: 'Region', field: 'region', widthRatio: 2, align: 'left' },
          { id: 'c2', header: 'Orders', field: 'orders', widthRatio: 1, align: 'right', format: 'number' },
          { id: 'c3', header: 'Revenue', field: 'rev', widthRatio: 2, align: 'right' },
        ],
        rows: [
          ['APAC', '128', 'USD 640,000'],
          ['EMEA', '94', 'USD 470,000'],
        ],
        transform: { left: 48, top: 120, width: 420, height: 110 },
      },
      rpId
    );
    reportPdf.addElement(
      PdfElementType.IMAGE,
      {
        name: 'Q4 Trend Chart',
        altText: 'Bar chart comparing Q4 APAC and EMEA cloud ARR growth',
        src: ONE_BY_ONE_PNG_DATA_URI,
        transform: { left: 48, top: 250, width: 120, height: 80 },
      },
      rpId
    );

    const reportSnap = reportPdf.save();
    const wordStruct = convertPdfToWordStructure(reportSnap);
    expect(wordStruct.blocks.map((b) => b.type)).toEqual(['heading', 'paragraph', 'table', 'image']);

    const sheetStruct = convertPdfToSheetStructure(reportSnap);
    expect(sheetStruct.sheets[0].rows).toContainEqual(['Region', 'Orders', 'Revenue']);
    expect(sheetStruct.sheets[0].rows).toContainEqual(['APAC', '128', 'USD 640,000']);

    const docxSnap = exportPdfToDocxSnapshot(reportSnap);
    expect(docxSnap.body.dataStream.endsWith('\n')).toBe(true);
    expect(docxSnap.body.dataStream).toContain('Executive Quarterly Summary');
    expect(docxSnap.body.tables?.[0].headers).toEqual(['Region', 'Orders', 'Revenue']);

    const wbSnap = exportPdfToWorkbookSnapshot(reportSnap);
    const firstSheet = wbSnap.sheets[wbSnap.sheetOrder[0]];
    expect(Object.values(firstSheet.cellData).length).toBeGreaterThanOrEqual(4);

    // Pure-TS `.docx` PKZIP bytes & `.csv`
    const docxBytes = await convertPdfBytesToDocxBytes(reportSnap);
    expect(String.fromCharCode(docxBytes[0], docxBytes[1])).toBe('PK');
    const docxAscii = new TextDecoder('utf-8', { fatal: false }).decode(docxBytes);
    expect(docxAscii).toContain('[Content_Types].xml');
    expect(docxAscii).toContain('word/document.xml');
    expect(docxAscii).toContain('<w:tbl>');
    expect(docxAscii).toContain('Executive Quarterly Summary');

    const csvText = await convertPdfBytesToCsv(reportSnap);
    expect(csvText).toContain('Region,Orders,Revenue');
    expect(csvText).toContain('APAC,128,"USD 640,000"');

    // --- Part B: OCR Adapter SPI (`searchable` & `editable` modes with Undo/Redo) ---
    registerOcrAdapter({
      name: 'mock-enterprise-ocr',
      recognizePage: async (info) => [
        { text: `OCR-INVOICE-${info.pageIndex + 1}`, xMm: 20, yMm: 25, widthMm: 65, heightMm: 6, confidence: 0.99 },
        { text: 'Amount Due: 8800.00', xMm: 20, yMm: 36, widthMm: 75, heightMm: 6, confidence: 0.97 },
      ],
    });

    const scanPdf = univerAPI.createPdf({ name: 'Scanned Waybill' });
    const scanBlocks = await scanPdf.applyOcrToPage(0, 'searchable');
    expect(scanBlocks).toHaveLength(2);
    const searchableBytes = await scanPdf.exportPdf();
    const ocrExtracted = await extractNativeTextSpansFromPdfBytes(searchableBytes, ['s1']);
    expect(ocrExtracted.s1.map((s) => s.text)).toEqual(
      expect.arrayContaining(['OCR-INVOICE-1', 'Amount Due: 8800.00'])
    );

    // Undo searchable OCR -> apply editable OCR -> verify Undo/Redo on editable TEXT promotion
    await univerAPI.undo();
    expect(scanPdf.getNativeTextSpans()).toHaveLength(0);

    await scanPdf.applyOcrToPage(0, 'editable');
    const scanP0 = scanPdf.getDocument().pageOrder[0];
    expect(Object.values(scanPdf.save().editState.elementsByPage[scanP0])).toHaveLength(2);
    await univerAPI.undo();
    expect(Object.values(scanPdf.save().editState.elementsByPage[scanP0])).toHaveLength(0);
    await univerAPI.redo();
    expect(Object.values(scanPdf.save().editState.elementsByPage[scanP0])).toHaveLength(2);

    // --- Part C: Multi-File Action Wizard Pipeline + `optimizePdfUnit` + `sanitizePdfUnit` ---
    const batchDocA = univerAPI.createPdf({ name: 'Batch Doc A' });
    const bPageA = batchDocA.getDocument().pageOrder[0];
    batchDocA.addElement(
      PdfElementType.TEXT,
      { content: 'Customer Token: SECRET-998877 | Normal Note', transform: { left: 40, top: 50, width: 280, height: 22 } },
      bPageA
    );
    batchDocA.insertAnnotation(bPageA, { annotationType: 'stickyNote', author: 'Internal', comment: 'Strip me' });
    batchDocA.addElement(
      PdfElementType.SVG,
      {
        svgContent: '<svg viewBox="0 0 20 20"><script>alert(1)</script><circle cx="10" cy="10" r="8"/></svg>',
        linkUrl: 'javascript:alert(1)',
        transform: { left: 40, top: 90, width: 32, height: 32 },
      },
      bPageA
    );
    batchDocA.addElement(PdfElementType.IMAGE, { src: ONE_BY_ONE_PNG_DATA_URI, transform: { left: 40, top: 140, width: 40, height: 40 } }, bPageA);
    batchDocA.addElement(PdfElementType.IMAGE, { src: ONE_BY_ONE_PNG_DATA_URI, transform: { left: 90, top: 140, width: 40, height: 40 } }, bPageA);
    batchDocA.addAttachment({
      fileName: 'internal-notes.txt',
      mimeType: 'text/plain',
      dataBase64: Buffer.from('confidential attachment').toString('base64'),
    });

    const optimizedOnly = optimizePdfUnit(batchDocA.save());
    expect(Object.keys(optimizedOnly.resourceBindings ?? {})).toHaveLength(1);

    const sanitizedOnly = sanitizePdfUnit(batchDocA.save());
    expect(sanitizedOnly.attachments).toBeUndefined();
    const sanEls = Object.values(sanitizedOnly.editState.elementsByPage[bPageA]);
    expect(sanEls.some((e) => e.type === PdfElementType.ANNOTATION)).toBe(false);
    const sanSvg = sanEls.find((e) => e.type === PdfElementType.SVG) as any;
    expect(sanSvg.svgContent).not.toContain('<script>');
    expect(sanSvg.linkUrl).toBeUndefined();

    const batchDocB = univerAPI.createPdf({ name: 'Batch Doc B' });
    const bPageB = batchDocB.getDocument().pageOrder[0];
    batchDocB.addElement(
      PdfElementType.TEXT,
      { formFieldName: 'orderField', fieldKey: 'orderField', content: ' Public Order #202 ', transform: { left: 40, top: 50, width: 200, height: 22 } },
      bPageB
    );

    const batchOutputs = await runPdfBatchPipeline(
      [
        { name: 'doc-a.pdf', unit: batchDocA.save() },
        { name: 'doc-b.pdf', unit: batchDocB.save() },
      ],
      [
        { type: 'rotatePages', rotation: 90 },
        { type: 'addWatermark', text: 'BATCH ARCHIVED' },
        { type: 'applyBatesNumbering', prefix: 'ARC-', startNumber: 10, digits: 5, continueAcrossFiles: true },
        { type: 'redactRegex', pattern: 'SECRET-\\d+', overlayLabel: '[REDACTED-TOKEN]' },
        { type: 'sanitizeMetadata' },
        { type: 'flattenForms' },
        { type: 'optimizeSize' },
      ]
    );

    expect(batchOutputs).toHaveLength(2);
    const outDocA = await PDFDocument.load(batchOutputs[0].pdfBytes);
    const outDocB = await PDFDocument.load(batchOutputs[1].pdfBytes);
    expect(outDocA.getPage(0).getRotation().angle).toBe(90);
    expect(outDocB.getPage(0).getRotation().angle).toBe(90);

    const spansOutA = await extractNativeTextSpansFromPdfBytes(batchOutputs[0].pdfBytes, ['a1']);
    const joinedOutA = spansOutA.a1.map((s) => s.text).join(' | ');
    expect(joinedOutA).toContain('ARC-00010');
    expect(joinedOutA).toContain('[REDACTED-TOKEN]');
    expect(joinedOutA).not.toContain('998877');

    const spansOutB = await extractNativeTextSpansFromPdfBytes(batchOutputs[1].pdfBytes, ['b1']);
    expect(spansOutB.b1.map((s) => s.text)).toContain('ARC-00011');

    // --- Part D: Embedded `/EmbeddedFiles` + SHA-256 Signature Tamper Detection + PDF/A-1b + PDF/UA Tagging ---
    const compliancePdf = univerAPI.createPdf({ name: 'Archival Accessible Contract' });
    const cpId = compliancePdf.getDocument().pageOrder[0];
    compliancePdf.addElement(
      PdfElementType.TEXT,
      {
        name: 'Heading',
        content: 'Master Archival Contract',
        style: { fontSize: 18, fontWeight: 'bold' },
        transform: { left: 48, top: 48, width: 320, height: 28 },
      },
      cpId
    );
    compliancePdf.addElement(
      PdfElementType.IMAGE,
      {
        name: 'Company Seal Image',
        altText: 'Official Corporate Seal of Starlight Cloud',
        src: ONE_BY_ONE_PNG_DATA_URI,
        transform: { left: 48, top: 100, width: 80, height: 80 },
      },
      cpId
    );

    const xmlPayload = '<Invoice><ID>INV-2026-900</ID><Total>12800.00</Total></Invoice>';
    compliancePdf.addAttachment({
      fileName: 'invoice-ubl.xml',
      mimeType: 'application/xml',
      dataBase64: Buffer.from(xmlPayload, 'utf-8').toString('base64'),
      description: 'Structured UBL Electronic Invoice XML',
    });
    compliancePdf.setSecurityPermissions({
      openPasswordHash: 'sha256:demo-hash',
      allowPrint: true,
      allowCopy: false,
      allowModify: false,
    });
    compliancePdf.setComplianceOptions({
      pdfACompliant: true,
      accessibilityTagged: true,
    });

    // Sign with deterministic SHA-256 envelope & verify post-signing tamper detection
    const signedSnapshot = signPdfUnitWithDigest(compliancePdf.save(), {
      signerName: 'Legal Director Chen',
      certificateSubject: 'CN=Legal Director Chen,O=Starlight Cloud',
      reason: 'Final Archival Approval',
      location: 'Shanghai',
    });
    expect(verifyPdfUnitSignature(signedSnapshot)).toMatchObject({
      signed: true,
      valid: true,
      tampered: false,
      signerName: 'Legal Director Chen',
    });

    const tamperedSnapshot = structuredClone(signedSnapshot);
    (tamperedSnapshot.editState.elementsByPage[cpId] as any)[
      Object.keys(tamperedSnapshot.editState.elementsByPage[cpId])[0]
    ].content = 'FORGED AMOUNT 9999999';
    expect(verifyPdfUnitSignature(tamperedSnapshot)).toMatchObject({
      signed: true,
      valid: false,
      tampered: true,
    });

    // Export compliant signed PDF and inspect `/EmbeddedFiles`, `/Metadata` XMP PDF/A-1b, `/OutputIntents`, `/MarkInfo`, & `/StructTreeRoot`
    const compliantBytes = await exportPdfBytes(signedSnapshot);
    const extractedAtts = await extractAttachmentsFromPdfBytes(compliantBytes);
    expect(extractedAtts).toHaveLength(1);
    expect(extractedAtts[0].fileName).toBe('invoice-ubl.xml');
    expect(extractedAtts[0].description).toBe('Structured UBL Electronic Invoice XML');
    expect(Buffer.from(extractedAtts[0].dataBase64, 'base64').toString('utf-8')).toBe(xmlPayload);

    const compliantDoc = await PDFDocument.load(compliantBytes);

    // 1. PDF/A-1b `/Metadata` XMP stream & `/OutputIntents`
    const metaRef = compliantDoc.catalog.get(PDFName.of('Metadata'));
    expect(metaRef).toBeInstanceOf(PDFRef);
    const metaStream = compliantDoc.context.lookup(metaRef) as PDFRawStream;
    expect(metaStream).toBeInstanceOf(PDFRawStream);
    const xmpText = new TextDecoder('utf-8').decode(metaStream.contents);
    expect(xmpText).toContain('<pdfaid:part>1</pdfaid:part>');
    expect(xmpText).toContain('<pdfaid:conformance>B</pdfaid:conformance>');
    expect(xmpText).toContain('<pdfuaid:part>1</pdfuaid:part>');
    expect(xmpText).toContain('Archival Accessible Contract');

    const outputIntents = compliantDoc.context.lookup(compliantDoc.catalog.get(PDFName.of('OutputIntents')), PDFArray);
    expect(outputIntents.size()).toBe(1);
    const oiDict = compliantDoc.context.lookup(outputIntents.get(0), PDFDict);
    expect((oiDict.get(PDFName.of('S')) as PDFName).decodeText()).toBe('GTS_PDFA1');
    expect((oiDict.get(PDFName.of('OutputConditionIdentifier')) as PDFString).decodeText()).toBe('sRGB IEC61966-2.1');

    // 2. PDF/UA `/MarkInfo << /Marked true >>` & `/StructTreeRoot` with `/Alt` on Figure StructElem
    const markInfo = compliantDoc.context.lookup(compliantDoc.catalog.get(PDFName.of('MarkInfo')), PDFDict);
    expect(markInfo.get(PDFName.of('Marked'))).toBe(PDFBool.True);

    const structTreeRoot = compliantDoc.context.lookup(
      compliantDoc.catalog.get(PDFName.of('StructTreeRoot')),
      PDFDict
    );
    expect((structTreeRoot.get(PDFName.of('Type')) as PDFName).decodeText()).toBe('StructTreeRoot');
    expect(structTreeRoot.get(PDFName.of('ParentTree'))).toBeInstanceOf(PDFRef);

    const rootKids = compliantDoc.context.lookup(structTreeRoot.get(PDFName.of('K')), PDFArray);
    const docStructElem = compliantDoc.context.lookup(rootKids.get(0), PDFDict);
    expect((docStructElem.get(PDFName.of('S')) as PDFName).decodeText()).toBe('Document');

    const elemKids = compliantDoc.context.lookup(docStructElem.get(PDFName.of('K')), PDFArray);
    expect(elemKids.size()).toBe(2);

    const figureStructElem = compliantDoc.context.lookup(elemKids.get(1), PDFDict);
    expect((figureStructElem.get(PDFName.of('S')) as PDFName).decodeText()).toBe('Figure');
    expect((figureStructElem.get(PDFName.of('Alt')) as PDFHexString).decodeText()).toBe(
      'Official Corporate Seal of Starlight Cloud'
    );

    univer.dispose();
  });
});
