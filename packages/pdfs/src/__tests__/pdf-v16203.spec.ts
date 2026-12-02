import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  buildMinimalTestTrueTypeFont,
  canonicalJsonStringify,
  collectUsedCodePointsFromPdfUnit,
  computePdfTableSummaryRow,
  createDefaultPdfUnitData,
  createHttpSilentPrintAdapter,
  DistributeSelectedPdfElementsCommand,
  exportCalibrationGridPdfBytes,
  exportPdfBytes,
  exportSignedPdfWithAuditSeal,
  formatPdfTableCell,
  fromPdfmeTemplate,
  IPdfSelectionService,
  mmToPt,
  paginatePdfTableRows,
  PDF_PAGE_PRESETS,
  PdfElementType,
  ptToMm,
  resolvePolygonNormalizedPoints,
  sha256Hex,
  sha256HexSync,
  signPdfWithAuditDigest,
  toPdfmeTemplate,
  UniverPdfsPlugin,
  validatePdfTemplateVariables,
  verifyPdfAuditDigest,
  verifyPdfAuditSeal,
} from '../index';

describe('@yudaocode/univer-pdfs v1.6.203 deep-optimization suite', () => {
  it('1. renders ELLIPSE, POLYGON, arrow-head/dashed LINE, richSpans, multi-column text flow, validates variables, and round-trips pdfme v5 schemas', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({
      name: 'Shapes and Rich Spans Contract',
      metadata: {
        sampleData: {
          contractNo: 'CT-2026-8801',
          partyA: '上海张江数智科技股份有限公司',
        },
      },
    });

    // 1) ELLIPSE with dashed border
    pdf.addElement(PdfElementType.ELLIPSE, {
      name: 'sealEllipse',
      fillColor: '#eff6ff',
      strokeColor: '#2563eb',
      strokeWidth: 2,
      dashArray: [4, 2],
      transform: { left: 36, top: 36, width: 110, height: 64 },
    } as any);

    // 2) POLYGON regular hexagon + star preset vertices check
    const hexPts = resolvePolygonNormalizedPoints(undefined, 6);
    expect(hexPts).toHaveLength(6);
    expect(hexPts[0]).toEqual({ x: 0.5, y: 0 });
    const starPts = resolvePolygonNormalizedPoints(undefined, 5, 0.45);
    expect(starPts).toHaveLength(10);

    pdf.addElement(PdfElementType.POLYGON, {
      name: 'hexBadge',
      sides: 6,
      fillColor: '#fef3c7',
      strokeColor: '#d97706',
      strokeWidth: 1.8,
      transform: { left: 170, top: 36, width: 76, height: 76 },
    } as any);

    // 3) Arrow-head dashed LINE
    pdf.addElement(PdfElementType.LINE, {
      name: 'flowArrow',
      strokeColor: '#0f172a',
      strokeWidth: 1.6,
      startArrow: true,
      endArrow: true,
      dashArray: [5, 3],
      transform: { left: 270, top: 64, width: 160, height: 14 },
    } as any);

    // 4) Rich-text spans (`multiVariableText` parity) + requiredVariables
    pdf.addElement(PdfElementType.TEXT, {
      name: 'contractSummary',
      content: 'Contract {contractNo} signed by ${partyA} for ${amount}',
      requiredVariables: ['contractNo', 'partyA', 'amount'],
      richSpans: [
        { text: 'Contract ', bold: false, color: '#334155', fontSize: 11 },
        { text: '{contractNo}', bold: true, underline: true, color: '#1d4ed8', fontSize: 12 },
        { text: ' — Party A: ', italic: true, color: '#475569', fontSize: 11 },
        { text: '${partyA}', bold: true, color: '#dc2626', fontSize: 11.5 },
        { text: ' | Amount: ${amount}', bold: true, underline: true, color: '#047857', fontSize: 11.5 },
      ],
      transform: { left: 36, top: 130, width: 480, height: 48 },
    } as any);

    // 5) Multi-column text flow (`columns: 3`)
    pdf.addElement(PdfElementType.TEXT, {
      name: 'termsColumns',
      content:
        'Clause 1: Delivery shall occur within five business days.\nClause 2: Inspection period is three days upon arrival.\nClause 3: Warranty covers twelve months from acceptance.\nClause 4: Dispute resolution follows arbitration rules.\nClause 5: Electronic seal digest carries legal audit validity.\nClause 6: Duplicate copies share identical archive hash.',
      columns: 3,
      columnGapPt: 14,
      style: { fontSize: 9.5, lineHeight: 1.35, color: '#1e293b', borderColor: '#cbd5e1', borderWidth: 0.75 },
      transform: { left: 36, top: 196, width: 510, height: 96 },
    } as any);

    // Template variable validation: `amount` is missing from sampleData!
    const missingCheck = pdf.validateVariables();
    expect(missingCheck.valid).toBe(false);
    expect(missingCheck.missingVariables).toEqual(['amount']);
    expect(missingCheck.referencedVariables).toEqual(
      expect.arrayContaining(['contractNo', 'partyA', 'amount'])
    );

    const completeData = {
      contractNo: 'CT-2026-8801',
      partyA: '上海张江数智科技股份有限公司',
      amount: '¥128,000.00',
    };
    const validCheck = validatePdfTemplateVariables(pdf.save(), completeData);
    expect(validCheck.valid).toBe(true);
    expect(validCheck.missingVariables).toEqual([]);

    // Verify font subsetter collects code points inside `richSpans`
    const codePoints = collectUsedCodePointsFromPdfUnit(pdf.save(), completeData);
    expect(codePoints).toContain('张'.codePointAt(0));
    expect(codePoints).toContain('¥'.codePointAt(0));

    // Export in both default ASCII/raster mode and subset-ttf CJK vector mode
    const ttfBytes = buildMinimalTestTrueTypeFont();
    const pdfBytes = await pdf.exportPdf(completeData, {
      cjkTextMode: 'subset-ttf',
      customFontBytes: ttfBytes,
    });
    const loadedDoc = await PDFDocument.load(pdfBytes);
    expect(loadedDoc.getPageCount()).toBe(1);
    expect(pdfBytes.byteLength).toBeGreaterThan(1500);

    // Round-trip via pdfme v5 adapter (`ellipse`, `polygon`, `line`, `multiVariableText`, plus `dateTime`/`date`/`time`)
    const exportedPdfme = pdf.toPdfmeTemplate();
    const schemaTypes = exportedPdfme.schemas[0].map((s) => s.type);
    expect(schemaTypes).toEqual(['ellipse', 'polygon', 'line', 'multiVariableText', 'text']);

    // Inject pdfme v5 `dateTime`, `date`, `time`, and SVG-backed polygon schemas to verify import & re-export parity
    exportedPdfme.schemas[0].push(
      {
        name: 'signAt',
        type: 'dateTime',
        content: '2026/11/30 14:30',
        format: 'yyyy/MM/dd HH:mm',
        position: { x: 15, y: 120 },
        width: 55,
        height: 8,
      },
      {
        name: 'effectiveDate',
        type: 'date',
        content: '2026-12-01',
        format: 'yyyy-MM-dd',
        position: { x: 75, y: 120 },
        width: 40,
        height: 8,
      },
      {
        name: 'cutoffTime',
        type: 'time',
        content: '18:00',
        format: 'HH:mm',
        position: { x: 120, y: 120 },
        width: 28,
        height: 8,
      }
    );

    const reimported = fromPdfmeTemplate(exportedPdfme, { name: 'Reimported v5' });
    const rePageId = reimported.document.pageOrder[0];
    const reEls = reimported.editState.elementOrderByPage[rePageId].map(
      (id) => reimported.editState.elementsByPage[rePageId][id]
    );
    expect(reEls[0].type).toBe(PdfElementType.ELLIPSE);
    expect(reEls[1].type).toBe(PdfElementType.POLYGON);
    expect(reEls[2].type).toBe(PdfElementType.LINE);
    expect((reEls[2] as any).startArrow).toBe(true);
    expect((reEls[2] as any).endArrow).toBe(true);
    expect((reEls[3] as any).richSpans).toHaveLength(5);
    expect((reEls[4] as any).columns).toBe(3);

    const reExportedPdfme = toPdfmeTemplate(reimported);
    expect(reExportedPdfme.schemas[0].map((s) => s.type)).toEqual([
      'ellipse',
      'polygon',
      'line',
      'multiVariableText',
      'text',
      'dateTime',
      'date',
      'time',
    ]);

    univer.dispose();
  });

  it('2. paginates multi-page dynamic invoice tables with accurate per-page subtotals (本页小计), final grand total (总计), zebra stripes, and column formatting', async () => {
    // Direct formatting & summary calculation checks
    expect(
      formatPdfTableCell(12580.5, {
        id: 'c1',
        header: '单价',
        field: 'price',
        widthRatio: 1,
        format: 'currency',
        currencySymbol: '¥',
        decimals: 2,
      })
    ).toBe('¥12,580.50');

    expect(
      formatPdfTableCell(0.13, {
        id: 'c2',
        header: '税率',
        field: 'tax',
        widthRatio: 1,
        format: 'percent',
        decimals: 1,
      })
    ).toBe('13.0%');

    const columns = [
      { id: 'c1', header: '品名', field: 'name', widthRatio: 2.5, align: 'left' as const, summaryType: 'none' as const },
      { id: 'c2', header: '批次', field: 'lot', widthRatio: 1.2, align: 'center' as const, summaryType: 'count' as const },
      { id: 'c3', header: '数量', field: 'qty', widthRatio: 1, align: 'right' as const, format: 'number' as const, summaryType: 'sum' as const },
      { id: 'c4', header: '税率', field: 'taxRate', widthRatio: 1, align: 'right' as const, format: 'percent' as const, decimals: 0, summaryType: 'avg' as const },
      { id: 'c5', header: '金额', field: 'amount', widthRatio: 1.6, align: 'right' as const, format: 'currency' as const, currencySymbol: '¥', decimals: 2, summaryType: 'sum' as const },
    ];

    // 10 invoice items: amounts 100, 200, ..., 1000 (sum = 5,500), qty 1..10 (sum = 55)
    const items = Array.from({ length: 10 }, (_, idx) => ({
      name: `工业伺服电机 M${idx + 1}`,
      lot: `L26-${idx + 1}`,
      qty: idx + 1,
      taxRate: 0.13,
      amount: (idx + 1) * 100,
    }));

    const summaryAll = computePdfTableSummaryRow(
      items.map((it) => [it.name, it.lot, it.qty, it.taxRate, it.amount]),
      columns,
      '总计'
    );
    expect(summaryAll).toEqual(['总计', '10', '55', '13%', '¥5,500.00']);

    // Build a 240x140mm invoice where the table height is 144pt:
    // headerHeight = 24pt, rowHeight = 20pt -> (144 - 24) / 20 = 6 body row slots per page!
    // With showPageSubtotal=true (1 slot) and showGrandTotal=true (1 slot on final page):
    // - Page 1: 5 data rows (items 1..5, qty=15, amount=¥1,500.00) + 1 本页小计 = 6 slots
    // - Page 2: remaining 5 > maxDataFinal (4), so takes 4 data rows (items 6..9, qty=30, amount=¥3,000.00) + 1 本页小计 = 5 slots
    // - Page 3: final 1 data row (item 10, qty=10, amount=¥1,000.00) + 1 本页小计 + 1 总计 = 3 slots
    const snap = createDefaultPdfUnitData({
      name: 'Multi-Page Dynamic Invoice',
      document: {
        pageSize: { ...PDF_PAGE_PRESETS.INVOICE_240_140 },
        pages: {
          p1: { id: 'p1', title: 'Invoice Page', backgroundColor: '#ffffff' },
        },
        pageOrder: ['p1'],
      },
    });

    const tableEl = {
      id: 'tbl-inv',
      type: PdfElementType.TABLE as const,
      name: '销售明细',
      bindingField: 'items',
      columns,
      headerHeight: 24,
      rowHeight: 20,
      zebraStripeColor: '#f1f5f9',
      showPageSubtotal: true,
      pageSubtotalLabel: '本页小计',
      showGrandTotal: true,
      grandTotalLabel: '总计',
      transform: { left: 24, top: 56, width: 620, height: 144 },
    };

    snap.editState.elementsByPage.p1 = {
      hdr: {
        id: 'hdr',
        type: PdfElementType.TEXT,
        content: 'Sales Voucher - Page {{page}} / {{totalPages}}',
        transform: { left: 24, top: 18, width: 320, height: 22 },
      },
      'tbl-inv': tableEl,
    };
    snap.editState.elementOrderByPage.p1 = ['hdr', 'tbl-inv'];

    const rawMatrix = items.map((it) => [it.name, it.lot, it.qty, it.taxRate, it.amount]);
    const chunks = paginatePdfTableRows(tableEl, rawMatrix, snap.document.pageSize.height);
    expect(chunks).toHaveLength(3);

    // Page 1 subtotal sums ONLY items 1..5
    expect(chunks[0].rows).toHaveLength(5);
    expect(chunks[0].subtotalRow).toEqual(['本页小计', '5', '15', '13%', '¥1,500.00']);
    expect(chunks[0].grandTotalRow).toBeUndefined();

    // Page 2 subtotal sums ONLY items 6..9
    expect(chunks[1].rows).toHaveLength(4);
    expect(chunks[1].subtotalRow).toEqual(['本页小计', '4', '30', '13%', '¥3,000.00']);
    expect(chunks[1].grandTotalRow).toBeUndefined();

    // Page 3 subtotal sums ONLY item 10, while grandTotalRow sums ALL 10 items!
    expect(chunks[2].rows).toHaveLength(1);
    expect(chunks[2].subtotalRow).toEqual(['本页小计', '1', '10', '13%', '¥1,000.00']);
    expect(chunks[2].grandTotalRow).toEqual(['总计', '10', '55', '13%', '¥5,500.00']);

    // Export real PDF bytes in cid-vector mode and verify 3 physical pages are emitted
    const exportedBytes = await exportPdfBytes(snap, { items }, { cjkTextMode: 'cid-vector' });
    const pdfDoc = await PDFDocument.load(exportedBytes);
    expect(pdfDoc.getPageCount()).toBe(3);
  });

  it('3. applies needle-printer hardware offset without mutating snapshot, generates 1mm/5mm/10mm calibration grid PDF, and distributes 3+ elements with Undo/Redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Needle Printer Calibration & Distribution' });
    pdf.setPageSize(PDF_PAGE_PRESETS.INVOICE_240_140);
    const pageId = pdf.getDocument().pageOrder[0];

    // Add 4 unequally spaced elements for horizontal & vertical equal-gap distribution
    const boxes = [
      { left: 20, top: 30, width: 40, height: 20 },
      { left: 75, top: 58, width: 50, height: 20 },
      { left: 190, top: 92, width: 30, height: 20 },
      { left: 320, top: 210, width: 40, height: 20 },
    ];
    for (let i = 0; i < boxes.length; i++) {
      pdf.addElement(PdfElementType.TEXT, {
        fieldKey: `box_${i + 1}`,
        content: `Box ${i + 1}`,
        transform: boxes[i],
      } as any);
    }

    const ids = pdf.save().editState.elementOrderByPage[pageId];
    expect(ids).toHaveLength(4);

    const sel = univer.__getInjector().get(IPdfSelectionService);
    // Distributing fewer than 3 elements must safely return false
    sel.selectElements([ids[0], ids[1]]);
    expect(pdf.distributeElements('horizontal')).toBe(false);

    // Select all 4 elements -> distribute horizontally!
    // minLeft = 20, maxRight = 320 + 40 = 360, totalWidth = 40+50+30+40 = 160
    // span - totalWidth = 340 - 160 = 180 -> equal gap = 180 / 3 = 60pt!
    sel.selectElements(ids);
    expect(pdf.distributeElements('horizontal')).toBe(true);

    let snap = pdf.save();
    const distributedLefts = ids.map((id) => snap.editState.elementsByPage[pageId][id].transform.left);
    expect(distributedLefts[0]).toBeCloseTo(20, 2);
    expect(distributedLefts[1]).toBeCloseTo(20 + 40 + 60, 2); // 120
    expect(distributedLefts[2]).toBeCloseTo(120 + 50 + 60, 2); // 230
    expect(distributedLefts[3]).toBeCloseTo(230 + 30 + 60, 2); // 320

    // Undo restores exact original positions!
    await univerAPI.undo();
    snap = pdf.save();
    expect(snap.editState.elementsByPage[pageId][ids[1]].transform.left).toBe(75);
    expect(snap.editState.elementsByPage[pageId][ids[2]].transform.left).toBe(190);

    // Redo re-applies equal horizontal distribution!
    await univerAPI.redo();
    snap = pdf.save();
    expect(snap.editState.elementsByPage[pageId][ids[1]].transform.left).toBeCloseTo(120, 2);

    // Vertical equal-gap distribution via CommandService
    // minTop = 30, maxBottom = 210 + 20 = 230, totalHeight = 80 -> gap = (200 - 80) / 3 = 40pt!
    expect(
      univerAPI.syncExecuteCommand(DistributeSelectedPdfElementsCommand.id, {
        direction: 'vertical',
      })
    ).toBe(true);
    snap = pdf.save();
    const distributedTops = ids.map((id) => snap.editState.elementsByPage[pageId][id].transform.top);
    expect(distributedTops).toEqual([30, 90, 150, 210]);

    // Hardware printer offset compensation (`printerOffsetXMm: 5`, `printerOffsetYMm: 3`)
    const baselinePdf = await pdf.exportInteractiveFormPdf();
    const shiftedPdf = await pdf.exportPdf(undefined, {
      interactiveForm: true,
      printerOffsetXMm: 5,
      printerOffsetYMm: 3,
    });

    const baseDoc = await PDFDocument.load(baselinePdf);
    const shiftedDoc = await PDFDocument.load(shiftedPdf);
    const baseRect = baseDoc.getForm().getTextField('box_1').acroField.getWidgets()[0].getRectangle();
    const shiftedRect = shiftedDoc.getForm().getTextField('box_1').acroField.getWidgets()[0].getRectangle();

    expect(shiftedRect.x - baseRect.x).toBeCloseTo(mmToPt(5), 2);
    expect(baseRect.y - shiftedRect.y).toBeCloseTo(mmToPt(3), 2);

    // Design snapshot remains 100% untouched by printerOffsetXMm / printerOffsetYMm!
    expect(pdf.save().editState.elementsByPage[pageId][ids[0]].transform).toMatchObject({
      left: 20,
      top: 30,
    });

    // Silent Print forwards printerOffsetXMm / printerOffsetYMm cleanly
    const mockPrintFetch = vi.fn(async (_url: string, init?: RequestInit) => {
      const payload = JSON.parse(String(init?.body || '{}'));
      expect(payload.printerOffsetXMm).toBe(2.5);
      expect(payload.printerOffsetYMm).toBe(-1.5);
      return {
        ok: true,
        status: 200,
        statusText: 'OK',
        json: async () => ({ jobId: 'OFFSET-JOB-1' }),
      } as unknown as Response;
    });
    univerAPI.setPdfIoAdapter(
      createHttpSilentPrintAdapter({
        endpoint: 'http://127.0.0.1:18000/print',
        fetchImpl: mockPrintFetch as any,
      })
    );
    const spRes = await pdf.silentPrint({
      printerName: 'EPSON-LQ-730K',
      printerOffsetXMm: 2.5,
      printerOffsetYMm: -1.5,
    });
    expect(spRes.jobId).toBe('OFFSET-JOB-1');
    expect(mockPrintFetch).toHaveBeenCalledTimes(1);

    // Calibration Grid PDF (`exportCalibrationGridPdfBytes` & `pdf.exportCalibrationGridPdf()`)
    const calBytes = await pdf.exportCalibrationGridPdf();
    const calDoc = await PDFDocument.load(calBytes);
    expect(calDoc.getPageCount()).toBe(1);
    const calSize = calDoc.getPage(0).getSize();
    expect(ptToMm(calSize.width)).toBeCloseTo(240, 0);
    expect(ptToMm(calSize.height)).toBeCloseTo(140, 0);

    const a4CalBytes = await exportCalibrationGridPdfBytes();
    const a4CalDoc = await PDFDocument.load(a4CalBytes);
    expect(a4CalDoc.getPage(0).getWidth()).toBeCloseTo(PDF_PAGE_PRESETS.A4.width, 1);

    univer.dispose();
  });

  it('4. computes FIPS 180-4 SHA-256 digests in pure TS and signs/verifies tamper-evident PDF audit seals', async () => {
    // 1) Standard NIST FIPS 180-4 SHA-256 test vectors
    expect(sha256HexSync('')).toBe('e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855');
    expect(sha256HexSync('abc')).toBe('ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad');
    expect(sha256HexSync('abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq')).toBe(
      '248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1'
    );
    const cjkSample = '电子会计档案防篡改哈希核验-2026';
    expect(await sha256Hex(cjkSample)).toBe(sha256HexSync(cjkSample));

    // Canonical JSON key ordering determinism
    expect(canonicalJsonStringify({ b: 2, a: { y: true, x: 1 } })).toBe(
      canonicalJsonStringify({ a: { x: 1, y: true }, b: 2 })
    );

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Electronic Audit Voucher' });
    pdf.addElement(PdfElementType.TEXT, {
      content: 'Voucher No: ${voucherNo} | Total: ${total}',
      transform: { left: 40, top: 48, width: 320, height: 28 },
    });

    // Unsigned PDF returns signed: false
    const unsignedBytes = await pdf.exportPdf({ voucherNo: 'V-2026-009', total: '¥98,500.00' });
    const unsignedCheck = await pdf.verifySignedPdf(unsignedBytes);
    expect(unsignedCheck).toEqual({
      signed: false,
      validSignatureStructure: false,
    });

    // Sign PDF via FPdf.exportSignedPdf (and verify alias `signPdfWithAuditDigest` / `verifyPdfAuditDigest`)
    const sealResult = await pdf.exportSignedPdf(
      {
        signer: '财务稽核主管·陈工',
        organization: '上海云原生数智中心',
        reason: '月度结算凭证归档签章',
        signedAt: '2026-11-30T16:00:00.000Z',
      },
      { voucherNo: 'V-2026-009', total: '¥98,500.00' }
    );

    expect(sealResult.digestHex).toMatch(/^[0-9a-f]{64}$/);
    expect(sealResult.signedAt).toBe('2026-11-30T16:00:00.000Z');

    const verified = await verifyPdfAuditSeal(sealResult.pdfBytes);
    expect(verified).toEqual({
      signed: true,
      validSignatureStructure: true,
      signer: '财务稽核主管·陈工',
      organization: '上海云原生数智中心',
      reason: '月度结算凭证归档签章',
      signedAt: '2026-11-30T16:00:00.000Z',
      digestHex: sealResult.digestHex,
    });

    // Verify aliases `signPdfWithAuditDigest` & `verifyPdfAuditDigest` produce identical deterministic digest for same signedAt
    const aliasSealed = await signPdfWithAuditDigest(
      pdf.save(),
      { voucherNo: 'V-2026-009', total: '¥98,500.00' },
      {
        signer: '财务稽核主管·陈工',
        organization: '上海云原生数智中心',
        reason: '月度结算凭证归档签章',
        signedAt: '2026-11-30T16:00:00.000Z',
      }
    );
    expect(aliasSealed.digestHex).toBe(sealResult.digestHex);
    expect((await verifyPdfAuditDigest(aliasSealed.pdfBytes)).validSignatureStructure).toBe(true);

    // Tamper Test A: Alter page content stream after signing -> must fail verification!
    const tamperedContentDoc = await PDFDocument.load(sealResult.pdfBytes);
    tamperedContentDoc.getPage(0).drawText('UNAUTHORIZED MODIFICATION', { x: 40, y: 400, size: 14 });
    const tamperedContentBytes = await tamperedContentDoc.save({ updateFieldAppearances: false });
    const tamperedContentVerify = await verifyPdfAuditSeal(tamperedContentBytes);
    expect(tamperedContentVerify.signed).toBe(true);
    expect(tamperedContentVerify.validSignatureStructure).toBe(false);

    // Tamper Test B: Alter PDF Author metadata after signing -> must fail verification!
    const tamperedMetaDoc = await PDFDocument.load(sealResult.pdfBytes);
    tamperedMetaDoc.setAuthor('Forged Signer');
    const tamperedMetaBytes = await tamperedMetaDoc.save({ updateFieldAppearances: false });
    const tamperedMetaVerify = await verifyPdfAuditSeal(tamperedMetaBytes);
    expect(tamperedMetaVerify.signed).toBe(true);
    expect(tamperedMetaVerify.validSignatureStructure).toBe(false);

    // Verify direct `exportSignedPdfWithAuditSeal` with `stampAuditFooter: false`
    const noFooterSealed = await exportSignedPdfWithAuditSeal(
      pdf.save(),
      { voucherNo: 'V-2026-009', total: '¥98,500.00' },
      {
        signer: 'Audit Bot',
        stampAuditFooter: false,
        signedAt: '2026-11-30T16:00:00.000Z',
      }
    );
    expect((await verifyPdfAuditSeal(noFooterSealed.pdfBytes)).validSignatureStructure).toBe(true);

    univer.dispose();
  });
});
