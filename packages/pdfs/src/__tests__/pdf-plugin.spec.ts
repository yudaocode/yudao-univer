import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  AlignSelectedPdfElementsCommand,
  computeAutoFitFontSize,
  createDefaultPdfUnitData,
  exportBatchPdfBytes,
  exportPdfBytes,
  fromPdfmeTemplate,
  inspectPdfExportCapabilities,
  IPdfSelectionService,
  normalizeBarcodePayloadForFormat,
  PDF_PAGE_PRESETS,
  PdfElementType,
  PdfIoTargetError,
  toPdfmeTemplate,
  UniverPdfsPlugin,
} from '../index';

describe('@yudaocode/univer-pdfs core plugin & facade', () => {
  it('registers UniverPdfsPlugin, creates UNIVER_PDF unit via FUniver, and supports undo/redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const pdf = univerAPI.createPdf({ name: 'Sales Order Template' });

    expect(pdf.getName()).toBe('Sales Order Template');
    expect(univerAPI.getActivePdf()?.getId()).toBe(pdf.getId());

    const doc = pdf.getDocument();
    expect(doc.pageOrder.length).toBe(1);
    const pageId = doc.pageOrder[0];

    // Add text element
    pdf.addElement(PdfElementType.TEXT, {
      content: 'Order: ${order.no}',
      bindingField: 'order.no',
      transform: { left: 50, top: 40, width: 200, height: 28 },
    });

    let saved = pdf.save();
    expect(saved.editState.elementOrderByPage[pageId].length).toBe(1);
    const elId = saved.editState.elementOrderByPage[pageId][0];

    // Update element position
    pdf.updateElement(elId, {
      transform: { left: 100, top: 80, width: 200, height: 28 },
    });
    saved = pdf.save();
    expect(saved.editState.elementsByPage[pageId][elId].transform.left).toBe(100);

    // Undo move -> reverts to left: 50
    await univerAPI.undo();
    saved = pdf.save();
    expect(saved.editState.elementsByPage[pageId][elId].transform.left).toBe(50);

    // Redo move -> restores left: 100
    await univerAPI.redo();
    saved = pdf.save();
    expect(saved.editState.elementsByPage[pageId][elId].transform.left).toBe(100);

    // Align element to page center
    const selectionService = univer.__getInjector().get(IPdfSelectionService);
    selectionService.selectElements([elId]);
    univerAPI.syncExecuteCommand(AlignSelectedPdfElementsCommand.id, { mode: 'center' });
    saved = pdf.save();
    expect(saved.editState.elementsByPage[pageId][elId].transform.left).toBeCloseTo((595.28 - 200) / 2, 1);

    // Add & undo second page
    pdf.addPage({ title: 'Page 2' });
    expect(pdf.getDocument().pageOrder.length).toBe(2);
    await univerAPI.undo();
    expect(pdf.getDocument().pageOrder.length).toBe(1);

    univer.dispose();
  });

  it('converts losslessly to/from pdfme Template and exports valid PDF bytes', async () => {
    const univer = new Univer();
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({
      name: 'Invoice',
      metadata: {
        sampleData: {
          order: { no: 'SO-20261130-001' },
          items: [{ name: 'Univer Enterprise', spec: 'Annual', qty: 2, amount: '$1,200' }],
        },
      },
    });

    pdf.addElement(PdfElementType.TEXT, {
      content: 'Order No: ${order.no}',
      bindingField: 'order.no',
      transform: { left: 40, top: 40, width: 240, height: 24 },
    });
    pdf.addElement(PdfElementType.QRCODE, {
      content: 'https://univer.ai/${order.no}',
      transform: { left: 460, top: 36, width: 72, height: 72 },
    });
    pdf.addElement(PdfElementType.TABLE, {
      bindingField: 'items',
      transform: { left: 40, top: 130, width: 500, height: 120 },
    });

    const pdfme = toPdfmeTemplate(pdf.save());
    expect(pdfme.schemas.length).toBe(1);
    expect(pdfme.schemas[0].length).toBe(3);

    const roundtrip = fromPdfmeTemplate(pdfme, { name: 'Roundtrip' });
    const roundtripPageId = roundtrip.document.pageOrder[0];
    expect(roundtrip.editState.elementOrderByPage[roundtripPageId].length).toBe(3);

    const bytes = await pdf.exportPdf();
    expect(bytes.byteLength).toBeGreaterThan(500);
    // Standard PDF magic header "%PDF-"
    const header = new TextDecoder().decode(bytes.slice(0, 5));
    expect(header).toBe('%PDF-');

    univer.dispose();
  });

  it('supports pluggable backend IO hooks (exportPdf, importPdf, onSave) with default frontend fallback', async () => {
    const savedSnapshots: string[] = [];
    const customExportSpy = vi.fn(async ({ defaultExport }) => {
      // Delegate to default frontend exporter or return custom backend bytes
      const baseBytes = await defaultExport();
      expect(baseBytes.byteLength).toBeGreaterThan(100);
      return new TextEncoder().encode('%PDF-1.7-BACKEND-MOCK');
    });

    const univer = new Univer();
    univer.registerPlugin(UniverPdfsPlugin, {
      io: {
        name: 'yudao-spring-boot-mock',
        exportPdf: customExportSpy,
        onSave: ({ snapshot }) => {
          savedSnapshots.push(snapshot.name);
        },
        importPdf: async (file) => {
          const parsedSnapshot = createDefaultPdfUnitData({
            name: `Backend Parsed: ${file.name}`,
          });
          return {
            mode: 'snapshot',
            snapshot: parsedSnapshot,
          };
        },
      },
    });

    const univerAPI = FUniver.newAPI(univer);
    expect(univerAPI.getPdfIoAdapter().name).toBe('yudao-spring-boot-mock');

    const pdf = univerAPI.createPdf({ name: 'Delivery Note' });
    const exported = await pdf.exportPdf({ orderNo: 'DO-001' });
    expect(customExportSpy).toHaveBeenCalledTimes(1);
    expect(new TextDecoder().decode(exported)).toBe('%PDF-1.7-BACKEND-MOCK');

    const saveOk = await pdf.saveToHost();
    expect(saveOk).toBe(true);
    expect(savedSnapshots).toEqual(['Delivery Note']);

    // Test backend importPdf hook replacing snapshot (undoable!)
    const mockFile = new File([new Uint8Array([37, 80, 68, 70])], 'contract.pdf', {
      type: 'application/pdf',
    });
    const outcome = await pdf.importPdfFile(mockFile);
    expect(outcome.mode).toBe('snapshot');
    expect(pdf.getName()).toBe('Backend Parsed: contract.pdf');

    // Switch back to default pure frontend adapter dynamically
    univerAPI.setPdfIoAdapter({ name: 'frontend-default' });
    const pureBytes = await pdf.exportPdf();
    expect(new TextDecoder().decode(pureBytes.slice(0, 5))).toBe('%PDF-');
    expect(await pdf.saveToHost()).toBe(false);

    // Verify needle-printer 240x140mm preset + watermark + {{page}}/{{totalPages}} + strip base PDF mode
    const invoiceSnap = createDefaultPdfUnitData({
      name: 'Needle Invoice',
      metadata: {
        watermarkText: 'INTERNAL-COPY',
        excludeBasePdfOnExport: true,
        startPageNumber: 2,
      },
    });
    invoiceSnap.document.pageSize = PDF_PAGE_PRESETS.INVOICE_240_140;
    const pid = invoiceSnap.document.pageOrder[0];
    invoiceSnap.editState.elementsByPage[pid]['p-num'] = {
      id: 'p-num',
      type: PdfElementType.TEXT,
      content: 'Page {{page}} / {{totalPages}}',
      transform: { left: 20, top: 20, width: 140, height: 20 },
    };
    invoiceSnap.editState.elementOrderByPage[pid].push('p-num');
    const invoicePdf = await exportPdfBytes(invoiceSnap);
    expect(invoicePdf.byteLength).toBeGreaterThan(400);
    expect(new TextDecoder().decode(invoicePdf.slice(0, 5))).toBe('%PDF-');

    univer.dispose();
  });

  it('supports v0.3.0 pdfme & Pro parity: interactive Form widgets (Checkbox/RadioGroup/Select), 6 barcode symbologies, SVG, autoFitFontSize, Batch Mail-Merge PDF, and Version History', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const pdf = univerAPI.createPdf({ name: 'Waybill Form & Batch Print' });
    pdf.setInteractionMode('form');
    expect(pdf.getInteractionMode()).toBe('form');

    pdf.addElement(PdfElementType.TEXT, {
      fieldKey: 'receiverAddress',
      bindingField: 'receiverAddress',
      content: '上海市浦东新区张江高科技园区科苑路88号芋道研发大楼A座18层',
      autoFitFontSize: true,
      minFontSize: 7,
      style: { fontSize: 14 },
      transform: { left: 40, top: 40, width: 120, height: 24 },
    } as any);

    pdf.addElement(PdfElementType.CHECKBOX, {
      fieldKey: 'insured',
      label: '保价运输',
      checked: true,
      transform: { left: 40, top: 80, width: 100, height: 22 },
    } as any);

    pdf.addElement(PdfElementType.RADIO_GROUP, {
      fieldKey: 'shipMethod',
      options: ['次日达', '陆运标快'],
      value: '次日达',
      transform: { left: 160, top: 80, width: 180, height: 24 },
    } as any);

    pdf.addElement(PdfElementType.SELECT, {
      fieldKey: 'invoiceKind',
      options: ['专票13%', '普票6%'],
      value: '专票13%',
      transform: { left: 360, top: 80, width: 140, height: 24 },
    } as any);

    pdf.addElement(PdfElementType.BARCODE, {
      name: 'ean13Code',
      content: '6901234567892',
      barcodeFormat: 'EAN13',
      transform: { left: 40, top: 120, width: 160, height: 50 },
    } as any);

    pdf.addElement(PdfElementType.SVG, {
      name: 'sealSvg',
      svgContent: '<svg viewBox="0 0 32 32"><circle cx="16" cy="16" r="14"/></svg>',
      transform: { left: 240, top: 120, width: 44, height: 44 },
    } as any);

    // 1. Auto-fit dynamic font shrinks 14pt down to fit narrow 120x24pt box!
    const fittedFs = computeAutoFitFontSize(
      '上海市浦东新区张江高科技园区科苑路88号芋道研发大楼A座18层',
      120,
      24,
      14,
      7
    );
    expect(fittedFs).toBeLessThan(14);
    expect(fittedFs).toBeGreaterThanOrEqual(7);

    // 2. Barcode payload normalization across all industrial formats
    expect(normalizeBarcodePayloadForFormat('6901234567899', 'EAN13')).toHaveLength(12);
    expect(normalizeBarcodePayloadForFormat('69012345', 'EAN8')).toHaveLength(7);
    expect(normalizeBarcodePayloadForFormat('012345678905', 'UPC')).toHaveLength(11);
    expect(normalizeBarcodePayloadForFormat('10012345678902', 'ITF14')).toHaveLength(13);

    // 3. Extract & Fill PDF Form Values + Version History
    expect(pdf.getFormValues()).toMatchObject({
      insured: true,
      shipMethod: '次日达',
      invoiceKind: '专票13%',
    });
    const v1 = pdf.saveVersion('初始面单表单');
    expect(v1?.id).toBeTruthy();

    expect(
      pdf.fillFormValues({
        insured: false,
        shipMethod: '陆运标快',
        invoiceKind: '普票6%',
      })
    ).toBe(true);
    expect(pdf.getFormValues()).toMatchObject({
      insured: false,
      shipMethod: '陆运标快',
      invoiceKind: '普票6%',
    });

    // 4. Lossless pdfme roundtrip for EAN13, SVG, Checkbox, RadioGroup, Select, and dynamicFontSize!
    const pdfmeTpl = pdf.toPdfmeTemplate();
    const typesInPdfme = pdfmeTpl.schemas[0].map((s) => s.type);
    expect(typesInPdfme).toEqual(
      expect.arrayContaining(['text', 'checkbox', 'radioGroup', 'select', 'ean13', 'svg'])
    );
    expect(pdfmeTpl.schemas[0][0].dynamicFontSize).toBeTruthy();

    const roundtripped = fromPdfmeTemplate(pdfmeTpl);
    const rtPage = roundtripped.document.pageOrder[0];
    expect(roundtripped.editState.elementOrderByPage[rtPage].length).toBe(6);

    // 5. Batch Multi-Record Mail-Merge PDF Export: 4 records × 1-page template -> single 4-page PDF!
    const batchBytes = await exportBatchPdfBytes(pdf.save(), [
      { receiverAddress: '北京海淀软件园1号', insured: true },
      { receiverAddress: '上海张江高科2号', insured: false },
      { receiverAddress: '深圳南山科技园3号', insured: true },
      { receiverAddress: '杭州未来科技城4号', insured: true },
    ]);
    const loadedBatchDoc = await PDFDocument.load(batchBytes);
    expect(loadedBatchDoc.getPageCount()).toBe(4);

    // 6. Restore milestone version
    expect(pdf.restoreVersion(v1!.id)).toBe(true);
    expect(pdf.getFormValues().insured).toBe(true);

    // 7. Dual-target per-operation IO (`browser` vs `server`) + Zero Silent Fallback
    expect(inspectPdfExportCapabilities(pdf.save()).snapshotByteSize).toBeGreaterThan(100);
    await expect(pdf.exportPdf(undefined, { target: 'server' })).rejects.toThrow(PdfIoTargetError);

    const srvPdfExport = vi.fn(async () => new TextEncoder().encode('%PDF-1.7-OPENPDF'));
    univerAPI.setPdfIoAdapter({ name: 'openpdf-backend', exportPdf: srvPdfExport });
    expect(pdf.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    expect(new TextDecoder().decode(await pdf.exportPdf(undefined, { target: 'server' }))).toBe(
      '%PDF-1.7-OPENPDF'
    );
    const localPdf = await pdf.exportPdf(undefined, { target: 'browser' });
    expect(new TextDecoder().decode(localPdf.slice(0, 5))).toBe('%PDF-');
    expect(srvPdfExport).toHaveBeenCalledTimes(1);

    univer.dispose();
  });
});
