import { ICommandService, IUniverInstanceService, LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFString } from 'pdf-lib';
import { describe, expect, it, vi } from 'vitest';
import {
  AddPdfElementCommand,
  createDefaultPdfUnitData,
  ImportPdfSourceCommand,
  importPdfSource,
  IPdfIoService,
  PdfElementType,
  PdfImportError,
  PdfIoService,
  PdfIoTargetError,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  UniverPdfsPlugin,
} from '../index';

function makePdfFile(bytes: Uint8Array, name = 'sample.pdf', type = 'application/pdf'): File {
  return new File([bytes.slice().buffer as ArrayBuffer], name, { type });
}

describe('@yudaocode/univer-pdfs unified IO capabilities & non-mutating staged import', () => {
  it('resolves defaultIoTarget and per-format capabilities across auto, browser, and server configurations', async () => {
    const io = new PdfIoService();

    // 1) Pure browser defaults (`defaultIoTarget === 'auto'`)
    expect(io.getDefaultIoTarget()).toBe('auto');
    const initialCaps = io.getIoCapabilities();
    expect(initialCaps.defaultIoTarget).toBe('auto');
    expect(initialCaps.recommendedDefaultTarget).toBe('browser');
    expect(initialCaps.formats.import.pdf).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(initialCaps.formats.import.json).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(initialCaps.formats.export.pdf).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(initialCaps.formats.export.json).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });

    // 2) Server adapter attached (`auto` prefers server only for server-supported formats)
    const serverImport = vi.fn(async () => createDefaultPdfUnitData({ id: 'srv-snap', name: 'Server Parsed' }));
    const serverExport = vi.fn(async () => new TextEncoder().encode('%PDF-1.7-SERVER'));
    io.setAdapter({
      name: 'enterprise-pdf-server',
      importPdf: serverImport,
      exportPdf: serverExport,
    });

    const autoWithServerCaps = io.getIoCapabilities();
    expect(autoWithServerCaps.recommendedDefaultTarget).toBe('server');
    expect(autoWithServerCaps.formats.import.pdf).toEqual({
      browser: true,
      server: true,
      defaultTarget: 'server',
    });
    expect(autoWithServerCaps.formats.import.json).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });
    expect(autoWithServerCaps.formats.export.pdf).toEqual({
      browser: true,
      server: true,
      defaultTarget: 'server',
    });
    expect(autoWithServerCaps.formats.export.json).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });

    // 3) Explicit `serverFormats` & `browserFormats` + `setDefaultIoTarget('browser')`
    io.patchAdapter({
      browserFormats: { import: ['pdf', 'json'], export: ['pdf'] },
      serverFormats: { import: ['pdf', 'json'], export: ['pdf', 'json'] },
    });
    expect(io.getIoCapabilities().formats.import.json).toEqual({
      browser: true,
      server: true,
      defaultTarget: 'server',
    });
    expect(io.getIoCapabilities().formats.export.json).toEqual({
      browser: false,
      server: true,
      defaultTarget: 'server',
    });

    io.setDefaultIoTarget('browser');
    expect(io.getDefaultIoTarget()).toBe('browser');
    const pinnedBrowserCaps = io.getIoCapabilities();
    expect(pinnedBrowserCaps.defaultIoTarget).toBe('browser');
    expect(pinnedBrowserCaps.recommendedDefaultTarget).toBe('browser');
    expect(pinnedBrowserCaps.formats.import.pdf.defaultTarget).toBe('browser');
    expect(pinnedBrowserCaps.formats.export.pdf.defaultTarget).toBe('browser');

    // Default `exportPdf` without explicit target honors `defaultIoTarget: 'browser'`
    const snap = createDefaultPdfUnitData({ id: 'u-browser-pinned', name: 'Browser Pinned' });
    const browserExported = await io.exportPdf({ unitId: snap.id, snapshot: snap });
    expect(serverExport).not.toHaveBeenCalled();
    expect(new TextDecoder().decode(browserExported.slice(0, 5))).toBe('%PDF-');

    // 4) `UniverPdfsPlugin` `config.defaultIoTarget = 'server'` without server adapter -> zero silent fallback
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin, { defaultIoTarget: 'server' });
    const pluginIo = univer.__getInjector().get(IPdfIoService);
    expect(pluginIo.getDefaultIoTarget()).toBe('server');
    expect(pluginIo.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    expect(pluginIo.getIoCapabilities().formats.import.pdf.defaultTarget).toBe('server');
    expect(pluginIo.getIoCapabilities().formats.export.pdf.defaultTarget).toBe('server');
    await expect(pluginIo.exportPdf({ unitId: snap.id, snapshot: snap })).rejects.toThrow(PdfIoTargetError);

    univer.dispose();
    io.dispose();
  });

  it('detects AcroForm fields, embedded JavaScript, and active annotations in importPdfSource warnings', async () => {
    const doc = await PDFDocument.create();
    const page1 = doc.addPage([420, 595]);
    doc.addPage([595, 842]);

    const form = doc.getForm();
    const f1 = form.createTextField('invoiceCode');
    f1.addToPage(page1, { x: 40, y: 500, width: 140, height: 22 });
    const f2 = form.createCheckBox('verifiedFlag');
    f2.addToPage(page1, { x: 40, y: 460, width: 18, height: 18 });

    // Inject catalog `/OpenAction` JavaScript action
    const jsAction = doc.context.obj({
      Type: 'Action',
      S: 'JavaScript',
      JS: PDFString.of('app.alert("untrusted");'),
    });
    doc.catalog.set(PDFName.of('OpenAction'), doc.context.register(jsAction));

    // Inject active non-widget page annotation (`/Highlight`)
    const highlightAnnot = doc.context.obj({
      Type: 'Annot',
      Subtype: 'Highlight',
      Rect: [PDFNumber.of(40), PDFNumber.of(400), PDFNumber.of(180), PDFNumber.of(420)],
    });
    const existingAnnots = page1.node.lookupMaybe(PDFName.of('Annots'), PDFArray) ?? doc.context.obj([]);
    existingAnnots.push(doc.context.register(highlightAnnot));
    page1.node.set(PDFName.of('Annots'), existingAnnots);

    const pdfBytes = await doc.save();
    const imported = await importPdfSource(pdfBytes, { fileName: 'complex-contract.pdf' });

    expect(imported.mode).toBe('overlay');
    expect(imported.pageSizes).toHaveLength(2);
    expect(imported.warnings).toBeDefined();
    const byCode = new Map((imported.warnings ?? []).map((w) => [w.code, w]));
    expect(byCode.get('ACROFORM_FIELDS_DETECTED')?.count).toBe(2);
    expect(byCode.get('EMBEDDED_JAVASCRIPT_DETECTED')?.count).toBe(1);
    expect(byCode.get('ACTIVE_ANNOTATIONS_DETECTED')?.count).toBe(1);
  });

  it('stages overlay & snapshot imports via importPdfWithReport without mutating the live unit and normalizes adapter outputs', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const injector = univer.__getInjector();
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const ioService = injector.get(IPdfIoService);

    const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'live-pdf-unit', name: 'Live Designer Unit' }
    );
    const initialPageId = unit.getPageOrder()[0];
    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: unit.getUnitId(),
      pageId: initialPageId,
      elementType: PdfElementType.TEXT,
      element: {
        id: 'el-keep-1',
        content: 'Overlay Header Kept',
        transform: { left: 36, top: 36, width: 180, height: 28, angle: 0 },
      } as any,
    });

    const revBeforeImport = unit.getRev();
    const snapBeforeImport = unit.save();

    // 1) Browser staged `overlay` import with 2 pages + AcroForm warning
    const pdfDoc = await PDFDocument.create();
    const p1 = pdfDoc.addPage([500, 700]);
    pdfDoc.addPage([600, 800]);
    const tf = pdfDoc.getForm().createTextField('serialNo');
    tf.addToPage(p1, { x: 20, y: 600, width: 120, height: 20 });
    const twoPageBytes = await pdfDoc.save();
    const overlayFile = makePdfFile(twoPageBytes, 'waybill-2p.pdf');

    const overlayReport = await ioService.importPdfWithReport(overlayFile, {
      unitId: unit.getUnitId(),
      target: 'browser',
    });

    // Live unit MUST remain 100% untouched!
    expect(unit.getRev()).toBe(revBeforeImport);
    expect(unit.save()).toEqual(snapBeforeImport);
    expect(unit.getPageOrder()).toHaveLength(1);
    expect(unit.save().sourceDocumentRef).toBeUndefined();

    // Candidate snapshot in report preserves existing overlay element on page 1 and resizes/adds page 2
    expect(overlayReport.executedBy).toBe('browser');
    expect(overlayReport.fileName).toBe('waybill-2p.pdf');
    expect(overlayReport.outcome.mode).toBe('overlay');
    expect(overlayReport.warnings.some((w) => w.code === 'ACROFORM_FIELDS_DETECTED')).toBe(true);
    expect(overlayReport.snapshot.sourceDocumentRef?.fileName).toBe('waybill-2p.pdf');
    expect(overlayReport.snapshot.document.pageOrder).toHaveLength(2);
    expect(overlayReport.snapshot.document.pageOrder[0]).toBe(initialPageId);
    expect(overlayReport.snapshot.document.pages[initialPageId].pageSize).toMatchObject({
      width: 500,
      height: 700,
    });
    const secondPageId = overlayReport.snapshot.document.pageOrder[1];
    expect(overlayReport.snapshot.document.pages[secondPageId].pageSize).toMatchObject({
      width: 600,
      height: 800,
    });
    expect(overlayReport.snapshot.editState.elementsByPage[initialPageId]['el-keep-1']).toBeDefined();

    // Confirming via ImportPdfSourceCommand mutates unit to match candidate structure
    if (overlayReport.outcome.mode === 'overlay') {
      commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
        unitId: unit.getUnitId(),
        sourceDocumentRef: overlayReport.outcome.sourceDocumentRef,
        pageSizes: overlayReport.outcome.pageSizes,
      });
    }
    expect(unit.getPageOrder()).toHaveLength(2);
    expect(unit.getElement(initialPageId, 'el-keep-1')).toBeDefined();

    // 2) Server staged `snapshot` import supporting `{ snapshot, warnings }` and raw `IPdfUnitData`
    const parsedServerSnap = createDefaultPdfUnitData({
      id: 'server-parsed-id',
      name: 'Server Reconstructed',
    });
    ioService.setAdapter({
      name: 'mock-server-parser',
      importPdf: async () => ({
        snapshot: parsedServerSnap,
        warnings: [
          '部分嵌入字体已映射为标准中文字体',
          { code: 'VECTOR_PATH_SIMPLIFIED', message: '复杂矢量路径已简化', count: 4 },
        ],
      }),
    });

    const revBeforeServerStage = unit.getRev();
    const serverReport = await ioService.importPdfWithReport(overlayFile, {
      unitId: unit.getUnitId(),
      target: 'server',
    });

    expect(unit.getRev()).toBe(revBeforeServerStage);
    expect(unit.getName()).toBe('Live Designer Unit');
    expect(serverReport.executedBy).toBe('server');
    expect(serverReport.outcome.mode).toBe('snapshot');
    expect(serverReport.snapshot.name).toBe('Server Reconstructed');
    expect(serverReport.warnings).toEqual([
      { code: 'IMPORT_WARNING_1', message: '部分嵌入字体已映射为标准中文字体' },
      { code: 'VECTOR_PATH_SIMPLIFIED', message: '复杂矢量路径已简化', count: 4 },
    ]);

    // Mutating report.snapshot does not mutate original adapter object
    serverReport.snapshot.name = 'Mutated Copy';
    expect(parsedServerSnap.name).toBe('Server Reconstructed');

    // Raw `IPdfUnitData` return shape from adapter
    ioService.setAdapter({
      name: 'raw-snapshot-server',
      importPdf: async () => createDefaultPdfUnitData({ id: 'raw-1', name: 'Raw Unit Data' }),
    });
    const rawReport = await ioService.importPdfWithReport(overlayFile, {
      unitId: unit.getUnitId(),
      target: 'server',
    });
    expect(rawReport.outcome.mode).toBe('snapshot');
    expect(rawReport.snapshot.name).toBe('Raw Unit Data');

    // Confirming snapshot via ReplacePdfSnapshotCommand updates live unit
    commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
      unitId: unit.getUnitId(),
      snapshot: rawReport.snapshot,
    });
    expect(unit.getName()).toBe('Raw Unit Data');

    univer.dispose();
  });

  it('attaches suggestedFallback on both browser and server errors with zero silent fallback', async () => {
    const io = new PdfIoService();
    const snap = createDefaultPdfUnitData({ id: 'err-unit', name: 'Error Check' });
    const corruptFile = makePdfFile(new TextEncoder().encode('NOT_A_VALID_PDF'), 'broken.pdf');

    // 1) Browser import failure -> suggestedFallback === 'server', never calls server silently
    const serverImportSpy = vi.fn();
    io.setAdapter({
      name: 'failing-or-unused-server',
      importPdf: serverImportSpy,
    });
    await expect(
      io.importPdfWithReport(corruptFile, { snapshot: snap, target: 'browser' })
    ).rejects.toMatchObject({
      name: 'PdfImportError',
      code: 'INVALID_PDF_HEADER',
      suggestedFallback: 'server',
    });
    expect(serverImportSpy).not.toHaveBeenCalled();

    // 2) Server adapter runtime failure on import -> suggestedFallback === 'browser', never falls back silently
    const validDoc = await PDFDocument.create();
    validDoc.addPage([400, 400]);
    const validFile = makePdfFile(await validDoc.save(), 'valid.pdf');

    io.setAdapter({
      name: 'http-503-server',
      importPdf: async () => {
        throw new Error('HTTP 503 Service Unavailable');
      },
      exportPdf: async () => {
        throw new Error('HTTP 502 Bad Gateway');
      },
    });

    await expect(
      io.importPdfWithReport(validFile, { snapshot: snap, target: 'server' })
    ).rejects.toMatchObject({
      message: 'HTTP 503 Service Unavailable',
      suggestedFallback: 'browser',
    });

    await expect(
      io.exportPdf({ unitId: snap.id, snapshot: snap, target: 'server' })
    ).rejects.toMatchObject({
      message: 'HTTP 502 Bad Gateway',
      suggestedFallback: 'browser',
    });

    // 3) Unconfigured server target -> PdfIoTargetError with suggestedFallback === 'browser'
    io.setAdapter({ name: 'frontend-only' });
    await expect(
      io.importPdfWithReport(validFile, { snapshot: snap, target: 'server' })
    ).rejects.toMatchObject({
      name: 'PdfIoTargetError',
      code: 'SERVER_ADAPTER_NOT_CONFIGURED',
      suggestedFallback: 'browser',
    });

    io.dispose();
  });
});
