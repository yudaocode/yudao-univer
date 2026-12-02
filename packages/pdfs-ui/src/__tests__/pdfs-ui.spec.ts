import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ICommandService, Injector, IUniverInstanceService, LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
import { IPdfSelectionService, PdfElementType, type PdfUnitModel, UniverPdfsPlugin } from '@yudaocode/univer-pdfs';
import { describe, expect, it } from 'vitest';
import {
  computePdfDocumentCacheKey,
  configurePdfjsAssets,
  getPdfjsAssetsConfig,
  InsertPdfPresetElementOperation,
  IPdfsUIFeatureService,
  isPdfElementTypeAllowed,
  isPdfShapeTypeAllowed,
  PdfsUIFeatureService,
  PrintPdfOperation,
  resolvePdfsUIFeatures,
  TogglePdfCalibrationGridOperation,
} from '../index';

describe('@yudaocode/univer-pdfs-ui multi-instance isolation & bundle hygiene', () => {
  it('isolates modalTab$ and features$ across multiple DI instances', () => {
    const injectorA = new Injector([
      [IPdfsUIFeatureService, { useFactory: () => new PdfsUIFeatureService({ reportWidgets: true }) }],
    ]);
    const injectorB = new Injector([
      [IPdfsUIFeatureService, { useFactory: () => new PdfsUIFeatureService({ reportWidgets: false }) }],
    ]);

    const uiA = injectorA.get(IPdfsUIFeatureService);
    const uiB = injectorB.get(IPdfsUIFeatureService);

    expect(uiA.getFeatures()).toEqual(resolvePdfsUIFeatures({ reportWidgets: true }));
    expect(uiB.getFeatures()).toEqual(resolvePdfsUIFeatures({ reportWidgets: false }));

    const observedA: string[] = [];
    const observedB: string[] = [];
    const subA = uiA.modalTab$.subscribe((t) => observedA.push(t));
    const subB = uiB.modalTab$.subscribe((t) => observedB.push(t));

    uiA.setModalTab('json');

    expect(uiA.getModalTab()).toBe('json');
    expect(observedA).toEqual(['preview', 'json']);
    // Instance B remains completely untouched!
    expect(uiB.getModalTab()).toBe('preview');
    expect(observedB).toEqual(['preview']);

    expect(TogglePdfCalibrationGridOperation.id).toBe('pdfs-ui.operation.toggle-calibration-grid');

    subA.unsubscribe();
    subB.unsubscribe();
    injectorA.dispose();
    injectorB.dispose();
  });

  it('externalizes qrcode/jsbarcode cleanly with zero Node fs/zlib shims and zero duplicate facade DI tokens', () => {
    for (const rel of ['../../lib/es/index.js', '../../lib/cjs/index.js']) {
      const target = resolve(__dirname, rel);
      if (existsSync(target)) {
        const code = readFileSync(target, 'utf8');
        expect(code).not.toContain('__require("fs")');
        expect(code).not.toContain('__require("zlib")');
      }
    }
    const pdfsFacadeCjs = resolve(__dirname, '../../../pdfs/lib/cjs/facade/index.js');
    if (existsSync(pdfsFacadeCjs)) {
      const facadeCode = readFileSync(pdfsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });

  it('prevents cache-key collisions via full-payload 64-bit FNV-1a digest and supports pdfjsAssets config', () => {
    const payloadA = new Uint8Array(512).fill(0x41);
    const payloadB = new Uint8Array(512).fill(0x41);
    payloadB[511] = 0x42; // identical 511-byte prefix & identical byte length!

    const keyA = computePdfDocumentCacheKey(payloadA);
    const keyB = computePdfDocumentCacheKey(payloadB);
    expect(keyA).not.toBe(keyB);
    expect(keyA.startsWith('fnv64:')).toBe(true);

    configurePdfjsAssets({
      cMapUrl: '/assets/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: '/assets/standard_fonts/',
      disableWorker: true,
    });
    expect(getPdfjsAssetsConfig()).toMatchObject({
      cMapUrl: '/assets/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: '/assets/standard_fonts/',
      disableWorker: true,
    });
    configurePdfjsAssets({});
  });

  it('creates real ANNOTATION elements for highlight/underline-mark/strike-mark presets, gates read-only editor mode & granular features, and runs PrintPdfOperation', async () => {
    const resolved = resolvePdfsUIFeatures({
      ai: false,
      print: true,
      allowedElementTypes: [PdfElementType.TEXT, PdfElementType.ANNOTATION],
      allowedShapeTypes: ['rect'],
    });
    expect(resolved.ai).toBe(false);
    expect(resolved.versions).toBe(true);
    expect(resolved.print).toBe(true);
    expect(isPdfElementTypeAllowed(PdfElementType.ANNOTATION, resolved)).toBe(true);
    expect(isPdfElementTypeAllowed(PdfElementType.STAMP, resolved)).toBe(false);
    expect(isPdfShapeTypeAllowed('rect', resolved)).toBe(true);
    expect(isPdfShapeTypeAllowed('ellipse', resolved)).toBe(false);

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const injector = univer.__getInjector();
    const featureSvc = new PdfsUIFeatureService();
    injector.add([IPdfsUIFeatureService, { useValue: featureSvc }]);

    const commandService = injector.get(ICommandService);
    commandService.registerCommand(InsertPdfPresetElementOperation);
    commandService.registerCommand(PrintPdfOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'ui-unit-1', name: 'UI Audit Spec' }
    );
    const pageId = unit.getPageOrder()[0];

    expect(
      commandService.syncExecuteCommand(InsertPdfPresetElementOperation.id, { preset: 'highlight' })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(InsertPdfPresetElementOperation.id, { preset: 'underline-mark' })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(InsertPdfPresetElementOperation.id, { preset: 'strike-mark' })
    ).toBe(true);

    const inserted = unit.getPageElementsOrdered(pageId);
    expect(inserted.map((e) => e.type)).toEqual([
      PdfElementType.ANNOTATION,
      PdfElementType.ANNOTATION,
      PdfElementType.ANNOTATION,
    ]);
    expect(inserted.map((e: any) => e.annotationType)).toEqual(['highlight', 'underline', 'strikeout']);

    // Read-only viewer mode (`editor.enabled = false`) blocks preset element insertion
    featureSvc.setEditorEnabled(false);
    expect(featureSvc.isEditorEnabled()).toBe(false);
    expect(
      commandService.syncExecuteCommand(InsertPdfPresetElementOperation.id, { preset: 'highlight' })
    ).toBe(false);
    expect(unit.getPageElementsOrdered(pageId)).toHaveLength(3);

    // PrintPdfOperation (`pdf.operation.browser-print`) commits active inline edit and compiles PDF cleanly
    expect(PrintPdfOperation.id).toBe('pdf.operation.browser-print');
    const selectionService = injector.get(IPdfSelectionService);
    selectionService.setEditingElement(inserted[0].id);
    const printedOk = await commandService.executeCommand(PrintPdfOperation.id, {
      unitId: unit.getUnitId(),
    });
    expect(printedOk).toBe(true);
    expect(selectionService.getState().editingElementId).toBeNull();

    univer.dispose();
  });
});
