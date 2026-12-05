import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ICommandService, Injector, IUniverInstanceService, LocaleType, Univer, UniverInstanceType } from '@univerjs/core';
import { connectInjector } from '@univerjs/ui';
import {
  exportPdfBytes,
  createDefaultPdfUnitData,
  IPdfIoService,
  IPdfSelectionService,
  PdfElementType,
  type PdfUnitModel,
  UniverPdfsPlugin,
} from '@yudaocode/univer-pdfs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  applyStagedPdfImportToUnit,
  computePdfDocumentCacheKey,
  configurePdfjsAssets,
  executeGuardedStagedImport,
  getPdfjsAssetsConfig,
  InsertPdfPresetElementOperation,
  type IPdfModalIoErrorState,
  IPdfsUIFeatureService,
  isPdfElementTypeAllowed,
  isPdfShapeTypeAllowed,
  OpenPdfPreviewOperation,
  PdfPreviewModal,
  PdfsUIFeatureService,
  PdfUnifiedIoSection,
  PrintPdfOperation,
  resolveInitialModalIoTarget,
  resolvePdfIoModalConfig,
  resolvePdfsUIFeatures,
  TogglePdfCalibrationGridOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
  UploadBasePdfOperation,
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

  it('routes interactive UploadBasePdfOperation to PdfPreviewModal, preserves programmatic file import, and renders unified yudao-io-* UX in both pure and dataset modes', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const injector = univer.__getInjector();
    const featureSvc = new PdfsUIFeatureService({ datasetBinding: false });
    injector.add([IPdfsUIFeatureService, { useValue: featureSvc }]);

    const commandService = injector.get(ICommandService);
    commandService.registerCommand(OpenPdfPreviewOperation);
    commandService.registerCommand(UploadBasePdfOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const selectionService = injector.get(IPdfSelectionService);
    const ioService = injector.get(IPdfIoService);

    const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'modal-io-unit', name: 'Unified IO Modal Unit' }
    );

    let previewOpenValue = false;
    const subPreview = selectionService.previewOpen$.subscribe((v) => {
      previewOpenValue = v;
    });

    // 1) Interactive `UploadBasePdfOperation` without `params?.file` opens unified modal on `'import'` tab without mutating unit
    const revBefore = unit.getRev();
    expect(commandService.syncExecuteCommand(UploadBasePdfOperation.id)).toBe(true);
    expect(previewOpenValue).toBe(true);
    expect(featureSvc.getModalTab()).toBe('import');
    expect(unit.getRev()).toBe(revBefore);

    // 2) Render `<PdfPreviewModal />` in `pdfs-pure` (`datasetBinding: false`) mode -> target selector + import + export testids present!
    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });
    const ConnectedModal = connectInjector(PdfPreviewModal, injector);
    const pureHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(pureHtml).toContain('data-testid="yudao-io-modal"');
    expect(pureHtml).toContain('data-testid="yudao-io-target-browser"');
    expect(pureHtml).toContain('data-testid="yudao-io-target-server"');
    expect(pureHtml).toContain('浏览器处理');
    expect(pureHtml).toContain('服务端处理');
    expect(pureHtml).toContain('可用');
    expect(pureHtml).toContain('未接入');
    expect(pureHtml).toContain('data-testid="yudao-io-file-input"');
    expect(pureHtml).toContain('data-testid="yudao-io-pick-file"');
    expect(pureHtml).toContain('选择 PDF 导入');
    expect(pureHtml).toContain('data-testid="yudao-io-export-download"');

    // 3) Render `<PdfPreviewModal />` in `datasetBinding: true` with server adapter & `defaultIoTarget: 'server'`
    featureSvc.setFeatures({ datasetBinding: true });
    featureSvc.setModalTab('preview');
    ioService.setAdapter({
      name: 'enterprise-pdf-backend',
      defaultIoTarget: 'server',
      importPdf: async () => createDefaultPdfUnitData({ id: 'srv-1', name: 'Server Imported' }),
      exportPdf: async () => new TextEncoder().encode('%PDF-1.7'),
    });
    expect(resolveInitialModalIoTarget(ioService.getIoCapabilities(), 'preview')).toBe('server');

    const datasetHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(datasetHtml).toContain('data-testid="yudao-io-modal"');
    expect(datasetHtml).toContain('data-testid="yudao-io-target-browser"');
    expect(datasetHtml).toContain('data-testid="yudao-io-target-server"');
    expect(datasetHtml).toContain('data-testid="yudao-io-file-input"');
    expect(datasetHtml).toContain('data-testid="yudao-io-pick-file"');
    expect(datasetHtml).toContain('data-testid="yudao-io-export-download"');
    expect(datasetHtml).not.toContain('未接入');

    // 4) Staged import review (`yudao-io-staged-result`, `yudao-io-warnings`, `yudao-io-confirm-import`, `yudao-io-cancel-import`)
    //    and error banner + one-click switch retry (`yudao-io-error-banner`, `yudao-io-switch-retry`)
    const samplePdfBytes = await exportPdfBytes(
      createDefaultPdfUnitData({ id: 'src-pdf', name: 'Source PDF' })
    );
    const sampleFile = new File([samplePdfBytes.slice().buffer as ArrayBuffer], 'contract-v2.pdf', {
      type: 'application/pdf',
    });
    const stagedReport = await ioService.importPdfWithReport(sampleFile, {
      unitId: unit.getUnitId(),
      target: 'browser',
    });
    stagedReport.warnings.push({
      code: 'ACROFORM_FIELDS_DETECTED',
      message: '检测到 1 个交互式 AcroForm 表单域',
      count: 1,
    });

    const stagedAndErrorHtml = renderToStaticMarkup(
      React.createElement(PdfUnifiedIoSection, {
        ioTarget: 'server',
        browserAvailable: true,
        serverAvailable: false,
        snapSizeKb: '1.8',
        editorEnabled: true,
        importing: false,
        rendering: false,
        selectedFileName: 'contract-v2.pdf',
        pendingImport: stagedReport,
        ioError: {
          operation: 'import',
          message: '当前未配置服务端 PDF 导入接口',
          failedTarget: 'server',
          fallbackTarget: 'browser',
        },
        fileInputRef: { current: null },
        onSelectTarget: () => {},
        onFileInputChange: () => {},
        onPickFileClick: () => {},
        onConfirmImport: () => {},
        onCancelImport: () => {},
        onSwitchAndRetry: () => {},
      })
    );
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-staged-result"');
    expect(stagedAndErrorHtml).toContain('contract-v2.pdf');
    expect(stagedAndErrorHtml).toContain('底图叠加');
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-warnings"');
    expect(stagedAndErrorHtml).toContain('检测到 1 个交互式 AcroForm 表单域');
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-confirm-import"');
    expect(stagedAndErrorHtml).toContain('确认应用到设计器');
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-cancel-import"');
    expect(stagedAndErrorHtml).toContain('取消本次导入');
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-error-banner"');
    expect(stagedAndErrorHtml).toContain('data-testid="yudao-io-switch-retry"');
    expect(stagedAndErrorHtml).toContain('切换为「浏览器处理」重试');

    // 5) Programmatic `UploadBasePdfOperation` with explicit `params.file` executes directly
    ioService.setAdapter({ name: 'frontend-default' });
    const appliedOk = await commandService.executeCommand(UploadBasePdfOperation.id, {
      file: sampleFile,
      target: 'browser',
    });
    expect(appliedOk).toBe(true);
    expect(unit.save().sourceDocumentRef?.fileName).toBe('contract-v2.pdf');

    // 6) Host-neutrality verification
    const forbiddenToken = ['a', 'j', 'r', 'e', 'p', 'o', 'r', 't'].join('');
    for (const srcRel of [
      '../views/preview/PdfPreviewModal.tsx',
      '../operations/pdf-ui.operation.ts',
      '../../../pdfs/src/services/pdf-io.service.ts',
    ]) {
      const content = readFileSync(resolve(__dirname, srcRel), 'utf8');
      expect(content.toLowerCase()).not.toContain(forbiddenToken);
    }

    errSpy.mockRestore();
    subPreview.unsubscribe();
    univer.dispose();
  });

  it('D4 + U10: enforces monotonic importReqSeqRef sequence guard on staged imports, checks ReplacePdfSnapshotCommand false return on confirm, and supports ioModal compact mode on plugin config & OpenPdfPreviewOperation params', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const injector = univer.__getInjector();

    // U10: Initialize PdfsUIFeatureService with compact `ioModal` config (matching UniverPdfsUIPlugin config.ioModal)
    expect(UniverPdfsUIPlugin.pluginName).toBe('UNIVER_PDFS_UI_PLUGIN');
    const resolvedCompact = resolvePdfIoModalConfig({
      tabs: ['import', 'export'],
      defaultTab: 'export',
      showPipelineBadge: false,
    });
    expect(resolvedCompact).toEqual({
      tabs: ['import', 'export'],
      defaultTab: 'export',
      showPipelineBadge: false,
      hasExplicitTabs: true,
    });

    const featureSvc = new PdfsUIFeatureService({ datasetBinding: false }, true, {
      tabs: ['import', 'export'],
      defaultTab: 'export',
      showPipelineBadge: false,
    });
    expect(featureSvc.getModalTab()).toBe('export');
    injector.add([IPdfsUIFeatureService, { useValue: featureSvc }]);

    const commandService = injector.get(ICommandService);
    commandService.registerCommand(OpenPdfPreviewOperation);
    commandService.registerCommand(UpdatePdfUIFeaturesOperation);

    const instanceService = injector.get(IUniverInstanceService);
    const selectionService = injector.get(IPdfSelectionService);
    const ioService = injector.get(IPdfIoService);

    const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      { id: 'compact-d4-unit', name: 'Compact & Guarded Unit' }
    );

    const origError = console.error;
    const errSpy = vi.spyOn(console, 'error').mockImplementation((...args: any[]) => {
      if (typeof args[0] === 'string' && args[0].includes('useLayoutEffect does nothing on the server')) {
        return;
      }
      origError(...args);
    });

    let isOpen = false;
    const subOpen = selectionService.previewOpen$.subscribe((v) => {
      isOpen = v;
    });

    // 1) Open modal with no override -> uses plugin-level `ioModal` (`tabs: ['import', 'export']`, `defaultTab: 'export'`, `showPipelineBadge: false`)
    expect(commandService.syncExecuteCommand(OpenPdfPreviewOperation.id)).toBe(true);
    expect(isOpen).toBe(true);
    expect(featureSvc.getModalTab()).toBe('export');

    const ConnectedModal = connectInjector(PdfPreviewModal, injector);
    const compactExportHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(compactExportHtml).toContain('data-testid="yudao-io-tab-import"');
    expect(compactExportHtml).toContain('data-testid="yudao-io-tab-export"');
    expect(compactExportHtml).not.toContain('data-testid="yudao-io-tab-json"');
    expect(compactExportHtml).not.toContain('data-testid="yudao-io-pipeline-badge"');
    expect(compactExportHtml).not.toContain('IO 管道:');
    // On `'export'` tab in compact mode: export button is shown, staged import picker is hidden
    expect(compactExportHtml).toContain('data-testid="yudao-io-export-download"');
    expect(compactExportHtml).not.toContain('data-testid="yudao-io-pick-file"');

    // 2) Per-open `OpenPdfPreviewOperation` `ioModal` override (`tabs: ['import']`, `showPipelineBadge: true`)
    expect(
      commandService.syncExecuteCommand(OpenPdfPreviewOperation.id, {
        ioModal: { tabs: ['import'], defaultTab: 'import', showPipelineBadge: true },
      })
    ).toBe(true);
    expect(featureSvc.getModalTab()).toBe('import');

    const compactImportHtml = renderToStaticMarkup(React.createElement(ConnectedModal));
    expect(compactImportHtml).toContain('data-testid="yudao-io-tab-import"');
    expect(compactImportHtml).not.toContain('data-testid="yudao-io-tab-export"');
    expect(compactImportHtml).not.toContain('data-testid="yudao-io-tab-json"');
    expect(compactImportHtml).toContain('data-testid="yudao-io-pipeline-badge"');
    expect(compactImportHtml).toContain('data-testid="yudao-io-pick-file"');
    expect(compactImportHtml).not.toContain('data-testid="yudao-io-export-download"');

    // Subsequent open without `params.ioModal` restores plugin base `ioModal` config cleanly
    expect(commandService.syncExecuteCommand(OpenPdfPreviewOperation.id)).toBe(true);
    expect(featureSvc.getModalTab()).toBe('export');
    expect(featureSvc.getIoModalConfig().showPipelineBadge).toBe(false);

    // 3) D4: Monotonic `importReqSeqRef` guard ensures a slow Request #1 never overwrites a faster Request #2
    let resolveSlowFirst!: (snap: any) => void;
    const capturedSignals: Array<AbortSignal | undefined> = [];
    ioService.setAdapter({
      name: 'racy-import-server',
      importPdf: async (file, ctx) => {
        capturedSignals.push(ctx.signal);
        if (file.name === 'slow-first.pdf') {
          return new Promise((resolve) => {
            resolveSlowFirst = resolve;
          });
        }
        return createDefaultPdfUnitData({ id: 'fast-second', name: 'Fast Second Snapshot' });
      },
    });

    const importReqSeqRef = { current: 0 };
    const importAbortRef: { current: AbortController | null } = { current: null };
    const appliedReports: string[] = [];
    const recordedErrors: IPdfModalIoErrorState[] = [];
    let importingFlag = false;

    const slowFile = new File([new Uint8Array([0x25, 0x50, 0x44, 0x46])], 'slow-first.pdf', {
      type: 'application/pdf',
    });
    const fastFile = new File([new Uint8Array([0x25, 0x50, 0x44, 0x46])], 'fast-second.pdf', {
      type: 'application/pdf',
    });

    // Simulate even an uncooperative custom ioService whose Promise resolves late without throwing AbortError
    let resolveUncooperativeFirst!: (val: any) => void;
    const uncooperativeIoStub = {
      importPdfWithReport: vi.fn((file: File, ctx?: { signal?: AbortSignal }) => {
        capturedSignals.push(ctx?.signal);
        if (file.name === 'slow-first.pdf') {
          return new Promise((resolve) => {
            resolveUncooperativeFirst = resolve;
          });
        }
        return Promise.resolve({
          snapshot: createDefaultPdfUnitData({ id: 'fast-2', name: 'Fast Second Winner' }),
          outcome: {
            mode: 'snapshot' as const,
            snapshot: createDefaultPdfUnitData({ id: 'fast-2', name: 'Fast Second Winner' }),
          },
          warnings: [],
          executedBy: 'server' as const,
          fileName: 'fast-second.pdf',
        });
      }),
    } as unknown as IPdfIoService;

    const p1 = executeGuardedStagedImport({
      file: slowFile,
      unitId: unit.getUnitId(),
      target: 'server',
      ioService: uncooperativeIoStub,
      importReqSeqRef,
      importAbortRef,
      onStart: () => {
        importingFlag = true;
      },
      onSuccess: (r) => appliedReports.push(r.snapshot.name),
      onError: (e) => recordedErrors.push(e),
      onSettled: () => {
        importingFlag = false;
      },
    });

    const p2 = executeGuardedStagedImport({
      file: fastFile,
      unitId: unit.getUnitId(),
      target: 'server',
      ioService: uncooperativeIoStub,
      importReqSeqRef,
      importAbortRef,
      onStart: () => {
        importingFlag = true;
      },
      onSuccess: (r) => appliedReports.push(r.snapshot.name),
      onError: (e) => recordedErrors.push(e),
      onSettled: () => {
        importingFlag = false;
      },
    });

    // Request #1's AbortSignal was aborted as soon as Request #2 started
    expect(capturedSignals[0]?.aborted).toBe(true);
    expect(capturedSignals[1]?.aborted).toBe(false);

    await p2;
    expect(appliedReports).toEqual(['Fast Second Winner']);
    expect(importingFlag).toBe(false);

    // Late resolution of Request #1 is dropped by `importReqSeqRef` and never overwrites state!
    resolveUncooperativeFirst({
      snapshot: createDefaultPdfUnitData({ id: 'stale-1', name: 'Stale First Loser' }),
      outcome: {
        mode: 'snapshot',
        snapshot: createDefaultPdfUnitData({ id: 'stale-1', name: 'Stale First Loser' }),
      },
      warnings: [],
      executedBy: 'server',
      fileName: 'slow-first.pdf',
    });
    const r1Out = await p1;
    expect(r1Out).toBeNull();
    expect(appliedReports).toEqual(['Fast Second Winner']);
    expect(recordedErrors).toHaveLength(0);
    void resolveSlowFirst;

    // 4) D4: Checking `ReplacePdfSnapshotCommand` return value on confirm surfaces explicit error when `false`
    const stagedSnapshotReport = {
      snapshot: createDefaultPdfUnitData({ id: 'confirmed-snap', name: 'Confirmed Snapshot' }),
      outcome: {
        mode: 'snapshot' as const,
        snapshot: createDefaultPdfUnitData({ id: 'confirmed-snap', name: 'Confirmed Snapshot' }),
      },
      warnings: [],
      executedBy: 'server' as const,
      fileName: 'confirmed.pdf',
    };

    const failingCommandStub = {
      syncExecuteCommand: vi.fn(() => false),
    } as unknown as ICommandService;
    const failedConfirm = applyStagedPdfImportToUnit(
      failingCommandStub,
      unit.getUnitId(),
      stagedSnapshotReport
    );
    expect(failedConfirm.applied).toBe(false);
    expect(failedConfirm.error).toMatchObject({
      operation: 'import',
      failedTarget: 'server',
      fallbackTarget: 'browser',
    });
    expect(failedConfirm.error?.message).toContain('false');

    // When `ReplacePdfSnapshotCommand` succeeds (`true`), unit snapshot updates cleanly
    const succeededConfirm = applyStagedPdfImportToUnit(
      commandService,
      unit.getUnitId(),
      stagedSnapshotReport
    );
    expect(succeededConfirm.applied).toBe(true);
    expect(succeededConfirm.error).toBeUndefined();
    expect(unit.getName()).toBe('Confirmed Snapshot');

    errSpy.mockRestore();
    subOpen.unsubscribe();
    univer.dispose();
  });
});
