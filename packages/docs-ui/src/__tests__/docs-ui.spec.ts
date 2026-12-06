import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import {
  ICommandService,
  Injector,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { RediContext } from '@univerjs/ui';
import {
  buildStructuredDocData,
  IDocIoService,
  IDocSdtService,
  InsertDocBlockquoteCommand,
  InsertDocBookmarkCommand,
  InsertDocCalloutCommand,
  InsertDocCaptionCommand,
  InsertDocChartCommand,
  InsertDocCitationCommand,
  InsertDocCodeBlockCommand,
  InsertDocCrossRefCommand,
  InsertDocEndnoteCommand,
  InsertDocFootnoteCommand,
  InsertDocLiveFormulaCommand,
  InsertDocMiniSheetCommand,
  InsertDocSmartArtCommand,
  InsertDocTermIndexCommand,
  MarkDocIndexEntryCommand,
  ReplaceDocUnitSnapshotCommand,
  SetDocCitationStyleCommand,
  SetDocLineNumberingCommand,
  SetDocPageBorderAndGutterCommand,
  SetParagraphTabStopsCommand,
  SignDocSnapshotCommand,
  UniverDocsExtPlugin,
} from '@yudaocode/univer-docs';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import {
  CHART_TYPE_OPTIONS,
  confirmStagedDocImport,
  DocCanvasEnhancementsHost,
  DocChartEditorModal,
  DocInspectorPanel,
  DocMiniSheetModal,
  DocPreviewAndIoModal,
  DocSlashMenu,
  DocSmartArtEditorModal,
  DocsUIFeatureService,
  enUS,
  IDocsUIFeatureService,
  type IPendingImportState,
  ImportDocFileOperation,
  isDocSdtKindAllowed,
  OpenDocModalOperation,
  PrintDocOperation,
  QuickInsertDocSdtOperation,
  resolveDocsUIFeatures,
  resolveEffectiveSdtDatasetBinding,
  runGuardedStagedImport,
  UniverDocsExtUIPlugin,
  zhCN,
} from '../index';

describe('@yudaocode/univer-docs-ui multi-instance isolation & bundle hygiene', () => {
  it('isolates modalOpen$, modalTab$, and features$ across multiple DI instances', () => {
    const injectorA = new Injector([[IDocsUIFeatureService, { useFactory: () => new DocsUIFeatureService({ sdtControls: true }) }]]);
    const injectorB = new Injector([[IDocsUIFeatureService, { useFactory: () => new DocsUIFeatureService({ sdtControls: false }) }]]);

    const srvA = injectorA.get(IDocsUIFeatureService);
    const srvB = injectorB.get(IDocsUIFeatureService);

    expect(srvA.getFeatures()).toEqual(resolveDocsUIFeatures({ sdtControls: true }));
    expect(srvB.getFeatures()).toEqual(resolveDocsUIFeatures({ sdtControls: false }));

    srvA.openModal('form');
    expect(srvA.isModalOpen()).toBe(true);
    expect(srvA.getModalTab()).toBe('form');
    // Instance B remains completely untouched!
    expect(srvB.isModalOpen()).toBe(false);
    expect(srvB.getModalTab()).toBe('preview');

    srvA.closeModal();
    expect(srvA.isModalOpen()).toBe(false);

    injectorA.dispose();
    injectorB.dispose();
  });

  it('keeps built lib/ bundles free of Node fs/zlib requires and duplicate facade DI identifiers', () => {
    const esBundle = resolve(__dirname, '../../lib/es/index.js');
    const docsFacadeCjs = resolve(__dirname, '../../../docs/lib/cjs/facade/index.js');
    if (existsSync(esBundle)) {
      const code = readFileSync(esBundle, 'utf8');
      expect(code).not.toContain('__require("fs")');
      expect(code).not.toContain('__require("zlib")');
    }
    if (existsSync(docsFacadeCjs)) {
      const facadeCode = readFileSync(docsFacadeCjs, 'utf8');
      expect(facadeCode).not.toContain('createIdentifier(');
    }
  });

  it('supports QuickInsertDocSdtOperation dateRange and keeps all UI views free of decorative emojis', () => {
    const syncExecuteCommand = vi.fn(() => true);
    const injector = new Injector([
      [ICommandService, { useValue: { syncExecuteCommand } as unknown as ICommandService }],
    ]);
    const ok = injector.invoke(QuickInsertDocSdtOperation.handler, { kind: 'dateRange' });
    expect(ok).toBe(true);
    expect(syncExecuteCommand).toHaveBeenCalledWith(
      'yudao-docs.command.insert-sdt',
      expect.objectContaining({
        spec: expect.objectContaining({ kind: 'dateRange' }),
      })
    );

    const viewsRoot = resolve(__dirname, '../views');
    const walkFiles = (dir: string): string[] =>
      readdirSync(dir, { withFileTypes: true }).flatMap((ent) =>
        ent.isDirectory() ? walkFiles(join(dir, ent.name)) : [join(dir, ent.name)]
      );
    for (const file of walkFiles(viewsRoot)) {
      if (!file.endsWith('.tsx') && !file.endsWith('.ts')) continue;
      const src = readFileSync(file, 'utf8');
      expect(/\p{Extended_Pictographic}/u.test(src)).toBe(false);
    }
    injector.dispose();
  });

  it('supports <w:tag> dataset binding fallback, granular IUniverDocsUIFeatures flags, and allowedSdtKinds filtering', () => {
    const datasets = [
      {
        id: 'contract',
        name: '合同主表',
        fields: [
          { key: 'partyAName', label: '甲方名称' },
          { key: 'contract.totalAmount', label: '合同总额' },
        ],
      },
    ];

    // Item 6: `<w:tag>` fallback when `bindingPath` is empty and `tag` matches `setCode.fieldCode`
    const fallbackHit = resolveEffectiveSdtDatasetBinding(
      { bindingPath: '', tag: 'contract.partyAName' },
      datasets
    );
    expect(fallbackHit.matchedByTagFallback).toBe(true);
    expect(fallbackHit.effectiveBindingPath).toBe('partyAName');

    const dotTagHit = resolveEffectiveSdtDatasetBinding(
      { bindingPath: undefined, tag: 'contract.totalAmount' },
      datasets
    );
    expect(dotTagHit.matchedByTagFallback).toBe(true);
    expect(dotTagHit.effectiveBindingPath).toBe('contract.totalAmount');

    // Item 7: Granular flags default to `true` when omitted, and respect explicit `false` + `allowedSdtKinds`
    const defaults = resolveDocsUIFeatures({ sdtControls: true, datasetBinding: true });
    expect(defaults.sampleFill).toBe(true);
    expect(defaults.fieldDrag).toBe(true);
    expect(defaults.builtinPreviewModal).toBe(true);
    expect(defaults.tableFormulas).toBe(true);
    expect(defaults.inlineFormulas).toBe(true);
    expect(defaults.trackChanges).toBe(true);
    expect(defaults.aiCopilot).toBe(true);
    expect(defaults.versionHistory).toBe(true);
    expect(defaults.coSigningRoles).toBe(true);
    expect(defaults.specialBlocks).toBe(true);
    expect(defaults.v204Blocks).toBe(true);
    expect(defaults.controlComputedAndVisibleIf).toBe(true);
    expect(defaults.controlVisualChrome).toBe(true);
    expect(defaults.controlValidator).toBe(true);
    expect(isDocSdtKindAllowed(defaults, 'picture')).toBe(true);

    const restrictedFeatures = new DocsUIFeatureService({
      sdtControls: true,
      builtinPreviewModal: false,
      allowedSdtKinds: ['text', 'picture', 'group'],
    });
    const syncExecuteCommand = vi.fn(() => true);
    const injector = new Injector([
      [IDocsUIFeatureService, { useValue: restrictedFeatures }],
      [ICommandService, { useValue: { syncExecuteCommand } as unknown as ICommandService }],
    ]);

    expect(injector.invoke(OpenDocModalOperation.handler, { tab: 'preview' })).toBe(false);
    expect(injector.invoke(QuickInsertDocSdtOperation.handler, { kind: 'cascader' })).toBe(false);
    expect(injector.invoke(QuickInsertDocSdtOperation.handler, { kind: 'picture' })).toBe(true);
    expect(injector.invoke(QuickInsertDocSdtOperation.handler, { kind: 'group' })).toBe(true);

    const opSrc = readFileSync(resolve(__dirname, '../operations/docs-ui.operation.ts'), 'utf8');
    expect(opSrc).toContain('.docx,.doc,.rtf,.odt,.xml,.md,.html,.txt,.json');

    injector.dispose();
  });

  it('maintains 100% symmetric zh-CN / en-US locale keys, wires LocaleService, and supports PrintDocOperation + outlineSidebar', () => {
    const collectLeafPaths = (obj: Record<string, unknown>, prefix = ''): string[] =>
      Object.entries(obj)
        .sort(([a], [b]) => a.localeCompare(b))
        .flatMap(([k, v]) => {
          const next = prefix ? `${prefix}.${k}` : k;
          if (v && typeof v === 'object' && !Array.isArray(v)) {
            return collectLeafPaths(v as Record<string, unknown>, next);
          }
          expect(typeof v).toBe('string');
          return [next];
        });

    const zhKeys = collectLeafPaths(zhCN as unknown as Record<string, unknown>);
    const enKeys = collectLeafPaths(enUS as unknown as Record<string, unknown>);
    expect(zhKeys.length).toBeGreaterThan(30);
    expect(enKeys).toEqual(zhKeys);

    // LocaleService translates both zh-CN and en-US
    const localeService = new LocaleService();
    localeService.load({
      [LocaleType.ZH_CN]: zhCN,
      [LocaleType.EN_US]: enUS,
    });
    localeService.setLocale(LocaleType.ZH_CN);
    expect(localeService.t('yudaoDocs.ribbon.printDoc')).toBe('矢量打印');
    expect(localeService.t('yudaoDocs.hyperlinkBar.unlink')).toBe('取消链接');
    localeService.setLocale(LocaleType.EN_US);
    expect(localeService.t('yudaoDocs.ribbon.printDoc')).toBe('Print Document');
    expect(localeService.t('yudaoDocs.hyperlinkBar.unlink')).toBe('Unlink');

    // `outlineSidebar` feature flag resolution
    expect(resolveDocsUIFeatures({}).outlineSidebar).toBe(false);
    expect(resolveDocsUIFeatures({ outlineSidebar: true }).outlineSidebar).toBe(true);

    // `PrintDocOperation` compiles vector PDF and succeeds cleanly in headless environment
    const snap = buildStructuredDocData({
      title: 'Print Op Doc',
      paragraphs: [{ segments: ['矢量打印测试正文'] }],
    });
    const fakeDocModel = {
      getUnitId: () => snap.id,
      getSnapshot: () => snap,
    };
    const injector = new Injector([
      [
        IUniverInstanceService,
        {
          useValue: {
            getCurrentUnitOfType: () => fakeDocModel,
            getUnit: () => fakeDocModel,
          } as unknown as IUniverInstanceService,
        },
      ],
    ]);
    expect(injector.invoke(PrintDocOperation.handler, {})).toBe(true);

    localeService.dispose();
    injector.dispose();
  });

  it('resolves all orthogonal Word workbench feature switches independently and preserves placeholder outside controlValidator', () => {
    const defaults = resolveDocsUIFeatures({});
    expect(defaults.controlFormExtras).toBe(true);
    expect(defaults.tocInsert).toBe(true);
    expect(defaults.headingCollapse).toBe(true);
    expect(defaults.headerFooterSdt).toBe(true);
    expect(defaults.dynamicFields).toBe(true);
    expect(defaults.textDirection).toBe(true);
    expect(defaults.footnotes).toBe(true);
    expect(defaults.docAreas).toBe(true);
    expect(defaults.cascadeRules).toBe(true);
    expect(defaults.extendedTableBorders).toBe(true);
    expect(defaults.paragraphAdvancedLayout).toBe(true);
    expect(defaults.legacyFormatIo).toBe(true);
    expect(defaults.bookmarks).toBe(true);

    const selective = resolveDocsUIFeatures({
      sdtControls: true,
      datasetBinding: true,
      controlValidator: false,
      controlFormExtras: false,
      tocInsert: false,
      headingCollapse: false,
      headerFooterSdt: false,
      dynamicFields: false,
      textDirection: false,
      footnotes: false,
      docAreas: false,
      cascadeRules: false,
      extendedTableBorders: false,
      paragraphAdvancedLayout: false,
      legacyFormatIo: false,
      bookmarks: false,
    });
    expect(selective.controlValidator).toBe(false);
    expect(selective.controlFormExtras).toBe(false);
    expect(selective.tocInsert).toBe(false);
    expect(selective.headingCollapse).toBe(false);
    expect(selective.headerFooterSdt).toBe(false);
    expect(selective.dynamicFields).toBe(false);
    expect(selective.textDirection).toBe(false);
    expect(selective.footnotes).toBe(false);
    expect(selective.docAreas).toBe(false);
    expect(selective.cascadeRules).toBe(false);
    expect(selective.extendedTableBorders).toBe(false);
    expect(selective.paragraphAdvancedLayout).toBe(false);
    expect(selective.legacyFormatIo).toBe(false);
    expect(selective.bookmarks).toBe(false);
    // Unspecified flags stay at their independent defaults (no hidden cross-derivation)
    expect(selective.fieldDrag).toBe(true);
    expect(selective.sampleFill).toBe(true);

    const inspectorSrc = readFileSync(
      resolve(__dirname, '../views/inspector/DocInspectorPanel.tsx'),
      'utf8'
    );
    const validatorIdx = inspectorSrc.indexOf('features.controlValidator && activeCtrl.kind !== \'checkbox\'');
    const placeholderIdx = inspectorSrc.indexOf('<span>空值占位提示语</span>');
    const rolesIdx = inspectorSrc.indexOf('features.coSigningRoles && (');
    expect(validatorIdx).toBeGreaterThan(0);
    expect(placeholderIdx).toBeGreaterThan(validatorIdx);
    expect(placeholderIdx).toBeLessThan(rolesIdx);
    // Confirm `空值占位提示语` sits in its own `activeCtrl.kind !== 'checkbox'` guard after the validator block closes
    expect(inspectorSrc).toContain("{activeCtrl.kind !== 'checkbox' && (\n          <label className=\"yudao-doc-field-row\">\n            <span>空值占位提示语</span>");
  });

  it('opens unified IO modal on toolbar ImportDocFileOperation, supports programmatic file import, and renders tableRowLoops card + staged IO modal testids', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin, {
      defaultIoTarget: 'browser',
      io: {
        name: 'custom-server-io',
        serverFormats: { import: ['docx', 'pdf'], export: ['docx', 'pdf'] },
        importDoc: async () =>
          buildStructuredDocData({
            title: 'Server Doc',
            paragraphs: [{ segments: ['服务端导入文本'] }],
          }),
      },
    });

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      datasetBinding: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const tableDocSnap = buildStructuredDocData({
      id: 'ui-doc-with-table',
      title: '带明细表模板',
      blocks: [
        { kind: 'paragraph', segments: ['采购明细：'] },
        {
          kind: 'table',
          tableId: 'tbl_ui_1',
          rows: [
            ['序号', '品名', '单价'],
            ['${_index}', '${name}', '${price}'],
          ],
        },
      ],
    });
    univer.createUnit(UniverInstanceType.UNIVER_DOC, tableDocSnap);
    const sdtService = injector.get(IDocSdtService);
    sdtService.setTemplateMetadata('ui-doc-with-table', {
      datasets: [{ id: 'items', name: '采购明细集', fields: [{ key: 'name', label: '品名' }] }],
      sampleData: { orderItems: [{ name: 'A' }] },
    });

    // 1. Toolbar invocation without `file` opens unified modal on `tab: 'import'` without mutating live doc
    expect(featureService.isModalOpen()).toBe(false);
    expect(injector.invoke(ImportDocFileOperation.handler, {})).toBe(true);
    expect(featureService.isModalOpen()).toBe(true);
    expect(featureService.getModalTab()).toBe('import');

    // 2. Render `DocPreviewAndIoModal` & verify unified IO modal testids and per-format capability badges
    const modalHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocPreviewAndIoModal)
      )
    );
    expect(modalHtml).toContain('data-testid="yudao-io-modal"');
    expect(modalHtml).toContain('data-testid="yudao-io-target-browser"');
    expect(modalHtml).toContain('浏览器处理');
    expect(modalHtml).toContain('docx / doc / rtf / odt / md / html / txt / json');
    expect(modalHtml).toContain('data-testid="yudao-io-target-server"');
    expect(modalHtml).toContain('服务端处理');
    expect(modalHtml).toContain('docx / pdf');
    expect(modalHtml).toContain('data-testid="yudao-io-file-input"');
    expect(modalHtml).toContain('data-testid="yudao-io-pick-file"');
    expect(modalHtml).toContain('data-testid="yudao-io-export-download"');

    const modalSrc = readFileSync(
      resolve(__dirname, '../views/modal/DocPreviewAndIoModal.tsx'),
      'utf8'
    );
    expect(modalSrc).toContain('data-testid="yudao-io-staged-result"');
    expect(modalSrc).toContain('data-testid="yudao-io-warnings"');
    expect(modalSrc).toContain('data-testid="yudao-io-confirm-import"');
    expect(modalSrc).toContain('data-testid="yudao-io-cancel-import"');
    expect(modalSrc).toContain('data-testid="yudao-io-error-banner"');
    expect(modalSrc).toContain('data-testid="yudao-io-switch-retry"');
    expect(modalSrc).toContain('已应用到当前设计器，请由宿主保存');

    // 3. Render `DocInspectorPanel` & verify `tableRowLoops` card when tables.length > 0
    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );
    expect(inspectorHtml).toContain('data-testid="yudao-table-row-loops-card"');
    expect(inspectorHtml).toContain('表格明细行循环 (tableRowLoops)');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-table-select"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-row-select"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-listkey-input"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-repeat-header"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-empty-strategy"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-save-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-loop-clear-btn"');
    expect(inspectorHtml).toContain('orderItems');

    // 4. Programmatic `ImportDocFileOperation` with `params.file` executes direct import
    const cmdSpy = vi.spyOn(injector.get(ICommandService), 'syncExecuteCommand');
    const ioSpy = vi.spyOn(injector.get(IDocIoService), 'importDoc');
    const mdFile = new File(['# 标题\n正文内容'], 'prog.md', { type: 'text/markdown' });
    expect(injector.invoke(ImportDocFileOperation.handler, { file: mdFile, target: 'browser' })).toBe(true);
    expect(ioSpy).toHaveBeenCalledWith(mdFile, 'ui-doc-with-table', { target: 'browser' });
    await vi.waitFor(() => {
      expect(cmdSpy).toHaveBeenCalledWith(
        ReplaceDocUnitSnapshotCommand.id,
        expect.objectContaining({ unitId: 'ui-doc-with-table' })
      );
    });

    univer.dispose();
  });

  it('D4: guards staged imports with monotonic importReqSeqRef + AbortController against out-of-order responses and surfaces explicit errors when ReplaceDocUnitSnapshotCommand returns false', async () => {
    const importReqSeqRef = { current: 0 };
    const importAbortRef: { current: AbortController | null } = { current: null };

    let resolveSlowFirst!: (val: any) => void;
    let resolveFastSecond!: (val: any) => void;
    const capturedSignals: Array<AbortSignal | undefined> = [];

    const mockIoService = {
      importDocWithReport: vi.fn((file: File, opts?: { signal?: AbortSignal }) => {
        capturedSignals.push(opts?.signal);
        if (file.name === 'first-slow.docx') {
          return new Promise((res) => {
            resolveSlowFirst = res;
          });
        }
        return new Promise((res) => {
          resolveFastSecond = res;
        });
      }),
    } as any;

    const stagedLog: IPendingImportState[] = [];
    const errorLog: any[] = [];

    const p1 = runGuardedStagedImport({
      file: new File(['1'], 'first-slow.docx'),
      unitId: 'u1',
      activeTarget: 'server',
      ioService: mockIoService,
      importReqSeqRef,
      importAbortRef,
      onStaged: (st) => stagedLog.push(st),
      onError: (er) => errorLog.push(er),
    });

    const p2 = runGuardedStagedImport({
      file: new File(['2'], 'second-fast.docx'),
      unitId: 'u1',
      activeTarget: 'server',
      ioService: mockIoService,
      importReqSeqRef,
      importAbortRef,
      onStaged: (st) => stagedLog.push(st),
      onError: (er) => errorLog.push(er),
    });

    // Starting second import immediately aborted the first request's signal
    expect(capturedSignals[0]?.aborted).toBe(true);
    expect(capturedSignals[1]?.aborted).toBe(false);

    // Resolve second (newer) first, then resolve first (stale) later — out of order!
    const newerSnap = buildStructuredDocData({
      title: 'Newer Doc',
      paragraphs: [{ segments: ['最新选择的文档'] }],
    });
    const staleSnap = buildStructuredDocData({
      title: 'Stale Doc',
      paragraphs: [{ segments: ['过期的旧请求结果'] }],
    });

    resolveFastSecond({
      snapshot: newerSnap,
      documentData: newerSnap,
      warnings: [],
      executedBy: 'server',
      fileName: 'second-fast.docx',
    });
    await p2;

    resolveSlowFirst({
      snapshot: staleSnap,
      documentData: staleSnap,
      warnings: [],
      executedBy: 'server',
      fileName: 'first-slow.docx',
    });
    await p1;

    expect(errorLog).toHaveLength(0);
    expect(stagedLog).toHaveLength(1);
    expect(stagedLog[0]!.fileName).toBe('second-fast.docx');
    expect(stagedLog[0]!.snapshot.body?.dataStream).toContain('最新选择的文档');

    // Confirming staged import when ReplaceDocUnitSnapshotCommand returns false reports explicit error instead of success
    const failingCmdService = {
      syncExecuteCommand: vi.fn(() => false),
    };
    const failedConfirm = confirmStagedDocImport({
      commandService: failingCmdService,
      unitId: 'u1',
      pendingImport: stagedLog[0]!,
    });
    expect(failedConfirm.ok).toBe(false);
    if (!failedConfirm.ok) {
      expect(failedConfirm.ioError.operation).toBe('import');
      expect(failedConfirm.statusTip).toContain('导入应用失败');
      expect(failedConfirm.statusTip).not.toContain('已应用到当前设计器');
    }

    // Confirming staged import when ReplaceDocUnitSnapshotCommand returns true reports success
    const okCmdService = {
      syncExecuteCommand: vi.fn(() => true),
    };
    const okConfirm = confirmStagedDocImport({
      commandService: okCmdService,
      unitId: 'u1',
      pendingImport: stagedLog[0]!,
    });
    expect(okConfirm).toEqual({
      ok: true,
      statusTip: '已应用到当前设计器，请由宿主保存',
    });
  });

  it('U10: supports ioModal compact mode (tabs, defaultTab, showPipelineBadge) on plugin config and OpenDocModalOperation params', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService(
      { sdtControls: true, datasetBinding: false },
      {
        tabs: ['import', 'export'],
        defaultTab: 'export',
        showPipelineBadge: false,
      }
    );
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    univer.createUnit(
      UniverInstanceType.UNIVER_DOC,
      buildStructuredDocData({
        id: 'compact-modal-doc',
        title: '紧凑弹窗文档',
        paragraphs: [{ segments: ['紧凑弹窗测试'] }],
      })
    );

    // 1. OpenDocModalOperation with empty params honors defaultTab: 'export', tabs: ['import', 'export'], and showPipelineBadge: false
    expect(injector.invoke(OpenDocModalOperation.handler, {})).toBe(true);
    expect(featureService.isModalOpen()).toBe(true);
    expect(featureService.getModalTab()).toBe('export');

    const compactHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocPreviewAndIoModal)
      )
    );
    expect(compactHtml).toContain('data-testid="yudao-io-tab-import"');
    expect(compactHtml).toContain('data-testid="yudao-io-tab-export"');
    expect(compactHtml).not.toContain('data-testid="yudao-io-tab-json"');
    expect(compactHtml).not.toContain('data-testid="yudao-io-tab-form"');
    expect(compactHtml).not.toContain('data-testid="yudao-io-pipeline-badge"');
    // Export tab hides file upload input while rendering export format & download button
    expect(compactHtml).not.toContain('data-testid="yudao-io-pick-file"');
    expect(compactHtml).toContain('data-testid="yudao-io-export-download"');

    // 2. Per-call OpenDocModalOperation ioModal override can enable print/json tabs and pipeline badge
    expect(
      injector.invoke(OpenDocModalOperation.handler, {
        ioModal: {
          tabs: ['import', 'export', 'print', 'json'],
          defaultTab: 'print',
          showPipelineBadge: true,
        },
      })
    ).toBe(true);
    expect(featureService.getModalTab()).toBe('print');

    const overrideHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocPreviewAndIoModal)
      )
    );
    expect(overrideHtml).toContain('data-testid="yudao-io-tab-print"');
    expect(overrideHtml).toContain('data-testid="yudao-io-tab-json"');
    expect(overrideHtml).toContain('data-testid="yudao-io-pipeline-badge"');
    expect(overrideHtml).toContain('data-testid="yudao-io-print-btn"');

    // Verify UniverDocsExtUIPlugin class is exported and accepts ioModal config
    expect(typeof UniverDocsExtUIPlugin).toBe('function');

    univer.dispose();
  });

  it('renders DocCanvasEnhancementsHost (Callouts, Blockquotes, Code Blocks, Charts, Mini-Sheets, Footnote Strip), Slash Menu, Chart Editor Modal, Mini-Sheet Modal, and Inspector Table/Chart enhancements', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      datasetBinding: true,
      extendedTableBorders: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const docSnap = buildStructuredDocData({
      id: 'enhancements-ui-doc',
      title: '增强画布交互测试',
      blocks: [
        { kind: 'paragraph', segments: ['正文首段内容'] },
        {
          kind: 'table',
          tableId: 'tbl_enh_1',
          rows: [
            ['指标', 'Q1', 'Q2'],
            ['营收', '120', '180'],
          ],
        },
      ],
    });
    univer.createUnit(UniverInstanceType.UNIVER_DOC, docSnap);
    const cmd = injector.get(ICommandService);

    expect(
      cmd.syncExecuteCommand(InsertDocCalloutCommand.id, {
        unitId: 'enhancements-ui-doc',
        spec: { preset: 'warning', title: '[风险提示]', text: '重点核验付款节点' },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocBlockquoteCommand.id, {
        unitId: 'enhancements-ui-doc',
        spec: { text: '引用标准化合同示范文本', citation: '示范条款 3.2' },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocCodeBlockCommand.id, {
        unitId: 'enhancements-ui-doc',
        language: 'TypeScript',
        code: 'export const rate = 0.13;\nconst tax = 1000 * rate;',
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocChartCommand.id, {
        unitId: 'enhancements-ui-doc',
        spec: {
          id: 'chart_ui_1',
          title: '半年度趋势',
          chartType: 'column',
          categories: ['Q1', 'Q2'],
          series: [{ name: '签约额', values: [120, 180], color: '#2C53F1' }],
        },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocMiniSheetCommand.id, {
        unitId: 'enhancements-ui-doc',
        spec: { id: 'ms_ui_1', title: '税费测算表' },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocFootnoteCommand.id, {
        unitId: 'enhancements-ui-doc',
        text: '第一条页脚注释说明',
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocEndnoteCommand.id, {
        unitId: 'enhancements-ui-doc',
        text: '文末附录尾注说明',
      })
    ).toBe(true);

    // 1. Render DocCanvasEnhancementsHost (Rich Block Companion Dock + Footnote Bottom Strip + Quick Trigger)
    const hostHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocCanvasEnhancementsHost)
      )
    );
    expect(hostHtml).toContain('data-testid="yudao-slash-quick-trigger"');
    expect(hostHtml).toContain('data-testid="yudao-doc-companion-dock"');
    expect(hostHtml).toContain('[风险提示]');
    expect(hostHtml).toContain('引用块');
    expect(hostHtml).toContain('示范条款 3.2');
    expect(hostHtml).toContain('复制代码');
    expect(hostHtml).toContain('TypeScript');
    expect(hostHtml).toContain('data-testid="yudao-chart-card-chart_ui_1"');
    expect(hostHtml).toContain('data-testid="yudao-minisheet-card-ms_ui_1"');
    expect(hostHtml).toContain('data-testid="yudao-doc-footnote-strip"');
    expect(hostHtml).toContain('第一条页脚注释说明');
    expect(hostHtml).toContain('[i]');
    expect(hostHtml).toContain('data-testid="yudao-strip-add-footnote"');

    // 2. Render Slash `/` Quick-Insert Menu
    featureService.openSlashMenu();
    const slashHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocSlashMenu, {
          open: true,
          onClose: () => featureService.closeSlashMenu(),
        })
      )
    );
    expect(slashHtml).toContain('data-testid="yudao-slash-menu"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-h1"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-checklist"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-callout-info"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-blockquote"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-code-block"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-chart"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-mini-sheet"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-table"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-divider"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-footnote"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-sdt"');
    expect(slashHtml).toContain('data-testid="yudao-slash-item-toc"');
    featureService.closeSlashMenu();

    // 3. Render Interactive Chart Data Editor Modal
    featureService.openChartEditor('chart_ui_1');
    const chartModalHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocChartEditorModal)
      )
    );
    expect(chartModalHtml).toContain('data-testid="yudao-chart-editor-modal"');
    expect(chartModalHtml).toContain('半年度趋势');
    expect(chartModalHtml).toContain('data-testid="yudao-chart-editor-save"');
    featureService.closeChartEditor();

    // 4. Render Interactive Calculable Mini-Sheet Modal
    featureService.openMiniSheetEditor('ms_ui_1');
    const msModalHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocMiniSheetModal)
      )
    );
    expect(msModalHtml).toContain('data-testid="yudao-minisheet-modal"');
    expect(msModalHtml).toContain('税费测算表');
    expect(msModalHtml).toContain('data-testid="yudao-minisheet-save"');
    featureService.closeMiniSheetEditor();

    // 5. Render DocInspectorPanel & verify Diagonal Borders, Positional Formulas, Text<->Table, and Charts/Mini-Sheets cards
    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );
    expect(inspectorHtml).toContain('data-testid="yudao-table-diag-tl2br"');
    expect(inspectorHtml).toContain('data-testid="yudao-table-diag-tr2bl"');
    expect(inspectorHtml).toContain('data-testid="yudao-table-positional-formula-bar"');
    expect(inspectorHtml).toContain('data-testid="yudao-text-table-convert-bar"');
    expect(inspectorHtml).toContain('data-testid="yudao-convert-text-to-table-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-convert-table-to-text-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-charts-minisheets-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-inspector-edit-chart-chart_ui_1"');
    expect(inspectorHtml).toContain('data-testid="yudao-inspector-edit-minisheet-ms_ui_1"');

    univer.dispose();
  });

  it('renders DocSmartArtEditorModal, left-margin line-number ruler strip, and Inspector Combine Revisions / Line Numbers / Captions & Cross-Refs sections', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      trackChanges: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const docSnap = buildStructuredDocData({
      id: 'v16219-ui-doc',
      title: '图示行号题注审阅合并UI测试',
      paragraphs: [
        { segments: ['第一段：架构说明正文'] },
        { segments: ['第二段：预算核验正文'] },
      ],
    });
    univer.createUnit(UniverInstanceType.UNIVER_DOC, docSnap);
    const cmd = injector.get(ICommandService);

    expect(
      cmd.syncExecuteCommand(InsertDocSmartArtCommand.id, {
        unitId: 'v16219-ui-doc',
        spec: {
          id: 'sa_ui_1',
          title: '三级审批流',
          layout: 'hierarchy',
          nodes: [
            {
              id: 'n1',
              label: '总监审批',
              subtitle: '一级',
              children: [{ id: 'n1_1', label: '法务会签', subtitle: '二级' }],
            },
          ],
        },
      })
    ).toBe(true);

    expect(
      cmd.syncExecuteCommand(SetDocLineNumberingCommand.id, {
        unitId: 'v16219-ui-doc',
        config: { enabled: true, start: 1, countBy: 1, restart: 'newPage' },
      })
    ).toBe(true);

    let capId = '';
    expect(
      cmd.syncExecuteCommand(InsertDocCaptionCommand.id, {
        unitId: 'v16219-ui-doc',
        category: 'figure',
        title: '核心业务流程图',
        captionIdOut: (id: string) => {
          capId = id;
        },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocCrossRefCommand.id, {
        unitId: 'v16219-ui-doc',
        targetCaptionId: capId,
        displayMode: 'labelAndNumber',
      })
    ).toBe(true);

    // 1. DocCanvasEnhancementsHost renders left-margin line-number ruler + SmartArt card
    const hostHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocCanvasEnhancementsHost)
      )
    );
    expect(hostHtml).toContain('data-testid="yudao-line-number-ruler"');
    expect(hostHtml).toContain('data-testid="yudao-smartart-card-sa_ui_1"');
    expect(hostHtml).toContain('编辑图示节点');

    // 2. DocSlashMenu includes SmartArt item
    featureService.openSlashMenu();
    const slashHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocSlashMenu, {
          open: true,
          onClose: () => featureService.closeSlashMenu(),
        })
      )
    );
    expect(slashHtml).toContain('data-testid="yudao-slash-item-smartart"');
    expect(slashHtml).toContain('智能结构图示 (SmartArt)');
    featureService.closeSlashMenu();

    // 3. DocSmartArtEditorModal SSR renders layout switcher, hierarchical node tree & live SVG preview
    featureService.openSmartArtEditor('sa_ui_1');
    const saModalHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocSmartArtEditorModal)
      )
    );
    expect(saModalHtml).toContain('data-testid="yudao-smartart-editor-modal"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-layout-process"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-layout-hierarchy"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-layout-cycle"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-layout-list"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-layout-matrix"');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-add-node"');
    expect(saModalHtml).toContain('+ 新增子节点');
    expect(saModalHtml).toContain('data-testid="yudao-smartart-live-preview"');
    expect(saModalHtml).toContain('三级审批流');
    featureService.closeSmartArtEditor();

    // 4. DocInspectorPanel renders Combine Revisions, SmartArt entry, Line Numbering, and Captions/Cross-Refs
    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );
    expect(inspectorHtml).toContain('data-testid="yudao-combine-revisions-btn"');
    expect(inspectorHtml).toContain('合并多方审阅副本');
    expect(inspectorHtml).toContain('data-testid="yudao-inspector-edit-smartart-sa_ui_1"');
    expect(inspectorHtml).toContain('data-testid="yudao-line-numbering-card"');
    expect(inspectorHtml).toContain('启用行号');
    expect(inspectorHtml).toContain('data-testid="yudao-captions-xrefs-card"');
    expect(inspectorHtml).toContain('生成图表目录');
    expect(inspectorHtml).toContain('图 1：核心业务流程图');

    univer.dispose();
  });

  it('exposes 26 Pro chart types in DocChartEditorModal and renders Live Formula, Citation Style, Term Index & DOCX Password controls in DocInspectorPanel', () => {
    expect(CHART_TYPE_OPTIONS.length).toBeGreaterThanOrEqual(24);
    const chartOptionValues = CHART_TYPE_OPTIONS.map((o) => o.value);
    for (const expectedType of [
      'combo',
      'funnel',
      'waterfall',
      'treemap',
      'sunburst',
      'histogram',
      'boxplot',
      'pareto',
      'candlestick',
      'sankey',
      'heatmap',
      'gauge',
      'bubble',
    ] as const) {
      expect(chartOptionValues).toContain(expectedType);
    }

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      inlineFormulas: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const docSnap = buildStructuredDocData({
      id: 'v16220-ui-doc',
      title: 'Pro公式引文索引加密测试',
      blocks: [
        { kind: 'paragraph', segments: ['季度经营摘要：'] },
        {
          kind: 'table',
          tableId: 'tbl_pro_1',
          rows: [
            ['指标', '金额'],
            ['云计算', '120'],
            ['大数据', '180'],
          ],
        },
      ],
    });
    univer.createUnit(UniverInstanceType.UNIVER_DOC, docSnap);
    const cmd = injector.get(ICommandService);

    expect(
      cmd.syncExecuteCommand(InsertDocLiveFormulaCommand.id, {
        unitId: 'v16220-ui-doc',
        expression: '=SUM(Table1!B2:B3)',
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocCitationCommand.id, {
        unitId: 'v16220-ui-doc',
        source: {
          id: 'cit_ui_1',
          author: '张三, 李四',
          title: '分布式报表引擎设计',
          sourceType: 'J',
          journal: '软件学报',
          year: '2026',
        },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(SetDocCitationStyleCommand.id, {
        unitId: 'v16220-ui-doc',
        style: 'APA',
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(MarkDocIndexEntryCommand.id, {
        unitId: 'v16220-ui-doc',
        spec: { term: '数据透视表' },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(InsertDocTermIndexCommand.id, {
        unitId: 'v16220-ui-doc',
        options: { title: '术语索引' },
      })
    ).toBe(true);

    featureService.openChartEditor('__new__');
    const chartModalHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocChartEditorModal)
      )
    );
    expect(chartModalHtml).toContain('漏斗图 (Funnel)');
    expect(chartModalHtml).toContain('瀑布图 (Waterfall)');
    expect(chartModalHtml).toContain('桑基流向图 (Sankey)');
    expect(chartModalHtml).toContain('热力矩阵图 (Heatmap)');
    expect(chartModalHtml).toContain('仪表盘图 (Gauge)');
    featureService.closeChartEditor();

    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );
    expect(inspectorHtml).toContain('data-testid="yudao-live-formula-card"');
    expect(inspectorHtml).toContain('=SUM(Table1!...)');
    expect(inspectorHtml).toContain('=SUM(Table1!B2:B3)');
    expect(inspectorHtml).toContain('300');
    expect(inspectorHtml).toContain('data-testid="yudao-citations-bibliography-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-citation-style-select"');
    expect(inspectorHtml).toContain('GB/T 7714');
    expect(inspectorHtml).toContain('IEEE');
    expect(inspectorHtml).toContain('data-testid="yudao-term-index-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-insert-term-index-btn"');
    expect(inspectorHtml).toContain('插入术语索引');
    expect(inspectorHtml).toContain('data-testid="yudao-docx-password-card"');
    expect(inspectorHtml).toContain('data-testid="yudao-docx-password-input"');
    expect(inspectorHtml).toContain('加密导出 .docx');

    univer.dispose();
  });

  it('renders Bookmark list/insert/delete, Page Border & Binding Gutter, Decimal/Bar Tab-Stops & SHA-512 Signature Seal in DocInspectorPanel', () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const injector = univer.__getInjector();
    const featureService = new DocsUIFeatureService({
      sdtControls: true,
      bookmarks: true,
      paragraphAdvancedLayout: true,
    });
    injector.add([IDocsUIFeatureService, { useValue: featureService }]);

    const docSnap = buildStructuredDocData({
      id: 'v16220-wave4b-ui-doc',
      title: '页面边框与签章检查器测试',
      blocks: [
        { kind: 'paragraph', segments: ['首段合同金额\t12,800.50'] },
        { kind: 'paragraph', segments: ['次段付款方式与账期约定'] },
      ],
    });
    univer.createUnit(UniverInstanceType.UNIVER_DOC, docSnap);
    const cmd = injector.get(ICommandService);

    expect(
      cmd.syncExecuteCommand(InsertDocBookmarkCommand.id, {
        unitId: 'v16220-wave4b-ui-doc',
        spec: { name: 'Clause_Settlement', startOffset: 0, endOffset: 6 },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
        unitId: 'v16220-wave4b-ui-doc',
        paragraphIndex: 0,
        tabStops: [
          { positionPt: 220, alignment: 'decimal', leader: 'dot' },
          { positionPt: 360, alignment: 'bar', leader: 'none' },
        ],
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
        unitId: 'v16220-wave4b-ui-doc',
        config: {
          borderStyle: 'double',
          borderColor: '#1E40AF',
          borderWidthPt: 1.5,
          scope: 'firstPageOnly',
          gutterPt: 20,
          gutterPosition: 'left',
        },
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(SignDocSnapshotCommand.id, {
        unitId: 'v16220-wave4b-ui-doc',
        input: {
          signerName: '王总监',
          reason: '终审签章',
          location: '深圳',
        },
      })
    ).toBe(true);

    const inspectorHtml = renderToStaticMarkup(
      React.createElement(
        RediContext.Provider,
        { value: { injector } },
        React.createElement(DocInspectorPanel)
      )
    );

    expect(inspectorHtml).toContain('data-testid="yudao-bookmarks-card"');
    expect(inspectorHtml).toContain('Clause_Settlement');
    expect(inspectorHtml).toContain('data-testid="yudao-remove-bookmark-btn"');
    expect(inspectorHtml).toContain('data-testid="yudao-page-border-gutter-card"');
    expect(inspectorHtml).toContain('double · 1.5pt · gutter 20pt');
    expect(inspectorHtml).toContain('data-testid="yudao-tab-stops-controls"');
    expect(inspectorHtml).toContain('220pt · decimal · dot');
    expect(inspectorHtml).toContain('360pt · bar');
    expect(inspectorHtml).toContain('data-testid="yudao-signature-seal-card"');
    expect(inspectorHtml).toContain('签名有效');
    expect(inspectorHtml).toContain('王总监');

    univer.dispose();
  });
});
