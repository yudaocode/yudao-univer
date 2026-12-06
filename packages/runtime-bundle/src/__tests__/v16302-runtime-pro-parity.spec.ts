import {
  ICommandService,
  ILocalStorageService,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import { ToggleBaseInspectorOperation, UniverBasesUIPlugin } from '@yudaocode/univer-bases-ui';
import { ToggleBoardInspectorOperation, UniverBoardsUIPlugin } from '@yudaocode/univer-boards-ui';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import { ToggleSlidesInspectorOperation, UniverSlidesUIPlugin } from '@yudaocode/univer-slides-ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { mountBase as mountBrowserBase } from '../../browser-src/bases';
import {
  createEmptySnapshot as createEmptyBrowserPdf,
  mountPdf as mountBrowserPdfWorkbench,
} from '../../browser-src/pdf-workbench';
import { mountSlides as mountBrowserSlides } from '../../browser-src/slides';
import { mountBases } from '../bases-entry';
import { mountBoards } from '../boards-entry';
import { mountWorkbook } from '../excel-entry';
import {
  BasesUnitComparisonAdapter,
  blueTheme,
  BoardsUnitComparisonAdapter,
  ChartDataSourceRuntimeService,
  ChartDataSourceRuntimeStatus,
  CollaborationEventNames,
  CollaborationStatus,
  compileSvgToSlideSnapshot,
  compileTypstToDocSnapshot,
  createAgentCollabRuntime,
  createDefaultBoardElement,
  createEmbedRegistry,
  createHtmlDataBindingEngine,
  createPermissionEngine,
  createUnitComparisonEngine,
  createUnitRuntimePool,
  createUniverAgentTooling,
  createWorktreeContentInspectionCommand,
  createWorktreeManager,
  darkBlueTheme,
  defaultTheme,
  DocsUnitComparisonAdapter,
  FEmbedHostSurface,
  formatResourceRef,
  getResourceRefUnitKey,
  getStoredLocaleTag,
  greenTheme,
  inspectContent,
  inspectSlideGlyphInkLint,
  installWindowUniverBindingBridge,
  isReferencedChartDataSource,
  isResourceRefRangePart,
  isResourceRefTablePart,
  normalizeResourceRefInput,
  orangeTheme,
  parseResourceRef,
  parseUnitResourceRef,
  PdfsUnitComparisonAdapter,
  prepareContentExecutionProgram,
  prepareUnitComparison,
  purpleTheme,
  redTheme,
  ReferencedDataSelector,
  ReferencedUnitViewer,
  renderHtmlView,
  renderUnitScreenshotSvg,
  resetSharedEmbedRegistry,
  resolveUnitScreenshotImageAssets,
  resolveUniverLocale,
  resolveUniverLocaleMetadata,
  resolveUniverTheme,
  RESOURCE_REF_FILE_KIND,
  ResourceRefChartDataSourceAdapter,
  ResourceRefError,
  SheetsUnitComparisonAdapter,
  showUniverApiSymbols,
  SlidesUnitComparisonAdapter,
  UNIVER_FACADE_API_CATALOG,
  UNIVER_SUPPORTED_BCP47_LOCALES,
  UniverChartEmbedPlugin,
  UniverDocsAdvancedPreset,
  UniverDocsCollaborationPreset,
  UniverResourcesPlugin,
  UniverSheetsAdvancedPreset,
  UniverSheetsCollaborationPreset,
  UnitComparisonDetailLevel,
  UnitComparisonFidelity,
  yellowTheme,
} from '../index';
import { mountPdf } from '../pdf-entry';
import { mountSlides } from '../slides-entry';
import { mountDoc } from '../word-entry';

function spyHeadlessRegisterPlugin() {
  const originalRegister = Univer.prototype.registerPlugin;
  return vi
    .spyOn(Univer.prototype, 'registerPlugin')
    .mockImplementation(function (this: Univer, plugin: any, config?: any) {
      const pluginName = String(plugin?.pluginName ?? plugin?.name ?? 'unknown');
      if (plugin === UniverPdfsUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IPdfsUIFeatureService)) {
          injector.add([
            IPdfsUIFeatureService,
            { useFactory: () => new PdfsUIFeatureService(config?.features) },
          ]);
        }
        const cmdSvc = injector.get(ICommandService);
        cmdSvc.registerCommand(SetPdfInteractionModeOperation);
        cmdSvc.registerCommand(UpdatePdfUIFeaturesOperation);
        return;
      }
      if (plugin === UniverBasesUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleBaseInspectorOperation);
        return;
      }
      if (plugin === UniverSlidesUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleSlidesInspectorOperation);
        return;
      }
      if (plugin === UniverBoardsUIPlugin) {
        const cmdSvc = this.__getInjector().get(ICommandService);
        cmdSvc.registerCommand(ToggleBoardInspectorOperation);
        return;
      }
      if (plugin === UniverFindReplacePlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IFindReplaceService)) {
          injector.add([IFindReplaceService, { useClass: FindReplaceService }]);
        }
        return;
      }
      if (plugin === UniverUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(ILocalStorageService)) {
          const mem = new Map<string, unknown>();
          injector.add([
            ILocalStorageService,
            {
              useValue: {
                getItem: async <T>(k: string) => (mem.get(k) as T) ?? null,
                setItem: async <T>(k: string, v: T) => {
                  mem.set(k, v);
                  return v;
                },
                removeItem: async (k: string) => {
                  mem.delete(k);
                },
                clear: async () => {
                  mem.clear();
                },
                key: async (index: number) => Array.from(mem.keys())[index] ?? null,
                keys: async () => Array.from(mem.keys()),
                iterate: async () => undefined as any,
              },
            },
          ]);
        }
        return;
      }
      if (
        pluginName.includes('_UI_PLUGIN') ||
        pluginName.includes('UI_PLUGIN') ||
        pluginName.includes('CROSSHAIR') ||
        pluginName.includes('FIND_REPLACE')
      ) {
        return;
      }
      return originalRegister.call(this, plugin, config);
    });
}

describe('v1.6.302 Shared Runtime & Browser Entries Pro 1.6.3 Clean-Room Parity', () => {
  afterEach(() => {
    vi.restoreAllMocks();
    resetSharedEmbedRegistry();
  });

  it('Workstream 1: decodes percent-encoded HTML binding segments, emits initial state synchronously on window.univerBinding, and runs renderHtmlView', async () => {
    const html = [
      '<div>',
      '  <span id="kpi" data-univer-cell-text="wb%2D1:Sales%20Sheet:B2">0</span>',
      '  <div id="tbl" data-univer-range-subscribe="wb%2D1:Sales%20Sheet:A1:B2"></div>',
      '</div>',
    ].join('\n');

    const workbook = {
      id: 'wb-1',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sales Sheet',
          cellData: {
            0: { 0: { v: 'Item' }, 1: { v: 'Amount' } },
            1: { 0: { v: 'Pro' }, 1: { v: 1280 } },
          },
        },
      },
    };

    const engine = createHtmlDataBindingEngine({ defaultUnitId: 'wb-1' });
    engine.registerWorkbook('wb-1', workbook as any);

    expect(engine.getCellState('wb%2D1:Sales%20Sheet:B2').rawValue).toBe(1280);
    expect(engine.getRangeState('wb%2D1:Sales%20Sheet:A1:B2').values[1][1]).toBe(1280);

    const fakeWin: Record<string, unknown> = {};
    const bridgeHandle = installWindowUniverBindingBridge(engine, {
      targetWindow: fakeWin,
    });
    try {
      const cellEvents: any[] = [];
      const rangeEvents: any[] = [];
      const binding = fakeWin.univerBinding as any;
      const unsubCell = binding.subscribeCellById(
        'wb%2D1:Sales%20Sheet:B2',
        (state: any) => cellEvents.push(state)
      );
      const unsubRange = binding.subscribeRangeById(
        'wb%2D1:Sales%20Sheet:A1:B2',
        (state: any) => rangeEvents.push(state)
      );

      // Synchronous initial emission upon registration
      expect(cellEvents).toHaveLength(1);
      expect(cellEvents[0].rawValue).toBe(1280);
      expect(rangeEvents).toHaveLength(1);
      expect(rangeEvents[0].values[1][1]).toBe(1280);

      binding.setCellValue('wb-1:Sales Sheet:B2', 2560);
      expect(cellEvents).toHaveLength(2);
      expect(cellEvents[1].rawValue).toBe(2560);

      const inserted = binding.insertRowsWithValues(
        'wb-1:Sales Sheet:A1:B2',
        [['Enterprise', 5120]]
      );
      expect(inserted.insertedCount).toBe(1);
      expect(binding.getCellState('wb-1:Sales Sheet:B3').rawValue).toBe(5120);

      unsubCell();
      unsubRange();
    } finally {
      bridgeHandle.dispose();
    }

    const host = {} as HTMLElement;
    const viewTargetWin: Record<string, unknown> = {};
    const view = await renderHtmlView({
      container: host,
      html,
      targetWindow: viewTargetWin,
      loadEngine: async () => workbook as any,
    });
    expect(view.inspect.open().boundElements.length).toBe(2);
    view.prepareToLeave();
    view.resume();
    view.flush();
    view.dispose();

    const abortCtrl = new AbortController();
    abortCtrl.abort();
    await expect(
      renderHtmlView({ container: host, html, signal: abortCtrl.signal })
    ).rejects.toThrow();
  });

  it('Workstream 2: preserves parseUnitResourceRef invariant while supporting #resource=... refs, chart runtime service, and canonical FEmbed descriptors', async () => {
    spyHeadlessRegisterPlugin();
    expect(() => parseUnitResourceRef('#unit=wb-1&type=slide')).toThrow(/Invalid unit type/);
    expect(RESOURCE_REF_FILE_KIND.SHEET).toBe('sheet');
    expect(RESOURCE_REF_FILE_KIND.SLIDE).toBe('slide');

    const rangeRef = parseResourceRef(
      '#resource=sheet/wb-sales?part=range&sheetId=q1&range=A1%3AD10'
    );
    expect(isResourceRefRangePart(rangeRef.part)).toBe(true);
    expect(getResourceRefUnitKey(rangeRef)).toBe('sheet:wb-sales');
    const formattedRange = formatResourceRef(rangeRef);
    expect(parseResourceRef(formattedRange)).toEqual(rangeRef);

    const tableRef = normalizeResourceRefInput({
      unitId: 'base-crm',
      type: 'base',
      part: { kind: 'table', tableId: 'tbl-deals', viewId: 'viw-grid' },
    });
    expect(isResourceRefTablePart(tableRef.part)).toBe(true);
    expect(formatResourceRef(tableRef)).toContain('tableId=tbl-deals');
    expect(() => parseResourceRef('invalid-ref')).toThrow(ResourceRefError);

    const chartDs = ResourceRefChartDataSourceAdapter.toReference({
      unit: { selector: 'wb-sales', type: 'sheet' },
      part: { kind: 'range', sheetId: 'q1', range: 'A1:B5' },
    });
    expect(isReferencedChartDataSource(chartDs)).toBe(true);
    const chartSvc = new ChartDataSourceRuntimeService();
    chartSvc.registerSource(chartDs, [
      ['Month', 'Revenue'],
      ['Jan', 100],
    ]);
    expect(chartSvc.getSourceState(chartDs.ref).status).toBe(ChartDataSourceRuntimeStatus.READY);

    expect(UniverResourcesPlugin.pluginName).toBe('UNIVER_RESOURCES_PLUGIN');
    expect(UniverChartEmbedPlugin.pluginName).toBe('UNIVER_CHART_EMBED_PLUGIN');
    expect(ReferencedUnitViewer({ resourceRef: formattedRange }).unitKey).toBe('sheet:wb-sales');
    let selectedRef: any = null;
    ReferencedDataSelector({
      value: null,
      onChange: (v) => {
        selectedRef = v;
      },
    }).select(formattedRange);
    expect(selectedRef?.unitId).toBe('wb-sales');

    const registry = createEmbedRegistry();
    registry.registerUnit('wb-sales', 'excel', {
      id: 'wb-sales',
      sheetOrder: ['q1'],
      sheets: { q1: { id: 'q1', name: 'Q1', cellData: { 0: { 0: { v: 42 } } } } },
    });

    const hostContainer = {} as HTMLElement;
    const docHandle = mountDoc(hostContainer, { embedRegistry: registry });
    try {
      const embed = docHandle.univerAPI.createEmbed({
        embedId: 'emb-canonical-1',
        host: {
          unitId: docHandle.unitId,
          surface: FEmbedHostSurface.DocBlock,
          context: { blockId: 'blk-1', bounds: { left: 10, top: 20, width: 400, height: 240 } },
        },
        content: {
          unitType: 'sheet',
          ref: '#unit=wb-sales&type=sheet',
        },
        displayTarget: { subUnitId: 'q1' },
      });

      expect(embed.getId()).toBe('emb-canonical-1');
      expect(embed.getHostUnitId()).toBe(docHandle.unitId);
      expect(embed.getHostType()).toBe(UniverInstanceType.UNIVER_DOC);
      expect(embed.getHostAnchorId()).toBe('blk-1');
      expect(embed.getChildUnitId()).toBe('wb-sales');
      expect(embed.getChildType()).toBe(UniverInstanceType.UNIVER_SHEET);
      expect(embed.getDescriptor().context.resolved).toBe(true);
      expect(embed.setBounds({ left: 15, top: 25, width: 420, height: 260 })).toBe(true);
      expect(embed.getBounds()).toEqual({ left: 15, top: 25, width: 420, height: 260 });
      expect(embed.setPlacement({ blockId: 'blk-2', width: 420, height: 260 })).toBe(true);
      expect(embed.getPlacement()).toMatchObject({ blockId: 'blk-2' });
      expect(embed.setDisplayTarget({ subUnitId: 'q1' })).toBe(true);

      expect(
        docHandle.univerAPI.getEmbed({ hostUnitId: docHandle.unitId, embedId: 'emb-canonical-1' })
      ).toBeDefined();
      expect(docHandle.univerAPI.listEmbeds({ hostUnitId: docHandle.unitId })).toHaveLength(1);
      const loaded = await docHandle.univerAPI.loadUnitAsync('#unit=wb-sales&type=sheet', {
        unitType: 'sheet',
      });
      expect(loaded.unitId).toBe('wb-sales');
      expect(
        docHandle.univerAPI.removeEmbed({
          hostUnitId: docHandle.unitId,
          embedId: 'emb-canonical-1',
        })
      ).toBe(true);
    } finally {
      await docHandle.dispose();
    }
  });

  it('Workstream 3: runs all 6 UnitComparisonAdapters, contextOffset/contextLimit doc slicing, and page/diagnostics metadata', () => {
    const engine = createUnitComparisonEngine();
    expect(engine.getAdapter('excel')).toBe(SheetsUnitComparisonAdapter);
    expect(engine.getAdapter('word')).toBe(DocsUnitComparisonAdapter);
    expect(engine.getAdapter('slides')).toBe(SlidesUnitComparisonAdapter);
    expect(engine.getAdapter('bases')).toBe(BasesUnitComparisonAdapter);
    expect(engine.getAdapter('boards')).toBe(BoardsUnitComparisonAdapter);
    expect(engine.getAdapter('pdf')).toBe(PdfsUnitComparisonAdapter);

    const session = prepareUnitComparison({
      comparisonId: 'cmp-doc-1',
      unitId: 'doc-contract',
      type: 'word',
      fidelity: UnitComparisonFidelity.HISTORY,
      leftData: {
        id: 'doc-contract',
        body: {
          dataStream: 'Alphaclauseone.\rBeta.\r\n',
          paragraphs: [{ startIndex: 15 }, { startIndex: 21 }],
        },
      },
      rightData: {
        id: 'doc-contract',
        body: {
          dataStream: 'AlphaUPDATEDclauseone.\rBetaChanged.\r\n',
          paragraphs: [{ startIndex: 22 }, { startIndex: 35 }],
        },
      },
      unsupportedMutationIds: ['doc.custom.op'],
    });

    const page1 = session.query({
      offset: 0,
      limit: 1,
      contextOffset: 2,
      contextLimit: 8,
      detail: UnitComparisonDetailLevel.FULL,
    });
    expect(page1.comparisonId).toBe('cmp-doc-1');
    expect(page1.unitId).toBe('doc-contract');
    expect(page1.fidelity).toBe(UnitComparisonFidelity.HISTORY);
    expect(page1.totalCount).toBeGreaterThanOrEqual(2);
    expect(page1.page).toEqual({ offset: 0, limit: 1, hasMore: true });
    expect(page1.diagnostics.unsupportedMutationIds).toContain('doc.custom.op');
    expect(page1.coverage.complete).toBe(false);
    expect(String(page1.items[0].afterValue ?? '').length).toBeLessThanOrEqual(8);
  });

  it('Workstream 4: exposes FCollaboration, CollaborationStatus, CollaborationEventNames, and async unit loaders on FUniver', async () => {
    spyHeadlessRegisterPlugin();
    const el = {} as HTMLElement;
    const wbHandle = mountWorkbook(el);
    try {
      const collab = wbHandle.univerAPI.getCollaboration();
      expect(collab.getCollaborationStatus(wbHandle.unitId)).toBe(CollaborationStatus.NOT_COLLAB);
      expect(collab.hasWritePending(wbHandle.unitId)).toBe(false);

      const statusEvents: any[] = [];
      const disp = (wbHandle.univerAPI as any).addEvent(
        CollaborationEventNames.CollaborationStatusChanged,
        (ev: any) => statusEvents.push(ev)
      );

      collab.registerServerUnit('srv-sheet-1', 'sheet', wbHandle.getSnapshot(), 7);
      const loaded = await collab.loadSheetAsync('srv-sheet-1');
      expect(loaded?.revision).toBe(7);
      expect(collab.getCollaborationStatus('srv-sheet-1')).toBe(CollaborationStatus.SYNCED);
      expect(statusEvents.some((e) => e.status === CollaborationStatus.SYNCED)).toBe(true);

      const revLoaded = await wbHandle.univerAPI.loadServerUnitOfRevision('srv-sheet-1', 'sheet', 7);
      expect(revLoaded?.unitId).toBe('srv-sheet-1');
      await expect(collab.flush('srv-sheet-1')).resolves.toBe(true);
      disp.dispose();
    } finally {
      await wbHandle.dispose();
    }
  });

  it('Workstream 5: supports multi-unit Worktree sessions, freeze/reopen, partial-merge reporting, and explicit CLI target flags', () => {
    const wtMgr = createWorktreeManager();
    const trunkSheet = {
      id: 'wb-1',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'S1', cellData: { 0: { 0: { v: 'A' }, 1: { v: 'B' } } } } },
    };
    const trunkDoc = {
      id: 'doc-1',
      title: 'Original',
      body: { dataStream: 'Hello\r\n', paragraphs: [{ startIndex: 5, paragraphId: 'p1' }] },
    };

    const wt = wtMgr.createWorktree({
      units: [
        { unitId: 'wb-1', unitType: 'excel', baselineRevision: 1, baselineSnapshot: trunkSheet },
        { unitId: 'doc-1', unitType: 'word', baselineRevision: 1, baselineSnapshot: trunkDoc },
      ],
    });
    expect(wt.unitIds).toEqual(['wb-1', 'doc-1']);

    const nextSheet = JSON.parse(JSON.stringify(trunkSheet));
    nextSheet.sheets.s1.cellData[0][0].v = 'A-branch';
    wtMgr.commitUnit(wt.id, 'wb-1', nextSheet, 'update A1');

    const nextDoc = JSON.parse(JSON.stringify(trunkDoc));
    nextDoc.title = 'Branch Title';
    wtMgr.commitUnit(wt.id, 'doc-1', nextDoc, 'update title');

    wtMgr.markReady(wt.id);
    expect(() => wtMgr.commitUnit(wt.id, 'wb-1', nextSheet, 'frozen')).toThrow(/frozen/);
    wtMgr.reopenWorktree(wt.id);
    wtMgr.markReady(wt.id);

    const divergedTrunkDoc = JSON.parse(JSON.stringify(trunkDoc));
    divergedTrunkDoc.title = 'Trunk Conflicting Title';

    const mergeRes = wtMgr.mergeWorktree(wt.id, {
      units: {
        'wb-1': { revision: 1, snapshot: trunkSheet },
        'doc-1': { revision: 2, snapshot: divergedTrunkDoc },
      },
    });
    expect(mergeRes.status).toBe('partially-merged');
    expect(mergeRes.mergedUnitIds).toEqual(['wb-1']);
    expect(mergeRes.failedUnitId).toBe('doc-1');

    const cli = createWorktreeContentInspectionCommand({
      worktreeManager: wtMgr,
      getTrunkUnit: (uid) =>
        uid === 'wb-1' ? { unitType: 'excel', revision: 1, snapshot: trunkSheet } : undefined,
    });
    expect(() => cli.execute(['wb-1'])).toThrow(/--trunk|--worktree/);
    expect(cli.execute(['--trunk', 'wb-1']).source).toBe('trunk');
    expect(cli.execute(['--worktree', wt.id, 'wb-1']).source).toBe('worktree');
  });

  it('Workstream 6A: provides FIFO acquireLease on runtime pool, all 7 themes, all 19 BCP-47 locales with RTL, FNetwork, and createSocket', async () => {
    spyHeadlessRegisterPlugin();
    const pool = createUnitRuntimePool<{ id: string; count: number }>();
    let factoryCalls = 0;
    const order: string[] = [];

    const p1 = pool.acquireLease('unit-x', async () => {
      factoryCalls += 1;
      await new Promise((r) => setTimeout(r, 10));
      return { id: 'unit-x', count: factoryCalls };
    });
    const p2 = pool.acquireLease('unit-x', () => ({ id: 'unit-x', count: 999 }));

    const lease1 = await p1;
    order.push(`got-1:${lease1.value.count}`);
    let lease2Resolved = false;
    const p2Tracked = p2.then((l2) => {
      lease2Resolved = true;
      order.push(`got-2:${l2.value.count}`);
      return l2;
    });
    await Promise.resolve();
    expect(lease2Resolved).toBe(false);
    lease1.release();
    const lease2 = await p2Tracked;
    expect(factoryCalls).toBe(1);
    expect(order).toEqual(['got-1:1', 'got-2:1']);
    lease2.invalidate();

    const agentCollab = createAgentCollabRuntime({
      unitId: 'u-1',
      initialState: { id: 'u-1', name: 'v2', sheets: {} },
      initialRevision: 2,
      fetchHead: () => ({ revision: 3, snapshot: { id: 'u-1', name: 'v3', sheets: {} } }),
    });
    agentCollab.execute({ mode: 'write' }, (ctx) => {
      ctx.mutate((d) => {
        (d as any).local = true;
      });
    });
    const fetched = await agentCollab.fetch();
    expect(fetched.revision).toBe(3);
    expect(fetched.conflict).toBe(true);
    expect(fetched.status).toBe('conflict');

    for (const [preset, expectedRef] of [
      ['default', defaultTheme],
      ['blue', blueTheme],
      ['darkBlue', darkBlueTheme],
      ['green', greenTheme],
      ['orange', orangeTheme],
      ['purple', purpleTheme],
      ['red', redTheme],
      ['yellow', yellowTheme],
    ] as const) {
      expect(resolveUniverTheme(preset)).toEqual(expectedRef);
    }

    expect(UNIVER_SUPPORTED_BCP47_LOCALES).toHaveLength(19);
    for (const tag of UNIVER_SUPPORTED_BCP47_LOCALES) {
      const meta = resolveUniverLocaleMetadata(tag);
      expect(meta.tag).toBe(tag);
      expect(meta.region.length).toBe(2);
      resolveUniverLocale(tag);
      expect(getStoredLocaleTag({ 'univer.locale': tag })).toBe(tag);
    }
    expect(resolveUniverLocaleMetadata('ar-SA').direction).toBe('rtl');
    expect(resolveUniverLocaleMetadata('fa-IR').direction).toBe('rtl');
    expect(resolveUniverLocaleMetadata('zh-CN').direction).toBe('ltr');
    expect(() => resolveUniverLocale('not_a_valid_bcp47_tag!!!' as any)).toThrow(RangeError);

    const el = {} as HTMLElement;
    const boardHandle = mountBoards(el);
    try {
      const net = boardHandle.univerAPI.getNetwork();
      expect(typeof net.get).toBe('function');
      expect(typeof net.post).toBe('function');
      expect(typeof net.getSSE).toBe('function');
      const sock = boardHandle.univerAPI.createSocket('ws://localhost:9999/collab');
      expect(typeof sock.send).toBe('function');
      sock.close();
    } finally {
      await boardHandle.dispose();
    }
  });

  it('Workstream 6B: supports Facade catalog show, unified inspectContent, CSP-safe Facade execution, SVG->Slide & Typst->Doc compilers, and screenshot/lint enhancements', async () => {
    expect(UNIVER_FACADE_API_CATALOG.length).toBeGreaterThanOrEqual(20);
    const shown = showUniverApiSymbols(['FWorkbook.getActiveSheet', 'FRange.setValues']);
    expect(shown.found).toHaveLength(2);

    const slideSnap = compileSvgToSlideSnapshot(
      '<svg viewBox="0 0 960 540"><rect x="40" y="30" width="200" height="80" fill="#2563EB"/><text x="60" y="75">Quarterly Review</text></svg>'
    );
    const firstSlide = slideSnap.slides[slideSnap.slideOrder[0]];
    expect(firstSlide.elementOrder.length).toBeGreaterThanOrEqual(2);

    const typstDoc = compileTypstToDocSnapshot(
      '#set document(title: "Clean Room Spec")\n= Introduction\nHello *bold* and _italic_.\n- Item one\n- Item two'
    );
    expect(typstDoc.title).toBe('Clean Room Spec');
    expect(typstDoc.body?.dataStream).toContain('Introduction');

    const wbSnap = {
      id: 'wb-mcp',
      name: 'MCP Sheet',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          cellData: { 0: { 0: { v: 10 }, 1: { f: "='[wb-ext]Sheet1'!A1+5", v: 15 } } },
        },
      },
    };
    const inspected = inspectContent(
      { unitId: 'wb-mcp', unitType: 'excel', snapshot: wbSnap },
      'Sheet1!A1:B1'
    );
    expect((inspected.data as any).values[0][0]).toBe(10);

    const program = prepareContentExecutionProgram({
      unitId: 'wb-mcp',
      unitType: 'excel',
      code: [
        'const wb = univerAPI.getActiveWorkbook();',
        'const sheet = wb.getActiveSheet();',
        'const range = sheet.getRange("A2");',
        'range.setValue(99);',
        'return range.getValue();',
      ].join('\n'),
    });
    const execRes = await program.run(wbSnap);
    expect(execRes.result).toBe(99);
    expect(execRes.mutated).toBe(true);
    expect((execRes.snapshot as any).sheets.s1.cellData[1][0].v).toBe(99);

    const mcp = createUniverAgentTooling();
    mcp.registerUnit('wb-mcp', 'excel', wbSnap);
    const showToolRes = mcp.callTool('univer_show_api', {
      symbols: ['FUniver.getActiveWorkbook'],
    });
    expect(showToolRes.isError).toBeFalsy();
    const execToolRes = mcp.callTool('univer_execute_facade_code', {
      unitId: 'wb-mcp',
      code: 'const s = univerAPI.getActiveWorkbook().getActiveSheet(); s.getRange("C1").setValue("ok"); return s.getRange("C1").getValue();',
    });
    expect(execToolRes.isError).toBeFalsy();

    const shot = renderUnitScreenshotSvg('excel', wbSnap, {
      scale: 2,
      maxPages: 1,
      maxPixels: 500_000,
      formulaReferenceUnits: {
        'wb-ext': {
          id: 'wb-ext',
          sheetOrder: ['s1'],
          sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: 100 } } } } },
        },
      },
      embeddedUnits: [
        {
          targetUnitId: 'slides-child',
          targetUnitType: 'slides',
          snapshot: slideSnap,
          bounds: { x: 20, y: 20, width: 160, height: 90 },
        },
      ],
    });
    expect(shot.metadata.scale).toBe(2);
    expect(shot.svg).toContain('105');
    expect(resolveUnitScreenshotImageAssets('slides', slideSnap)).toEqual([]);

    const boardShot = renderUnitScreenshotSvg('boards', {
      id: 'b-1',
      name: 'Board',
      elementOrder: ['n1', 'n2'],
      frameOrder: [],
      elements: {
        n1: createDefaultBoardElement('shape', {
          id: 'n1',
          x: 10,
          y: 10,
          width: 100,
          height: 60,
          text: 'Node 1',
        }),
        n2: createDefaultBoardElement('shape', {
          id: 'n2',
          x: 30,
          y: 20,
          width: 100,
          height: 60,
          text: 'Node 2',
        }),
      },
    });
    expect(boardShot.layoutAnalysis).toBeDefined();
    expect(boardShot.layoutAnalysis?.overlapCount).toBeGreaterThanOrEqual(1);

    const slideLint = inspectSlideGlyphInkLint(slideSnap);
    expect(slideLint.coverage.pages).toHaveLength(1);
    expect(slideLint.coverage.rules.length).toBeGreaterThan(0);
    expect(typeof slideLint.fingerprint).toBe('string');
    expect(slideLint.fingerprint.length).toBeGreaterThan(0);
  });

  it('Workstream 7: validates collaborator policies in setObjectPermissions and exports Pro 1.6.3 presets', () => {
    const perm = createPermissionEngine();
    const res = perm.setObjectPermissions('doc-1', [
      { objectId: 'blk-ok', policy: 'members', memberIds: ['user-editor'] },
      { objectId: 'blk-bad', policy: 'invalid-policy' as any },
    ]);
    expect(res.refreshError).toBeNull();
    expect(res.failed).toHaveLength(1);
    expect(res.failed[0].objectId).toBe('blk-bad');

    perm.setPoint('doc-1', 'export', false);
    expect(perm.canPerformUnitAction('doc-1', 'export', 'user-editor')).toBe(false);
    expect(perm.getEntityPermission('doc-1', 'blk-ok', 'user-editor').editable).toBe(true);
    expect(perm.getElementPermission('doc-1', 'blk-ok', 'user-outsider').editable).toBe(false);

    expect(UniverSheetsAdvancedPreset().name).toBe('UniverSheetsAdvancedPreset');
    expect(UniverDocsAdvancedPreset().name).toBe('UniverDocsAdvancedPreset');
    expect(UniverSheetsCollaborationPreset().name).toBe('UniverSheetsCollaborationPreset');
    expect(UniverDocsCollaborationPreset().name).toBe('UniverDocsCollaborationPreset');
  });

  it('All 6 Suites /facade & Browser pdf-workbench: wires getBaseUI, Slides text editing facade, Sheets note/table facades, and pdf-workbench univerAPI + { container } overload', async () => {
    spyHeadlessRegisterPlugin();
    const prevHtmlEl = (globalThis as any).HTMLElement;
    class FakeHTMLElement {}
    (globalThis as any).HTMLElement = FakeHTMLElement;

    try {
      const baseEsm = mountBases(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        expect(typeof baseEsm.univerAPI.getBaseUI).toBe('function');
        expect(baseEsm.univerAPI.getBaseUI()).toBeDefined();
      } finally {
        await baseEsm.dispose();
      }

      const baseBrowser = await mountBrowserBase(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        expect(typeof baseBrowser.univerAPI.getBaseUI).toBe('function');
      } finally {
        await baseBrowser.dispose();
      }

      const slideEsm = mountSlides(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        const deck = slideEsm.univerAPI.getActiveSlideDeck()!;
        expect(deck.isTextEditing()).toBe(false);
        await expect(deck.endTextEditingAsync()).resolves.toBe(false);
      } finally {
        await slideEsm.dispose();
      }

      const slideBrowser = await mountBrowserSlides(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        expect(typeof slideBrowser.deck.isTextEditing).toBe('function');
        expect(typeof slideBrowser.deck.endTextEditingAsync).toBe('function');
      } finally {
        await slideBrowser.dispose();
      }

      const sheetHandle = mountWorkbook(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        const fSheet = sheetHandle.univerAPI.getActiveWorkbook()!.getActiveSheet();
        const fRange = fSheet.getRange('A1:B2');
        expect(typeof fRange.createOrUpdateNote).toBe('function');
        expect(typeof fSheet.addTable).toBe('function');
        expect(typeof fSheet.getSubTableInfos).toBe('function');
      } finally {
        await sheetHandle.dispose();
      }

      const pdfEsm = mountPdf(new FakeHTMLElement() as unknown as HTMLElement);
      try {
        expect(typeof pdfEsm.univerAPI.getCollaboration).toBe('function');
        expect(typeof pdfEsm.univerAPI.getNetwork).toBe('function');
      } finally {
        await pdfEsm.dispose();
      }

      await expect(mountBrowserPdfWorkbench(null as any)).rejects.toMatchObject({
        code: 'INVALID_INPUT',
      });
      await expect(mountBrowserPdfWorkbench({ container: null as any })).rejects.toMatchObject({
        code: 'INVALID_INPUT',
      });

      const pdfWb = await mountBrowserPdfWorkbench({
        container: new FakeHTMLElement() as unknown as HTMLElement,
        mode: 'workbench',
        defaultOpenInspector: false,
        snapshot: createEmptyBrowserPdf({ id: 'pdf-wb-overload' }),
      });
      try {
        expect(pdfWb.mode).toBe('workbench');
        expect(pdfWb.univer).toBeTruthy();
        expect(pdfWb.univerAPI).toBeTruthy();
        expect(typeof pdfWb.univerAPI.getActivePdf).toBe('function');
        expect(typeof pdfWb.univerAPI.getCollaboration).toBe('function');
      } finally {
        await pdfWb.dispose();
      }
    } finally {
      if (prevHtmlEl === undefined) {
        delete (globalThis as any).HTMLElement;
      } else {
        (globalThis as any).HTMLElement = prevHtmlEl;
      }
    }
  });
});
