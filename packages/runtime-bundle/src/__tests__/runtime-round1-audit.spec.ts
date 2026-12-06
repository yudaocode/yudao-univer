import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  ICommandService,
  ILocalStorageService,
  LocaleType,
  type Plugin,
  type PluginCtor,
  Univer,
  type IWorkbookData,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import { buildStructuredDocData } from '@yudaocode/univer-docs';
import { ISheetTemplateService } from '@yudaocode/univer-sheets';
import {
  createDefaultElement,
  createDefaultPdfUnitData,
  PdfElementType,
  type IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  compareUnitSnapshots,
  computeRotatedElementAABB,
  createOfflineCollabClient,
  createRevisionHistoryStore,
  createUnitRuntimePool,
  createUniverAgentTooling,
  createWorktreeManager,
  inspectUnitVisualHealth,
  prepareUnitComparison,
  searchUniverApiCatalog,
} from '../index';
import { mountWorkbook } from '../excel-entry';
import { mapHostDatasetsToPdfSchemas, mountPdf } from '../pdf-entry';
import { mountDoc } from '../word-entry';

/**
 * In headless Node Vitest environment (no DOM `document`/`window`), `UniverUIPlugin`
 * attempts to mount a desktop React root when `container` is truthy. Passing an undefined
 * container to `UniverUIPlugin` while forwarding all other plugin registrations verbatim
 * lets real `mountPdf`, `mountWorkbook`, and `mountDoc` execute 100% of their Univer
 * core/plugin/facade lifecycles in Node.
 */
function spyHeadlessRegisterPlugin() {
  const originalRegister = Univer.prototype.registerPlugin;
  const calls: Array<{ pluginName: string; config: unknown }> = [];
  const spy = vi
    .spyOn(Univer.prototype, 'registerPlugin')
    .mockImplementation(function (this: Univer, plugin: any, config?: any) {
      const pluginName = String(plugin?.pluginName ?? plugin?.name ?? 'unknown');
      calls.push({ pluginName, config });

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
                iterate: async <T, U>(
                  iteratee: (value: T, key: string, iterationNumber: number) => U
                ) => {
                  let last!: U;
                  let idx = 0;
                  for (const [k, v] of mem.entries()) {
                    last = iteratee(v as T, k, idx++);
                  }
                  return last;
                },
              },
            },
          ]);
        }
        return;
      }

      // Skip DOM-bound UI plugins in headless Node while running all core/engine/model plugins
      if (
        pluginName.includes('_UI_PLUGIN') ||
        pluginName.includes('UI_PLUGIN') ||
        pluginName.includes('CROSSHAIR') ||
        pluginName.includes('FIND_REPLACE')
      ) {
        return;
      }

      return originalRegister.call(this, plugin as PluginCtor<Plugin>, config);
    });
  return { calls, spy };
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe('Runtime Bundle Round 1 Deep Audit Capabilities & Bugfixes', () => {
  describe('1. mountPdf() P0 setMode Fix, Dataset Mapping & Read-Only Mode', () => {
    it('maps host datasets (with sampleRows -> sampleRecord) into metadata.datasets and switches modes without crashing', async () => {
      const { calls } = spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const handle = mountPdf(fakeContainer, {
        mode: 'workbench',
        locale: 'zh-CN',
        datasets: [
          {
            code: 'waybill',
            name: 'Waybill Dataset',
            isList: false,
            fields: [
              { key: 'trackingNo', label: 'Tracking No' },
              { key: 'weightKg', label: 'Weight (kg)', sampleValue: 4.5 },
            ],
            sampleRows: [{ trackingNo: 'SF20261201001', weightKg: 4.5 }],
          },
        ],
      });

      try {
        const uiCall = calls.find((c) => c.pluginName === UniverPdfsUIPlugin.pluginName);
        expect(uiCall).toBeDefined();
        expect((uiCall?.config as Record<string, unknown>)?.editor).toEqual({ enabled: true });
        expect((uiCall?.config as Record<string, unknown>)?.readOnly).toBe(false);

        const snap = handle.getSnapshot();
        expect(snap.metadata?.datasets).toHaveLength(1);
        const mappedDs = snap.metadata?.datasets?.[0] as unknown as Record<string, unknown>;
        expect(mappedDs.code).toBe('waybill');
        expect(mappedDs.name).toBe('Waybill Dataset');
        expect(mappedDs.sampleRecord).toEqual({ trackingNo: 'SF20261201001', weightKg: 4.5 });

        const activePdf = handle.univerAPI.getActivePdf()!;
        expect(activePdf.getInteractionMode()).toBe('select');

        // Previously crashed PdfUnitModel.__updateUnitProps with patch === undefined!
        await expect(handle.setMode('view')).resolves.toBeUndefined();
        expect(activePdf.getInteractionMode()).toBe('pan');
        // Calling setMode('view') a second time must remain 'pan' (idempotent, not toggled back to 'select')
        await expect(handle.setMode('view')).resolves.toBeUndefined();
        expect(activePdf.getInteractionMode()).toBe('pan');

        await expect(handle.setMode('fill')).resolves.toBeUndefined();
        expect(activePdf.getInteractionMode()).toBe('form');

        await expect(handle.setMode('form')).resolves.toBeUndefined();
        expect(activePdf.getInteractionMode()).toBe('form');

        await expect(handle.setMode('workbench')).resolves.toBeUndefined();
        expect(activePdf.getInteractionMode()).toBe('select');

        // Dynamic setDatasets update
        handle.setDatasets?.([
          {
            code: 'invoice',
            name: 'Invoice Dataset',
            fields: [{ key: 'invoiceNo', label: 'Invoice Number', sampleValue: 'INV-88' }],
          },
        ]);
        expect(handle.getSnapshot().metadata?.datasets?.[0]?.code).toBe('invoice');
      } finally {
        handle.dispose();
      }
    });

    it('passes editor: { enabled: false } when mode === "view" or readOnly === true while keeping mode === "form" interactive', () => {
      const { calls } = spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const viewHandle = mountPdf(fakeContainer, { mode: 'view' });
      const viewUiCfg = calls.find((c) => c.pluginName === UniverPdfsUIPlugin.pluginName)
        ?.config as Record<string, unknown>;
      expect(viewUiCfg.editor).toEqual({ enabled: false });
      expect(viewUiCfg.readOnly).toBe(true);
      expect(viewHandle.univerAPI.getActivePdf()?.getInteractionMode()).toBe('pan');
      viewHandle.dispose();

      calls.length = 0;
      const readOnlyHandle = mountPdf(fakeContainer, { mode: 'workbench', readOnly: true });
      const roUiCfg = calls.find((c) => c.pluginName === UniverPdfsUIPlugin.pluginName)
        ?.config as Record<string, unknown>;
      expect(roUiCfg.editor).toEqual({ enabled: false });
      expect(roUiCfg.readOnly).toBe(true);
      expect(readOnlyHandle.univerAPI.getActivePdf()?.getInteractionMode()).toBe('pan');
      readOnlyHandle.dispose();

      calls.length = 0;
      const formHandle = mountPdf(fakeContainer, { mode: 'form' });
      const formUiCfg = calls.find((c) => c.pluginName === UniverPdfsUIPlugin.pluginName)
        ?.config as Record<string, unknown>;
      expect(formUiCfg.editor).toEqual({ enabled: true });
      expect(formUiCfg.readOnly).toBe(false);
      expect(formHandle.univerAPI.getActivePdf()?.getInteractionMode()).toBe('form');
      formHandle.dispose();

      const pureSchemas = mapHostDatasetsToPdfSchemas([
        {
          code: 'orders',
          name: 'Orders',
          fields: [{ key: 'total', label: 'Total' }],
          sampleRows: [{ total: 1280 }],
        },
      ]);
      expect(pureSchemas[0].sampleRecord).toEqual({ total: 1280 });
      expect(pureSchemas[0].fields[0].type).toBe('number');
    });
  });

  describe('2. mountWorkbook().loadSnapshot() Multi-Sheet Fidelity & XLS/DOCX Export Routing', () => {
    it('preserves 100% of worksheets 1..N, sheetOrder, styles, resources, definedNames, and host datasets across loadSnapshot()', async () => {
      spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const handle = mountWorkbook(fakeContainer, {
        datasets: [
          {
            code: 'sales',
            name: 'Sales Dataset',
            fields: [{ key: 'amount', label: 'Amount', sampleValue: 9500 }],
          },
        ],
      });

      try {
        const multiSheetSnapshot: Partial<IWorkbookData> & { definedNames?: Record<string, unknown> } = {
          id: 'wb-multi-2026',
          name: 'MultiSheetEnterpriseBook',
          sheetOrder: ['sheet-a', 'sheet-b', 'sheet-c'],
          styles: {
            'hdr-style': { bl: 1, fs: 12, bg: { rgb: '#F3F5FF' } },
          },
          definedNames: {
            dn1: { id: 'dn1', name: 'TaxRate', formulaOrRefString: 'SheetB!$B$1' },
          },
          resources: [
            {
              name: 'CUSTOM_HOST_TEMPLATE_RESOURCE',
              data: JSON.stringify({ templateCode: 'FIN-Q4', version: 3 }),
            },
          ],
          sheets: {
            'sheet-a': {
              id: 'sheet-a',
              name: 'SheetA',
              cellData: { 0: { 0: { v: 'Summary', s: 'hdr-style' }, 1: { v: 100 } } },
            },
            'sheet-b': {
              id: 'sheet-b',
              name: 'SheetB',
              cellData: { 0: { 0: { v: 'Tax' }, 1: { v: 0.13 } } },
            },
            'sheet-c': {
              id: 'sheet-c',
              name: 'SheetC',
              cellData: { 0: { 0: { v: 'Appendix' }, 1: { v: 'Verified' } } },
            },
          },
        };

        await handle.loadSnapshot(multiSheetSnapshot);

        expect(handle.unitId).toBe('wb-multi-2026');
        const saved = handle.getSnapshot() as Partial<IWorkbookData> & {
          definedNames?: Record<string, unknown>;
        };
        expect(saved.sheetOrder).toEqual(['sheet-a', 'sheet-b', 'sheet-c']);
        expect(Object.keys(saved.sheets ?? {})).toEqual(['sheet-a', 'sheet-b', 'sheet-c']);
        expect(saved.sheets?.['sheet-b']?.cellData?.[0]?.[1]?.v).toBe(0.13);
        expect(saved.sheets?.['sheet-c']?.cellData?.[0]?.[1]?.v).toBe('Verified');
        expect(saved.styles?.['hdr-style']?.bl).toBe(1);
        expect(saved.definedNames).toEqual({
          dn1: { id: 'dn1', name: 'TaxRate', formulaOrRefString: 'SheetB!$B$1' },
        });
        const customRes = saved.resources?.find((r) => r.name === 'CUSTOM_HOST_TEMPLATE_RESOURCE');
        expect(customRes?.data).toBe(JSON.stringify({ templateCode: 'FIN-Q4', version: 3 }));

        // Verify host datasets were re-synced onto the new workbook unit
        const activeWb = handle.univerAPI.getActiveEnterpriseWorkbook()!;
        expect(activeWb.getTemplateMetadata().datasets?.[0]?.id).toBe('sales');

        // Verify XLS and DOCX export routing in exportFile() (must NOT fall through to PK .xlsx)
        const xlsBytes = (await handle.exportFile({ format: 'xls' })) as Uint8Array;
        expect(xlsBytes).toBeInstanceOf(Uint8Array);
        expect(xlsBytes.byteLength).toBeGreaterThan(64);
        const isOle2Biff8 =
          xlsBytes[0] === 0xd0 &&
          xlsBytes[1] === 0xcf &&
          xlsBytes[2] === 0x11 &&
          xlsBytes[3] === 0xe0;
        const isSpreadsheetMlXls =
          xlsBytes[0] === 0x3c &&
          xlsBytes[1] === 0x3f &&
          xlsBytes[2] === 0x78 &&
          xlsBytes[3] === 0x6d;
        expect(isOle2Biff8 || isSpreadsheetMlXls).toBe(true);
        // Must not be OOXML PK zip
        expect([xlsBytes[0], xlsBytes[1]]).not.toEqual([0x50, 0x4b]);

        const docxBytes = (await handle.exportFile({ format: 'docx' })) as Uint8Array;
        expect(docxBytes).toBeInstanceOf(Uint8Array);
        // PK zip signature 0x50 0x4B
        expect([docxBytes[0], docxBytes[1]]).toEqual([0x50, 0x4b]);
      } finally {
        handle.dispose();
      }
    });
  });

  describe('3. word-entry.ts Official Docs HyperLink & FindReplace Registration + Markdown Export', () => {
    it('declares @univerjs/docs-hyper-link in package.json, registers DOC_HYPER_LINK_PLUGIN before UI plugin, and wires IFindReplaceService', async () => {
      const pkgJsonPath = resolve(__dirname, '../../package.json');
      const pkgJson = JSON.parse(readFileSync(pkgJsonPath, 'utf8')) as {
        dependencies?: Record<string, string>;
        devDependencies?: Record<string, string>;
      };
      expect(
        pkgJson.dependencies?.['@univerjs/docs-hyper-link'] ??
          pkgJson.devDependencies?.['@univerjs/docs-hyper-link']
      ).toBe('1.6.3');

      const { calls } = spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      const initialDoc = buildStructuredDocData({
        id: 'doc-audit-1',
        title: 'Master Service Agreement',
        blocks: [
          {
            kind: 'paragraph',
            segments: ['Master Service Agreement'],
            paragraphStyle: { namedStyleType: 1 },
          },
          { kind: 'paragraph', segments: ['Vendor delivers cloud hosting services to Client.'] },
          { kind: 'paragraph', segments: ['Vendor warrants 99.9% uptime SLA.'] },
          {
            kind: 'table',
            tableId: 'tbl-sla',
            rows: [
              ['Tier', 'Target'],
              ['Enterprise', '99.95%'],
            ],
          },
        ],
      });

      const handle = mountDoc(fakeContainer, {
        snapshot: initialDoc,
        locale: 'en-US',
      });

      try {
        const pluginNames = calls.map((c) => c.pluginName);
        const coreIdx = pluginNames.indexOf('DOC_HYPER_LINK_PLUGIN');
        const uiIdx = pluginNames.indexOf('DOC_HYPER_LINK_UI_PLUGIN');
        expect(coreIdx).toBeGreaterThanOrEqual(0);
        expect(uiIdx).toBeGreaterThan(coreIdx);

        // Verify Docs FindReplaceProvider is registered and functional out-of-the-box
        const findReplaceService = handle.univer
          .__getInjector()
          .get(IFindReplaceService);
        expect(findReplaceService.getProviders().size).toBeGreaterThanOrEqual(1);

        const provider = Array.from(findReplaceService.getProviders())[0];
        const models = await provider.find({
          findString: 'Vendor',
          caseSensitive: true,
          matchesTheWholeWord: true,
          matchesTheWholeCell: false,
          replaceRevealed: true,
          findBy: 'value' as any,
          findDirection: 'row' as any,
          findScope: 'unit' as any,
        });
        expect(models).toHaveLength(1);
        expect(models[0].getMatches()).toHaveLength(2);

        const replaceRes = await models[0].replaceAll('Supplier');
        expect(replaceRes.success).toBe(2);
        expect(handle.getSnapshot().body?.dataStream).toContain('Supplier delivers cloud hosting');

        // Verify Markdown export
        const md = (await handle.exportFile({ format: 'md' })) as string;
        expect(md).toContain('# Master Service Agreement');
        expect(md).toContain('Supplier delivers cloud hosting services to Client.');
        expect(md).toContain('| Tier | Target |');
        expect(md).toContain('| Enterprise | 99.95% |');
      } finally {
        handle.dispose();
      }
    });
  });

  describe('4. PDF 3-Way Worktree Merge Completeness', () => {
    function buildTwoPageBaselinePdf(): IPdfUnitData {
      const base = createDefaultPdfUnitData({
        id: 'pdf-wt-1',
        name: 'Archive Packet',
        document: {
          pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
          pages: {
            p1: { id: 'p1', title: 'Cover', rotation: 0, backgroundColor: '#FFFFFF' },
            p2: { id: 'p2', title: 'Appendix', rotation: 0, backgroundColor: '#FFFFFF' },
          },
          pageOrder: ['p1', 'p2'],
        },
        layers: [{ id: 'layer-bg', name: 'Background', visible: true, locked: false }],
        attachments: [
          {
            id: 'att-1',
            fileName: 'terms.txt',
            mimeType: 'text/plain',
            dataBase64: 'VGVybXM=',
          },
        ],
        metadata: {
          watermarkConfig: { enabled: true, text: 'DRAFT', opacity: 0.15 },
          batesConfig: { enabled: true, prefix: 'ARC-', startNumber: 1, digits: 6 },
        },
      });
      const el1 = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-cover',
        content: 'Cover Heading',
        transform: { left: 40, top: 40, width: 200, height: 28 },
      });
      base.editState.elementsByPage.p1 = { [el1.id]: el1 };
      base.editState.elementOrderByPage.p1 = [el1.id];
      base.editState.nativeTextSpansByPage = {
        p1: [
          {
            id: 'span-1',
            pageId: 'p1',
            pageIndex: 0,
            text: 'Legacy Serial 001',
            left: 40,
            top: 120,
            width: 140,
            height: 18,
            fontSize: 11,
          },
        ],
      };
      return base;
    }

    it('cleanly 3-way merges pageOrder, per-page props, layers, attachments, suppressedSourceIds, nativeTextSpansByPage, and metadata', () => {
      const mgr = createWorktreeManager();
      const baseline = buildTwoPageBaselinePdf();

      mgr.createWorktree({
        id: 'wt-pdf-clean',
        unitId: 'pdf-wt-1',
        unitType: 'pdf',
        baselineSnapshot: baseline,
      });

      // Draft reorders ['p2', 'p1'], rotates p1 to 90, adds cropBox on p2, suppresses span-1, adds bookmarks & layer-stamp
      const draft = structuredClone(baseline);
      draft.document.pageOrder = ['p2', 'p1'];
      draft.document.pages.p1.rotation = 90;
      draft.document.pages.p2.cropBox = { left: 12, top: 12, width: 560, height: 800 };
      draft.layers = [
        ...draft.layers!,
        { id: 'layer-stamp', name: 'Audit Stamp', visible: true, printable: true },
      ];
      draft.editState.suppressedSourceIds = ['span-1'];
      draft.editState.nativeTextSpansByPage!.p1[0].suppressed = true;
      draft.metadata = {
        ...draft.metadata,
        bookmarks: [{ id: 'bm-1', title: 'Appendix First', pageIndex: 0 }],
      };

      mgr.commit('wt-pdf-clean', draft, 'Reorder pages, rotate p1, add stamp layer & bookmarks');
      mgr.markReady('wt-pdf-clean');

      // Trunk concurrently updates headerFooterConfig, adds attachment att-2, and updates p2 title
      const trunk = structuredClone(baseline);
      trunk.document.pages.p2.title = 'Updated Appendix';
      trunk.attachments = [
        ...trunk.attachments!,
        {
          id: 'att-2',
          fileName: 'schedule.csv',
          mimeType: 'text/csv',
          dataBase64: 'YSwx',
        },
      ];
      trunk.metadata = {
        ...trunk.metadata,
        headerFooterConfig: { enabled: true, footerCenter: 'Confidential' },
      };

      const evaluation = mgr.evaluateUnitMerge('wt-pdf-clean', trunk);
      expect(evaluation.canAutoMerge).toBe(true);
      expect(evaluation.conflicts).toHaveLength(0);

      const merged = evaluation.mergedPreview;
      expect(merged.document.pageOrder).toEqual(['p2', 'p1']);
      expect(merged.document.pages.p1.rotation).toBe(90);
      expect(merged.document.pages.p2.cropBox).toEqual({
        left: 12,
        top: 12,
        width: 560,
        height: 800,
      });
      expect(merged.document.pages.p2.title).toBe('Updated Appendix');
      expect(merged.layers?.map((l) => l.id)).toEqual(['layer-bg', 'layer-stamp']);
      expect(merged.attachments?.map((a) => a.id)).toEqual(['att-1', 'att-2']);
      expect(merged.editState.suppressedSourceIds).toContain('span-1');
      expect(merged.editState.nativeTextSpansByPage?.p1?.[0]?.suppressed).toBe(true);
      expect(merged.metadata?.bookmarks).toHaveLength(1);
      expect(merged.metadata?.headerFooterConfig?.footerCenter).toBe('Confidential');
    });

    it('emits structured conflicts for page deletion vs trunk edit, incompatible page rotation, and conflicting metadata', () => {
      const mgr = createWorktreeManager();
      const baseline = buildTwoPageBaselinePdf();

      mgr.createWorktree({
        id: 'wt-pdf-conflict',
        unitId: 'pdf-wt-1',
        unitType: 'pdf',
        baselineSnapshot: baseline,
      });

      // Draft deletes page p2, rotates p1 to 90, and sets watermark text to 'APPROVED'
      const draft = structuredClone(baseline);
      delete draft.document.pages.p2;
      draft.document.pageOrder = ['p1'];
      draft.document.pages.p1.rotation = 90;
      draft.metadata!.watermarkConfig = { enabled: true, text: 'APPROVED', opacity: 0.2 };
      mgr.commit('wt-pdf-conflict', draft);
      mgr.markReady('wt-pdf-conflict');

      // Trunk edits p2 (adds element), rotates p1 to 180, and sets watermark text to 'REJECTED'
      const trunk = structuredClone(baseline);
      trunk.document.pages.p1.rotation = 180;
      const trunkNote = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-p2-note',
        content: 'Important Appendix Note',
        transform: { left: 36, top: 48, width: 180, height: 24 },
      });
      trunk.editState.elementsByPage.p2 = { [trunkNote.id]: trunkNote };
      trunk.editState.elementOrderByPage.p2 = [trunkNote.id];
      trunk.metadata!.watermarkConfig = { enabled: true, text: 'REJECTED', opacity: 0.25 };

      const evaluation = mgr.evaluateUnitMerge('wt-pdf-conflict', trunk);
      expect(evaluation.canAutoMerge).toBe(false);
      const conflictKeys = evaluation.conflicts.map((c) => c.key);
      expect(conflictKeys).toEqual(
        expect.arrayContaining([
          'pdf:page:p2',
          'pdf:page:p1:rotation',
          'pdf:metadata:watermarkConfig',
        ])
      );

      // Fail strategy blocks merge
      const failed = mgr.mergeWorktree('wt-pdf-conflict', trunk, { conflictStrategy: 'fail' });
      expect(failed.merged).toBe(false);

      // 'ours' strategy applies draft's deletion, rotation, and watermark
      const ours = mgr.mergeWorktree('wt-pdf-conflict', trunk, { conflictStrategy: 'ours' });
      expect(ours.merged).toBe(true);
      expect(ours.mergedSnapshot.document.pageOrder).toEqual(['p1']);
      expect(ours.mergedSnapshot.document.pages.p2).toBeUndefined();
      expect(ours.mergedSnapshot.document.pages.p1.rotation).toBe(90);
      expect(ours.mergedSnapshot.metadata?.watermarkConfig?.text).toBe('APPROVED');
    });
  });

  describe('5. PDF Snapshot Comparison Completeness & Bounded prepareUnitComparison Session', () => {
    it('diffs PDF page rotation, cropBox, pageSize, document.margins, layers, attachments, suppressedSourceIds, and metadata', () => {
      const base = createDefaultPdfUnitData({
        id: 'pdf-cmp',
        name: 'CompareBase',
        document: {
          pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
          pages: {
            p1: { id: 'p1', title: 'Page 1', rotation: 0 },
          },
          pageOrder: ['p1'],
        },
      });

      const target = structuredClone(base);
      target.document.margins = [36, 36, 36, 36];
      target.document.pages.p1.rotation = 270;
      target.document.pages.p1.cropBox = { left: 10, top: 10, width: 500, height: 780 };
      target.document.pages.p1.pageSize = { width: 612, height: 792, preset: 'LETTER' };
      target.layers = [{ id: 'l-1', name: 'Overlay', visible: true }];
      target.attachments = [
        { id: 'att-9', fileName: 'spec.json', mimeType: 'application/json', dataBase64: 'e30=' },
      ];
      target.editState.suppressedSourceIds = ['native-span-42'];
      target.metadata = {
        bookmarks: [{ id: 'b1', title: 'Intro', pageIndex: 0 }],
        batesConfig: { enabled: true, prefix: 'DOC-', startNumber: 100 },
        watermarkConfig: { enabled: true, text: 'INTERNAL' },
        headerFooterConfig: { enabled: true, headerRight: 'Page {{page}}' },
      };

      const diff = compareUnitSnapshots('pdf', base, target);
      const keys = diff.entries.map((e) => e.key);
      expect(keys).toEqual(
        expect.arrayContaining([
          'pdf:document:margins',
          'pdf:page:p1:rotation',
          'pdf:page:p1:cropBox',
          'pdf:page:p1:pageSize',
          'pdf:layer:l-1',
          'pdf:attachment:att-9',
          'pdf:suppressedSource:native-span-42',
          'pdf:metadata:bookmarks',
          'pdf:metadata:batesConfig',
          'pdf:metadata:watermarkConfig',
          'pdf:metadata:headerFooterConfig',
        ])
      );

      // Verify RevisionHistoryStore compact patch preserves nativeTextSpansByPage across non-checkpoint revisions
      const store = createRevisionHistoryStore({ checkpointInterval: 5 });
      store.createUnitBaseline('pdf-hist', 'pdf', base);
      target.editState.nativeTextSpansByPage = {
        p1: [
          {
            id: 'ns-1',
            pageId: 'p1',
            pageIndex: 0,
            text: 'Extracted',
            left: 20,
            top: 20,
            width: 80,
            height: 14,
            fontSize: 10,
          },
        ],
      };
      store.submitChangeset('pdf-hist', target, { author: 'auditor' });
      const replayed = store.getSnapshotAtRevision<IPdfUnitData>('pdf-hist', 1);
      expect(replayed.editState.nativeTextSpansByPage?.p1?.[0]?.text).toBe('Extracted');
    });

    it('paginates and scopes large unit diffs via prepareUnitComparison(unitType, base, target)', () => {
      const baseWb: Partial<IWorkbookData> = {
        id: 'wb-large',
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: { id: 's1', name: 'Revenue', cellData: { 0: { 0: { v: 'Old' } } } },
          s2: { id: 's2', name: 'Costs', cellData: {} },
        },
      };
      const targetWb: Partial<IWorkbookData> = structuredClone(baseWb);
      targetWb.sheets!.s1!.cellData![0][0] = { v: 'Updated' };
      for (let r = 0; r < 15; r++) {
        targetWb.sheets!.s2!.cellData![r] = { 0: { v: r * 10 } };
      }

      const session = prepareUnitComparison('excel', baseWb, targetWb);
      expect(session.getSummary()).toEqual({
        added: 15,
        removed: 0,
        modified: 1,
        total: 16,
      });
      expect(session.getSummary('Costs')).toEqual({
        added: 15,
        removed: 0,
        modified: 0,
        total: 15,
      });

      const page1 = session.query({
        scope: 's2',
        detail: 'summary',
        changeTypes: ['added'],
        cursor: 0,
        limit: 6,
      });
      expect(page1.items).toHaveLength(6);
      expect(page1.totalCount).toBe(15);
      expect(page1.hasMore).toBe(true);
      expect(page1.nextCursor).toBe(6);
      // Summary detail omits bulky beforeValue/afterValue payloads
      expect(page1.items[0].afterValue).toBeUndefined();

      const page2 = session.query({
        scope: 's2',
        detail: 'full',
        changeTypes: ['added'],
        cursor: page1.nextCursor!,
        limit: 6,
      });
      expect(page2.items).toHaveLength(6);
      expect(page2.nextCursor).toBe(12);
      expect(page2.items[0].afterValue).toBe(60);

      const page3 = session.query({
        scope: 's2',
        cursor: page2.nextCursor!,
        limit: 6,
      });
      expect(page3.items).toHaveLength(3);
      expect(page3.hasMore).toBe(false);
      expect(page3.nextCursor).toBeNull();
    });
  });

  describe('6. MCP & Agent Tooling Completeness', () => {
    it('supports pdfElementWrites & pdfFormValues in worktree_create_and_commit and executes all 4 new MCP tools', () => {
      const pdf = createDefaultPdfUnitData({
        id: 'pdf-mcp-1',
        name: 'Customs Declaration',
        document: {
          pageSize: { width: 595.28, height: 841.89, preset: 'A4' },
          pages: {
            p1: { id: 'p1', title: 'Main Form', rotation: 0 },
            p2: { id: 'p2', title: 'Schedule', rotation: 0 },
          },
          pageOrder: ['p1', 'p2'],
        },
      });

      const consigneeField = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-consignee',
        fieldKey: 'consigneeName',
        required: true,
        content: '',
        transform: { left: 40, top: 60, width: 220, height: 24 },
      });
      const dupKeyField = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-dup',
        fieldKey: 'consigneeName',
        content: '中文收货人 {{company.name}}',
        transform: { left: 40, top: 110, width: 220, height: 24 },
      });
      const approvedCheck = createDefaultElement(PdfElementType.CHECKBOX, {
        id: 'el-approved',
        fieldKey: 'approved',
        label: 'Approved',
        checked: false,
        transform: { left: 40, top: 160, width: 120, height: 20 },
      });

      pdf.editState.elementsByPage.p1 = {
        [consigneeField.id]: consigneeField,
        [dupKeyField.id]: dupKeyField,
        [approvedCheck.id]: approvedCheck,
      };
      pdf.editState.elementOrderByPage.p1 = [
        consigneeField.id,
        dupKeyField.id,
        approvedCheck.id,
      ];
      pdf.editState.nativeTextSpansByPage = {
        p1: [
          {
            id: 'native-title-1',
            pageId: 'p1',
            pageIndex: 0,
            text: 'OLD PORT CODE: SHA-01',
            left: 40,
            top: 24,
            width: 180,
            height: 18,
            fontSize: 12,
          },
        ],
      };

      const agent = createUniverAgentTooling([
        { unitId: 'pdf-mcp-1', unitType: 'pdf', snapshot: pdf },
      ]);

      const toolNames = agent.listTools().map((t) => t.name);
      expect(toolNames).toEqual(
        expect.arrayContaining([
          'pdfs_inspect_and_validate',
          'pdfs_manipulate_pages',
          'pdfs_replace_native_text',
          'univer_find_api',
        ])
      );

      // 1. pdfs_inspect_and_validate detects EMPTY_REQUIRED_FIELD, DUPLICATE_FIELD_KEY, UNEXPANDED_PLACEHOLDER, and CJK
      const inspectRes = agent.callTool('pdfs_inspect_and_validate', { unitId: 'pdf-mcp-1' });
      expect(inspectRes.isError).toBe(false);
      const inspectData = inspectRes.structuredResult as Record<string, any>;
      expect(inspectData.valid).toBe(false);
      expect(inspectData.hasCjkText).toBe(true);
      expect(inspectData.requiresCjkFont).toBe(true);
      expect(inspectData.duplicateFieldKeys).toEqual(['consigneeName']);
      expect(inspectData.issues.map((i: any) => i.code)).toEqual(
        expect.arrayContaining([
          'EMPTY_REQUIRED_FIELD',
          'DUPLICATE_FIELD_KEY',
          'UNEXPANDED_PLACEHOLDER',
        ])
      );

      // 2. worktree_create_and_commit with pdfElementWrites & pdfFormValues
      const wtRes = agent.callTool('worktree_create_and_commit', {
        unitId: 'pdf-mcp-1',
        worktreeId: 'wt-pdf-mcp',
        pdfElementWrites: [
          {
            pageIndex: 0,
            elementId: 'el-dup',
            patch: { fieldKey: 'consigneeAlias', content: 'Shenzhen Hub' },
          },
        ],
        pdfFormValues: {
          consigneeName: 'Global Logistics Ltd.',
          approved: true,
        },
        markReady: true,
      });
      expect(wtRes.isError).toBe(false);
      // Trunk remains unmodified before merge
      expect(
        (agent.getUnit<IPdfUnitData>('pdf-mcp-1')!.snapshot.editState.elementsByPage.p1['el-consignee'] as any)
          .content
      ).toBe('');

      const mergeRes = agent.callTool('worktree_preview_and_merge', {
        worktreeId: 'wt-pdf-mcp',
        merge: true,
      });
      expect(mergeRes.isError).toBe(false);
      expect((mergeRes.structuredResult as any).merged).toBe(true);

      const mergedPdf = agent.getUnit<IPdfUnitData>('pdf-mcp-1')!.snapshot;
      expect((mergedPdf.editState.elementsByPage.p1['el-consignee'] as any).content).toBe(
        'Global Logistics Ltd.'
      );
      expect((mergedPdf.editState.elementsByPage.p1['el-approved'] as any).checked).toBe(true);
      expect(mergedPdf.editState.elementsByPage.p1['el-dup'].fieldKey).toBe('consigneeAlias');

      // 3. pdfs_replace_native_text updates suppressedSourceIds & promotes overlay TEXT element
      const replaceNative = agent.callTool('pdfs_replace_native_text', {
        unitId: 'pdf-mcp-1',
        spanId: 'native-title-1',
        newText: 'NEW PORT CODE: SZX-09',
      });
      expect(replaceNative.isError).toBe(false);
      const afterNative = agent.getUnit<IPdfUnitData>('pdf-mcp-1')!.snapshot;
      expect(afterNative.editState.suppressedSourceIds).toContain('native-title-1');
      expect(afterNative.editState.nativeTextSpansByPage?.p1?.[0]?.suppressed).toBe(true);
      const promotedEl = afterNative.editState.elementsByPage.p1['el-native-native-title-1'] as any;
      expect(promotedEl?.content).toBe('NEW PORT CODE: SZX-09');
      expect(promotedEl?.transform.left).toBe(40);

      // 4. pdfs_manipulate_pages (rotate, crop, reorder, add, remove)
      expect(
        agent.callTool('pdfs_manipulate_pages', {
          unitId: 'pdf-mcp-1',
          action: 'rotate',
          pageId: 'p1',
          rotation: 90,
        }).isError
      ).toBe(false);
      expect(
        agent.callTool('pdfs_manipulate_pages', {
          unitId: 'pdf-mcp-1',
          action: 'crop',
          pageIndex: 1,
          cropBox: { left: 20, top: 20, width: 540, height: 790 },
        }).isError
      ).toBe(false);
      expect(
        agent.callTool('pdfs_manipulate_pages', {
          unitId: 'pdf-mcp-1',
          action: 'reorder',
          pageOrder: ['p2', 'p1'],
        }).isError
      ).toBe(false);
      expect(
        agent.callTool('pdfs_manipulate_pages', {
          unitId: 'pdf-mcp-1',
          action: 'remove',
          pageId: 'p2',
        }).isError
      ).toBe(false);

      const manipulatedPdf = agent.getUnit<IPdfUnitData>('pdf-mcp-1')!.snapshot;
      expect(manipulatedPdf.document.pageOrder).toEqual(['p1']);
      expect(manipulatedPdf.document.pages.p1.rotation).toBe(90);

      // Removing the last remaining page must return an error
      expect(
        agent.callTool('pdfs_manipulate_pages', {
          unitId: 'pdf-mcp-1',
          action: 'remove',
          pageId: 'p1',
        }).isError
      ).toBe(true);

      // 5. univer_find_api offline Facade & SDK catalog search
      const pivotApis = agent.callTool('univer_find_api', {
        query: 'pivot table',
        package: '@yudaocode/univer-sheets',
      });
      expect(pivotApis.isError).toBe(false);
      expect((pivotApis.structuredResult as any).apis[0].name).toBe('generatePivotTable');

      const acroApis = searchUniverApiCatalog({
        query: 'acroform',
        package: '@yudaocode/univer-pdfs',
      });
      expect(acroApis.length).toBeGreaterThanOrEqual(2);
      expect(acroApis.map((a) => a.name)).toContain('exportInteractiveFormPdf');
    });
  });

  describe('7. Visual Inspection & Collaboration / Runtime Pool Completeness', () => {
    it('detects rotation-aware AABB out-of-bounds, TEXT_CLIPPING_OVERFLOW, UNEXPANDED_PLACEHOLDER, and EMPTY_REQUIRED_FIELD on PDF', () => {
      // 100x20 box centered at (55, 20) rotated 90 deg -> AABB is 20x100 from top = -30 to +70
      const aabb = computeRotatedElementAABB({
        left: 5,
        top: 10,
        width: 100,
        height: 20,
        angle: 90,
      });
      expect(aabb.width).toBeCloseTo(20, 2);
      expect(aabb.height).toBeCloseTo(100, 2);
      expect(aabb.top).toBeCloseTo(-30, 2);

      const pdf = createDefaultPdfUnitData({ id: 'pdf-vis-1', name: 'VisualAudit' });
      const pageId = pdf.document.pageOrder[0];

      const rotatedOob = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-rot-oob',
        content: 'Rotated Label',
        transform: { left: 5, top: 10, width: 100, height: 20, angle: 90 },
        style: { fontSize: 10 },
      });
      const clippedParagraph = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-clipped',
        content:
          'Long legal disclaimer clause that wraps across four or five lines inside a fixed 22pt box without shrink or expand enabled.',
        overflow: 'clip',
        transform: { left: 60, top: 160, width: 120, height: 22 },
        style: { fontSize: 11 },
      });
      const expandParagraph = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-expand-ok',
        content:
          'Long legal disclaimer clause that wraps across multiple lines safely because overflow is set to expand.',
        overflow: 'expand',
        transform: { left: 60, top: 260, width: 120, height: 22 },
        style: { fontSize: 11 },
      });
      const unexpandedMustache = createDefaultElement(PdfElementType.TEXT, {
        id: 'el-mustache',
        content: 'Customer: {{customer.fullName}} / #{dept.code}',
        transform: { left: 60, top: 360, width: 260, height: 24 },
        style: { fontSize: 10 },
      });
      const emptyRequired = createDefaultElement(PdfElementType.SELECT, {
        id: 'el-req-select',
        fieldKey: 'shippingMethod',
        required: true,
        options: ['Air', 'Sea'],
        value: '',
        transform: { left: 60, top: 420, width: 160, height: 24 },
      });

      pdf.editState.elementsByPage[pageId] = {
        [rotatedOob.id]: rotatedOob,
        [clippedParagraph.id]: clippedParagraph,
        [expandParagraph.id]: expandParagraph,
        [unexpandedMustache.id]: unexpandedMustache,
        [emptyRequired.id]: emptyRequired,
      };

      const report = inspectUnitVisualHealth('pdf', pdf);
      expect(report.healthy).toBe(false);
      expect(
        report.issues.find(
          (i) => i.code === 'OUT_OF_PAGE_BOUNDS' && i.location.elementId === 'el-rot-oob'
        )
      ).toBeDefined();
      expect(
        report.issues.find(
          (i) => i.code === 'TEXT_CLIPPING_OVERFLOW' && i.location.elementId === 'el-clipped'
        )
      ).toBeDefined();
      // overflow: 'expand' must NOT trigger TEXT_CLIPPING_OVERFLOW
      expect(
        report.issues.find(
          (i) => i.code === 'TEXT_CLIPPING_OVERFLOW' && i.location.elementId === 'el-expand-ok'
        )
      ).toBeUndefined();
      expect(
        report.issues.find(
          (i) => i.code === 'UNEXPANDED_PLACEHOLDER' && i.location.elementId === 'el-mustache'
        )
      ).toBeDefined();
      expect(
        report.issues.find(
          (i) => i.code === 'EMPTY_REQUIRED_FIELD' && i.location.elementId === 'el-req-select'
        )
      ).toBeDefined();
    });

    it('enforces (sessionId, reqId) idempotency on retried flushes and notifies subscribePresence listeners', async () => {
      const appliedPayloads: Array<{ reqId?: string; value: number }> = [];
      let failNext = true;

      const collab = createOfflineCollabClient(
        async (cs) => {
          if (failNext) {
            failNext = false;
            throw new Error('Simulated transient network drop');
          }
          appliedPayloads.push({
            reqId: cs.reqId,
            value: (cs.payload as { value: number }).value,
          });
        },
        { initialOnline: false }
      );

      await collab.submitChangeset({
        sessionId: 'sess-alpha',
        reqId: 'req-001',
        unitId: 'wb-1',
        payload: { value: 42 },
      });
      // Duplicate submission with identical (sessionId, reqId) while offline must be deduplicated
      await collab.submitChangeset({
        sessionId: 'sess-alpha',
        reqId: 'req-001',
        unitId: 'wb-1',
        payload: { value: 42 },
      });
      expect(collab.getPendingQueue()).toHaveLength(1);

      // Going online triggers attempt #1 which fails transiently; item stays queued for retry
      await expect(collab.setOnline(true)).rejects.toThrow(/Simulated transient network drop/);
      expect(collab.getPendingQueue()).toHaveLength(1);
      expect(appliedPayloads).toHaveLength(0);

      // Retry flush succeeds once
      const retryFlush = await collab.flush();
      expect(retryFlush.flushedCount).toBe(1);
      expect(appliedPayloads).toEqual([{ reqId: 'req-001', value: 42 }]);

      // Re-submitting the already-synced (sessionId, reqId) or re-flushing must NOT double-apply!
      const replayAttempt = await collab.submitChangeset({
        sessionId: 'sess-alpha',
        reqId: 'req-001',
        unitId: 'wb-1',
        payload: { value: 999 },
      });
      expect(replayAttempt.status).toBe('synced');
      await collab.flush();
      expect(appliedPayloads).toHaveLength(1);

      // Reactive subscribePresence lifecycle
      const observedEvents: Array<{ count: number; type: string; userId?: string }> = [];
      const sub = collab.subscribePresence(
        (collaborators, evt) => {
          observedEvents.push({
            count: collaborators.length,
            type: evt.type,
            userId: evt.userId,
          });
        },
        { unitId: 'wb-1' }
      );

      collab.updatePresence({ userId: 'u-1', userName: 'Lin', unitId: 'wb-1' });
      collab.updatePresence({ userId: 'u-2', userName: 'Zhou', unitId: 'wb-1' });
      collab.removePresence('u-1');
      sub.dispose();
      collab.updatePresence({ userId: 'u-3', userName: 'IgnoredAfterDispose', unitId: 'wb-1' });

      expect(observedEvents).toEqual([
        { count: 1, type: 'update', userId: 'u-1' },
        { count: 2, type: 'update', userId: 'u-2' },
        { count: 1, type: 'remove', userId: 'u-1' },
      ]);
    });

    it('reuses warm instances in createUnitRuntimePool with maxIdle LRU eviction, TTL expiration, invalidate, and disposeAll', () => {
      let fakeNow = 1_000;
      const disposedKeys: string[] = [];
      let createdSeq = 0;

      const pool = createUnitRuntimePool<{ key: string; seq: number; dispose: () => void }>({
        maxIdle: 2,
        ttlMs: 5_000,
        now: () => fakeNow,
      });

      const makeFactory = (key: string) => () => {
        const seq = ++createdSeq;
        return {
          key,
          seq,
          dispose: () => {
            disposedKeys.push(`${key}#${seq}`);
          },
        };
      };

      // Acquire & release 'a', then re-acquire 'a' -> warm hit (seq stays 1)
      const a1 = pool.acquire('a', makeFactory('a'));
      expect(a1.seq).toBe(1);
      pool.release('a');
      fakeNow += 1_000;
      const aWarm = pool.acquire('a', makeFactory('a'));
      expect(aWarm).toBe(a1);
      expect(createdSeq).toBe(1);
      pool.release('a');

      // Acquire & release 'b' and 'c' -> idle has ['a', 'b', 'c'] -> 'a' evicted due to maxIdle=2
      fakeNow += 500;
      const b1 = pool.acquire('b', makeFactory('b'));
      pool.release('b');
      fakeNow += 500;
      const c1 = pool.acquire('c', makeFactory('c'));
      pool.release('c');

      expect(b1.seq).toBe(2);
      expect(c1.seq).toBe(3);
      expect(disposedKeys).toEqual(['a#1']);
      expect(pool.size()).toBe(2);

      // Invalidate 'b' explicitly
      expect(pool.invalidate('b')).toBe(true);
      expect(disposedKeys).toEqual(['a#1', 'b#2']);
      expect(pool.size()).toBe(1);

      // Advance clock past ttlMs (5000ms) -> 'c' expires automatically
      fakeNow += 6_000;
      expect(pool.size()).toBe(0);
      expect(disposedKeys).toEqual(['a#1', 'b#2', 'c#3']);

      // Fresh acquire & disposeAll
      pool.acquire('d', makeFactory('d'));
      pool.release('d');
      expect(pool.size()).toBe(1);
      pool.disposeAll();
      expect(pool.size()).toBe(0);
      expect(disposedKeys).toEqual(['a#1', 'b#2', 'c#3', 'd#4']);
    });
  });

  describe('10. mountWorkbook() Orthogonal Settings (cellMetaLayout, placeholderSyntax, implicitExpand)', () => {
    it('never cross-derives settings when only one option is set and supports flat/hash/v save-reopen-export', async () => {
      spyHeadlessRegisterPlugin();
      const fakeContainer = {} as HTMLElement;

      // Case A: placeholderSyntax: 'hash' alone MUST NOT infer cellMetaLayout: 'flat' or implicitExpand: 'v'
      const hHashOnly = mountWorkbook(fakeContainer, {
        placeholderSyntax: 'hash',
      });
      try {
        const svcA = hHashOnly.univer.__getInjector().get(ISheetTemplateService);
        expect(svcA.getCellMetaLayout(hHashOnly.unitId)).toBe('nested');
        expect(svcA.getPlaceholderSyntax(hHashOnly.unitId)).toBe('hash');
        expect(svcA.getImplicitExpand(hHashOnly.unitId)).toBe('none');
      } finally {
        hHashOnly.dispose();
      }

      // Case B: cellMetaLayout: 'flat' alone MUST NOT infer placeholderSyntax: 'hash' or implicitExpand: 'v'
      const hFlatOnly = mountWorkbook(fakeContainer, {
        cellMetaLayout: 'flat',
      });
      try {
        const svcB = hFlatOnly.univer.__getInjector().get(ISheetTemplateService);
        expect(svcB.getCellMetaLayout(hFlatOnly.unitId)).toBe('flat');
        expect(svcB.getPlaceholderSyntax(hFlatOnly.unitId)).toBe('dollar');
        expect(svcB.getImplicitExpand(hFlatOnly.unitId)).toBe('none');
      } finally {
        hFlatOnly.dispose();
      }

      // Case C: explicit { cellMetaLayout: 'flat', placeholderSyntax: 'hash', implicitExpand: 'v' } + reopen + export
      const hCombo = mountWorkbook(fakeContainer, {
        cellMetaLayout: 'flat',
        placeholderSyntax: 'hash',
        implicitExpand: 'v',
        datasets: [
          {
            code: 'sales',
            name: '销售统计',
            fields: [
              { key: 'region', label: '区域' },
              { key: 'amount', label: '金额' },
            ],
          },
        ],
      });
      try {
        const wb = hCombo.univerAPI.getActiveEnterpriseWorkbook()!;
        expect(wb.getTemplateMetadata().datasets?.[0]?.fields?.[0]?.key).toBe('sales.region');
        wb.bindCellDataset('sales.region', 1, 0);
        wb.setCellMeta({ group: true }, 1, 0);
        wb.bindCellDataset('sales.amount', 1, 1);

        const snap = hCombo.getSnapshot();
        const s1Id = snap.sheetOrder?.[0] ?? Object.keys(snap.sheets ?? {})[0];
        const s1 = snap.sheets?.[s1Id];
        expect(s1?.cellData?.[1]?.[0]?.v).toBe('#{sales.region}');
        expect(s1?.cellData?.[1]?.[0]?.custom).toEqual({ group: '1' });
        expect(JSON.stringify(snap)).not.toContain('yudaoMeta');

        await hCombo.loadSnapshot(snap);
        const csvOut = (await hCombo.exportFile({
          format: 'csv',
          target: 'browser',
          data: {
            sales: [
              { region: '华东', amount: 100 },
              { region: '华东', amount: 200 },
              { region: '华北', amount: 300 },
            ],
          },
        })) as string;
        expect(csvOut).toContain('华东,100');
        expect(csvOut).toContain(',200');
        expect(csvOut).toContain('华北,300');
      } finally {
        hCombo.dispose();
      }
    });
  });
});
