import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import {
  ICommandService,
  ILocalStorageService,
  UndoCommandId,
  Univer,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import { AddPdfElementCommand, PdfElementType, ReplacePdfSnapshotCommand } from '@yudaocode/univer-pdfs';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { mountDesigner } from '../index';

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

const pkgRoot = path.resolve(__dirname, '../..');
const repoRoot = path.resolve(pkgRoot, '../..');
const browserDir = path.join(pkgRoot, 'browser');

describe('Runtime Bundle v1.6.216 Feedback Acceptance (U1, U2, U3, U6, U7, U8, D1)', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('U1: compiles external TypeScript consumer against browser-types and browser/*.d.ts with zero errors', () => {
    for (const dtsFile of [
      'browser-types.d.ts',
      'index.d.ts',
      'sheets.d.ts',
      'sheets-workbench.d.ts',
      'docs.d.ts',
      'docs-workbench.d.ts',
      'pdf.d.ts',
      'pdf-workbench.d.ts',
    ]) {
      expect(fs.existsSync(path.join(browserDir, dtsFile))).toBe(true);
    }

    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'yudao-browser-types-check-'));
    try {
      const consumerTs = `
import type {
  BrowserSaveToken,
  IBrowserManifest,
  IBrowserTypedLoader,
  BrowserSheetsHandle,
  BrowserSheetsWorkbenchHandle,
  BrowserDocsHandle,
  BrowserDocsWorkbenchHandle,
  BrowserPdfViewHandle,
  BrowserPdfWorkbenchHandle,
} from '${path.join(pkgRoot, 'lib/types/browser-types').replace(/\\/g, '/')}';
import { createBrowserLoader } from '${path.join(browserDir, 'index').replace(/\\/g, '/')}';
import { io as sheetsIo } from '${path.join(browserDir, 'sheets-workbench').replace(/\\/g, '/')}';
import { io as docsIo } from '${path.join(browserDir, 'docs-workbench').replace(/\\/g, '/')}';
import { io as pdfIo } from '${path.join(browserDir, 'pdf-workbench').replace(/\\/g, '/')}';

export async function verifyHostTyping(el: HTMLElement, manifest: IBrowserManifest) {
  const loader: IBrowserTypedLoader = createBrowserLoader('https://cdn.example.com/browser/', {
    manifest,
    expectedName: '@yudaocode/univer-runtime-bundle',
    expectedManifestIntegrity: 'sha384-abc',
  });

  const sheetsWb: BrowserSheetsWorkbenchHandle = await loader.mountDesigner(el, {
    type: 'excel',
    mode: 'workbench',
  });
  const dirty1: boolean = sheetsWb.isDirty();
  const unsub1: () => void = sheetsWb.onDirtyChange((d: boolean) => { void d; });
  const { snapshot: wbWithTokSnap, saveToken } = sheetsWb.getSnapshotWithSaveToken();
  const tokCopy: BrowserSaveToken = sheetsWb.captureSaveToken();
  void wbWithTokSnap;
  void tokCopy;
  sheetsWb.markSaved(saveToken, { persistedVersion: 1 });
  sheetsWb.markSaved();
  sheetsWb.setDatasets([{ code: 'sales', name: '销售', fields: ['month', 'amount'] }]);
  await sheetsWb.endEditing();
  const wbSnap = sheetsWb.getSnapshot();
  sheetsIo.normalizePrintConfig(wbSnap);
  await sheetsWb.loadSnapshot(wbSnap);
  sheetsWb.getIoCapabilities();
  await sheetsWb.stageImport(new Uint8Array([1, 2]), { target: 'browser', signal: new AbortController().signal });
  await sheetsWb.exportFile({ format: 'xlsx', target: 'browser', signal: new AbortController().signal });
  unsub1();
  await sheetsWb.dispose();

  const sheetsView: BrowserSheetsHandle = await loader.mountDesigner(el, { type: 'excel', mode: 'view' });
  await sheetsView.dispose();

  const docsWb: BrowserDocsWorkbenchHandle = await loader.mountDesigner(el, { type: 'word', mode: 'workbench' });
  docsWb.setDatasets([]);
  const docSummary = docsIo.summarizeTemplate(docsWb.getSnapshot());
  void docSummary.datasetCodes;
  await docsWb.dispose();

  const docsView: BrowserDocsHandle = await loader.mountDesigner(el, { type: 'word', mode: 'view' });
  await docsView.dispose();

  const pdfWb: BrowserPdfWorkbenchHandle = await loader.mountDesigner(el, { type: 'pdf', mode: 'workbench' });
  await pdfWb.save();
  await pdfWb.dispose();

  const pdfView: BrowserPdfViewHandle = await loader.mountDesigner(el, { type: 'pdf', mode: 'view' });
  await pdfView.dispose();

  void dirty1;
  void sheetsIo.anchorCellToSheetPx;
  void pdfIo.createFidelityExpectations;
}
`;
      const consumerFile = path.join(tmpDir, 'host-consumer.ts');
      const tsconfigFile = path.join(tmpDir, 'tsconfig.json');
      fs.writeFileSync(consumerFile, consumerTs, 'utf8');
      fs.writeFileSync(
        tsconfigFile,
        JSON.stringify(
          {
            compilerOptions: {
              target: 'ES2022',
              module: 'ESNext',
              moduleResolution: 'Bundler',
              strict: true,
              noEmit: true,
              skipLibCheck: true,
              lib: ['ES2022', 'DOM'],
            },
            include: ['host-consumer.ts'],
          },
          null,
          2
        ),
        'utf8'
      );

      const tscBin = path.join(repoRoot, 'node_modules/.bin/tsc');
      execFileSync(tscBin, ['-p', tsconfigFile], { stdio: 'pipe' });
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });

  it('U6: emits standalone index.js, manifest.integrity.json, syncFiles closure, and rejects tampered sync chunks or manifest', async () => {
    const indexCode = fs.readFileSync(path.join(browserDir, 'index.js'), 'utf8');
    expect(/(?:^|;)\s*import\s*["']/.test(indexCode)).toBe(false);

    const manifestRaw = fs.readFileSync(path.join(browserDir, 'manifest.json'), 'utf8');
    const manifest = JSON.parse(manifestRaw);
    const integrityMeta = JSON.parse(
      fs.readFileSync(path.join(browserDir, 'manifest.integrity.json'), 'utf8')
    );

    const expectedManifestSri = `sha384-${crypto.createHash('sha384').update(manifestRaw, 'utf8').digest('base64')}`;
    expect(integrityMeta.integrity).toBe(expectedManifestSri);
    expect(manifest.xlsxFidelity).toBeDefined();
    expect(Array.isArray(manifest.xlsxFidelity.supportedChartTypes)).toBe(true);

    for (const entryName of ['sheets', 'sheets-workbench', 'docs', 'docs-workbench', 'pdf', 'pdf-workbench']) {
      const entry = manifest.entries[entryName];
      expect(Array.isArray(entry.syncFiles)).toBe(true);
      expect(entry.syncFiles.length).toBeGreaterThan(0);
      for (const syncRel of entry.syncFiles) {
        expect(manifest.files[syncRel]?.integrity).toMatch(/^sha384-/);
      }
    }

    const loaderMod: any = await import(pathToFileURL(path.join(browserDir, 'index.js')).href);

    // 1. Verify pinned manifest integrity passes on real manifest and rejects tampered manifest
    await expect(
      loaderMod.verifyManifestIntegrity(manifestRaw, integrityMeta.integrity)
    ).resolves.toBeUndefined();
    await expect(
      loaderMod.verifyManifestIntegrity(`${manifestRaw} `, integrityMeta.integrity)
    ).rejects.toMatchObject({
      code: 'MANIFEST_INTEGRITY_MISMATCH',
    });

    // 2. Rejects wrong expectedName
    expect(() =>
      loaderMod.validateBrowserManifest(manifest, { expectedName: '@other/pkg' })
    ).toThrow(/包名不匹配/);

    // 3. Simulating a tampered synchronous chunk blocks entry load and names the exact chunk
    const pdfSyncChunk: string = manifest.entries.pdf.syncFiles[0];
    const baseUrl = 'https://self-hosted.example.com/browser/';
    const prevDoc = (globalThis as any).document;
    const headLinks: any[] = [];

    (globalThis as any).document = {
      head: {
        appendChild(link: any) {
          headLinks.push(link);
          queueMicrotask(() => {
            if (link.rel === 'modulepreload' && link.href === `${baseUrl}${pdfSyncChunk}`) {
              link.onerror?.();
            } else {
              link.onload?.();
            }
          });
          return link;
        },
      },
      createElement(tag: string) {
        const node: any = {
          tagName: tag.toUpperCase(),
          rel: '',
          href: '',
          crossOrigin: '',
          integrity: '',
          relList: { supports: (t: string) => t === 'modulepreload' },
          remove() {
            const idx = headLinks.indexOf(node);
            if (idx >= 0) headLinks.splice(idx, 1);
          },
        };
        return node;
      },
      querySelectorAll(sel: string) {
        if (sel === 'link[rel="stylesheet"]') return headLinks.filter((l) => l.rel === 'stylesheet');
        if (sel === 'link[rel="modulepreload"]') return headLinks.filter((l) => l.rel === 'modulepreload');
        return [];
      },
    };

    try {
      const loader = loaderMod.createBrowserLoader(baseUrl, { manifest });
      await expect(loader.loadEntry('pdf')).rejects.toThrow(
        new RegExp(pdfSyncChunk.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
      );
    } finally {
      if (prevDoc === undefined) delete (globalThis as any).document;
      else (globalThis as any).document = prevDoc;
    }
  });

  it('D1 + U2 + U3: enforces atomic loadSnapshot rollback, O(1) dirty tracking with undo-to-clean, idempotent dispose, and AbortSignal across Excel/Word/PDF', async () => {
    spyHeadlessRegisterPlugin();
    const makeContainer = () => ({} as HTMLElement);

    // --- 1. EXCEL ---
    const excelHandle = await mountDesigner(makeContainer(), {
      type: 'excel',
      mode: 'workbench',
      datasets: [{ code: 'sales', name: '销售明细', fields: [{ key: 'amount', label: '金额' }] }],
      onImport: async (_file, _target, opts) => {
        await new Promise((resolve, reject) => {
          const t = setTimeout(resolve, 400);
          opts?.signal?.addEventListener('abort', () => {
            clearTimeout(t);
            const err = new Error('Aborted');
            err.name = 'AbortError';
            reject(err);
          });
        });
        return { id: 'wb-1', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'S1', cellData: {} } } } as any;
      },
    });

    try {
      const dirtyEvents: boolean[] = [];
      const unsub = excelHandle.onDirtyChange((d) => dirtyEvents.push(d));

      expect(excelHandle.isDirty()).toBe(false);

      // setDatasets must NOT change dirty state
      excelHandle.setDatasets?.([{ code: 'orders', name: '订单', fields: [{ key: 'no', label: '单号' }] }]);
      expect(excelHandle.isDirty()).toBe(false);

      // D1: invalid workbook snapshot with empty sheets + embedded charts throws & leaves workbook + charts unchanged
      const beforeExcelSnap = JSON.parse(JSON.stringify(excelHandle.getSnapshot()));
      await expect(
        excelHandle.loadSnapshot({
          sheetOrder: ['x'],
          sheets: {},
          __templateMetadata: {
            charts: [{ id: 'injected-chart', chartType: 'column', dataRange: 'A1:B3' }],
          },
        } as any)
      ).rejects.toMatchObject({ code: 'INVALID_SNAPSHOT' });
      expect(excelHandle.getSnapshot()).toEqual(beforeExcelSnap);
      expect(excelHandle.isDirty()).toBe(false);

      // U3: AbortSignal cancels stageImport with AbortError and leaves workbook untouched
      const ac = new AbortController();
      let seenAbortedInAdapter = false;
      ac.signal.addEventListener('abort', () => {
        seenAbortedInAdapter = true;
      });
      const pendingStage = excelHandle.stageImport!(
        new File([new Uint8Array([1, 2, 3])], 'slow.xlsx'),
        { target: 'server', signal: ac.signal }
      );
      setTimeout(() => ac.abort(), 20);
      await expect(pendingStage).rejects.toMatchObject({ name: 'AbortError' });
      expect(seenAbortedInAdapter).toBe(true);
      expect(excelHandle.isDirty()).toBe(false);

      // U2: Valid loadSnapshot marks dirty = true; markSaved() resets to false
      await excelHandle.loadSnapshot(beforeExcelSnap);
      expect(excelHandle.isDirty()).toBe(true);
      excelHandle.markSaved();
      expect(excelHandle.isDirty()).toBe(false);
      expect(dirtyEvents).toEqual([true, false]);
      unsub();
    } finally {
      await excelHandle.dispose();
      // U1: idempotent second dispose
      await excelHandle.dispose();
    }

    // --- 2. WORD ---
    const wordHandle = await mountDesigner(makeContainer(), {
      type: 'word',
      mode: 'workbench',
      datasets: [{ code: 'contract', name: '合同', fields: [{ key: 'partyA', label: '甲方' }] }],
    });
    try {
      expect(wordHandle.isDirty()).toBe(false);
      const beforeWordSnap = JSON.parse(JSON.stringify(wordHandle.getSnapshot()));

      // D1: snapshot without valid body throws INVALID_SNAPSHOT & leaves metadata unchanged
      await expect(
        wordHandle.loadSnapshot({
          metadata: { datasets: [{ code: 'z' }] },
        } as any)
      ).rejects.toMatchObject({ code: 'INVALID_SNAPSHOT' });
      expect(wordHandle.getSnapshot()).toEqual(beforeWordSnap);
      expect(wordHandle.isDirty()).toBe(false);

      wordHandle.setDatasets?.([{ code: 'contract2', name: '合同2', fields: [{ key: 'partyB', label: '乙方' }] }]);
      expect(wordHandle.isDirty()).toBe(false);
    } finally {
      await wordHandle.dispose();
      await wordHandle.dispose();
    }

    // --- 3. PDF ---
    const pdfHandle = await mountDesigner(makeContainer(), {
      type: 'pdf',
      mode: 'workbench',
      datasets: [{ code: 'inv', name: '发票', fields: [{ key: 'total', label: '总额' }] }],
    });
    try {
      expect(pdfHandle.isDirty()).toBe(false);

      // Edit via undoable AddPdfElementCommand -> dirty = true; Undo back to baseline -> dirty = false!
      const snap0 = pdfHandle.getSnapshot() as any;
      const firstPageId = snap0.document.pageOrder[0];
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId: firstPageId,
        element: {
          id: 'el-dirty-test',
          type: PdfElementType.TEXT,
          content: '测试标题',
          transform: { left: 20, top: 20, width: 100, height: 24 },
        },
      });
      expect(pdfHandle.isDirty()).toBe(true);

      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(false);

      // D1: Force ReplacePdfSnapshotCommand to return false -> throws LOAD_FAILED & preserves metadata
      const beforePdfSnap = JSON.parse(JSON.stringify(pdfHandle.getSnapshot()));
      const cmdSvc = pdfHandle.univer.__getInjector().get(
        (await import('@univerjs/core')).ICommandService
      );
      const origSync = cmdSvc.syncExecuteCommand.bind(cmdSvc);
      cmdSvc.syncExecuteCommand = ((id: string, params?: any, opts?: any) => {
        if (id === ReplacePdfSnapshotCommand.id) return false as any;
        return origSync(id, params, opts);
      }) as typeof cmdSvc.syncExecuteCommand;

      try {
        const mutatedCandidate = JSON.parse(JSON.stringify(beforePdfSnap));
        mutatedCandidate.metadata = {
          datasets: [{ code: 'polluted', name: '污染数据集', fields: [] }],
          sampleData: { polluted: 1 },
        };
        await expect(pdfHandle.loadSnapshot(mutatedCandidate)).rejects.toMatchObject({
          code: 'LOAD_FAILED',
        });
      } finally {
        cmdSvc.syncExecuteCommand = origSync;
      }

      expect(pdfHandle.getSnapshot()).toEqual(beforePdfSnap);
      expect(pdfHandle.isDirty()).toBe(false);
    } finally {
      await pdfHandle.dispose();
      await pdfHandle.dispose();
    }
  });
});
