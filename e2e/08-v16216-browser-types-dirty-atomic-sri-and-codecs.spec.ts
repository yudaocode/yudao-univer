import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { expect, test } from '@playwright/test';

const BROWSER_DIR = path.resolve(__dirname, '../packages/runtime-bundle/browser');

function mimeTypeFor(filePath: string): string {
  if (filePath.endsWith('.js') || filePath.endsWith('.mjs')) {
    return 'application/javascript; charset=utf-8';
  }
  if (filePath.endsWith('.css')) return 'text/css; charset=utf-8';
  if (filePath.endsWith('.json')) return 'application/json; charset=utf-8';
  if (filePath.endsWith('.ttf')) return 'font/ttf';
  if (filePath.endsWith('.bcmap')) return 'application/octet-stream';
  return 'application/octet-stream';
}

test.describe('v1.6.216 Browser Bundle E2E Acceptance (U1–U9, D1–D10)', () => {
  test('verifies sync-chunk SRI blocking, atomic loadSnapshot, dirty state + undo-to-clean, AbortSignal, and codec helpers in real Chrome', async ({
    page,
  }) => {
    const manifestIntegrityMeta = JSON.parse(
      fs.readFileSync(path.join(BROWSER_DIR, 'manifest.integrity.json'), 'utf8')
    );
    const realManifest = JSON.parse(
      fs.readFileSync(path.join(BROWSER_DIR, 'manifest.json'), 'utf8')
    );
    const targetTamperChunk: string = realManifest.entries['pdf'].syncFiles[0];

    let tamperChunkEnabled = false;
    let tamperManifestEnabled = false;
    const fontFetchHeaders: Record<string, string | undefined>[] = [];

    const server = http.createServer((req, res) => {
      const urlObj = new URL(req.url || '/', 'http://127.0.0.1');
      if (urlObj.pathname === '/host.html') {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(`<!doctype html>
<html>
<head><meta charset="utf-8" /></head>
<body style="margin:0;padding:0;">
  <div id="excel-host" style="width:960px;height:540px;"></div>
  <div id="word-host" style="width:960px;height:540px;"></div>
  <div id="pdf-host" style="width:960px;height:540px;"></div>
</body>
</html>`);
        return;
      }

      if (urlObj.pathname === '/fonts/404.ttf') {
        fontFetchHeaders.push({
          token: req.headers['x-font-token'] as string | undefined,
          cookie: req.headers.cookie,
        });
        res.writeHead(404, { 'Content-Type': 'text/plain', 'Access-Control-Allow-Origin': '*' });
        res.end('Not found');
        return;
      }

      if (urlObj.pathname === '/fonts/bad-sri.ttf') {
        res.writeHead(200, { 'Content-Type': 'font/ttf', 'Access-Control-Allow-Origin': '*' });
        res.end(Buffer.from('not-matching-sri-bytes'));
        return;
      }

      if (urlObj.pathname.startsWith('/browser/')) {
        const rel = urlObj.pathname.slice('/browser/'.length);
        const full = path.resolve(BROWSER_DIR, rel);
        if (!full.startsWith(BROWSER_DIR) || !fs.existsSync(full) || fs.statSync(full).isDirectory()) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        let body = fs.readFileSync(full);
        if (tamperManifestEnabled && rel === 'manifest.json') {
          body = Buffer.concat([body, Buffer.from('\n')]);
        }
        if (tamperChunkEnabled && rel === targetTamperChunk) {
          body = Buffer.concat([body, Buffer.from('\n/*tampered*/\n')]);
        }
        res.writeHead(200, {
          'Content-Type': mimeTypeFor(full),
          'Access-Control-Allow-Origin': '*',
          'Cache-Control': 'no-store',
        });
        res.end(body);
        return;
      }

      res.writeHead(404);
      res.end('Not found');
    });

    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const port = (server.address() as { port: number }).port;
    const baseOrigin = `http://127.0.0.1:${port}`;

    try {
      await page.goto(`${baseOrigin}/host.html`);

      // Phase 1: U6 — Tampered manifest.json rejected by expectedManifestIntegrity
      tamperManifestEnabled = true;
      const tamperedManifestCheck = await page.evaluate(
        async ({ integrity }) => {
          const browserIndexUrl = '/browser/index.js';
          const mod: any = await import(browserIndexUrl);
          const loader = mod.createBrowserLoader('/browser/', {
            expectedManifestIntegrity: integrity,
          });
          try {
            await loader.getManifest();
            return { ok: true, code: '', message: '' };
          } catch (err: any) {
            return { ok: false, code: err?.code || '', message: err?.message || String(err) };
          }
        },
        { integrity: manifestIntegrityMeta.integrity }
      );
      expect(tamperedManifestCheck.ok).toBe(false);
      expect(tamperedManifestCheck.code).toBe('MANIFEST_INTEGRITY_MISMATCH');
      tamperManifestEnabled = false;

      // Phase 2: U6 — Tampered synchronous dependency chunk rejected by real Chrome <link rel="modulepreload" integrity>
      tamperChunkEnabled = true;
      const tamperedChunkCheck = await page.evaluate(
        async ({ integrity }) => {
          const browserIndexUrl = '/browser/index.js';
          const mod: any = await import(browserIndexUrl);
          const loader = mod.createBrowserLoader('/browser/', {
            expectedName: '@yudaocode/univer-runtime-bundle',
            expectedManifestIntegrity: integrity,
          });
          try {
            await loader.loadEntry('pdf');
            return { ok: true, message: '' };
          } catch (err: any) {
            return { ok: false, message: err?.message || String(err) };
          }
        },
        { integrity: manifestIntegrityMeta.integrity }
      );
      expect(tamperedChunkCheck.ok).toBe(false);
      expect(tamperedChunkCheck.message).toContain(targetTamperChunk);
      tamperChunkEnabled = false;

      // Phase 3: Full Chrome verification of D1, U2, U3, D2, D5, D6, D8, U5, U7, U8, U9 across real browser/ entries
      const browserResult = await page.evaluate(
        async ({ integrity }) => {
          const browserIndexUrl = '/browser/index.js';
          const mod: any = await import(browserIndexUrl);
          const loader = mod.createBrowserLoader('/browser/', {
            expectedName: '@yudaocode/univer-runtime-bundle',
            expectedManifestIntegrity: integrity,
          });

          // --- 1. SHEETS WORKBENCH (D1, U2, U3, D2, D5, D6, D8, U5, U7) ---
          const excelEl = document.getElementById('excel-host')!;
          let abortedSeenInServer = false;
          const sheetsHandle = await loader.mountDesigner(excelEl, {
            type: 'excel',
            mode: 'workbench',
            datasets: [{ code: 'sales', name: '销售', fields: ['month', 'amount'] }],
            io: {
              importSheet: async (_file: any, ctx: any) => {
                await new Promise((resolve, reject) => {
                  const timer = setTimeout(resolve, 500);
                  ctx?.signal?.addEventListener('abort', () => {
                    abortedSeenInServer = Boolean(ctx.signal.aborted);
                    clearTimeout(timer);
                    reject(new DOMException('Aborted', 'AbortError'));
                  });
                });
                return sheetsHandle.getSnapshot();
              },
            },
          });

          const sheetsMod: any = await loader.loadEntry('sheets-workbench');
          const initialSheetsDirty = sheetsHandle.isDirty();

          // U2: setDatasets does NOT mark dirty
          sheetsHandle.setDatasets([{ code: 'orders', name: '订单', fields: ['orderNo'] }]);
          const afterSetDatasetsDirty = sheetsHandle.isDirty();

          // U2: Editing cell -> dirty = true; Undo -> dirty = false!
          await sheetsHandle.setCellValue(0, 0, '测试编辑');
          const afterCellEditDirty = sheetsHandle.isDirty();
          await sheetsHandle.workbook.undo();
          const afterUndoDirty = sheetsHandle.isDirty();

          // D1: Invalid loadSnapshot with empty sheets + chart throws INVALID_SNAPSHOT & preserves workbook + charts
          const snapBeforeInvalid = JSON.parse(JSON.stringify(sheetsHandle.getSnapshot()));
          let d1SheetsErrorCode = '';
          try {
            await sheetsHandle.loadSnapshot({
              sheetOrder: ['x'],
              sheets: {},
              __templateMetadata: {
                charts: [{ id: 'bad-chart', chartType: 'column', dataRange: 'A1:B3' }],
              },
            });
          } catch (err: any) {
            d1SheetsErrorCode = err?.code || '';
          }
          const snapAfterInvalid = JSON.parse(JSON.stringify(sheetsHandle.getSnapshot()));
          const sheetsUnchangedOnFail =
            JSON.stringify(snapBeforeInvalid) === JSON.stringify(snapAfterInvalid);

          // U3: AbortSignal cancels stageImport
          const ac = new AbortController();
          const stagePromise = sheetsHandle.stageImport(new Uint8Array([1, 2, 3]), {
            target: 'server',
            signal: ac.signal,
          });
          setTimeout(() => ac.abort(), 30);
          let abortErrorName = '';
          try {
            await stagePromise;
          } catch (err: any) {
            abortErrorName = err?.name || '';
          }

          // U2: Valid loadSnapshot marks dirty = true; markSaved() resets to false
          await sheetsHandle.loadSnapshot(snapBeforeInvalid);
          const afterValidLoadDirty = sheetsHandle.isDirty();
          sheetsHandle.markSaved();
          const afterMarkSavedDirty = sheetsHandle.isDirty();

          // D2 + U5: encodeXlsxWithReport on missing-sheet chart yields CHART_REF_SHEET_MISSING without rewriting
          const missingChartSnap = sheetsMod.createEmptySnapshot();
          missingChartSnap.sheets['sheet-1'].name = '汇总';
          missingChartSnap.__templateMetadata = {
            charts: [
              {
                id: 'c-missing',
                sheetId: 'sheet-1',
                chartType: 'line',
                series: [{ name: '销量', valueRange: "'不存在'!$B$2:$B$5" }],
              },
            ],
          };
          const xlsxReport = await sheetsMod.io.encodeXlsxWithReport(missingChartSnap);

          // D5 + D8: Print settings + formula error #DIV/0! round-trip
          const printAndErrSnap = sheetsMod.createEmptySnapshot();
          printAndErrSnap.sheets['sheet-1'].name = '报表一';
          printAndErrSnap.sheets['sheet-1'].cellData = {
            0: { 0: { v: '标题' }, 1: { f: '=1/0', v: '#DIV/0!' } },
          };
          printAndErrSnap.__templateMetadata = {
            printConfig: {
              paperSize: 'A4',
              paperOrientation: 'landscape',
              scaleMode: 'fitWidth',
              repeatHeaderRow: 1,
              printArea: 'A1:B10',
            },
          };
          const encodedPrintXlsx = await sheetsMod.io.encodeXlsx(printAndErrSnap);
          const decodedPrintXlsx = await sheetsMod.io.decodeXlsx(encodedPrintXlsx);
          const reEncodedPrintXlsx = await sheetsMod.io.encodeXlsx(decodedPrintXlsx.snapshot);
          const reDecodedPrintXlsx = await sheetsMod.io.decodeXlsx(reEncodedPrintXlsx);

          // D6: Multi-sheet pagination keeps sheet2 un-truncated & carries merged cell value
          const multiWb = sheetsMod.createEmptySnapshot();
          multiWb.sheetOrder = ['s1', 's2'];
          const s1Cells: Record<number, any> = {};
          for (let r = 0; r < 30; r++) s1Cells[r] = { 0: { v: r === 8 ? '跨页合并值' : `R${r}` } };
          const s2Cells: Record<number, any> = {};
          for (let r = 0; r < 100; r++) s2Cells[r] = { 0: { v: `S2-${r}` } };
          multiWb.sheets = {
            s1: {
              id: 's1',
              name: '表一',
              rowCount: 30,
              columnCount: 5,
              cellData: s1Cells,
              mergeData: [{ startRow: 8, endRow: 11, startColumn: 0, endColumn: 0 }],
            },
            s2: {
              id: 's2',
              name: '表二',
              rowCount: 100,
              columnCount: 5,
              cellData: s2Cells,
            },
          };
          const paginatedRes = sheetsMod.io.paginateWorkbook(multiWb, { pageSize: 10, headerRows: 0 });
          const paginatedPages = paginatedRes.pages ?? [];
          const page2CarryVal = paginatedPages[1]?.sheets?.s1?.cellData?.[0]?.[0]?.v;
          const sheet2RowCountOnPage1 = Object.keys(paginatedPages[0]?.sheets?.s2?.cellData ?? {}).length;

          // U7: Anchor helpers exposed on browser io
          const pxPos = sheetsMod.io.anchorCellToSheetPx(multiWb.sheets.s1, {
            col: 2,
            row: 3,
            colOffEmu: 5 * 9525,
            rowOffEmu: 4 * 9525,
          });
          const backAnchor = sheetsMod.io.sheetPxToAnchorCell(multiWb.sheets.s1, pxPos.x, pxPos.y);

          await sheetsHandle.dispose();
          await sheetsHandle.dispose(); // idempotent!

          // --- 2. DOCS WORKBENCH (D1, U2, U8) ---
          const wordEl = document.getElementById('word-host')!;
          const docsHandle = await loader.mountDesigner(wordEl, {
            type: 'word',
            mode: 'workbench',
            datasets: [{ code: 'contract', name: '合同', fields: ['partyA'] }],
          });
          const docsMod: any = await loader.loadEntry('docs-workbench');
          const beforeDocSnap = JSON.parse(JSON.stringify(docsHandle.getSnapshot()));
          let d1DocsErrorCode = '';
          try {
            await docsHandle.loadSnapshot({
              metadata: { datasets: [{ id: 'z', name: 'Z', isList: true, fields: [] }] },
            });
          } catch (err: any) {
            d1DocsErrorCode = err?.code || '';
          }
          const docsUnchangedOnFail =
            JSON.stringify(beforeDocSnap) === JSON.stringify(docsHandle.getSnapshot());

          docsHandle.insertText('合同正文 ${contract.partyA}');
          const docsDirtyAfterInsert = docsHandle.isDirty();
          const templateSummary = docsMod.io.summarizeTemplate(docsHandle.getSnapshot());
          docsHandle.markSaved();
          const docsDirtyAfterSave = docsHandle.isDirty();
          await docsHandle.dispose();

          // --- 3. PDF WORKBENCH & U9 STRUCTURED FONT FAILURE KINDS ---
          const pdfEl = document.getElementById('pdf-host')!;
          const pdfMod: any = await loader.loadEntry('pdf-workbench');
          const seedPdfSnap = pdfMod.createEmptySnapshot({ name: '发票套打' });
          seedPdfSnap.metadata = {
            datasets: [{ code: 'keep_ds', name: '保留数据集', fields: [] }],
            sampleData: { keep: 42 },
          };
          const pdfHandle = await loader.mountDesigner(pdfEl, {
            type: 'pdf',
            mode: 'workbench',
            snapshot: seedPdfSnap,
            stripTransientMetadataOnSave: true,
          });
          const pdfInitialDirty = pdfHandle.isDirty();
          let d1PdfErrorCode = '';
          try {
            await pdfHandle.loadSnapshot({ schema: 'bad' } as any);
          } catch (err: any) {
            d1PdfErrorCode = err?.code || '';
          }
          const pdfSavedAfterBadLoad = pdfHandle.getSnapshot();

          // U9: 404 -> kind: 'http', status: 404; SRI mismatch -> kind: 'integrity'
          const s1Sample = pdfMod.io.createFidelitySamples().s1ShortCjk;
          let failed404: any = null;
          try {
            await pdfMod.io.encodePdf(s1Sample, {
              render: {
                fonts: [
                  {
                    family: 'Test404',
                    url: '/fonts/404.ttf',
                    credentials: 'include',
                    fetchInit: { headers: { 'X-Font-Token': 'verified-16216' } },
                  },
                ],
              },
            });
          } catch (err: any) {
            failed404 = err?.failedFonts?.[0] ?? null;
          }

          let failedSri: any = null;
          try {
            await pdfMod.io.encodePdf(s1Sample, {
              render: {
                fonts: [
                  {
                    family: 'TestSri',
                    url: '/fonts/bad-sri.ttf',
                    integrity: 'sha384-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA',
                  },
                ],
              },
            });
          } catch (err: any) {
            failedSri = err?.failedFonts?.[0] ?? null;
          }

          await pdfHandle.dispose();
          await pdfHandle.dispose();

          return {
            sheets: {
              initialSheetsDirty,
              afterSetDatasetsDirty,
              afterCellEditDirty,
              afterUndoDirty,
              d1SheetsErrorCode,
              sheetsUnchangedOnFail,
              abortErrorName,
              abortedSeenInServer,
              afterValidLoadDirty,
              afterMarkSavedDirty,
              xlsxReportWarningCodes: xlsxReport.warnings.map((w: any) => w.code),
              printRoundTrip: reDecodedPrintXlsx.snapshot.__templateMetadata?.printConfig,
              errorCellRoundTripVal: reDecodedPrintXlsx.snapshot.sheets['sheet-1']?.cellData?.[0]?.[1]?.v,
              paginatedCount: paginatedPages.length,
              page2CarryVal,
              sheet2RowCountOnPage1,
              backAnchor,
            },
            docs: {
              d1DocsErrorCode,
              docsUnchangedOnFail,
              docsDirtyAfterInsert,
              docsDirtyAfterSave,
              summaryDatasetCodes: templateSummary.datasetCodes,
              summaryPlaceholderCount: templateSummary.placeholderCount,
            },
            pdf: {
              pdfInitialDirty,
              d1PdfErrorCode,
              preservedSampleData: pdfSavedAfterBadLoad?.metadata?.sampleData,
              failed404,
              failedSri,
            },
          };
        },
        { integrity: manifestIntegrityMeta.integrity }
      );

      // Sheets assertions
      expect(browserResult.sheets.initialSheetsDirty).toBe(false);
      expect(browserResult.sheets.afterSetDatasetsDirty).toBe(false);
      expect(browserResult.sheets.afterCellEditDirty).toBe(true);
      expect(browserResult.sheets.afterUndoDirty).toBe(false);
      expect(browserResult.sheets.d1SheetsErrorCode).toBe('INVALID_SNAPSHOT');
      expect(browserResult.sheets.sheetsUnchangedOnFail).toBe(true);
      expect(browserResult.sheets.abortErrorName).toBe('AbortError');
      expect(browserResult.sheets.abortedSeenInServer).toBe(true);
      expect(browserResult.sheets.afterValidLoadDirty).toBe(true);
      expect(browserResult.sheets.afterMarkSavedDirty).toBe(false);
      expect(browserResult.sheets.xlsxReportWarningCodes).toContain('CHART_REF_SHEET_MISSING');
      expect(browserResult.sheets.printRoundTrip).toMatchObject({
        paperSize: 'A4',
        paperOrientation: 'landscape',
        scaleMode: 'fitWidth',
        repeatHeaderRow: 1,
      });
      expect(browserResult.sheets.errorCellRoundTripVal).toBe('#DIV/0!');
      expect(browserResult.sheets.paginatedCount).toBe(3);
      expect(browserResult.sheets.page2CarryVal).toBe('跨页合并值');
      expect(browserResult.sheets.sheet2RowCountOnPage1).toBe(100);
      expect(browserResult.sheets.backAnchor).toMatchObject({ col: 2, row: 3 });

      // Docs assertions
      expect(browserResult.docs.d1DocsErrorCode).toBe('INVALID_SNAPSHOT');
      expect(browserResult.docs.docsUnchangedOnFail).toBe(true);
      expect(browserResult.docs.docsDirtyAfterInsert).toBe(true);
      expect(browserResult.docs.docsDirtyAfterSave).toBe(false);
      expect(browserResult.docs.summaryDatasetCodes).toContain('contract');
      expect(browserResult.docs.summaryPlaceholderCount).toBeGreaterThanOrEqual(1);

      // PDF & U9 assertions
      expect(browserResult.pdf.pdfInitialDirty).toBe(false);
      expect(['SNAPSHOT_INVALID', 'INVALID_SNAPSHOT']).toContain(browserResult.pdf.d1PdfErrorCode);
      expect(browserResult.pdf.preservedSampleData).toEqual({ keep: 42 });
      expect(browserResult.pdf.failed404).toMatchObject({
        kind: 'http',
        status: 404,
      });
      expect(browserResult.pdf.failedSri).toMatchObject({
        kind: 'integrity',
      });
      expect(fontFetchHeaders[0]?.token).toBe('verified-16216');
    } finally {
      (server as any).closeAllConnections?.();
      server.close();
    }
  });
});
