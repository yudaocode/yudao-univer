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

test.describe('v1.6.217 Browser Bundle E2E Acceptance (XLSX Print Isolation & Snapshot-Bound markSaved)', () => {
  test('verifies Chrome CDN sheets.js multi-sheet print isolation and saveToken baseline monotonicity across Excel/Word/PDF handles', async ({
    page,
  }) => {
    const server = http.createServer((req, res) => {
      const urlObj = new URL(req.url || '/', 'http://127.0.0.1');
      if (urlObj.pathname === '/host.html') {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(`<!doctype html>
<html>
<head><meta charset="utf-8" /></head>
<body style="margin:0;padding:0;">
  <div id="excel-a" style="width:900px;height:480px;"></div>
  <div id="excel-b" style="width:900px;height:480px;"></div>
  <div id="pdf-wb" style="width:900px;height:480px;"></div>
</body>
</html>`);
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
        res.writeHead(200, {
          'Content-Type': mimeTypeFor(full),
          'Access-Control-Allow-Origin': '*',
          'Cache-Control': 'no-store',
        });
        res.end(fs.readFileSync(full));
        return;
      }

      res.writeHead(404);
      res.end('Not found');
    });

    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
    const port = (server.address() as { port: number }).port;
    const baseOrigin = `http://127.0.0.1:${port}`;

    try {
      await page.goto(`${baseOrigin}/host.html`);

      const result = await page.evaluate(async (origin) => {
        const baseUrl = `${origin}/browser`;
        const indexMod = await import(`${baseUrl}/index.js`);
        const loader = indexMod.createBrowserLoader(baseUrl);

        // =========================================================================
        // 1. Exact Chrome Reproduction: browser/sheets.js decodeXlsx -> encodeXlsxWithReport
        // =========================================================================
        const sheetsMod = await loader.loadEntry('sheets');
        const reproInputWb = {
          id: 'wb-chrome-repro',
          name: 'PrintIsolationRepro',
          appVersion: '1.6.2',
          locale: 'zhCN',
          styles: {},
          sheetOrder: ['s1', 's2'],
          sheets: {
            s1: {
              id: 's1',
              name: 'Sheet1',
              cellData: {
                0: { 0: { v: 'Header 1', t: 1 } },
                1: { 0: { v: 'Header 2', t: 1 } },
                2: { 0: { v: 'Data 1', t: 1 } },
              },
              custom: {
                printConfig: {
                  orientation: 'landscape',
                  paperOrientation: 'landscape',
                  repeatHeaderRow: 2,
                  printArea: 'A1:H50',
                  footerCenter: 'Sheet1 only',
                },
              },
            },
            s2: {
              id: 's2',
              name: 'Sheet2',
              cellData: {
                0: { 0: { v: 'Sheet2 Data', t: 1 } },
              },
              custom: {
                printConfig: {
                  orientation: 'portrait',
                  paperOrientation: 'portrait',
                },
              },
            },
          },
        };

        const initialXlsx = await sheetsMod.io.encodeXlsx(reproInputWb);
        const decoded = await sheetsMod.io.decodeXlsx(initialXlsx, 'repro.xlsx');
        const report = await sheetsMod.io.encodeXlsxWithReport(decoded.snapshot);
        const reDecoded = await sheetsMod.io.decodeXlsx(report.bytes, 'roundtrip.xlsx');
        const [outSid1, outSid2] = reDecoded.snapshot.sheetOrder;
        const outCfg1 = sheetsMod.io.resolveSheetPrintConfig(reDecoded.snapshot, outSid1);
        const outCfg2 = sheetsMod.io.resolveSheetPrintConfig(reDecoded.snapshot, outSid2);

        // =========================================================================
        // 2. Snapshot-Bound markSaved(token) in real Chrome across Sheets & PDF Workbench
        // =========================================================================
        const h1 = await loader.mountDesigner(document.getElementById('excel-a')!, {
          type: 'excel',
          mode: 'workbench',
        });
        const h2 = await loader.mountDesigner(document.getElementById('excel-b')!, {
          type: 'excel',
          mode: 'edit',
        });
        const pdfWb = await loader.mountDesigner(document.getElementById('pdf-wb')!, {
          type: 'pdf',
          mode: 'workbench',
        });

        try {
          // Edit A on h1
          h1.setCellValue(0, 0, 'Save-A');
          const { saveToken: tokenA } = h1.getSnapshotWithSaveToken();

          // Continue editing to B while Save A is in flight
          h1.setCellValue(0, 1, 'Edit-B-During-Save');
          const markARes = h1.markSaved(tokenA);
          const dirtyAtBAfterMarkA = h1.isDirty();

          // Undo B back to A -> must become clean (false)!
          await h1.workbook.undo();
          // Allow microtask/onlyLocal layout settle
          await new Promise((r) => setTimeout(r, 30));
          const dirtyAfterUndoToA = h1.isDirty();

          // Redo back to B -> dirty (true); capture tokenB; confirm tokenB -> clean; late tokenA -> returns false!
          await h1.workbook.redo();
          await new Promise((r) => setTimeout(r, 30));
          const { saveToken: tokenB } = h1.getSnapshotWithSaveToken();
          const markBRes = h1.markSaved(tokenB);
          const dirtyAtBAfterMarkB = h1.isDirty();
          const lateMarkARes = h1.markSaved(tokenA);
          const dirtyAfterLateA = h1.isDirty();

          // Scope isolation: h2 rejecting h1's token
          let foreignTokenCode = '';
          try {
            h2.markSaved(tokenB);
          } catch (err: any) {
            foreignTokenCode = err?.code || '';
          }

          // PDF workbench: capture token in workbench -> switch to view -> markSaved(token) -> switch back to workbench -> clean!
          const pdfSnap0 = pdfWb.getSnapshot()!;
          const modifiedSnap = JSON.parse(JSON.stringify(pdfSnap0));
          modifiedSnap.name = 'Modified PDF Template';
          await pdfWb.loadSnapshot(modifiedSnap);
          const pdfDirtyBeforeSave = pdfWb.isDirty();
          const { saveToken: pdfToken } = pdfWb.getSnapshotWithSaveToken();
          await pdfWb.setMode('view');
          const pdfMarkInViewRes = pdfWb.markSaved(pdfToken);
          const pdfDirtyInView = pdfWb.isDirty();
          await pdfWb.setMode('workbench');
          const pdfDirtyBackInWorkbench = pdfWb.isDirty();

          return {
            exportWarnings: report.warnings,
            outCfg1,
            outCfg2,
            markARes,
            dirtyAtBAfterMarkA,
            dirtyAfterUndoToA,
            markBRes,
            dirtyAtBAfterMarkB,
            lateMarkARes,
            dirtyAfterLateA,
            foreignTokenCode,
            pdfDirtyBeforeSave,
            pdfMarkInViewRes,
            pdfDirtyInView,
            pdfDirtyBackInWorkbench,
          };
        } finally {
          await h1.dispose();
          await h2.dispose();
          await pdfWb.dispose();
        }
      }, baseOrigin);

      // Verify Item 1 in Chrome
      expect(result.exportWarnings).toEqual([]);
      expect(result.outCfg1.orientation).toBe('landscape');
      expect(result.outCfg1.repeatHeaderRow).toBe(2);
      expect(result.outCfg1.printArea).toBe('A1:H50');
      expect(result.outCfg1.footerCenter).toBe('Sheet1 only');

      expect(result.outCfg2.orientation).toBe('portrait');
      expect(result.outCfg2.repeatHeaderRow).toBeUndefined();
      expect(result.outCfg2.printArea).toBeUndefined();
      expect(result.outCfg2.footerCenter).toBeUndefined();

      // Verify Item 2 in Chrome
      expect(result.markARes).toBe(true);
      expect(result.dirtyAtBAfterMarkA).toBe(true);
      expect(result.dirtyAfterUndoToA).toBe(false);
      expect(result.markBRes).toBe(true);
      expect(result.dirtyAtBAfterMarkB).toBe(false);
      expect(result.lateMarkARes).toBe(false);
      expect(result.dirtyAfterLateA).toBe(false);
      expect(result.foreignTokenCode).toBe('FOREIGN_SAVE_TOKEN');
      expect(result.pdfDirtyBeforeSave).toBe(true);
      expect(result.pdfMarkInViewRes).toBe(true);
      expect(result.pdfDirtyInView).toBe(false);
      expect(result.pdfDirtyBackInWorkbench).toBe(false);
    } finally {
      (server as any).closeAllConnections?.();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });
});
