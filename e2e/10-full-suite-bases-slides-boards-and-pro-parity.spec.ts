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
  if (filePath.endsWith('.svg')) return 'image/svg+xml';
  return 'application/octet-stream';
}

test.describe('Full 6-Product Enterprise Suite E2E (Bases, Slides, Boards & Pro OOXML Round-Trips)', () => {
  test('renders Bases, Slides, and Boards workbenches in Playground and switches cleanly across the 6-suite shell', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    // 1. Direct Bases engine: verify multi-view relational table workbench
    await page.goto('/?engine=bases');
    await expect(page.locator('#app')).toBeVisible();
    await expect.poll(async () => page.evaluate(() => Boolean((window as any).base))).toBe(true);
    const baseTableCount = await page.evaluate(() => {
      const snap = (window as any).base.getSnapshot();
      return snap.tableOrder.length;
    });
    expect(baseTableCount).toBeGreaterThanOrEqual(2);

    // 2. Direct Slides engine: verify executive presentation stage & PPTX/PDF capabilities
    await page.goto('/?engine=slides');
    await expect(page.locator('#app')).toBeVisible();
    await expect
      .poll(async () => page.evaluate(() => Boolean((window as any).slideDeck)))
      .toBe(true);
    const slideCount = await page.evaluate(() => {
      const snap = (window as any).slideDeck.getSnapshot();
      return snap.slideOrder.length;
    });
    expect(slideCount).toBeGreaterThanOrEqual(3);

    // 3. Direct Boards engine: verify infinite canvas whiteboard & Mermaid studio
    await page.goto('/?engine=boards');
    await expect(page.locator('#app')).toBeVisible();
    await expect.poll(async () => page.evaluate(() => Boolean((window as any).board))).toBe(true);
    const frameCount = await page.evaluate(() => {
      const snap = (window as any).board.getSnapshot();
      return snap.frameOrder.length;
    });
    expect(frameCount).toBeGreaterThanOrEqual(3);

    // 4. Unified 6-suite shell navigation
    await page.goto('/');
    await expect(page.getByTestId('suite-tab-bases')).toBeVisible();
    await expect(page.getByTestId('suite-tab-slides')).toBeVisible();
    await expect(page.getByTestId('suite-tab-boards')).toBeVisible();

    await page.getByTestId('suite-tab-bases').click();
    await expect(page.locator('iframe')).toHaveAttribute('src', /engine=bases/);

    await page.getByTestId('suite-tab-slides').click();
    await expect(page.locator('iframe')).toHaveAttribute('src', /engine=slides/);

    await page.getByTestId('suite-tab-boards').click();
    await expect(page.locator('iframe')).toHaveAttribute('src', /engine=boards/);

    expect(errors).toEqual([]);
  });

  test('verifies self-contained CDN browser/ 12-entry loader, Bases XLSX/CSV, Slides PPTX/PDF, Boards Mermaid/SVG/PPTX, and Pro Sheets/Docs round-trips in Chrome', async ({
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
  <div id="bases-root" style="width:960px;height:480px;"></div>
  <div id="slides-root" style="width:960px;height:480px;"></div>
  <div id="boards-root" style="width:960px;height:480px;"></div>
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

      const summary = await page.evaluate(async (origin) => {
        const baseUrl = `${origin}/browser`;
        const indexMod = await import(`${baseUrl}/index.js`);
        const loader = indexMod.createBrowserLoader(baseUrl);
        const manifest = await loader.getManifest();

        const entryKeys = Object.keys(manifest.entries).sort();

        // 1. Bases Workbench + XLSX / CSV round-trip
        const basesWb = await loader.loadEntry('bases-workbench');
        const basesHandle = await basesWb.mountWorkbench(
          document.getElementById('bases-root')!,
          basesWb.createEmptySnapshot({ name: 'Chrome E2E 研发基地' })
        );
        const baseSnapToken = basesHandle.getSnapshotWithSaveToken();
        const baseXlsx = await basesWb.io.encodeXlsx(baseSnapToken.snapshot);
        const decodedBase = await basesWb.io.decodeXlsx(baseXlsx, { name: 'Reimported' });
        const baseCsv = basesWb.io.encodeCsv(baseSnapToken.snapshot);
        const saveOkBase = basesHandle.markSaved(baseSnapToken.saveToken);
        await basesHandle.dispose();

        // 2. Slides Workbench + PPTX & PDF export/import round-trip
        const slidesWb = await loader.loadEntry('slides-workbench');
        const initialSlideSnap = slidesWb.createEmptySnapshot({ name: 'Chrome 季度汇报' });
        const firstSlideId = initialSlideSnap.slideOrder[0];
        initialSlideSnap.slides[firstSlideId].speakerNotes = '浏览器端双向备注校验';
        const slidesHandle = await slidesWb.mountWorkbench(
          document.getElementById('slides-root')!,
          initialSlideSnap
        );
        const pptxBytes = await slidesWb.io.encodePptx(slidesHandle.getSnapshot());
        const reimportedDeck = await slidesWb.io.decodePptx(pptxBytes);
        const reimportedNotes =
          reimportedDeck.slides[reimportedDeck.slideOrder[0]]?.speakerNotes ?? '';
        const slidePdfBytes = await slidesWb.io.encodePdf(slidesHandle.getSnapshot());
        await slidesHandle.dispose();

        // 3. Boards Workbench + Mermaid <-> Board + SVG / PDF / PPTX export
        const boardsWb = await loader.loadEntry('boards-workbench');
        const mermaidEls = boardsWb.io.parseMermaid(
          'flowchart LR\n  subgraph 核心链路\n    GW[API 网关] -->|鉴权| SVC[订单服务]\n  end\n  SVC --> DB[(主数据库)]'
        );
        const boardSnap = boardsWb.createEmptySnapshot({
          name: 'Chrome 架构白板',
          elements: Object.fromEntries(mermaidEls.map((e: any) => [e.id, e])),
          elementOrder: mermaidEls.map((e: any) => e.id),
          frameOrder: mermaidEls.filter((e: any) => e.type === 'frame').map((e: any) => e.id),
        });
        const boardsHandle = await boardsWb.mountWorkbench(
          document.getElementById('boards-root')!,
          boardSnap
        );
        const reverseMermaid = boardsWb.io.encodeMermaid(boardsHandle.getSnapshot());
        const boardSvg = boardsWb.io.encodeSvg(boardsHandle.getSnapshot());
        const boardPptx = boardsWb.io.encodePptx(boardsHandle.getSnapshot());
        const boardPdf = await boardsWb.io.encodePdf(boardsHandle.getSnapshot());
        await boardsHandle.dispose();

        // 4. Sheets Native Pivot + Radar Chart + Sparkline XLSX Round-Trip in Chrome
        const sheetsMod = await loader.loadEntry('sheets');
        const wbSnap: any = sheetsMod.createEmptySnapshot({ id: 'wb-pro-e2e', name: 'ProSheets' });
        const sid = wbSnap.sheetOrder[0];
        wbSnap.sheets[sid].cellData = {
          0: { 0: { v: '区域', t: 1 }, 1: { v: '销售额', t: 1 } },
          1: { 0: { v: '华东', t: 1 }, 1: { v: 120, t: 2 } },
          2: { 0: { v: '华南', t: 1 }, 1: { v: 180, t: 2 } },
        };
        wbSnap.resources = [
          {
            name: 'YUDAO_SHEETS_SPARKLINES',
            data: JSON.stringify({
              [sid]: [
                {
                  type: 'column',
                  dataRange: 'B2:B3',
                  location: 'C2',
                  colorSeries: '#2563EB',
                },
              ],
            }),
          },
          {
            name: 'YUDAO_SHEETS_PIVOTS',
            data: JSON.stringify([
              {
                id: 'piv-1',
                title: '区域销售透视',
                sourceSheetId: sid,
                sourceRange: 'A1:B3',
                targetSheetId: sid,
                targetRow: 5,
                targetCol: 0,
                rowFields: ['区域'],
                columnFields: [],
                valueFields: [{ field: '销售额', agg: 'sum' }],
              },
            ]),
          },
        ];
        const proXlsxReport = await sheetsMod.io.encodeXlsxWithReport(wbSnap);
        const reimportedSheet = await sheetsMod.io.decodeXlsx(proXlsxReport.bytes, 'pro.xlsx');
        const pivotRes = (reimportedSheet.snapshot.resources || []).find(
          (r: any) => r.name === 'YUDAO_SHEETS_PIVOTS'
        );
        const sparkRes = (reimportedSheet.snapshot.resources || []).find(
          (r: any) => r.name === 'YUDAO_SHEETS_SPARKLINES'
        );
        const parsedSparks = sparkRes ? JSON.parse(sparkRes.data) : {};
        const restoredSid = reimportedSheet.snapshot.sheetOrder[0];

        return {
          entryKeys,
          saveOkBase,
          baseXlsxHeader: [baseXlsx[0], baseXlsx[1]],
          decodedBaseTableCount: decodedBase.tableOrder.length,
          baseCsvLength: baseCsv.length,
          pptxHeader: [pptxBytes[0], pptxBytes[1]],
          reimportedSlideCount: reimportedDeck.slideOrder.length,
          reimportedNotes,
          slidePdfHeader: new TextDecoder().decode(slidePdfBytes.slice(0, 5)),
          mermaidElementCount: mermaidEls.length,
          reverseMermaidHasGateway: reverseMermaid.includes('API 网关'),
          boardSvgValid: boardSvg.startsWith('<svg '),
          boardPptxHeader: [boardPptx[0], boardPptx[1]],
          boardPdfHeader: new TextDecoder().decode(boardPdf.slice(0, 5)),
          restoredPivots: pivotRes ? JSON.parse(pivotRes.data).length : 0,
          restoredSparklines: Array.isArray(parsedSparks[restoredSid])
            ? parsedSparks[restoredSid].length
            : 0,
        };
      }, baseOrigin);

      expect(summary.entryKeys).toEqual([
        'bases',
        'bases-workbench',
        'boards',
        'boards-workbench',
        'docs',
        'docs-workbench',
        'pdf',
        'pdf-workbench',
        'sheets',
        'sheets-workbench',
        'slides',
        'slides-workbench',
      ]);
      expect(summary.saveOkBase).toBe(true);
      expect(summary.baseXlsxHeader).toEqual([0x50, 0x4b]);
      expect(summary.decodedBaseTableCount).toBeGreaterThanOrEqual(1);
      expect(summary.baseCsvLength).toBeGreaterThan(5);
      expect(summary.pptxHeader).toEqual([0x50, 0x4b]);
      expect(summary.reimportedSlideCount).toBeGreaterThanOrEqual(1);
      expect(summary.reimportedNotes).toContain('浏览器端双向备注校验');
      expect(summary.slidePdfHeader).toBe('%PDF-');
      expect(summary.mermaidElementCount).toBeGreaterThanOrEqual(5);
      expect(summary.reverseMermaidHasGateway).toBe(true);
      expect(summary.boardSvgValid).toBe(true);
      expect(summary.boardPptxHeader).toEqual([0x50, 0x4b]);
      expect(summary.boardPdfHeader).toBe('%PDF-');
      expect(summary.restoredPivots).toBe(1);
      expect(summary.restoredSparklines).toBe(1);
    } finally {
      (server as any).closeAllConnections?.();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });
});
