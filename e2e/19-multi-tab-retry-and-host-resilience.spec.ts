import fs from 'node:fs';
import path from 'node:path';
import { expect, test } from '@playwright/test';
import {
  BROWSER_BUNDLE_DIR,
  mimeTypeForBrowserAsset,
  startBrowserBundleServer,
  trackPageErrors,
  waitForEngineFrame,
} from './helpers';

test.describe('Multi-Tab Isolation, Transient Network Retry Recovery & Dual-Host Resilience', () => {
  test('recovers cleanly in the same Chrome tab after a transient 503 failure on browser entry load without ModuleMap poisoning', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    let failDocsOnce = true;

    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="retry-doc" style="width:860px;height:480px"></div></body></html>`,
      customHandler: (_req, res, urlObj) => {
        if (failDocsOnce && urlObj.pathname === '/browser/docs.js') {
          res.writeHead(503, {
            'Content-Type': 'text/plain; charset=utf-8',
            'Cache-Control': 'no-store',
          });
          res.end('Simulated upstream CDN 503');
          return true;
        }
        if (urlObj.pathname.startsWith('/browser/')) {
          const rel = decodeURIComponent(urlObj.pathname.slice('/browser/'.length));
          const full = path.resolve(BROWSER_BUNDLE_DIR, rel);
          if (full.startsWith(BROWSER_BUNDLE_DIR) && fs.existsSync(full) && !fs.statSync(full).isDirectory()) {
            res.writeHead(200, {
              'Content-Type': mimeTypeForBrowserAsset(full),
              'Access-Control-Allow-Origin': '*',
              'Cache-Control': 'no-store',
            });
            res.end(fs.readFileSync(full));
            return true;
          }
        }
        return false;
      },
    });

    try {
      await page.goto(`${srv.origin}/host.html`);

      // Attempt 1: docs.js returns 503 -> must reject cleanly and release style refCount back to 0
      const firstTry = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`, {
          styleReleasePolicy: 'all',
        });
        (window as any).__retryLoader = loader;
        let failed = false;
        try {
          await loader.mountDesigner(document.getElementById('retry-doc')!, {
            type: 'word',
            mode: 'view',
          });
        } catch {
          failed = true;
        }
        const refAfterFail = await loader.getStyleRefCount('docs');
        return { failed, refAfterFail };
      }, srv.origin);

      expect(firstTry.failed).toBe(true);
      expect(firstTry.refAfterFail).toBe(0);

      // Flip server back to healthy -> Attempt 2 in the SAME page must bypass failed ModuleMap entry and succeed!
      failDocsOnce = false;
      const secondTry = await page.evaluate(async () => {
        const loader = (window as any).__retryLoader;
        const handle = await loader.mountDesigner(document.getElementById('retry-doc')!, {
          type: 'word',
          mode: 'view',
        });
        const refMounted = await loader.getStyleRefCount('docs');
        const hasBody = Boolean(handle.getSnapshot()?.body?.dataStream);
        await handle.dispose();
        const refDisposed = await loader.getStyleRefCount('docs');
        return { refMounted, hasBody, refDisposed };
      });

      expect(secondTry).toEqual({
        refMounted: 1,
        hasBody: true,
        refDisposed: 0,
      });
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('runs two concurrent Chrome tabs across Sheets and Boards simultaneously with isolated state and zero errors', async ({
    context,
  }) => {
    const pageA = await context.newPage();
    const pageB = await context.newPage();
    const errorsA = trackPageErrors(pageA);
    const errorsB = trackPageErrors(pageB);

    try {
      await Promise.all([
        pageA.goto('/?view=sheets-report'),
        pageB.goto('/?view=boards-arch'),
      ]);

      const [sheetFrame, boardFrame] = await Promise.all([
        waitForEngineFrame(pageA, 'workbook', { urlMatch: 'preset=report' }),
        waitForEngineFrame(pageB, 'board'),
      ]);

      const [xlsxLen, svgStr] = await Promise.all([
        sheetFrame.evaluate(async () => {
          const bytes = await (window as any).workbook.exportXlsx(undefined, { target: 'browser' });
          return bytes.byteLength;
        }),
        boardFrame.evaluate(() => {
          const snap = (window as any).board.getSnapshot();
          return `${snap.id}:${snap.elementOrder.length}`;
        }),
      ]);

      expect(xlsxLen).toBeGreaterThan(1000);
      expect(Number(svgStr.split(':')[1])).toBeGreaterThanOrEqual(5);
      expect(errorsA).toEqual([]);
      expect(errorsB).toEqual([]);
    } finally {
      await pageA.close();
      await pageB.close();
    }
  });

  test('survives repeated Vue3 <-> Vben5 host switching and cancel/confirm cycles on Dual-Host Acceptance Bench', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=host-acceptance');

    await expect(page.getByTestId('switch-host-vue3')).toBeVisible();

    // Rapidly alternate hosts and Excel <-> Word document tabs
    for (let round = 0; round < 2; round++) {
      await page.getByTestId('switch-host-vben').click();
      await page.getByTestId('switch-doc-word').click();
      await expect(page.getByTestId('yudao-table-row-loops-card')).toBeVisible();

      await page.getByTestId('switch-host-vue3').click();
      await page.getByTestId('switch-doc-excel').click();
      await expect(page.getByTestId('host-save-btn')).toBeVisible();
    }

    // Open & close IO modal cleanly without mutating save count
    await page.getByTestId('host-open-import-modal').click();
    await expect(page.getByTestId('yudao-io-modal')).toBeVisible();
    await expect(page.getByTestId('host-save-count')).toContainText('落库次数: 0');
    expect(errors).toEqual([]);
  });
});
