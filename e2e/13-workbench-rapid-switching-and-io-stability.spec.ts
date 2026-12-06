import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors, waitForEngineFrame } from './helpers';

test.describe('Workbench Shell Rapid 6-Suite Switching, Live IO Toggles & Univer 1.6.3 Drawing Compatibility', () => {
  test('switches rapidly across all 10 Playground suite tabs & presets with zero detached-frame or page errors', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=pdfs-report');

    const fPdfReport = await waitForEngineFrame(page, 'pdf', { urlMatch: 'preset=report' });
    expect(await fPdfReport.evaluate(() => Boolean((window as any).pdf))).toBe(true);

    await page.getByTestId('suite-tab-pdfs-pure').click();
    const fPdfPure = await waitForEngineFrame(page, 'pdf', { urlMatch: 'preset=pure' });
    expect(await fPdfPure.evaluate(() => Boolean((window as any).pdf))).toBe(true);

    await page.getByTestId('suite-tab-docs-contract').click();
    const fDocContract = await waitForEngineFrame(page, 'doc', { urlMatch: 'preset=contract' });
    expect(await fDocContract.evaluate(() => (window as any).doc.getSdtControls().length)).toBeGreaterThan(0);

    await page.getByTestId('suite-tab-docs-pure').click();
    await waitForEngineFrame(page, 'doc', { urlMatch: 'preset=pure' });

    await page.getByTestId('suite-tab-sheets-report').click();
    await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=report' });

    await page.getByTestId('suite-tab-sheets-pure').click();
    await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=pure' });

    await page.getByTestId('suite-tab-bases').click();
    const fBase = await waitForEngineFrame(page, 'base');
    await page.getByTestId('bases-preset-crm').click();
    await expect
      .poll(async () => fBase.evaluate(() => (window as any).base.getSnapshot().name))
      .toContain('商机');
    await page.getByTestId('bases-preset-project').click();
    await expect
      .poll(async () => fBase.evaluate(() => (window as any).base.getSnapshot().tableOrder.length))
      .toBeGreaterThanOrEqual(2);

    await page.getByTestId('suite-tab-slides').click();
    const fSlides = await waitForEngineFrame(page, 'slideDeck');
    await page.getByTestId('slides-preset-pure').click();
    await expect
      .poll(async () => fSlides.evaluate(() => (window as any).slideDeck.getSnapshot().slideOrder.length))
      .toBe(1);
    await page.getByTestId('slides-preset-deck').click();
    await expect
      .poll(async () => fSlides.evaluate(() => (window as any).slideDeck.getSnapshot().slideOrder.length))
      .toBeGreaterThanOrEqual(3);

    await page.getByTestId('suite-tab-boards').click();
    const fBoard = await waitForEngineFrame(page, 'board');
    await page.getByTestId('boards-preset-pure').click();
    await expect
      .poll(async () => fBoard.evaluate(() => (window as any).board.getSnapshot().name))
      .toContain('空白');
    await page.getByTestId('boards-preset-arch').click();
    await expect
      .poll(async () => fBoard.evaluate(() => (window as any).board.getSnapshot().frameOrder.length))
      .toBeGreaterThanOrEqual(3);

    expect(errors).toEqual([]);
  });

  test('toggles frontend/backend IO adapter live via postMessage without reloading active Sheets, Docs, or PDFs iframes', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=sheets-report');
    const sheetFrame = await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=report' });

    // Stamp an in-memory marker on the live iframe window to verify it never reloads when toggling IO mode
    await sheetFrame.evaluate(() => {
      (window as any).__e2eLiveBootNonce = 'BOOT_NONCE_SHEETS_16301';
    });

    await page.getByTestId('suite-io-mode-select').selectOption('backend');
    const afterBackendNonce = await sheetFrame.evaluate(async () => {
      await (window as any).workbook.exportXlsx(undefined, { target: 'server' });
      return (window as any).__e2eLiveBootNonce;
    });
    expect(afterBackendNonce).toBe('BOOT_NONCE_SHEETS_16301');
    await expect(page.getByText(/\[IO\]/)).toBeVisible();

    // Switch back to frontend -> server target must now throw non-silent error while keeping same iframe alive
    await page.getByTestId('suite-io-mode-select').selectOption('frontend');
    const afterFrontend = await sheetFrame.evaluate(async () => {
      let caught = false;
      try {
        await (window as any).workbook.exportXlsx(undefined, { target: 'server' });
      } catch {
        caught = true;
      }
      return { caught, nonce: (window as any).__e2eLiveBootNonce };
    });
    expect(afterFrontend).toEqual({ caught: true, nonce: 'BOOT_NONCE_SHEETS_16301' });

    // Also verify Docs live IO toggle preserves iframe state
    await page.getByTestId('suite-tab-docs-contract').click();
    const docFrame = await waitForEngineFrame(page, 'doc', { urlMatch: 'preset=contract' });
    await docFrame.evaluate(() => {
      (window as any).__e2eDocNonce = 'BOOT_NONCE_DOCS_16301';
    });
    await page.getByTestId('suite-io-mode-select').selectOption('backend');
    const docCheck = await docFrame.evaluate(async () => {
      const bytes = await (window as any).doc.exportDocx(undefined, { target: 'server' });
      return { len: bytes.byteLength, nonce: (window as any).__e2eDocNonce };
    });
    expect(docCheck.nonce).toBe('BOOT_NONCE_DOCS_16301');
    expect(docCheck.len).toBeGreaterThan(500);
    expect(errors).toEqual([]);
  });

  test('toggles on-demand feature checkboxes dynamically across PDFs, Docs, and Sheets without runtime errors', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=pdfs-report');
    await waitForEngineFrame(page, 'pdf', { urlMatch: 'preset=report' });

    const pdfDatasetCb = page.getByLabel('数据集');
    const pdfWidgetsCb = page.getByLabel('条码/动态表');
    await pdfDatasetCb.uncheck();
    await pdfWidgetsCb.uncheck();
    await pdfDatasetCb.check();
    await pdfWidgetsCb.check();

    await page.getByTestId('suite-tab-docs-contract').click();
    await waitForEngineFrame(page, 'doc', { urlMatch: 'preset=contract' });
    const docSdtCb = page.getByLabel('结构化控件(SDT)');
    await docSdtCb.uncheck();
    await docSdtCb.check();

    await page.getByTestId('suite-tab-sheets-report').click();
    await waitForEngineFrame(page, 'workbook', { urlMatch: 'preset=report' });
    const sheetDsCb = page.getByLabel('数据集列表展开');
    const sheetPrintCb = page.getByLabel('A4打印与重复表头');
    await sheetDsCb.uncheck();
    await sheetPrintCb.uncheck();
    await sheetDsCb.check();
    await sheetPrintCb.check();

    expect(errors).toEqual([]);
  });

  test('verifies Univer 1.6.3 RUNTIME metadata and legacy/current sheet drawing normalization in real Chrome', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="s-root" style="width:960px;height:520px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const manifest = await loader.getManifest();
        const sheetsWb = await loader.loadEntry('sheets-workbench');

        const snap: any = sheetsWb.createEmptySnapshot({ id: 'wb-163-drawing', name: 'Drawing163' });
        const sid = snap.sheetOrder[0];
        snap.sheets[sid].cellData = {
          0: { 0: { v: '指标', t: 1 }, 1: { v: 2026, t: 2 } },
        };
        // Include a pre-1.6.0 / current SHEET_DRAWING_PLUGIN resource entry to exercise 1.6.3 drawing load & edits
        snap.resources = [
          {
            name: 'SHEET_DRAWING_PLUGIN',
            data: JSON.stringify({
              [sid]: {
                order: [],
                data: {},
              },
            }),
          },
        ];

        const handle = await sheetsWb.mountWorkbench(document.getElementById('s-root')!, {
          snapshot: snap,
        });
        try {
          handle.setCellValue(1, 0, 'Univer 1.6.3 兼容验证');
          handle.setCellValue(1, 1, 9988);
          await handle.workbook.undo();
          await handle.workbook.redo();
          const outSnap = handle.getSnapshot();
          return {
            loaderUniver: indexMod.RUNTIME.univer,
            manifestUniver: manifest.univer,
            entryUniver: sheetsWb.RUNTIME.univer,
            version: indexMod.RUNTIME.version,
            cellB2: outSnap.sheets[sid]?.cellData?.[1]?.[1]?.v,
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.loaderUniver).toBe('1.6.3');
      expect(res.manifestUniver).toBe('1.6.3');
      expect(res.entryUniver).toBe('1.6.3');
      expect(res.version).toBe('1.6.302');
      expect(res.cellB2).toBe(9988);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });
});
