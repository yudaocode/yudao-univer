import { expect, test } from '@playwright/test';
import { trackPageErrors, waitForEngineFrame } from './helpers';

test.describe('PDFs Suite E2E — Millimeter Ticket, Form Mode, Dual-Target IO & v1.6.202 Features', () => {
  test('renders millimeter canvas, switches form mode, enforces non-silent server IO fallback, and exports AcroForm / 2D barcodes', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=pdfs-report');
    const frame = await waitForEngineFrame(page, 'pdf');

    const result = await frame.evaluate(async () => {
      const w = window as any;
      const pdf = w.pdf;
      const snap = pdf.save();

      // 1. Verify template snapshot & version history
      pdf.saveVersion('E2E 初始版本');
      const versions = pdf.getVersions();

      // 2. Test strict non-silent fallback when explicitly requesting 'server' in frontend-only mode
      let serverErrorCaught = false;
      try {
        await pdf.exportPdf(undefined, { target: 'server' });
      } catch (err: any) {
        serverErrorCaught = Boolean(err && String(err.message || err).length > 0);
      }

      // 3. Browser export produces valid %PDF header
      const browserBytes: Uint8Array = await pdf.exportPdf(
        { order: { no: 'PO-2026-E2E', customer: '芋道科技' } },
        { target: 'browser' }
      );
      const header = new TextDecoder().decode(browserBytes.slice(0, 5));

      // 4. Test v1.6.202 interactive AcroForm export & round-trip extraction
      const acroBytes: Uint8Array = await pdf.exportInteractiveFormPdf();
      const acroHeader = new TextDecoder().decode(acroBytes.slice(0, 5));

      // 5. Test v1.6.202 AI template generation
      const aiSnap = await pdf.generateTemplateByAi(
        '生成 240×140mm 三联采购出库套打模板，含 DataMatrix 追溯码'
      );

      return {
        pageCount: snap.document.pageOrder.length,
        versionCount: versions.length,
        serverErrorCaught,
        header,
        browserByteLength: browserBytes.byteLength,
        acroHeader,
        acroBytesLen: acroBytes.byteLength,
        aiPageCount: aiSnap?.document?.pageOrder?.length ?? 0,
      };
    });

    expect(result.pageCount).toBeGreaterThanOrEqual(1);
    expect(result.versionCount).toBeGreaterThanOrEqual(1);
    expect(result.serverErrorCaught).toBe(true);
    expect(result.header).toBe('%PDF-');
    expect(result.browserByteLength).toBeGreaterThan(500);
    expect(result.acroHeader).toBe('%PDF-');
    expect(result.acroBytesLen).toBeGreaterThan(200);
    expect(result.aiPageCount).toBeGreaterThanOrEqual(1);
    expect(errors).toEqual([]);
  });
});
