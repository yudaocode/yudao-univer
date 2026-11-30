import { expect, test } from '@playwright/test';
import { trackPageErrors, waitForEngineFrame } from './helpers';

test.describe('Sheets Suite E2E — Chinese Complex Report, Full XLSX, Dynamic Fill, Protection & Direct PDF', () => {
  test('expands report dataset, enforces non-silent server IO fallback, exports full XLSX & vector PDF, and manages dynamic fill rows', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=sheets-report');
    const frame = await waitForEngineFrame(page, 'workbook');

    const result = await frame.evaluate(async () => {
      const w = window as any;
      const wb = w.workbook;

      // 1. Strict non-silent fallback when explicitly requesting server export in frontend-only mode
      let serverErrorCaught = false;
      try {
        await wb.exportXlsx(undefined, { target: 'server' });
      } catch (err: any) {
        serverErrorCaught = Boolean(err && String(err.message || err).length > 0);
      }

      // 2. Browser XLSX export produces valid PK zip archive
      const xlsxBytes: Uint8Array = await wb.exportXlsx(undefined, { target: 'browser' });
      const pkSig = String.fromCharCode(xlsxBytes[0], xlsxBytes[1]);

      // 3. Direct browser vector PDF export
      const pdfBytes: Uint8Array = await wb.exportPdf(undefined, undefined, { target: 'browser' });
      const pdfHeader = new TextDecoder().decode(pdfBytes.slice(0, 5));

      // 4. Dynamic fill row insertion & changeset extraction
      wb.insertFillRow();
      const cs = wb.getFillChangeset();

      // 5. AI Formula Copilot + v1.6.203 Portable Report Package Export
      const aiFormula = await wb.generateAiFormula('将 F10 转换为人民币大写金额');
      const pkgJson: string = wb.exportReportPackage();

      return {
        serverErrorCaught,
        pkSig,
        xlsxLen: xlsxBytes.byteLength,
        pdfHeader,
        pdfLen: pdfBytes.byteLength,
        insertedCount: cs?.inserted?.length ?? 0,
        aiFormula,
        pkgJsonLen: pkgJson.length,
      };
    });

    expect(result.serverErrorCaught).toBe(true);
    expect(result.pkSig).toBe('PK');
    expect(result.xlsxLen).toBeGreaterThan(1000);
    expect(result.pdfHeader).toBe('%PDF-');
    expect(result.pdfLen).toBeGreaterThan(400);
    expect(result.insertedCount).toBeGreaterThanOrEqual(1);
    expect(result.aiFormula).toContain('CNMONEY');
    expect(result.pkgJsonLen).toBeGreaterThan(100);
    expect(errors).toEqual([]);
  });
});
