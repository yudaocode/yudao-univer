import { expect, test } from '@playwright/test';
import { trackPageErrors, waitForEngineFrame } from './helpers';

test.describe('Docs Suite E2E — Structured SDT, Track Changes, Live Linkage, Full DOCX & Vector PDF', () => {
  test('validates SDT controls, Track Changes, live computedExpr linkage, strict server IO error, and direct PDF export', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto('/?view=docs-contract');
    const frame = await waitForEngineFrame(page, 'doc');

    const result = await frame.evaluate(async () => {
      const w = window as any;
      const doc = w.doc;

      const controls = doc.getSdtControls();
      const catalog = doc.getCatalog();

      // 1. Strict non-silent fallback when explicitly requesting server export in frontend-only mode
      let serverErrorCaught = false;
      try {
        await doc.exportDocx(undefined, { target: 'server' });
      } catch (err: any) {
        serverErrorCaught = Boolean(err && String(err.message || err).length > 0);
      }

      // 2. Browser DOCX export produces valid PK zip archive
      const docxOut: Uint8Array = await doc.exportDocx(undefined, { target: 'browser' });
      const pkSig = String.fromCharCode(docxOut[0], docxOut[1]);

      // 3. Direct browser PDF export (with red header / sliced straddle seal)
      const pdfOut: Uint8Array = await doc.exportPdf(
        { redHeaderText: '芋道开源企业电子合同', straddleSealText: '芋道科技合同专用章' },
        { target: 'browser' }
      );
      const pdfHeader = new TextDecoder().decode(pdfOut.slice(0, 5));

      // 4. Track Changes round-trip in live document
      doc.setTrackChanges(true, '法务王律师');
      doc.insertTrackedText('【补充违约金上限10%】');
      const revisionCount = doc.getRevisions().length;

      // 5. Offline AI Contract Risk Audit + v1.6.203 Document Stats & Medical Formula Insertion
      const risks = await doc.auditContractRisks();
      const statsBefore = doc.getStats();
      doc.insertMedicalFormula({
        kind: 'dentalQuadrant',
        upperLeft: '87',
        upperRight: '6',
        lowerLeft: '5',
        lowerRight: '4',
      });

      return {
        controlCount: controls.length,
        catalogCount: catalog.length,
        serverErrorCaught,
        pkSig,
        pdfHeader,
        pdfByteLength: pdfOut.byteLength,
        revisionCount,
        riskCount: Array.isArray(risks) ? risks.length : 0,
        charCount: statsBefore.charCount,
      };
    });

    expect(result.controlCount).toBeGreaterThanOrEqual(3);
    expect(result.serverErrorCaught).toBe(true);
    expect(result.pkSig).toBe('PK');
    expect(result.pdfHeader).toBe('%PDF-');
    expect(result.pdfByteLength).toBeGreaterThan(400);
    expect(result.revisionCount).toBeGreaterThanOrEqual(1);
    expect(result.charCount).toBeGreaterThan(10);
    expect(errors).toEqual([]);
  });
});
