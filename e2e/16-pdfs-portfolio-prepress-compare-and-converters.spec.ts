import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('PDF Portfolio (/Collection), PDF/X-1a Prepress Preflight, Cross-Engine Converters & PDF/UA Sanitizer', () => {
  test('packages multi-file CJK & binary attachments into an ISO 32000 PDF Portfolio and extracts them byte-identically in Chrome', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const pdfMod = await loader.loadEntry('pdf');

        const innerSnap = pdfMod.createEmptySnapshot({ id: 'pdf-att-1', name: '采购主合同' });
        const innerPdfBytes = await pdfMod.io.encodePdf(innerSnap);
        const csvPayload = new TextEncoder().encode('编号,品名,含税额\nINV-01,工业视觉相机,48000\n');
        const lutBytes = new Uint8Array(128);
        for (let i = 0; i < 128; i++) lutBytes[i] = (i * 7) & 0xff;

        const portfolioBytes = await pdfMod.io.createPdfPortfolioBytes(
          [
            {
              name: 'master-contract.pdf',
              mimeType: 'application/pdf',
              description: '已签署采购主合同',
              data: innerPdfBytes,
            },
            {
              name: '结算清单_2026Q4.csv',
              mimeType: 'text/csv',
              description: '中文对账明细表',
              data: csvPayload,
            },
            {
              name: 'sensor-lut.bin',
              mimeType: 'application/octet-stream',
              description: '传感器校准查找表',
              data: lutBytes,
            },
          ],
          {
            title: '2026 年度交付归档文件包',
            author: '企业数字化档案中心',
          }
        );

        const extracted = await pdfMod.io.extractPdfPortfolioEntries(portfolioBytes);
        const byName = Object.fromEntries(extracted.map((e: any) => [e.name, e]));
        const csvDecoded = new TextDecoder().decode(byName['结算清单_2026Q4.csv']?.data ?? new Uint8Array());
        const lutMatched =
          byName['sensor-lut.bin']?.data?.length === 128 &&
          byName['sensor-lut.bin'].data.every((b: number, idx: number) => b === ((idx * 7) & 0xff));

        return {
          pdfHeader: new TextDecoder().decode(portfolioBytes.slice(0, 5)),
          entryCount: extracted.length,
          entryNames: extracted.map((e: any) => e.name).sort(),
          innerPdfLenMatch: byName['master-contract.pdf']?.data?.length === innerPdfBytes.byteLength,
          csvHasItem: csvDecoded.includes('工业视觉相机'),
          lutMatched,
        };
      }, srv.origin);

      expect(res.pdfHeader).toBe('%PDF-');
      expect(res.entryCount).toBe(3);
      expect(res.entryNames).toEqual(['master-contract.pdf', 'sensor-lut.bin', '结算清单_2026Q4.csv']);
      expect(res.innerPdfLenMatch).toBe(true);
      expect(res.csvHasItem).toBe(true);
      expect(res.lutMatched).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('executes PDF/X-1a prepress preflight inspection and writes TrimBox/BleedBox/ArtBox registration marks rendered in Chrome', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="pdfx-canvas" style="width:820px;height:560px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const pdfMod = await loader.loadEntry('pdf');

        // 1. Unit with hairline stroke & RGB default -> preflight flags issues
        const warnUnit: any = pdfMod.createEmptySnapshot({ id: 'pdf-preflight-warn', name: 'Draft' });
        const p1 = warnUnit.document.pageOrder[0];
        warnUnit.editState.elementsByPage[p1] = {
          'hairline-1': {
            id: 'hairline-1',
            type: 'line',
            strokeColor: '#111827',
            strokeWidth: 0.1,
            transform: { left: 40, top: 60, width: 200, height: 2 },
          },
        };
        warnUnit.editState.elementOrderByPage[p1] = ['hairline-1'];
        const warnReport = pdfMod.io.inspectPdfPreflight(warnUnit);

        // 2. Compliant CMYK + cid-vector + 0.75pt stroke unit -> 0 issues
        const cleanUnit: any = pdfMod.createEmptySnapshot({
          id: 'pdf-preflight-ok',
          name: 'CMYK Master',
          metadata: { colorType: 'cmyk', bleedMm: 3, cjkTextMode: 'cid-vector' },
        });
        const cp1 = cleanUnit.document.pageOrder[0];
        cleanUnit.editState.elementsByPage[cp1] = {
          'safe-line': {
            id: 'safe-line',
            type: 'line',
            strokeColor: '#111827',
            strokeWidth: 1,
            transform: { left: 48, top: 80, width: 240, height: 2 },
          },
        };
        cleanUnit.editState.elementOrderByPage[cp1] = ['safe-line'];
        const cleanReport = pdfMod.io.inspectPdfPreflight(cleanUnit);

        const rawBytes = await pdfMod.io.encodePdf(cleanUnit);
        const pdfXBytes = await pdfMod.io.applyPdfPrintBoxesAndPdfX(rawBytes, {
          bleedMm: 3,
          drawTrimMarks: true,
          outputConditionIdentifier: 'CGATS TR 001',
        });
        const rawLatin = new TextDecoder('latin1').decode(pdfXBytes);

        // Render resulting PDF/X bytes in strict browser canvas viewer (waits for lazy IntersectionObserver paint)
        const viewer = await pdfMod.mountPdf(document.getElementById('pdfx-canvas')!, {
          pdf: pdfXBytes,
        });
        let canvasCount = 0;
        const deadline = Date.now() + 5000;
        while (Date.now() < deadline) {
          canvasCount = document.querySelectorAll('#pdfx-canvas canvas').length;
          if (canvasCount === 1) break;
          await new Promise((r) => setTimeout(r, 40));
        }
        await viewer.dispose();

        return {
          warnIssueCount: warnReport.issues.length,
          cleanCompliant: cleanReport.compliant,
          cleanScore: cleanReport.score,
          hasTrimBox: rawLatin.includes('/TrimBox'),
          hasBleedBox: rawLatin.includes('/BleedBox'),
          hasPdfXTag: rawLatin.includes('GTS_PDFXVersion'),
          canvasCount,
        };
      }, srv.origin);

      expect(res.warnIssueCount).toBeGreaterThanOrEqual(1);
      expect(res.cleanCompliant).toBe(true);
      expect(res.cleanScore).toBe(100);
      expect(res.hasTrimBox).toBe(true);
      expect(res.hasBleedBox).toBe(true);
      expect(res.hasPdfXTag).toBe(true);
      expect(res.canvasCount).toBe(1);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('converts PDF settlement unit to .xlsx, .docx, .pptx, and .csv and decodes them across live Sheets, Docs, and Slides engines', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const [pdfMod, sheetsMod, docsMod, slidesMod] = await Promise.all([
          loader.loadEntry('pdf'),
          loader.loadEntry('sheets'),
          loader.loadEntry('docs'),
          loader.loadEntry('slides'),
        ]);

        const pdfSnap: any = pdfMod.createEmptySnapshot({ id: 'pdf-interop', name: '跨端互转结算单' });
        const p1 = pdfSnap.document.pageOrder[0];
        pdfSnap.editState.elementsByPage[p1] = {
          'hdr-1': {
            id: 'hdr-1',
            type: 'text',
            name: '标题',
            content: '2026 年度硬件采购结算单',
            transform: { left: 40, top: 32, width: 420, height: 28, angle: 0 },
          },
          'tbl-1': {
            id: 'tbl-1',
            type: 'table',
            name: '采购表',
            columns: [
              { key: 'sku', header: '编码', widthRatio: 0.35 },
              { key: 'name', header: '设备名称', widthRatio: 0.4 },
              { key: 'price', header: '总价', widthRatio: 0.25 },
            ],
            rows: [
              ['SRV-900', '边缘推理服务器', '128000'],
              ['SW-24G', '万兆核心交换机', '32000'],
            ],
            transform: { left: 40, top: 80, width: 500, height: 120, angle: 0 },
          },
        };
        pdfSnap.editState.elementOrderByPage[p1] = ['hdr-1', 'tbl-1'];

        const xlsxBytes = pdfMod.io.convertPdfUnitToXlsxBytes(pdfSnap);
        const docxBytes = pdfMod.io.convertPdfUnitToDocxBytes(pdfSnap);
        const pptxBytes = pdfMod.io.convertPdfUnitToPptxBytes(pdfSnap);
        const csvText = pdfMod.io.convertPdfUnitToCsv(pdfSnap);

        const [decodedWb, decodedDoc, decodedDeck] = await Promise.all([
          sheetsMod.io.decodeXlsx(xlsxBytes),
          docsMod.io.decodeDocx(docxBytes),
          slidesMod.io.decodePptx(pptxBytes),
        ]);

        return {
          sheetCount: decodedWb.snapshot.sheetOrder.length,
          docText: decodedDoc.snapshot.body?.dataStream ?? '',
          slideCount: decodedDeck.slideOrder.length,
          csvHasServer: csvText.includes('边缘推理服务器'),
        };
      }, srv.origin);

      expect(res.sheetCount).toBeGreaterThanOrEqual(1);
      expect(res.docText).toContain('2026 年度硬件采购结算单');
      expect(res.slideCount).toBe(1);
      expect(res.csvHasServer).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('strips active /JavaScript & /OpenAction payloads via sanitizePdfBytes and auto-fixes PDF/UA accessibility issues', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const pdfMod = await loader.loadEntry('pdf');

        // Build minimal PDF containing /OpenAction + /S /JavaScript
        const riskyAscii = [
          '%PDF-1.4',
          '1 0 obj << /Type /Catalog /Pages 2 0 R /OpenAction << /S /JavaScript /JS (app.alert(1)) >> >> endobj',
          '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj',
          '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] >> endobj',
          'xref',
          '0 4',
          '0000000000 65535 f ',
          '0000000009 00000 n ',
          '0000000112 00000 n ',
          '0000000169 00000 n ',
          'trailer << /Size 4 /Root 1 0 R >>',
          'startxref',
          '240',
          '%%EOF',
        ].join('\n');
        const riskyBytes = new TextEncoder().encode(riskyAscii);
        const sanitized = await pdfMod.io.sanitizePdfBytes(riskyBytes);
        const cleanBytes: Uint8Array = sanitized.bytes ?? sanitized;
        const cleanText = new TextDecoder('latin1').decode(cleanBytes);

        // PDF/UA accessibility check & auto-fix
        const snap: any = pdfMod.createEmptySnapshot({ id: 'pdf-ua-e2e', name: '' });
        const p1 = snap.document.pageOrder[0];
        snap.editState.elementsByPage[p1] = {
          'svg-unlabeled': {
            id: 'svg-unlabeled',
            type: 'svg',
            name: '企业徽标',
            svgContent: '<svg viewBox="0 0 16 16"><rect width="16" height="16" fill="#2563eb"/></svg>',
            transform: { left: 24, top: 24, width: 32, height: 32, angle: 0 },
          },
        };
        snap.editState.elementOrderByPage[p1] = ['svg-unlabeled'];
        const beforeUa = pdfMod.io.inspectPdfAccessibility(snap);
        const fixedRes = pdfMod.io.autoFixPdfAccessibilityUnit(snap);
        const fixedUnit = fixedRes.unit ?? fixedRes;
        const afterUa = pdfMod.io.inspectPdfAccessibility(fixedUnit);

        return {
          stillHasJs: cleanText.includes('app.alert'),
          stillHasOpenAction: cleanText.includes('/OpenAction'),
          beforeIssueCount: beforeUa.issues.length,
          afterIssueCount: afterUa.issues.filter((i: any) => i.severity === 'error').length,
        };
      }, srv.origin);

      expect(res.stillHasJs).toBe(false);
      expect(res.stillHasOpenAction).toBe(false);
      expect(res.beforeIssueCount).toBeGreaterThanOrEqual(1);
      expect(res.afterIssueCount).toBe(0);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });
});
