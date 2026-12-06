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

test.describe('v1.6.220 Full Suite Enterprise Capabilities in Real Chrome', () => {
  test('verifies Sheets Slicer/Timeline/ChartSheet XLSX roundtrip, Docs Encrypted DOCX & Live Formula, PDFs XLSX/DOCX/Sanitize/PDF-UA, Bases Pivot & Vector PDF, Slides Group/Boolean/Encrypted PPTX, and Boards LaTeX/Resources/Templates via browser/ CDN entries', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    const server = http.createServer((req, res) => {
      const urlObj = new URL(req.url || '/', 'http://127.0.0.1');
      if (urlObj.pathname === '/host.html') {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(`<!doctype html>
<html>
<head><meta charset="utf-8" /></head>
<body style="margin:0;padding:0;">
  <div id="sheets-root" style="width:960px;height:520px;"></div>
  <div id="slides-root" style="width:960px;height:520px;"></div>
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

      const report = await page.evaluate(async (origin) => {
        const baseUrl = `${origin}/browser`;
        const indexMod = await import(`${baseUrl}/index.js`);
        const loader = indexMod.createBrowserLoader(baseUrl);

        // 1. Sheets: Mount workbench -> create Slicer, Timeline & Standalone Chart Sheet -> XLSX round-trip
        const sheetsWbMod = await loader.loadEntry('sheets-workbench');
        const wbSnap: any = sheetsWbMod.createEmptySnapshot({
          id: 'wb-16220',
          name: 'SalesAnalytics',
        });
        const sid = wbSnap.sheetOrder[0];
        wbSnap.sheets[sid].cellData = {
          0: { 0: { v: '大区', t: 1 }, 1: { v: '日期', t: 1 }, 2: { v: '销售额', t: 1 } },
          1: { 0: { v: '华东', t: 1 }, 1: { v: '2026-01-15', t: 1 }, 2: { v: 120, t: 2 } },
          2: { 0: { v: '华南', t: 1 }, 1: { v: '2026-04-10', t: 1 }, 2: { v: 260, t: 2 } },
          3: { 0: { v: '华东', t: 1 }, 1: { v: '2026-07-22', t: 1 }, 2: { v: 340, t: 2 } },
        };
        const sheetsContainer = document.getElementById('sheets-root')!;
        const sheetsHandle = await sheetsWbMod.mountWorkbench(sheetsContainer, {
          snapshot: wbSnap,
        });
        const fWb = sheetsHandle.univerAPI.getActiveEnterpriseWorkbook();
        const slicer = fWb
          .newSlicer()
          .setId('slicer-region')
          .setTitle('大区筛选')
          .setSourceRange('A1:C4')
          .setFieldColumn(0)
          .insert();
        const slicerItems = slicer.getItems();
        slicer.setSelection({ mode: 'include', values: ['华东'] });

        const timeline = fWb
          .newTimeline()
          .setId('tl-date')
          .setTitle('季度时间轴')
          .setSourceRange('A1:C4')
          .setDateFieldColumn(1)
          .setGranularity('QUARTER')
          .insert();
        const quarterBuckets = timeline.getBuckets();

        fWb.insertChartSheet(
          {
            id: 'cs-chart-1',
            chartType: 'column',
            title: '大区销售趋势',
            dataRange: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
            valueAxisScale: 'log',
            valueAxisLogBase: 10,
          },
          '图表页'
        );

        const savedWb = sheetsHandle.getSnapshot();
        const xlsxBytes = await sheetsWbMod.io.encodeXlsx(savedWb);
        const decodedXlsx = await sheetsWbMod.io.decodeXlsx(xlsxBytes);
        const restoredChartSheet = Object.values(decodedXlsx.snapshot.sheets).find(
          (s: any) => s?.name === '图表页' || s?.custom?.isChartSheet === true
        );
        const xlsbBytes = sheetsWbMod.io.encodeXlsb(wbSnap);
        const isXlsb = sheetsWbMod.io.isXlsbBytes(xlsbBytes);
        const decodedXlsb = sheetsWbMod.io.decodeXlsb(xlsbBytes);
        const decodedXlsbVal =
          decodedXlsb.sheets[decodedXlsb.sheetOrder[0]]?.cellData?.[2]?.[2]?.v;
        sheetsHandle.dispose();

        // 2. Docs: Live Cross-Unit Formula + MS-OFFCRYPTO Agile Encrypted .docx Round-Trip
        const docsMod = await loader.loadEntry('docs');
        const docSnap = docsMod.createEmptyDocument({
          id: 'doc-16220',
          body: {
            dataStream: '年度预算总额核定说明。\r\n',
            paragraphs: [{ startIndex: 11 }],
            sectionBreaks: [{ startIndex: 12 }],
            textRuns: [],
            customBlocks: [],
            tables: [],
            customRanges: [],
          },
        });
        const liveFormulaVal = docsMod.io.evaluateDocLiveFormula(
          docSnap,
          "=CNMONEY(SUM('[Budget]Q1'!B1:B2))",
          {
            externalUnits: {
              Budget: {
                Q1: { B1: 1200, B2: 800 },
              },
            },
          }
        );
        const plainDocx = await docsMod.io.encodeDocx(docSnap);
        const encDocx = docsMod.io.encryptDocxBytes(plainDocx, 'DocPass#2026');
        const isEncDocx = docsMod.io.isEncryptedDocxBytes(encDocx);
        const decDocxPlain = docsMod.io.decryptDocxBytes(encDocx, 'DocPass#2026');
        const restoredDoc = await docsMod.io.decodeDocx(decDocxPlain);
        const odtBytes = docsMod.io.encodeOdt(docSnap);
        const restoredFromOdt = docsMod.io.decodeOdt(odtBytes);

        // 3. PDFs: Pure-TS PDF -> Editable .xlsx & .docx + Binary Sanitize + PDF/UA Accessibility
        const pdfMod = await loader.loadEntry('pdf');
        const pdfSnap = pdfMod.createEmptySnapshot({ id: 'pdf-16220', name: '采购结算单' });
        const p1 = pdfSnap.document.pageOrder[0];
        pdfSnap.editState.elementsByPage[p1] = {
          'tbl-1': {
            id: 'tbl-1',
            type: 'table',
            name: '明细表',
            columns: [
              { key: 'item', header: '品名', widthRatio: 0.5 },
              { key: 'amt', header: '金额', widthRatio: 0.5 },
            ],
            rows: [
              { item: '云服务器', amt: '12800' },
              { item: '数据库实例', amt: '6400' },
            ],
            transform: { left: 36, top: 80, width: 480, height: 120, angle: 0 },
          } as any,
          'img-no-alt': {
            id: 'img-no-alt',
            type: 'svg',
            name: 'Logo',
            svgContent: '<svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="8" fill="#2563eb"/></svg>',
            transform: { left: 36, top: 24, width: 40, height: 40, angle: 0 },
          } as any,
        };
        pdfSnap.editState.elementOrderByPage[p1] = ['img-no-alt', 'tbl-1'];
        const pdfXlsxBytes = pdfMod.io.convertPdfUnitToXlsxBytes(pdfSnap);
        const pdfDocxBytes = pdfMod.io.convertPdfUnitToDocxBytes(pdfSnap);
        const decodedFromPdfXlsx = await sheetsWbMod.io.decodeXlsx(pdfXlsxBytes);
        const uaBefore = pdfMod.io.inspectPdfAccessibility(pdfSnap);
        const fixedPdfSnap = pdfMod.io.autoFixPdfAccessibilityUnit(pdfSnap, {
          defaultLang: 'zh-CN',
          generateFallbackAltText: true,
        });
        const uaAfter = pdfMod.io.inspectPdfAccessibility(fixedPdfSnap);
        const exportedPdfBytes = await pdfMod.io.encodePdf(fixedPdfSnap);
        const sanitizedPdf = await pdfMod.io.sanitizePdfBytes(exportedPdfBytes);
        const pdfXBytes = await pdfMod.io.applyPdfPrintBoxesAndPdfX(sanitizedPdf.bytes, {
          bleedMm: 3,
          drawTrimMarks: true,
        });
        const portfolioBytes = await pdfMod.io.createPdfPortfolioBytes([
          {
            name: 'statement.csv',
            mimeType: 'text/csv',
            description: '结算明细',
            data: new TextEncoder().encode('item,amount\ncloud,12800'),
          },
        ]);
        const portfolioExtracted = await pdfMod.io.extractPdfPortfolioEntries(portfolioBytes);

        // 4. Bases: 9th Pivot View + Multi-Page CJK Vector PDF & Print HTML Export
        const basesMod = await loader.loadEntry('bases');
        const baseSnap = basesMod.createEmptySnapshot({ id: 'base-16220', name: '项目经营库' });
        const baseTbl = baseSnap.tables[baseSnap.activeTableId];
        const pivotView = Object.values(baseTbl.views).find((v: any) => v.type === 'pivot') || {
          id: 'vw-pivot-e2e',
          name: '透视分析',
          type: 'pivot',
          pivotConfig: {
            rowFieldIds: [baseTbl.fieldOrder[0]],
            columnFieldIds: [],
            valueSpecs: [{ aggregation: 'count', showValuesAs: 'percentOfGrandTotal' }],
            displayMode: 'chart-and-table',
            chartType: 'column',
          },
        };
        const pivotRes = basesMod.io.computeBasePivotView(baseSnap, baseTbl, pivotView as any);
        const basePdfBytes = basesMod.io.exportBaseToPdfBytes(baseSnap);
        const basePrintHtml = basesMod.io.exportBasePrintHtml(baseSnap);

        // 5. Slides: Group/Ungroup + <p:grpSp> PPTX round-trip + Planar Shape Boolean Merge + Encrypted PPTX
        const slidesMod = await loader.loadEntry('slides');
        const slidesContainer = document.getElementById('slides-root')!;
        const slidesHandle = await slidesMod.mountSlides(slidesContainer, {
          mode: 'edit',
        });
        const fDeck = slidesHandle.univerAPI.getActivePresentation();
        const fSlide = fDeck.getSlides()[0];
        const sA = fSlide.addElement('shape', {
          shapeType: 'rect',
          x: 100,
          y: 100,
          width: 140,
          height: 100,
          fillColor: '#2563eb',
        } as any)!;
        const sB = fSlide.addElement('shape', {
          shapeType: 'ellipse',
          x: 170,
          y: 100,
          width: 140,
          height: 100,
          fillColor: '#0ea5e9',
        } as any)!;
        const booleanMerged = slidesMod.io.mergeSlideShapes([sA as any, sB as any], 'union');
        const grp = fSlide.groupElements([sA.id, sB.id]);
        const groupPptx = await slidesMod.io.encodePptx(slidesHandle.getSnapshot(), {
          password: 'SlideSecret!99',
        });
        const isEncPptx = slidesMod.io.isEncryptedPptxBytes(groupPptx);
        const restoredDeck = await slidesMod.io.decodePptx(groupPptx, {
          password: 'SlideSecret!99',
        });
        const restoredFirstSlide = restoredDeck.slides[restoredDeck.slideOrder[0]];
        const hasRestoredGroup = Object.values(restoredFirstSlide.elements).some(
          (el: any) => el.type === 'group'
        );
        slidesHandle.dispose();

        // 6. Boards: LaTeX Vector Math SVG + Static Resource Stencils + Scene Templates + Print HTML
        const boardsMod = await loader.loadEntry('boards');
        const latexSvg = boardsMod.io.renderBoardLatexSvg(
          '\\sum_{i=1}^{n} \\frac{\\alpha_i}{\\sqrt{x^2 + 1}}'
        );
        const archBoard = boardsMod.io.createBoardFromTemplate('system-architecture');
        const boardPrintHtml = boardsMod.io.exportBoardPrintHtml(archBoard, {
          scope: 'frames',
          dpiScale: 2,
        });

        return {
          slicerItemTotal: slicerItems.total,
          quarterBucketCount: quarterBuckets.length,
          hasRestoredChartSheet: Boolean(restoredChartSheet),
          isXlsb,
          decodedXlsbVal,
          liveFormulaDisplay: String(liveFormulaVal.evaluatedString ?? liveFormulaVal.rawValue ?? ''),
          isEncDocx,
          restoredDocStream: restoredDoc.snapshot.body?.dataStream ?? '',
          restoredOdtStream: restoredFromOdt.body?.dataStream ?? '',
          pdfXlsxHeader: [pdfXlsxBytes[0], pdfXlsxBytes[1]],
          pdfDocxHeader: [pdfDocxBytes[0], pdfDocxBytes[1]],
          pdfXlsxSheetCount: decodedFromPdfXlsx.snapshot.sheetOrder.length,
          uaIssuesBefore: uaBefore.issues.length,
          uaIssuesAfter: uaAfter.issues.length,
          sanitizedPdfMagic: new TextDecoder().decode(sanitizedPdf.bytes.slice(0, 5)),
          pdfXMagic: new TextDecoder().decode(pdfXBytes.slice(0, 5)),
          portfolioCount: portfolioExtracted.length,
          portfolioFirstName: portfolioExtracted[0]?.name ?? '',
          pivotGrandTotal: pivotRes.totalRecordCount,
          pivotHasChartSvg: pivotRes.chartSvg.includes('<svg'),
          basePdfMagic: new TextDecoder().decode(basePdfBytes.slice(0, 5)),
          basePrintHasTable: basePrintHtml.includes('<table'),
          booleanMergedCount: booleanMerged.length,
          groupCreated: Boolean(grp),
          isEncPptx,
          hasRestoredGroup,
          latexHasSvg: latexSvg.includes('<svg'),
          stencilPackCount: boardsMod.io.BOARD_RESOURCE_STENCIL_PACKS.length,
          archTemplateFrameCount: archBoard.frameOrder.length,
          boardPrintHasSvg: boardPrintHtml.includes('<svg'),
        };
      }, baseOrigin);

      expect(errors).toEqual([]);
      expect(report.slicerItemTotal).toBe(2);
      expect(report.quarterBucketCount).toBeGreaterThanOrEqual(3);
      expect(report.hasRestoredChartSheet).toBe(true);
      expect(report.isXlsb).toBe(true);
      expect(report.decodedXlsbVal).toBe(260);
      expect(report.liveFormulaDisplay).toContain('贰仟元整');
      expect(report.isEncDocx).toBe(true);
      expect(report.restoredDocStream).toContain('年度预算总额核定说明');
      expect(report.restoredOdtStream).toContain('年度预算总额核定说明');
      expect(report.pdfXlsxHeader).toEqual([0x50, 0x4b]);
      expect(report.pdfDocxHeader).toEqual([0x50, 0x4b]);
      expect(report.pdfXlsxSheetCount).toBeGreaterThanOrEqual(1);
      expect(report.uaIssuesBefore).toBeGreaterThan(report.uaIssuesAfter);
      expect(report.sanitizedPdfMagic).toBe('%PDF-');
      expect(report.pdfXMagic).toBe('%PDF-');
      expect(report.portfolioCount).toBe(1);
      expect(report.portfolioFirstName).toBe('statement.csv');
      expect(report.pivotGrandTotal).toBeGreaterThanOrEqual(1);
      expect(report.basePdfMagic).toBe('%PDF-');
      expect(report.basePrintHasTable).toBe(true);
      expect(report.booleanMergedCount).toBeGreaterThanOrEqual(1);
      expect(report.groupCreated).toBe(true);
      expect(report.isEncPptx).toBe(true);
      expect(report.hasRestoredGroup).toBe(true);
      expect(report.latexHasSvg).toBe(true);
      expect(report.stencilPackCount).toBe(4);
      expect(report.archTemplateFrameCount).toBeGreaterThanOrEqual(2);
      expect(report.boardPrintHasSvg).toBe(true);
    } finally {
      (server as any).closeAllConnections?.();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });
});
