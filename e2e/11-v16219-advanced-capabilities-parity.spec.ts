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

test.describe('v1.6.219 Seven Advanced Capability Pillars in Real Chrome', () => {
  test('verifies Sheets ODS/Encrypted XLSX/What-If, Docs Multi-Reviewer Combine, PDFs Split & PDF-to-PPTX, Bases Automations & Cross-Base Sync, Slides Morph & PNG Export, and Boards PPTX/PDF Auto-Tiler via browser/ CDN entries', async ({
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
  <div id="root" style="width:960px;height:540px;"></div>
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

        // 1. Sheets: OpenDocument .ods round-trip + Password-encrypted .xlsx + 1-var What-If Data Table
        const sheetsMod = await loader.loadEntry('sheets');
        const wb: any = sheetsMod.createEmptySnapshot({ id: 'wb-16219', name: 'FinancialModel' });
        const sid = wb.sheetOrder[0];
        wb.sheets[sid].cellData = {
          0: { 0: { v: '单价', t: 1 }, 1: { v: 100, t: 2 } },
          1: { 0: { v: '销量', t: 1 }, 1: { v: 50, t: 2 } },
          2: { 0: { v: '总收入', t: 1 }, 1: { f: '=B1*B2', v: 5000, t: 2 } },
        };
        const odsBytes = sheetsMod.io.encodeOds(wb);
        const odsRestored = sheetsMod.io.decodeOds(odsBytes);
        const odsRestoredSid = odsRestored.sheetOrder[0];
        const odsFormula = odsRestored.sheets[odsRestoredSid]?.cellData?.[2]?.[1]?.f ?? '';

        const encryptedXlsx = await sheetsMod.io.encodeXlsx(wb, { password: 'Secret-2026!' });
        let wrongPasswordCode = '';
        try {
          await sheetsMod.io.decodeXlsx(encryptedXlsx, { password: 'wrong' });
        } catch (err: any) {
          wrongPasswordCode = err?.code || err?.message || 'ERROR';
        }
        const decryptedXlsx = await sheetsMod.io.decodeXlsx(encryptedXlsx, {
          password: 'Secret-2026!',
        });
        const decSid = decryptedXlsx.snapshot.sheetOrder[0];
        const decryptedPrice = decryptedXlsx.snapshot.sheets[decSid]?.cellData?.[0]?.[1]?.v;

        const dataTableRes = sheetsMod.io.evaluateOneVariableDataTable(wb, {
          sheetId: sid,
          inputCellA1: 'B1',
          inputValues: [80, 100, 120],
          formulaCellsA1: ['B3'],
        });

        // 2. Docs: Multi-reviewer document combine preserving multi-author revisions
        const docsMod = await loader.loadEntry('docs');
        const makeDoc = (id: string, bodyText: string) =>
          docsMod.createEmptyDocument({
            id,
            body: {
              dataStream: `${bodyText}\r\n`,
              paragraphs: [{ startIndex: bodyText.length }],
              sectionBreaks: [{ startIndex: bodyText.length + 1 }],
              textRuns: [],
              customBlocks: [],
              tables: [],
              customRanges: [],
            },
          });
        const origDoc = makeDoc('orig', '甲方应在合同签订后十个工作日内支付首付款。');
        const legalDoc = makeDoc('legal', '甲方应在合同生效后七个工作日内支付首付款。');
        const financeDoc = makeDoc('fin', '甲方应在合同签订后十个工作日内以银行转账支付首付款。');
        const combinedDoc = docsMod.io.combineReviewedDocuments(origDoc, [
          { author: '法务审阅', doc: legalDoc },
          { author: '财务审阅', doc: financeDoc },
        ]);
        const combinedRevisions = docsMod.io.readTemplateMetadata(combinedDoc).revisions ?? [];

        // 3. PDFs: Multi-page split by ranges + Pure-TS PDF -> Editable .pptx conversion
        const pdfMod = await loader.loadEntry('pdf');
        const pdfSnap = pdfMod.createEmptySnapshot({ id: 'pdf-3p', name: '三页交付单' });
        pdfSnap.document.pages['page-2'] = { id: 'page-2', title: 'Page 2' };
        pdfSnap.document.pages['page-3'] = { id: 'page-3', title: 'Page 3' };
        pdfSnap.document.pageOrder = ['page-1', 'page-2', 'page-3'];
        pdfSnap.editState.elementsByPage['page-1'] = {
          't-1': {
            id: 't-1',
            type: 'text',
            name: 'Header',
            content: 'Page One Summary',
            transform: { left: 40, top: 40, width: 260, height: 32, angle: 0 },
          } as any,
        };
        pdfSnap.editState.elementOrderByPage['page-1'] = ['t-1'];
        const splitParts = pdfMod.io.splitPdfUnit(pdfSnap, ['1', '2-3']);
        const convertedPptx = pdfMod.io.encodePptxFromUnit(pdfSnap);

        // 4. Bases: Multi-step automation execution + Cross-Base 1-way table sync
        const basesMod = await loader.loadEntry('bases');
        const baseA = basesMod.createEmptySnapshot({ id: 'base-src', name: '源业务库' });
        const tblAId = baseA.activeTableId;
        const primaryFid = baseA.tables[tblAId].primaryFieldId;
        const firstRecId = baseA.tables[tblAId].recordOrder[0];
        baseA.automations = [
          {
            id: 'rule-tag',
            name: '手动归档标记',
            tableId: tblAId,
            enabled: true,
            trigger: 'recordUpdated',
            steps: [
              {
                id: 'st-1',
                type: 'updateRecord',
                fieldUpdates: { [primaryFid]: '自动化已更新标题' },
              },
            ],
          },
        ];
        const autoExec = await basesMod.io.executeAutomations(baseA, {
          trigger: 'manual',
          ruleId: 'rule-tag',
          tableId: tblAId,
          recordId: firstRecId,
        });
        const baseB = basesMod.createEmptySnapshot({ id: 'base-dst', name: '汇总目标库' });
        const tblBId = baseB.activeTableId;
        baseB.tables[tblBId].records = {};
        baseB.tables[tblBId].recordOrder = [];
        const syncRes = basesMod.io.syncTables.oneWay(autoExec.unitData, tblAId, baseB, tblBId);

        // 5. Slides: Cross-slide Morph keyframe interpolation + High-DPI PNG canvas rasterization
        const slidesMod = await loader.loadEntry('slides');
        const deck = slidesMod.createEmptySnapshot({ name: 'Morph E2E Deck' });
        const s1Id = deck.slideOrder[0];
        deck.slides[s1Id].elements['hero-box'] = {
          id: 'hero-box',
          type: 'shape',
          morphName: '!!hero-card',
          shapeType: 'roundRect',
          x: 60,
          y: 120,
          width: 200,
          height: 100,
          fillColor: '#2563eb',
          strokeColor: '#1d4ed8',
          strokeWidth: 2,
          text: '阶段一',
        };
        deck.slides[s1Id].elementOrder.push('hero-box');
        const s2 = structuredClone(deck.slides[s1Id]);
        s2.id = 'slide-morph-2';
        s2.transition = { type: 'morph', durationMs: 800 };
        (s2.elements['hero-box'] as any).x = 460;
        (s2.elements['hero-box'] as any).width = 360;
        deck.slides['slide-morph-2'] = s2;
        deck.slideOrder.push('slide-morph-2');

        const midSlide = slidesMod.io.computeMorphSlide(deck.slides[s1Id], s2, 0.5);
        const midHeroX = (midSlide.elements['hero-box'] as any)?.x;
        const slidePngUrl = await slidesMod.io.encodeSlideImage(deck, s1Id, {
          format: 'png',
          scale: 2,
        });

        // 6. Boards: Tile exported PPTX slides directly onto infinite whiteboard frames
        const boardsMod = await loader.loadEntry('boards');
        const deckPptxBytes = await slidesMod.io.encodePptx(deck);
        const tiledElements = await boardsMod.io.importPptxPages(deckPptxBytes, {
          columns: 2,
        });
        const tiledFrames = tiledElements.filter((el: any) => el.type === 'frame');

        return {
          odsHeader: [odsBytes[0], odsBytes[1]],
          odsFormula,
          wrongPasswordCode,
          decryptedPrice,
          dataTableValues: dataTableRes.matrix.map((r: any) => r[0]),
          combinedRevisionCount: combinedRevisions.length,
          combinedAuthors: Array.from(new Set(combinedRevisions.map((r: any) => r.author))).sort(),
          splitPageCounts: splitParts.map((p: any) => p.unit.document.pageOrder.length),
          convertedPptxHeader: [convertedPptx[0], convertedPptx[1]],
          autoUpdatedTitle:
            autoExec.unitData.tables[tblAId].records[firstRecId].cells[primaryFid],
          syncedInsertedCount: syncRes.insertedCount,
          midHeroX,
          slidePngPrefix: slidePngUrl.slice(0, 22),
          tiledFrameCount: tiledFrames.length,
        };
      }, baseOrigin);

      expect(errors).toEqual([]);
      expect(report.odsHeader).toEqual([0x50, 0x4b]);
      expect(report.odsFormula).toBe('=B1*B2');
      expect(report.wrongPasswordCode).toContain('XLSX_INVALID_PASSWORD');
      expect(report.decryptedPrice).toBe(100);
      expect(report.dataTableValues).toEqual([4000, 5000, 6000]);
      expect(report.combinedRevisionCount).toBeGreaterThanOrEqual(2);
      expect(report.combinedAuthors).toEqual(['法务审阅', '财务审阅']);
      expect(report.splitPageCounts).toEqual([1, 2]);
      expect(report.convertedPptxHeader).toEqual([0x50, 0x4b]);
      expect(report.autoUpdatedTitle).toBe('自动化已更新标题');
      expect(report.syncedInsertedCount).toBeGreaterThanOrEqual(1);
      expect(report.midHeroX).toBe(260);
      expect(report.slidePngPrefix).toContain('data:image/png;base64,');
      expect(report.tiledFrameCount).toBe(2);
    } finally {
      (server as any).closeAllConnections?.();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });
});
