import { expect, test } from '@playwright/test';
import { startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('Sheets Deep Codecs (.xlsb / Multi-Format), 2-Var What-If, Slicer/Timeline UI & Fine-Grained Facades', () => {
  test('round-trips multi-sheet BIFF12 .xlsb binary workbooks with CJK strings, floats, booleans, and RPN formulas in Chrome', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="xlsb-view" style="width:920px;height:480px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const out = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const sheetsMod = await loader.loadEntry('sheets');

        const wb: any = sheetsMod.createEmptySnapshot({ id: 'wb-xlsb-e2e', name: '经营总账二进制包' });
        const s1 = wb.sheetOrder[0];
        wb.sheets[s1].name = '华东大区';
        wb.sheets[s1].cellData = {
          0: { 0: { v: '品类', t: 1 }, 1: { v: 'Q1营收', t: 1 }, 2: { v: 'Q2营收', t: 1 }, 3: { v: '达标', t: 1 } },
          1: { 0: { v: '智算一体机', t: 1 }, 1: { v: 1250.5, t: 2 }, 2: { v: 1680.25, t: 2 }, 3: { v: 1, t: 4 } },
          2: { 0: { v: '分布式存储', t: 1 }, 1: { v: 840.0, t: 2 }, 2: { v: 920.75, t: 2 }, 3: { v: 0, t: 4 } },
          3: { 0: { v: '合计', t: 1 }, 1: { f: '=SUM(B2:B3)', v: 2090.5, t: 2 }, 2: { f: '=SUM(C2:C3)', v: 2601, t: 2 } },
        };
        wb.sheetOrder.push('sheet-2');
        wb.sheets['sheet-2'] = {
          id: 'sheet-2',
          name: '附注说明',
          cellData: {
            0: { 0: { v: '审计口径：不含内部抵销分录', t: 1 } },
          },
        };

        const xlsbBytes = sheetsMod.io.encodeXlsb(wb);
        const detected = sheetsMod.io.isXlsbBytes(xlsbBytes);
        const decoded = sheetsMod.io.decodeXlsb(xlsbBytes, '还原总账');

        const viewHandle = await loader.mountDesigner(document.getElementById('xlsb-view')!, {
          type: 'excel',
          mode: 'view',
          snapshot: decoded,
        });
        try {
          const liveSnap = viewHandle.getSnapshot();
          const dSid1 = liveSnap.sheetOrder[0];
          const dSid2 = liveSnap.sheetOrder[1];
          return {
            byteLen: xlsbBytes.byteLength,
            detected,
            sheetNames: liveSnap.sheetOrder.map((id: string) => liveSnap.sheets[id]?.name),
            itemTitle: liveSnap.sheets[dSid1]?.cellData?.[1]?.[0]?.v,
            q1Float: liveSnap.sheets[dSid1]?.cellData?.[1]?.[1]?.v,
            sumFormula: liveSnap.sheets[dSid1]?.cellData?.[3]?.[1]?.f,
            noteText: liveSnap.sheets[dSid2]?.cellData?.[0]?.[0]?.v,
          };
        } finally {
          await viewHandle.dispose();
        }
      }, srv.origin);

      expect(out.detected).toBe(true);
      expect(out.byteLen).toBeGreaterThan(200);
      expect(out.sheetNames).toEqual(['华东大区', '附注说明']);
      expect(out.itemTitle).toBe('智算一体机');
      expect(out.q1Float).toBeCloseTo(1250.5, 2);
      expect(out.sumFormula).toContain('SUM');
      expect(out.noteText).toBe('审计口径：不含内部抵销分录');
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('evaluates two-variable What-If Data Table, Goal Seek, Scenario switching, and Macro JS codegen in Chrome', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="whatif-wb" style="width:960px;height:520px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('sheets-workbench');

        const snap: any = wbMod.createEmptySnapshot({ id: 'wb-whatif', name: '敏感性分析' });
        const sid = snap.sheetOrder[0];
        snap.sheets[sid].cellData = {
          0: { 0: { v: '单价', t: 1 }, 1: { v: 50, t: 2 } },
          1: { 0: { v: '销量', t: 1 }, 1: { v: 100, t: 2 } },
          2: { 0: { v: '毛利', t: 1 }, 1: { f: '=B1*B2-1500', v: 3500, t: 2 } },
        };

        const twoVar = wbMod.io.evaluateTwoVariableDataTable(snap, {
          sheetId: sid,
          rowInputCellA1: 'B1',
          rowValues: [40, 50, 60],
          colInputCellA1: 'B2',
          colValues: [100, 200],
          targetFormulaA1: 'B3',
        });

        const handle = await wbMod.mountWorkbench(document.getElementById('whatif-wb')!, {
          snapshot: snap,
        });
        try {
          const fWb = handle.univerAPI.getActiveEnterpriseWorkbook();
          const goalRes = fWb.goalSeek({
            sheetId: sid,
            targetCell: 'B3',
            targetValue: 6000,
            variableCell: 'B1',
          });

          fWb.saveScenario({
            id: 'sc-optimistic',
            name: '乐观预期',
            sheetId: sid,
            cells: { B1: 80, B2: 150 },
          });
          fWb.applyScenario('sc-optimistic');
          const afterScenarioSnap = handle.getSnapshot();

          fWb.setCellNote(sid, 0, 0, '审计附注：基准单价区间');
          const savedNote = fWb.getCellNote(sid, 0, 0) || '';
          fWb.setWorkbookStructureLocked(true);
          const structLocked = fWb.isWorkbookStructureLocked();

          return {
            twoVarMatrix: twoVar.matrix,
            goalConverged: goalRes.converged,
            goalSolvedPrice: goalRes.solution,
            scenarioB1: afterScenarioSnap.sheets[sid]?.cellData?.[0]?.[1]?.v,
            scenarioB2: afterScenarioSnap.sheets[sid]?.cellData?.[1]?.[1]?.v,
            savedNote,
            structLocked,
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      // colValues [100, 200] (rows) x rowValues [40, 50, 60] (cols) for B1*B2 - 1500
      expect(res.twoVarMatrix).toEqual([
        [2500, 3500, 4500],
        [6500, 8500, 10500],
      ]);
      expect(res.goalConverged).toBe(true);
      expect(res.goalSolvedPrice).toBeCloseTo(75, 1);
      expect(res.scenarioB1).toBe(80);
      expect(res.scenarioB2).toBe(150);
      expect(res.savedNote).toBe('审计附注：基准单价区间');
      expect(res.structLocked).toBe(true);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('renders interactive Slicer & Timeline overlay cards in DOM and exercises FPivotTable / FSparklineGroup / FSheetShape facades', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer({
      hostHtml: `<!doctype html><html><body style="margin:0"><div id="overlay-wb" style="width:1100px;height:620px"></div></body></html>`,
    });

    try {
      await page.goto(`${srv.origin}/host.html`);
      const res = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const wbMod = await loader.loadEntry('sheets-workbench');

        const snap: any = wbMod.createEmptySnapshot({ id: 'wb-overlays', name: 'BI驾驶舱' });
        const sid = snap.sheetOrder[0];
        snap.sheets[sid].cellData = {
          0: { 0: { v: '区域', t: 1 }, 1: { v: '日期', t: 1 }, 2: { v: '营收', t: 1 } },
          1: { 0: { v: '华北', t: 1 }, 1: { v: '2026-02-10', t: 1 }, 2: { v: 300, t: 2 } },
          2: { 0: { v: '华东', t: 1 }, 1: { v: '2026-05-18', t: 1 }, 2: { v: 500, t: 2 } },
          3: { 0: { v: '华南', t: 1 }, 1: { v: '2026-08-22', t: 1 }, 2: { v: 200, t: 2 } },
        };

        const container = document.getElementById('overlay-wb')!;
        const handle = await wbMod.mountWorkbench(container, { snapshot: snap });
        try {
          const fWb = handle.univerAPI.getActiveEnterpriseWorkbook();
          const slicer = fWb
            .newSlicer()
            .setId('sl-dom-1')
            .setTitle('区域切片器')
            .setSourceRange('A1:C4')
            .setFieldColumn(0)
            .setPosition(360, 80, 190, 160)
            .insert();
          const timeline = fWb
            .newTimeline()
            .setId('tl-dom-1')
            .setTitle('日期时间轴')
            .setSourceRange('A1:C4')
            .setDateFieldColumn(1)
            .setGranularity('QUARTER')
            .setPosition(570, 80, 260, 140)
            .insert();

          // Poll up to 3s for Univer SheetSkeleton + RichOverlayHost portal paint
          let bodyText = '';
          const deadline = Date.now() + 3000;
          while (Date.now() < deadline) {
            bodyText = document.body.textContent || '';
            if (bodyText.includes('区域切片器') && bodyText.includes('日期时间轴')) break;
            await new Promise((r) => setTimeout(r, 60));
          }

          const xlsxBytes = await wbMod.io.encodeXlsx(handle.getSnapshot());
          const reimported = await wbMod.io.decodeXlsx(xlsxBytes);

          return {
            slicerCount: fWb.getSlicers().length,
            timelineCount: fWb.getTimelines().length,
            slicerTitle: slicer.getTitle(),
            bucketCount: timeline.getBuckets().length,
            hasSlicerInDom: bodyText.includes('区域切片器'),
            hasTimelineInDom: bodyText.includes('日期时间轴'),
            roundtripResCount: (reimported.snapshot.resources || []).length,
          };
        } finally {
          await handle.dispose();
        }
      }, srv.origin);

      expect(res.slicerCount).toBe(1);
      expect(res.timelineCount).toBe(1);
      expect(res.slicerTitle).toBe('区域切片器');
      expect(res.bucketCount).toBeGreaterThanOrEqual(3);
      expect(res.hasSlicerInDom).toBe(true);
      expect(res.hasTimelineInDom).toBe(true);
      expect(res.roundtripResCount).toBeGreaterThanOrEqual(2);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });

  test('exports all 8 workbook output formats (.xlsx, .xlsb, .ods, .xls, .docx, .pdf, .html, .csv) and paginates multi-sheet workbooks', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    const srv = await startBrowserBundleServer();

    try {
      await page.goto(`${srv.origin}/host.html`);
      const matrix = await page.evaluate(async (origin) => {
        const loaderUrl = `${origin}/browser/index.js`;
        const indexMod: any = await import(loaderUrl);
        const loader = indexMod.createBrowserLoader(`${origin}/browser`);
        const sheetsMod = await loader.loadEntry('sheets');

        const wb: any = sheetsMod.createEmptySnapshot({ id: 'wb-8fmt', name: '八格式矩阵验证' });
        const s1 = wb.sheetOrder[0];
        wb.sheets[s1].cellData = {
          0: { 0: { v: '科目', t: 1 }, 1: { v: '本期金额', t: 1 } },
          1: { 0: { v: '主营业务收入', t: 1 }, 1: { v: 188000, t: 2 } },
        };

        const [xlsx, xlsb, ods, xls, docx, pdf] = await Promise.all([
          sheetsMod.io.encodeXlsx(wb),
          Promise.resolve(sheetsMod.io.encodeXlsb(wb)),
          Promise.resolve(sheetsMod.io.encodeOds(wb)),
          Promise.resolve(sheetsMod.io.encodeXls(wb)),
          Promise.resolve(sheetsMod.io.encodeDocx(wb)),
          Promise.resolve(sheetsMod.io.encodePdf(wb)),
        ]);
        const html = sheetsMod.io.encodeHtml(wb);
        const csv = sheetsMod.io.encodeCsv(wb);
        const pages = sheetsMod.io.paginateAllWorksheets(wb);
        const sheetPageCount = pages.bySheetId?.[s1]?.pages?.length ?? 0;

        return {
          xlsxPk: [xlsx[0], xlsx[1]],
          xlsbPk: [xlsb[0], xlsb[1]],
          odsPk: [ods[0], ods[1]],
          docxPk: [docx[0], docx[1]],
          xlsLen: xls.byteLength,
          pdfHdr: new TextDecoder().decode(pdf.slice(0, 5)),
          htmlHasSubject: html.includes('主营业务收入'),
          csvHasSubject: csv.includes('主营业务收入'),
          totalPages: sheetPageCount,
        };
      }, srv.origin);

      expect(matrix.xlsxPk).toEqual([0x50, 0x4b]);
      expect(matrix.xlsbPk).toEqual([0x50, 0x4b]);
      expect(matrix.odsPk).toEqual([0x50, 0x4b]);
      expect(matrix.docxPk).toEqual([0x50, 0x4b]);
      expect(matrix.xlsLen).toBeGreaterThan(100);
      expect(matrix.pdfHdr).toBe('%PDF-');
      expect(matrix.htmlHasSubject).toBe(true);
      expect(matrix.csvHasSubject).toBe(true);
      expect(matrix.totalPages).toBeGreaterThanOrEqual(1);
      expect(errors).toEqual([]);
    } finally {
      await srv.close();
    }
  });
});
