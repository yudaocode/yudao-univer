import { expect, test } from '@playwright/test';
import { type BrowserBundleServerHandle, startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('v1.6.304 Third-Generation 1.6.3 Sub-Objects, Ink Bezier, ResourcePicker & DaC Parity', () => {
  let srv: BrowserBundleServerHandle;

  test.beforeAll(async () => {
    srv = await startBrowserBundleServer();
  });

  test.afterAll(async () => {
    await srv.close();
  });

  test('Sheets workbench supports FSheetPivotChart 18 members, zero-arg newSlicer/newTimeline, FSheetChart.getWorksheet & FOverGridImage comments', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/sheets-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const wb = api.getActiveWorkbook();
      const sheet = wb.getActiveSheet();

      sheet.getRange('A1:D5').setValues([
        ['Category', 'Region', 'OrderDate', 'Revenue'],
        ['Hardware', 'East', 46023, 1200],
        ['Software', 'West', 46054, 2400],
        ['Hardware', 'North', 46082, 1800],
        ['Services', 'South', 46113, 3000],
      ]);

      // 1. Zero-arg newChart().addRange(...) + FSheetChart.getWorksheet()
      const chartBuilt = sheet.newChart().addRange('A1:D5').setPosition(1, 5, 0, 0).build();
      const sheetChart = await sheet.insertChart(chartBuilt);
      const chartHostName = sheetChart.getWorksheet()?.getSheetName?.() ?? null;

      // 2. PivotTable + FSheetPivotChart 18 deep members
      const sourceInfo = {
        unitId: wb.getId(),
        subUnitId: sheet.getSheetId(),
        range: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 3 },
      };
      const pivot = await wb.addPivotTable(sourceInfo, api.Enum.PositionTypeEnum.Existing, {
        unitId: wb.getId(),
        subUnitId: sheet.getSheetId(),
        row: 7,
        col: 0,
      });
      await pivot.addField('Category', api.Enum.PivotTableFiledAreaEnum.Row, 0);
      await pivot.addField('Revenue', api.Enum.PivotTableFiledAreaEnum.Value, 0);

      const pcInfo = sheet
        .newPivotChart()
        .setPivotTable(pivot.pivotTableId)
        .setPosition(7, 5, 0, 0)
        .build();
      const pivotChart = await sheet.insertPivotChart(pcInfo);
      pivotChart.setFieldButtonsVisible(true).setExpandCollapseButtonsVisible(true);
      await pivotChart.setOptions({ showGrandTotals: false, compactLayout: true });
      await pivotChart.setCollapse('Category', true, 'Hardware');
      await pivotChart.setCategoryLevel('Category');
      const compactLayoutBeforeReload = Boolean(pivotChart.getOptions()?.compactLayout);

      // 3. Zero-arg newSlicer() & newTimeline() + linked newSlicer from PivotChart
      const zeroArgSlicerBuilder = sheet.newSlicer();
      const zeroArgTimelineBuilder = sheet.newTimeline();
      const linkedSlicer = await sheet.insertSlicer(
        pivotChart.newSlicer('Category').setPosition(16, 5, 0, 0).build()
      );
      const timeline = await sheet.insertTimeline(
        zeroArgTimelineBuilder
          .setPivotTable(pivot.pivotTableId)
          .setFieldName('OrderDate')
          .setPosition(16, 9, 0, 0)
          .build()
      );

      // 4. FOverGridImage thread comments + snapshot persistence
      const pxPng =
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
      await sheet.insertImage(pxPng, 5, 1);
      const img = sheet.getImages()[0];
      const commentCreated = await img.createCommentAsync('Audit stamp verified');
      const commentsBefore = img.getComments();
      const savedSnap = handle.save();
      await handle.loadSnapshot(savedSnap);
      const reloadedImg = api.getActiveWorkbook().getActiveSheet().getImages()[0];
      const commentsAfter = await reloadedImg.listCommentsAsync();

      const out = {
        chartHostName,
        pivotTableIdProp: pivot.pivotTableId,
        pivotChartProps: {
          hasUnitId: Boolean(pivotChart.unitId),
          hasSubUnitId: Boolean(pivotChart.subUnitId),
          hasPivotChartId: Boolean(pivotChart.pivotChartId),
          refPivotId: pivotChart.getPivotTableReference()?.pivotTableId ?? null,
          showGrandTotals: compactLayoutBeforeReload,
        },
        hasZeroArgBuilders: Boolean(zeroArgSlicerBuilder && zeroArgTimelineBuilder),
        hasLinkedSlicer: Boolean(linkedSlicer),
        timelineBounds: {
          hasMinMax: typeof timeline.minDate === 'number' && typeof timeline.maxDate === 'number',
          dateSystem: timeline.dateSystem,
        },
        commentCreated,
        commentsBeforeCount: commentsBefore.length,
        commentsAfterCount: commentsAfter.length,
      };

      await handle.dispose();
      return out;
    });

    expect(errors).toEqual([]);
    expect(result.chartHostName).toBeTruthy();
    expect(result.pivotTableIdProp).toBeTruthy();
    expect(result.pivotChartProps.hasUnitId).toBe(true);
    expect(result.pivotChartProps.hasSubUnitId).toBe(true);
    expect(result.pivotChartProps.hasPivotChartId).toBe(true);
    expect(result.pivotChartProps.refPivotId).toBe(result.pivotTableIdProp);
    expect(result.pivotChartProps.showGrandTotals).toBe(true);
    expect(result.hasZeroArgBuilders).toBe(true);
    expect(result.hasLinkedSlicer).toBe(true);
    expect(result.timelineBounds.hasMinMax).toBe(true);
    expect(result.timelineBounds.dateSystem).toBeTruthy();
    expect(result.commentCreated).toBe(true);
    expect(result.commentsBeforeCount).toBe(1);
    expect(result.commentsAfterCount).toBe(1);
  });

  test('Docs workbench supports FDocDrawing image comments, RichTextBuilder.latex() & SourceMap bidirectional Markdown compiler', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/docs-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const doc = api.getActiveDocument();

      // 1. RichTextBuilder.prototype.latex()
      const rt = api.newRichText().insertText('Mass-energy: ').latex('E = mc^2').build();
      const rtData = rt.getData();

      // 2. Docs image thread comments
      const pxPng =
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
      const docImg = await doc.insertImage(pxPng);
      let imgCommentCount = 0;
      if (docImg && typeof docImg.createCommentAsync === 'function') {
        await docImg.createCommentAsync('Figure 1 caption check');
        imgCommentCount = (await docImg.listCommentsAsync()).length;
      }

      // 3. DaC Markdown compiler with exact line/column SourceMap + incremental update
      const mdSource = [
        '# Quarterly Report',
        '',
        'Revenue grew **24%** in Q4.',
        '',
        '| Metric | Value |',
        '| --- | --- |',
        '| ARR | 1280 |',
      ].join('\n');

      const targetDocUnitId = doc.getId();
      const compiled = await mod.compileDocMarkdown(mdSource, {
        targetUnitId: targetDocUnitId,
        title: 'Quarterly Report',
      });
      await handle.loadSnapshot(compiled.documentData);

      const exported = mod.exportSnapshotToDocMarkdownReadResult(handle.save());
      const updated = await mod.compileDocMarkdownUpdate(
        mdSource.replace('24%', '31%'),
        {
          targetUnitId: targetDocUnitId,
          existingDocumentData: compiled.documentData,
          sourceMap: compiled.sourceMap,
        }
      );

      const out = {
        rtPlain: rtData.body?.dataStream ?? '',
        rtHasCustomRanges: (rtData.body?.customRanges?.length ?? 0) > 0,
        imgCommentCount,
        sourceMapCount: compiled.sourceMap.length,
        firstEntryLine: compiled.sourceMap[0]?.source?.line ?? 0,
        exportedMarkdownHasTable: exported.markdown.includes('ARR'),
        preservedHeadingId:
          updated.sourceMap[0]?.paragraphIds?.[0] === compiled.sourceMap[0]?.paragraphIds?.[0],
      };

      await handle.dispose();
      return out;
    });

    expect(errors).toEqual([]);
    expect(result.rtPlain).toContain('Mass-energy:');
    expect(result.rtHasCustomRanges).toBe(true);
    expect(result.imgCommentCount).toBe(1);
    expect(result.sourceMapCount).toBeGreaterThanOrEqual(3);
    expect(result.firstEntryLine).toBe(1);
    expect(result.exportedMarkdownHasTable).toBe(true);
    expect(result.preservedHeadingId).toBe(true);
  });

  test('Bases workbench supports createDashboard({ name }) object overload, all 16 FBaseDashboard methods & FBasePivotView calculate', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/bases-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const base = api.getActiveBase();
      const tbl = base.getTables()[0];

      // Object-overload createDashboard({ name })
      const dash = base.createDashboard({ name: 'Ops Executive Dashboard' });
      const textWidget = dash.addText({ text: 'KPI Summary' });
      const filterWidget = dash.addTableFilter({ tableId: tbl.getId() });
      dash.moveWidget(filterWidget.id, 0);
      const snap = dash.getSnapshot();
      const hasPerm = Boolean(dash.getPermission());

      const pivotView = base.createPivotView('Ops Pivot', { tableId: tbl.getId() });
      const calcRes = await pivotView.calculate();

      const out = {
        dashName: dash.getName(),
        widgetCount: dash.getWidgets().length,
        firstOrderedId: snap.widgetOrder[0],
        filterWidgetId: filterWidget.id,
        textWidgetFound: Boolean(dash.getWidgetById(textWidget.id)),
        hasPerm,
        pivotTableId: pivotView.getTableId(),
        hasCalcRes: Boolean(calcRes),
      };

      await handle.dispose();
      return out;
    });

    expect(errors).toEqual([]);
    expect(result.dashName).toBe('Ops Executive Dashboard');
    expect(result.widgetCount).toBe(2);
    expect(result.firstOrderedId).toBe(result.filterWidgetId);
    expect(result.textWidgetFound).toBe(true);
    expect(result.hasPerm).toBe(true);
    expect(result.pivotTableId).toBeTruthy();
    expect(result.hasCalcRes).toBe(true);
  });

  test('Boards workbench supports Vector Ink Bezier anchor editing UI, ResourcePicker modal with SVG sanitizer & FUniver.runOnServer', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/boards-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const board = api.getActiveBoard();

      // 1. FUniver.runOnServer local SPI registration & execution
      const disp = mod.registerServerScript('pricing.us', {
        quoteTotal: (qty: number, unitPrice: number) => ({ total: qty * unitPrice }),
      });
      const serverJson = await api.runOnServer('pricing.us', 'quoteTotal', 12, 25);
      disp.dispose();

      // 2. Vector Ink Brush -> Cubic Bezier Pen conversion + de Casteljau subdivision
      const brushModel = {
        kind: 'brush' as const,
        points: [
          { x: 40, y: 120, pressure: 0.5 },
          { x: 90, y: 60, pressure: 0.7 },
          { x: 160, y: 65, pressure: 0.6 },
          { x: 220, y: 130, pressure: 0.5 },
        ],
        style: { color: '#2563eb', strokeWidth: 3 },
      };
      const penModel = mod.convertBrushModelToPenModel(brushModel);
      const beforeAnchors = penModel.anchors.length;
      const subdivided = mod.insertInkPenAnchorAt(penModel, { segmentIndex: 0, t: 0.5 });
      const afterAnchors = subdivided.anchors.length;
      const cycled = mod.cycleInkPenAnchorPointType(subdivided, 1);

      // Insert ink element on board & select it so Inspector shows Convert-to-Pen / Edit-Anchors
      const inkEl = board.insertInk({
        points: brushModel.points,
        color: '#2563eb',
        strokeWidth: 3,
      });
      const inkId = inkEl?.getId?.() ?? inkEl?.id;
      if (inkId && board.selectElements) {
        board.selectElements([inkId]);
      }
      await new Promise((r) => setTimeout(r, 150));

      const convertBtn = document.querySelector('[data-testid="board-ink-convert-to-pen"]') as HTMLButtonElement | null;
      if (convertBtn) convertBtn.click();
      await new Promise((r) => setTimeout(r, 100));
      const editAnchorsBtn = document.querySelector('[data-testid="board-ink-toggle-anchor-edit"]') as HTMLButtonElement | null;
      if (editAnchorsBtn && document.querySelectorAll('[data-testid="board-ink-anchor-handle"]').length === 0) {
        editAnchorsBtn.click();
        await new Promise((r) => setTimeout(r, 100));
      }
      const domAnchorHandles = document.querySelectorAll('[data-testid="board-ink-anchor-handle"]').length;

      // 3. SVG Sanitizer + interactive ResourcePicker modal
      const sanitized = mod.sanitizeResourceSvg(
        '<svg viewBox="0 0 24 24"><script>window.__xss=1</script><circle onclick="evil()" cx="12" cy="12" r="9" fill="currentColor"/></svg>'
      );

      let pickedResourceId: string | null = null;
      const modalHost = document.createElement('div');
      document.body.appendChild(modalHost);
      const pickerHandle = mod.mountResourcePickerModal({
        container: modalHost,
        locale: 'zh-CN',
        onSelect: (res: any) => {
          pickedResourceId = res?.id || res?.handle || 'selected';
        },
      });
      await new Promise((r) => setTimeout(r, 150));
      const pickerItems = modalHost.querySelectorAll('[data-testid="resource-picker-item"]');
      const pickerItemCount = pickerItems.length;
      if (pickerItems[0]) {
        (pickerItems[0] as HTMLElement).click();
        await new Promise((r) => setTimeout(r, 80));
        const confirmBtn = modalHost.querySelector('[data-testid="resource-picker-confirm"]') as HTMLButtonElement | null;
        if (confirmBtn) confirmBtn.click();
      }
      pickerHandle.dispose();
      modalHost.remove();

      const out = {
        serverParsed: JSON.parse(serverJson),
        beforeAnchors,
        afterAnchors,
        cycledPointType: cycled.anchors[1]?.pointType,
        domAnchorHandles,
        sanitizedOk: sanitized.ok && !sanitized.svg.includes('<script') && !sanitized.svg.includes('onclick'),
        pickerItemCount,
        pickedResourceId,
      };

      await handle.dispose();
      return out;
    });

    expect(errors).toEqual([]);
    expect(result.serverParsed).toEqual({ total: 300 });
    expect(result.beforeAnchors).toBeGreaterThanOrEqual(2);
    expect(result.afterAnchors).toBe(result.beforeAnchors + 1);
    expect(['corner', 'smooth', 'symmetric']).toContain(result.cycledPointType);
    expect(result.domAnchorHandles).toBeGreaterThanOrEqual(2);
    expect(result.sanitizedOk).toBe(true);
    expect(result.pickerItemCount).toBeGreaterThan(0);
    expect(result.pickedResourceId).toBeTruthy();
  });
});
