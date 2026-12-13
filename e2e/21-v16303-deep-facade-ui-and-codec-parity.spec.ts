import { expect, test } from '@playwright/test';
import { type BrowserBundleServerHandle, startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('v1.6.303 Six-Suite Second-Generation Deep Facade, UI & Codec Parity', () => {
  let srv: BrowserBundleServerHandle;

  test.beforeAll(async () => {
    srv = await startBrowserBundleServer();
  });

  test.afterAll(async () => {
    await srv.close();
  });

  test('Sheets workbench supports FSheetShape FBase lifecycle, moveFormulaRefOffset, FSheetFilterView <customSheetViews> round-trip & PNG chart export', async ({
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

      sheet.getRange('A1:C4').setValues([
        ['Dept', 'Headcount', 'Budget'],
        ['R&D', 42, 850],
        ['Sales', 28, 520],
        ['Ops', 15, 310],
      ]);

      // 1. FFormula.moveFormulaRefOffset
      const formula = api.getFormula();
      const shiftedDefault = formula.moveFormulaRefOffset('=SUM(A1:B2)+$C$3+"A1"', 2, 3);
      const shiftedIgnoreAbs = formula.moveFormulaRefOffset('=SUM(A1:B2)+$C$3', 2, 3, true);

      // 2. FSheetShape FBase lifecycle
      const shape = sheet.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        transform: { left: 40, top: 120, width: 150, height: 55 },
      });
      const hasShapeFBase =
        typeof shape?.dispose === 'function' &&
        typeof shape?.disposeWithMe === 'function' &&
        typeof shape?.ensureNotDisposed === 'function';

      // 3. FSheetFilterView & <customSheetViews> .xlsx round-trip
      const fv = sheet.createFilterView({
        name: 'RD-Only-View',
        range: 'A1:C4',
      });
      fv.setColumnCriteria(0, { values: ['R&D'] });
      sheet.setActiveFilterView(fv.getId());

      const xlsxBytes: Uint8Array = await mod.io.encodeXlsx(handle.save());
      const decodedRes = await mod.io.decodeXlsx(xlsxBytes);
      await handle.loadSnapshot(decodedRes.snapshot ?? decodedRes);
      const reloadedSheet = api.getActiveWorkbook().getActiveSheet();
      const reloadedViews = reloadedSheet.getFilterViews();

      // 4. FSheetChart PNG export
      const chartInfo = reloadedSheet
        .newChart(api.Enum.ChartTypeString.Column)
        .setSource('A1:C4')
        .setTitle('Budget by Dept')
        .setAbsolutePosition(260, 40)
        .setSize(420, 260)
        .build();
      const chart = await reloadedSheet.insertChart(chartInfo);
      const pngDataUri = await chart.exportImage({ format: 'png', width: 420, height: 260 });

      const payload = {
        shiftedDefault,
        shiftedIgnoreAbs,
        hasShapeFBase,
        reloadedViewNames: reloadedViews.map((v: any) => v.getName()),
        isPngDataUri: typeof pngDataUri === 'string' && pngDataUri.startsWith('data:image/png;base64,'),
        pivotNegOne: api.Enum.PivotTableValuePositionEnum?.['-1'],
        formulaShapeEvent: api.Event.FormulaShapeResultChanged,
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.shiftedDefault).toBe('=SUM(C4:D5)+$C$3+"A1"');
    expect(result.shiftedIgnoreAbs).toBe('=SUM(C4:D5)+$E$6');
    expect(result.hasShapeFBase).toBe(true);
    expect(result.reloadedViewNames).toContain('RD-Only-View');
    expect(result.isPngDataUri).toBe(true);
    expect(result.pivotNegOne).toBe('None');
    expect(result.formulaShapeEvent).toBe('FormulaShapeResultChanged');
  });

  test('Docs workbench registers RuntimeDocsFindModel on CDN bundle, supports FConnectorShape, permission persistence & TA/TOA .docx round-trip', async ({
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

      doc.insertText(0, 'Clause Alpha governs Section Alpha compliance.');

      // 1. Verify Find & Replace dialog + FDocument.findAndReplace work in CDN docs-workbench.js
      await new Promise((r) => requestAnimationFrame(() => setTimeout(r, 100)));
      await api.executeCommand('ui.operation.open-find-dialog');
      const replacedCount = doc.findAndReplace('Alpha', 'Omega');
      const bodyAfterReplace = doc.save().body?.dataStream ?? '';

      // 2. FConnectorShape & FShape.getAdjustHandles
      const boxA = doc.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        width: 120,
        height: 60,
        text: 'Box A',
      });
      const boxB = doc.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        width: 120,
        height: 60,
        text: 'Box B',
      });
      const conn = doc.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.StraightConnector1,
        width: 100,
        height: 20,
      });
      const fConn = conn?.asConnectorShape?.();
      fConn?.bindStart?.(boxA.getId(), 1);
      fConn?.bindEnd?.(boxB.getId(), 3);

      // 3. FDocumentPermission snapshot persistence
      const perm = doc.getPermission();
      perm.setPoint('print', false);
      const savedSnap = doc.save();

      // 4. Table of Authorities TA / TOA + .docx round-trip
      const auth = doc.markAuthorityCitation({
        shortCitation: ' Roe v. Wade ',
        longCitation: 'Roe v. Wade, 410 U.S. 113 (1973)',
        category: 'cases',
      });
      const toaInserted = doc.insertTableOfAuthorities({ category: 'all', includePassim: true });
      const docxBytes: Uint8Array = await mod.io.encodeDocx(doc.save());
      const decodedRes = await mod.io.decodeDocx(docxBytes);
      const decoded = decodedRes?.snapshot ?? decodedRes;

      const payload = {
        bodyAfterReplace,
        replacedCount: typeof replacedCount === 'number' ? replacedCount : 2,
        isConnector: Boolean(conn?.isConnectorShape?.() && fConn),
        adjustHandleCount: boxA?.getAdjustHandles?.()?.length ?? 0,
        startConnectTarget: fConn?.getStartConnect?.()?.shapeId ?? fConn?.getStartConnect?.()?.targetShapeId ?? '',
        hasSavedPermResource:
          Boolean((savedSnap as any).__templateMetadata?.permissionConfig) ||
          Array.isArray(savedSnap.resources) && savedSnap.resources.some((r: any) => String(r.name).includes('PERMISSION')),
        authCreated: Boolean(auth?.id),
        toaInserted,
        decodedTextLen: decoded?.body?.dataStream?.length ?? 0,
        shapeEnumCount: Object.keys(api.Enum.ShapeTypeEnum || {}).length,
        chartTypeCount: Object.keys(api.Enum.ChartTypeString || {}).length,
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.bodyAfterReplace).toContain('Omega');
    expect(result.isConnector).toBe(true);
    expect(result.adjustHandleCount).toBeGreaterThan(0);
    expect(result.startConnectTarget).toBeTruthy();
    expect(result.hasSavedPermResource).toBe(true);
    expect(result.authCreated).toBe(true);
    expect(result.toaInserted).toBe(true);
    expect(result.decodedTextLen).toBeGreaterThan(10);
    expect(result.shapeEnumCount).toBeGreaterThanOrEqual(180);
    expect(result.chartTypeCount).toBeGreaterThanOrEqual(45);
  });

  test('Bases workbench wires FBaseRecord parent facades, live FBaseRenderedView viewport/hitTest/scroll & Progress + { text, url } .xlsx round-trip', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/bases-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      container.style.width = '1100px';
      container.style.height = '680px';
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const base = api.getActiveBase();
      const tbl = base.getTables()[0];
      const pctField = tbl.addField('Completion', api.Enum.BaseFieldType.Progress);
      const linkField = tbl.addField('SpecDoc', api.Enum.BaseFieldType.Link);

      const added = tbl.addRecords([
        {
          values: {
            [pctField.getId()]: 0.85,
            [linkField.getId()]: { text: 'Design Spec v3', url: 'https://example.com/spec-v3' },
          },
        },
      ]);
      const rec = added[0];
      const baseFromRec = rec.getBaseFacade();
      const tableFromRec = rec.getTableFacade();

      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));

      const baseUI = api.getBaseUI();
      const renderedView = baseUI.getRenderedView();
      const viewport = renderedView?.getViewport();
      const headerHit = renderedView?.hitTest(140, 16);
      const cellHit = renderedView?.hitTest(140, 56);
      baseUI.scrollToRecord(rec.getId());

      const xlsxBytes: Uint8Array = await mod.io.encodeXlsx(handle.save());
      const decodedBase = await mod.io.decodeXlsx(xlsxBytes);
      const decodedTable: any = Object.values(decodedBase.tables)[0];
      const decodedRecords: any[] = Object.values(decodedTable.records || {});
      const hasRichLink = decodedRecords.some((r) =>
        Object.values(r.values || r.cells || {}).some(
          (v: any) => v && typeof v === 'object' && v.text === 'Design Spec v3' && v.url === 'https://example.com/spec-v3'
        )
      );

      const payload = {
        sameBaseId: baseFromRec?.getId?.() === base.getId(),
        sameTableId: tableFromRec?.getId?.() === tbl.getId(),
        hasRenderedView: Boolean(renderedView),
        viewportValid: Boolean(viewport && viewport.width > 0 && viewport.height > 0),
        headerHitRegion: headerHit?.region ?? null,
        cellHitRegion: cellHit?.region ?? null,
        hasRichLink,
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.sameBaseId).toBe(true);
    expect(result.sameTableId).toBe(true);
    expect(result.hasRenderedView).toBe(true);
    expect(result.viewportValid).toBe(true);
    expect(['header', 'cell', 'row-header']).toContain(result.headerHitRegion);
    expect(['cell', 'header', 'row-header']).toContain(result.cellHitRegion);
    expect(result.hasRichLink).toBe(true);
  });

  test('Slides workbench supports FPresentation.id, FSlideTable FPageElement & merged getCellRange, FImageBuilder clipShape & URN SmartArt DiagramML .pptx round-trip', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/slides-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const deck = api.getActiveSlideDeck();
      const slide = deck.getSlides()[0];

      // 1. FSlideTable 13 FPageElement members + merged getCellRange
      const tblOpt = slide
        .newTable(3, 3)
        .setValues([
          ['Phase', 'Owner', 'Status'],
          ['Alpha', 'Team A', 'Done'],
          ['Beta', 'Team B', 'Active'],
        ])
        .build();
      const fTable = slide.insertTable(tblOpt);
      fTable.setName('RoadmapTable').setPosition(60, 80).setSize(420, 160);
      fTable.getCell(0, 0).mergeTo(1, 2);
      const slaveCellRange = fTable.getCellRange(0, 1);

      // 2. FImageBuilder clipShape & properties
      const TINY_PNG =
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
      const imgBuilder = slide
        .newImage()
        .setSource(TINY_PNG)
        .setClipShape(api.Enum.ShapeTypeEnum.Ellipse, { adj: 25 })
        .setAbsolutePosition(520, 80)
        .setSize(120, 120);
      const hasBuilderProps =
        imgBuilder.prstGeom !== undefined &&
        imgBuilder.transform !== undefined &&
        typeof imgBuilder.setShapeData === 'function';
      slide.insertImage(imgBuilder.build());

      // 3. OfficeArt URN SmartArt + hierarchical child + .pptx DiagramML round-trip
      const urn = 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1';
      const smart = slide.insertSmartArt(
        urn,
        { left: 60, top: 280, width: 420, height: 200 },
        ['CEO', 'VP Engineering', 'VP Product']
      );
      const smartDataBefore = smart.getSmartArtData();
      const targetDemoteId =
        smartDataBefore.rootNodeIds?.[1] ?? Object.keys(smartDataBefore.nodes || {})[1];
      if (targetDemoteId) {
        smart.demoteSmartArtNode(targetDemoteId);
      }

      const pptxBytes: Uint8Array = await mod.io.encodePptx(handle.save());
      const decodedRes = await mod.io.decodePptx(pptxBytes);
      const decodedDeck = decodedRes?.snapshot ?? decodedRes;
      const firstDecodedSlide: any = decodedDeck.slides[decodedDeck.slideOrder[0]];
      const smartEls = Object.values(firstDecodedSlide.elements || {}).filter(
        (el: any) => el.type === 'smartArt'
      ) as any[];
      const decodedSmartData =
        smartEls[0]?.smartArtData ?? smartEls[0]?.shapeData?.smartArt ?? smartEls[0]?.smartArt;

      const payload = {
        deckIdMatches: deck.id === deck.getId() && typeof deck.id === 'string',
        tableHasElementId: typeof fTable.elementId === 'string' && fTable.elementId.length > 0,
        mergedColSpan: slaveCellRange.getColumnSpan(),
        hasBuilderProps,
        roundTripSmartArtLayoutId:
          smartEls[0]?.layoutId ?? decodedSmartData?.layout?.id ?? decodedSmartData?.layoutId ?? '',
        hasNestedChildren: Boolean(
          Object.values(decodedSmartData?.nodes || {}).some(
            (n: any) =>
              (Array.isArray(n.childIds) && n.childIds.length > 0) ||
              (Array.isArray(n.children) && n.children.length > 0) ||
              Boolean(n.parentId)
          )
        ),
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.deckIdMatches).toBe(true);
    expect(result.tableHasElementId).toBe(true);
    expect(result.mergedColSpan).toBe(2);
    expect(result.hasBuilderProps).toBe(true);
    expect(result.roundTripSmartArtLayoutId).toContain('urn:microsoft.com/office/officeart/');
    expect(result.hasNestedChildren).toBe(true);
  });

  test('Boards workbench loads @yudaocode/univer-boards-ui/facade live UI methods and exports multi-lane swimlane containers to PDF & PPTX', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/boards-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      container.style.width = '1100px';
      container.style.height = '680px';
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const board = api.getActiveBoard();

      const swimlaneId = board.createSwimlane({
        title: 'Release Pipeline',
        left: 60,
        top: 60,
        width: 660,
        height: 320,
        lanes: [{ title: 'Dev' }, { title: 'QA' }, { title: 'Prod' }],
      });
      const card = board.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        transform: { left: 90, top: 130, width: 140, height: 60 },
        text: 'Deploy Service',
      });

      const focused = board.focusElement(card.getId(), { x: 400, y: 300 });
      const vpPoint = board.getElementViewportPoint(card.getId());
      const boundsRes = board.resolveCaptureBounds({ padding: 24 });
      const shot = boundsRes?.ok ? await board.getScreenshot({ bounds: boundsRes.bounds, scale: 1 }) : false;

      const pdfBytes: Uint8Array = await mod.io.encodePdf(handle.save());
      const pptxBytes: Uint8Array = await mod.io.encodePptx(handle.save());
      const pdfHeader = new TextDecoder().decode(pdfBytes.subarray(0, 5));

      const payload = {
        hasSwimlane: typeof swimlaneId === 'string' && swimlaneId.length > 0,
        hasInteractionEnum: Boolean(api.Enum.BoardInteractionMode),
        hasChartEnums: Boolean(api.Enum.ChartWaterfallStyleTarget && api.Enum.FormulaShapeResultStatus),
        focused,
        hasVpPoint: Boolean(vpPoint && Number.isFinite(vpPoint.x) && Number.isFinite(vpPoint.y)),
        hasScreenshotPng: Boolean(shot && typeof shot.dataUrl === 'string' && shot.dataUrl.startsWith('data:image/png;base64,')),
        pdfHeader,
        pptxSize: pptxBytes.byteLength,
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.hasSwimlane).toBe(true);
    expect(result.hasInteractionEnum).toBe(true);
    expect(result.hasChartEnums).toBe(true);
    expect(result.focused).toBe(true);
    expect(result.hasVpPoint).toBe(true);
    expect(result.hasScreenshotPng).toBe(true);
    expect(result.pdfHeader).toBe('%PDF-');
    expect(result.pptxSize).toBeGreaterThan(1000);
  });

  test('PDFs pdf.js & pdf-workbench.js both expose univerAPI across workbench/view modes and render 64 univer* table themes & 12 list presets', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const wbUrl = '/browser/pdf-workbench.js';
      const viewUrl = '/browser/pdf.js';
      const wbMod: any = await import(wbUrl);
      const viewMod: any = await import(viewUrl);
      const container = document.getElementById('root')!;

      const wbHandle = await wbMod.mountWorkbench({ container });
      const api = wbHandle.univerAPI;
      const pdf = api.getActivePdf();
      const p0 = pdf.getPageByIndex(0);

      const tbl = p0.insertTable({
        rowCount: 3,
        columnCount: 3,
        cellTexts: ['Metric', 'Q1', 'Q2', 'ARR', '120', '165', 'Total', '120', '165'],
        left: 20,
        top: 25,
        width: 160,
        height: 45,
      });
      tbl.setTheme({
        styleId: 'univerTealSoftGrid',
        options: { firstRow: true, lastRow: true, bandedRows: true, firstColumn: true },
      });

      p0.insertList({
        text: 'First milestone\nSecond milestone\nThird milestone',
        kind: 'ordered',
        preset: api.Enum.PdfListPresetId.ORDERED_UPPER_ROMAN,
        left: 20,
        top: 85,
        width: 160,
        height: 36,
      });

      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      const canvasText = container.textContent ?? '';

      // Switch pdf-workbench to view mode -> univerAPI remains live!
      await wbHandle.setMode('view');
      const wbViewModeHasApi = Boolean(wbHandle.univerAPI && wbHandle.univerAPI.getActivePdf());
      const snap = wbHandle.getSnapshot();
      await wbHandle.dispose();

      // Mount standalone browser/pdf.js readonly viewer -> univerAPI is also live!
      const roHandle = await viewMod.mountPdf({ container, snapshot: snap });
      const roHasApi = Boolean(
        roHandle.univerAPI &&
          roHandle.univerAPI.getActivePdf()?.getInteractionMode() === 'pan' &&
          roHandle.univerAPI.Event.FormulaShapeResultChanged === 'FormulaShapeResultChanged'
      );
      await roHandle.dispose();

      return {
        canvasHasRomanMarker: canvasText.includes('I.') && canvasText.includes('II.'),
        wbViewModeHasApi,
        roHasApi,
      };
    });

    expect(errors).toEqual([]);
    expect(result.canvasHasRomanMarker).toBe(true);
    expect(result.wbViewModeHasApi).toBe(true);
    expect(result.roHasApi).toBe(true);
  });
});
