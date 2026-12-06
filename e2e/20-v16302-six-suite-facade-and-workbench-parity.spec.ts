import { expect, test } from '@playwright/test';
import { type BrowserBundleServerHandle, startBrowserBundleServer, trackPageErrors } from './helpers';

test.describe('v1.6.302 Six-Suite Standard Facade & Browser Workbench Parity', () => {
  let srv: BrowserBundleServerHandle;

  test.beforeAll(async () => {
    srv = await startBrowserBundleServer();
  });

  test.afterAll(async () => {
    await srv.close();
  });

  test('Sheets workbench exposes standard FWorkbook / FWorksheet / FRange / FEnum / FCollaboration APIs', async ({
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

      sheet.getRange('A1:C3').setValues([
        ['Region', 'Q1', 'Q2'],
        ['North', 120, 150],
        ['South', 95, 130],
      ]);

      sheet.addRowOutline(1, 2);
      const outlines = sheet.getDimensionOutlines();

      const chartInfo = sheet
        .newChart(api.Enum.ChartTypeString.Donut)
        .setSource('Sheet1!A1:B3')
        .setTitle('Regional Share')
        .setAbsolutePosition(320, 40)
        .setSize(360, 240)
        .build();
      const chart = await sheet.insertChart(chartInfo);

      const shape = sheet.insertShape({
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        transform: { left: 40, top: 160, width: 160, height: 60 },
      });
      shape?.getText?.().setText('Summary Card').setBold(true);

      const screenshot = sheet.getRange('A1:C3').getScreenshot({ includeHeaders: true });
      const collabStatus = api.getCollaboration().getCollaborationStatus(wb.getId());
      const payload = {
        outlineCount: outlines.length,
        hasChart: Boolean(chart && sheet.getCharts().length >= 1),
        shapeText: shape?.getText?.().getPlainText?.() ?? '',
        hasScreenshot: typeof screenshot === 'string' && screenshot.startsWith('data:image/svg+xml'),
        collabStatus,
        hasPivotMethod: typeof wb.addPivotTable === 'function',
        hasChartSheetMethod: typeof wb.insertChartSheet === 'function',
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.outlineCount).toBe(1);
    expect(result.hasChart).toBe(true);
    expect(result.shapeText).toBe('Summary Card');
    expect(result.hasScreenshot).toBe(true);
    expect(result.hasPivotMethod).toBe(true);
    expect(result.hasChartSheetMethod).toBe(true);
  });

  test('Docs workbench exposes standard FDocument callout, quote, code, table, footnote & unit comparison APIs', async ({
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

      doc.insertText(0, 'Architecture Specification');
      const snapBefore = doc.save();

      const callout = doc.insertCallout({ text: 'Important review note' });
      const quote = doc.insertQuote({ text: 'Clean-room implementation reference' });
      const code = doc.insertCode({ text: 'const ready = true;', language: 'typescript' });
      const table = doc.insertTableFromData([
        ['Module', 'Status'],
        ['Docs', 'Aligned'],
      ]);
      const fnId = doc.insertFootnote(0, { text: 'Primary specification citation' });
      const snapAfter = doc.save();

      const cmp = api
        .prepareUnitComparison({
          unitId: doc.getId(),
          type: 1,
          leftData: snapBefore,
          rightData: snapAfter,
        })
        .query();
      const payload = {
        hasCallout: Boolean(callout && doc.getCallouts().length >= 1),
        hasQuote: Boolean(quote && doc.getQuotes().length >= 1),
        hasCode: Boolean(code && doc.getCodes().length >= 1),
        hasTable: Boolean(table && doc.getTables().length >= 1),
        hasFootnote: Boolean(fnId && doc.getFootnotes().length >= 1),
        hasBorderPresetEnum: Boolean(api.Enum.DocsTableBorderPreset),
        diffCount: cmp.items.length,
      };

      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.hasCallout).toBe(true);
    expect(result.hasQuote).toBe(true);
    expect(result.hasCode).toBe(true);
    expect(result.hasTable).toBe(true);
    expect(result.hasFootnote).toBe(true);
    expect(result.hasBorderPresetEnum).toBe(true);
    expect(result.diffCount).toBeGreaterThan(0);
  });

  test('Bases workbench executes structured row formulas, Progress fields, views & FBaseUI seamlessly', async ({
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

      const now = Date.now();
      const base = api.createBase({
        id: 'e2e-tour-base',
        name: 'Feature Explorer',
        schemaVersion: 1,
        createdAt: now,
        updatedAt: now,
        tables: {},
        tableOrder: [],
      });
      const table = base.insertTable('Explore Bases', { primaryFieldName: 'Feature' });
      const status = table.addField('Stage', api.Enum.BaseFieldType.SingleSelect, {
        field: {
          config: {
            options: [
              { id: 'todo', name: 'To Do', color: 'blue' },
              { id: 'done', name: 'Done', color: 'green' },
            ],
          },
          defaultValue: 'todo',
        },
      });
      const progress = table.addField('Progress', api.Enum.BaseFieldType.Progress);
      const minutes = table.addField('Minutes', api.Enum.BaseFieldType.Number, {
        field: { config: { decimalPlaces: 0 } },
      });
      const link = table.addField('Docs', api.Enum.BaseFieldType.Link);
      const formulaName = table.getFormulaName();
      const remaining = table.addField('Minutes left', api.Enum.BaseFieldType.Formula, {
        field: {
          config: {
            formula: `=ROUND(${formulaName}[[#This Row],[Minutes]]*(1-${formulaName}[[#This Row],[Progress]]/100),0)`,
          },
        },
        externalReferences: [],
      });

      const inserted = table.addRecords([
        {
          values: {
            [table.getPrimaryFieldId()]: 'Structured Formula',
            [status.getId()]: 'todo',
            [progress.getId()]: 60,
            [minutes.getId()]: 25,
            [link.getId()]: { text: 'Guide', url: 'https://example.com/guide' },
          },
        },
      ]);

      const gridView = table.getViewByName('Grid');
      gridView.setFieldWidth(table.getPrimaryFieldId(), 220);
      const kanban = table.createView('Board', api.Enum.BaseViewType.Kanban, {
        view: { config: { groupFieldId: status.getId() } },
      });
      kanban.setFilter({
        conjunction: api.Enum.BaseFilterConjunction.AND,
        conditions: [
          {
            fieldId: status.getId(),
            operator: api.Enum.BaseFilterOperator.IS_NOT,
            operand: 'done',
          },
        ],
      });
      kanban.setSort([{ fieldId: minutes.getId(), direction: api.Enum.BaseSortDirection.DESC }]);

      const baseUI = api.getBaseUI();
      await baseUI.activateTable(table.getId());
      await baseUI.activateView(kanban.getId());

      const computedMinutesLeft = inserted[0].getValue(remaining.getId());
      const payload = {
        tableCount: base.getTables().length,
        computedMinutesLeft: Number(computedMinutesLeft),
        activeViewId: baseUI.getActiveViewId(),
        kanbanViewId: kanban.getId(),
      };
      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.tableCount).toBe(1);
    expect(result.computedMinutesLeft).toBe(10);
    expect(result.activeViewId).toBe(result.kanbanViewId);
  });

  test('Slides workbench executes FSlideTableBuilder, range styling, and OfficeArt URN SmartArt editing', async ({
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
      const presentation = api.getActivePresentation();
      const slide = presentation.getSlides()[0];

      slide.setSpeakerNotes('Interactive comparison slide');
      const table = slide.insertTable(
        slide
          .newTable()
          .setValues([
            ['SLIDES TOOLKIT', '', ''],
            ['Element', 'Capability', 'Status'],
            ['Tables', 'Range styling & merge', 'Ready'],
            ['SmartArt', 'URN layout & outline tree', 'Ready'],
          ])
          .setAbsolutePosition(48, 80)
          .setSize(640, 180)
          .build()
      );
      table.mergeCells({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 });
      table.setColumnWidth(0, 140);
      table.setCellBackground(table.getRowsRange(0, 2), '#102A43');
      table.setCellTextColor(table.getRowsRange(0, 2), '#FFFFFF');

      const diagram = slide.insertSmartArt(
        'urn:microsoft.com/office/officeart/2005/8/layout/process1',
        { left: 48, top: 300, width: 640, height: 110 }
      );
      const smartData = diagram.getSmartArtData();
      const nodeIds = Object.keys(smartData.nodes);
      const labels = ['Create', 'Visualize', 'Present'];
      nodeIds.forEach((nid, idx) => {
        if (labels[idx]) {
          diagram.updateSmartArtNode(nid, { text: labels[idx] });
        }
      });

      const pptxBytes = await mod.io.encodePptx(handle.getSnapshot());
      const payload = {
        rowCount: table.getRowCount(),
        colCount: table.getColumnCount(),
        nodeCount: nodeIds.length,
        pptxByteLen: pptxBytes.byteLength,
      };
      await handle.dispose();
      return payload;
    });

    expect(errors).toEqual([]);
    expect(result.rowCount).toBe(4);
    expect(result.colCount).toBe(3);
    expect(result.nodeCount).toBeGreaterThanOrEqual(3);
    expect(result.pptxByteLen).toBeGreaterThan(1000);
  });

  test('Boards workbench supports multi-lane swimlanes, nested container translation & connector sites', async ({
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

      const swimlaneId = board.createSwimlane({
        left: 60,
        top: 60,
        width: 720,
        height: 360,
        title: 'Delivery Pipeline',
        orientation: api.Enum.BoardSwimlaneOrientation.Vertical,
        lanes: [
          { id: 'lane-plan', title: 'Plan', size: 240 },
          { id: 'lane-build', title: 'Build', size: 240 },
          { id: 'lane-ship', title: 'Ship', size: 240 },
        ],
      });

      const cardA = board.insertShape({
        parentId: swimlaneId,
        laneId: 'lane-plan',
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        transform: { left: 24, top: 72, width: 160, height: 64 },
        text: 'Design Spec',
      });
      const cardB = board.insertShape({
        parentId: swimlaneId,
        laneId: 'lane-build',
        shapeType: api.Enum.ShapeTypeEnum.RoundRect,
        transform: { left: 264, top: 72, width: 160, height: 64 },
        text: 'Clean-Room Build',
      });
      const connId = board.insertConnector({
        parentId: swimlaneId,
        start: {
          kind: 'shapeSite',
          shapeId: cardA.getId(),
          connectionSiteId: api.Enum.BoardConnectorSite.Right,
        },
        end: {
          kind: 'shapeSite',
          shapeId: cardB.getId(),
          connectionSiteId: api.Enum.BoardConnectorSite.Left,
        },
        label: 'Verified',
      });

      const beforeBounds = board.getElementBounds(cardA.getId());
      board.translateElement(swimlaneId, { dx: 50, dy: 30 });
      const afterBounds = board.getElementBounds(cardA.getId());
      const descendants = board.getContainerDescendants(swimlaneId);
      const mermaid = board.toMermaid();

      await handle.dispose();
      return {
        hasConnector: Boolean(connId),
        descendantCount: descendants.length,
        dxMoved: Math.round((afterBounds?.left ?? 0) - (beforeBounds?.left ?? 0)),
        dyMoved: Math.round((afterBounds?.top ?? 0) - (beforeBounds?.top ?? 0)),
        hasMermaid: mermaid.length > 10,
      };
    });

    expect(errors).toEqual([]);
    expect(result.hasConnector).toBe(true);
    expect(result.descendantCount).toBeGreaterThanOrEqual(2);
    expect(result.dxMoved).toBe(50);
    expect(result.dyMoved).toBe(30);
    expect(result.hasMermaid).toBe(true);
  });

  test('PDFs workbench supports { container } overload, univerAPI, 64 table presets & rich page authoring', async ({
    page,
  }) => {
    const errors = trackPageErrors(page);
    await page.goto(`${srv.origin}/host.html`);

    const result = await page.evaluate(async () => {
      const modUrl = '/browser/pdf-workbench.js';
      const mod: any = await import(modUrl);
      const container = document.getElementById('root')!;
      const handle = await mod.mountWorkbench({ container });
      const api = handle.univerAPI;
      const pdf = api.getActivePdf();
      const page0 = pdf.getPageByIndex(0);

      const presets = api.getPdfTableThemePresets();
      const horizontalPreset = presets.find((p: any) => p.id === 'univerNeutralHorizontalLines');
      const softGridPreset = presets.find((p: any) => p.id === 'univerNeutralSoftGrid');

      page0
        .insertTextBox({
          text: 'FIELD GUIDE HEADER',
          left: 42,
          top: 32,
          width: 360,
          height: 22,
          fontSize: 11,
          fill: '#174A7E',
        })
        .setTextStyle({ bold: true, charSpacing: 1 });

      const table = page0.insertTable({
        rowCount: 3,
        columnCount: 2,
        cellTexts: ['Capability', 'State', 'Table Presets', '64+ Themes', 'List Presets', '12 Styles'],
        left: 42,
        top: 80,
        width: 480,
        height: 90,
      });
      table.setTheme({ styleId: horizontalPreset.id, options: { firstRow: true } });
      table.getCell(0, 0).setStyle({
        fill: { color: '#EDF2F5' },
        fontColor: '#182433',
        verticalAlign: api.Enum.PdfTableCellVerticalAlign.MIDDLE,
      });

      page0
        .insertList({
          text: 'Verify binary PDF generation',
          kind: api.Enum.PdfListKind.ORDERED,
          preset: api.Enum.PdfListPresetId.ORDERED_DECIMAL_DOT,
          left: 42,
          top: 200,
          width: 420,
          height: 32,
          fontSize: 10,
          fill: '#182433',
        })
        .setStartNumber(1);

      const pdfBytes = await handle.exportFile({ target: 'browser' });
      const headerAscii = String.fromCharCode(...pdfBytes.slice(0, 5));
      await handle.dispose();
      return {
        presetCount: presets.length,
        hasHorizontal: Boolean(horizontalPreset),
        hasSoftGrid: Boolean(softGridPreset),
        headerAscii,
        byteLength: pdfBytes.byteLength,
      };
    });

    expect(errors).toEqual([]);
    expect(result.presetCount).toBeGreaterThanOrEqual(64);
    expect(result.hasHorizontal).toBe(true);
    expect(result.hasSoftGrid).toBe(true);
    expect(result.headerAscii).toBe('%PDF-');
    expect(result.byteLength).toBeGreaterThan(500);
  });
});
