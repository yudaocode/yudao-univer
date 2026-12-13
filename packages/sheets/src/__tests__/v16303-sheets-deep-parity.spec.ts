import {
  CellValueType,
  type IWorkbookData,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import '@univerjs/engine-formula/facade';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import { describe, expect, it } from 'vitest';
import {
  CustomDataFieldManager,
  FChartBuilderBase,
  FConnectorShape,
  FSheetFilterView,
  FSheetShape,
  FWaterfallChartBuilder,
} from '../facade';
import {
  ChartTypeString,
  ColumnSeparatorType,
  decodeXlsx,
  DocumentFlavor,
  encodeXlsx,
  extractStoreZipEntries,
  PivotTableFiledAreaEnum,
  PivotTableValuePositionEnum,
  PositionTypeEnum,
  SectionType,
  ShapeTypeEnum,
  SmartArtCategoryEnum,
  SmartArtDirectionEnum,
  SmartArtInsertPositionEnum,
  SmartArtNodeRoleEnum,
  SmartArtTextFontSizeModeEnum,
  UniverSheetsExtPlugin,
} from '../index';

function createDeepParityEnv() {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function createTwoSheetSalesWorkbook(): Partial<IWorkbookData> {
  return {
    id: 'wb-deep-parity-16303',
    name: 'Deep Parity Sales Workbook',
    sheetOrder: ['sheet-east', 'sheet-west'],
    sheets: {
      'sheet-east': {
        id: 'sheet-east',
        name: 'EastSales',
        rowCount: 30,
        columnCount: 12,
        cellData: {
          0: {
            0: { v: 'Region', t: CellValueType.STRING },
            1: { v: 'Product', t: CellValueType.STRING },
            2: { v: 'Revenue', t: CellValueType.STRING },
            3: { v: 'Profit', t: CellValueType.STRING },
          },
          1: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'Cloud', t: CellValueType.STRING },
            2: { v: 200, t: CellValueType.NUMBER },
            3: { v: 80, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: 'North', t: CellValueType.STRING },
            1: { v: 'Edge', t: CellValueType.STRING },
            2: { v: 120, t: CellValueType.NUMBER },
            3: { v: 30, t: CellValueType.NUMBER },
          },
          3: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'AI', t: CellValueType.STRING },
            2: { v: 400, t: CellValueType.NUMBER },
            3: { v: 160, t: CellValueType.NUMBER },
          },
          4: {
            0: { v: 'South', t: CellValueType.STRING },
            1: { v: 'Cloud', t: CellValueType.STRING },
            2: { v: 90, t: CellValueType.NUMBER },
            3: { v: 18, t: CellValueType.NUMBER },
          },
        },
      },
      'sheet-west': {
        id: 'sheet-west',
        name: 'WestOps',
        rowCount: 20,
        columnCount: 8,
        cellData: {
          0: {
            0: { v: 'Team', t: CellValueType.STRING },
            1: { v: 'Score', t: CellValueType.STRING },
          },
          1: {
            0: { v: 'Alpha', t: CellValueType.STRING },
            1: { v: 95, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: 'Beta', t: CellValueType.STRING },
            1: { v: 60, t: CellValueType.NUMBER },
          },
        },
      },
    },
  };
}

function decodeBase64ToBytes(b64: string): Uint8Array {
  const binary = atob(b64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

describe('v1.6.303 Sheets Deep Facade, Enum/Event, FilterView OOXML & Chart/Pivot Parity', () => {
  it('1. FSheetShape and FConnectorShape extend FBase with working dispose, disposeWithMe, and ensureNotDisposed', () => {
    const { univer, univerAPI } = createDeepParityEnv();
    try {
      const wb = univerAPI.createWorkbook(createTwoSheetSalesWorkbook());
      const sheet = wb.getSheetByName('EastSales')!;

      const rect = sheet.insertShape({
        shapeType: ShapeTypeEnum.Rect,
        text: 'KPI Card',
        left: 40,
        top: 20,
        width: 160,
        height: 60,
      }) as FSheetShape;
      expect(rect).toBeInstanceOf(FBase);
      expect(rect).toBeInstanceOf(FSheetShape);
      expect(typeof rect.dispose).toBe('function');
      expect(typeof rect.disposeWithMe).toBe('function');
      expect(typeof rect.ensureNotDisposed).toBe('function');

      const conn = sheet.insertShape({
        shapeType: ShapeTypeEnum.StraightConnector1,
        left: 200,
        top: 50,
        width: 100,
        height: 40,
      }) as FConnectorShape;
      expect(conn).toBeInstanceOf(FBase);
      expect(conn).toBeInstanceOf(FConnectorShape);

      let cleanedUp = 0;
      rect.disposeWithMe({
        dispose: () => {
          cleanedUp++;
        },
      });
      expect(() => rect.ensureNotDisposed()).not.toThrow();
      // Mutating shape state before dispose must not corrupt FBase Disposable internals
      rect.setText('Updated KPI');
      expect(rect.getText().getPlainText()).toBe('Updated KPI');

      rect.dispose();
      expect(cleanedUp).toBe(1);
      expect(() => rect.ensureNotDisposed()).toThrow();
    } finally {
      univer.dispose();
    }
  });

  it('2. exposes 0-diff Enum members and dispatches Event.FormulaShapeResultChanged when formula-bound shape output changes', async () => {
    const { univer, univerAPI } = createDeepParityEnv();
    try {
      const E = univerAPI.Enum;

      // Numeric PivotTableValuePositionEnum
      expect(PivotTableValuePositionEnum.None).toBe(-1);
      expect(PivotTableValuePositionEnum.Column).toBe(1);
      expect(PivotTableValuePositionEnum.Row).toBe(2);
      expect(PivotTableValuePositionEnum[-1]).toBe('None');
      expect((E.PivotTableValuePositionEnum as any)['-1']).toBe('None');
      expect(E.PivotTableValuePositionEnum.Column).toBe(1);
      expect(E.PivotTableValuePositionEnum.Row).toBe(2);

      // ColumnSeparatorType, DocumentFlavor & SectionType
      expect(E.ColumnSeparatorType.COLUMN_SEPARATOR_STYLE_UNSPECIFIED).toBe(0);
      expect(E.ColumnSeparatorType.NONE).toBe(1);
      expect(E.ColumnSeparatorType.BETWEEN_EACH_COLUMN).toBe(2);
      expect(ColumnSeparatorType.BETWEEN_EACH_COLUMN).toBe(2);

      expect(E.DocumentFlavor.UNSPECIFIED).toBe(0);
      expect(E.DocumentFlavor.TRADITIONAL).toBe(1);
      expect(E.DocumentFlavor.MODERN).toBe(2);
      expect(E.DocumentFlavor.DRAWINGML).toBe(3);
      expect(DocumentFlavor.DRAWINGML).toBe(3);

      expect(E.SectionType.SECTION_TYPE_UNSPECIFIED).toBe(0);
      expect(E.SectionType.CONTINUOUS).toBe(1);
      expect(E.SectionType.NEXT_COLUMN).toBe(2);
      expect(E.SectionType.NEXT_PAGE).toBe(3);
      expect(E.SectionType.EVEN_PAGE).toBe(4);
      expect(E.SectionType.ODD_PAGE).toBe(5);
      expect(SectionType.NEXT_COLUMN).toBe(2);

      // SmartArt* enums
      expect(E.SmartArtCategoryEnum.All).toBe('all');
      expect(E.SmartArtCategoryEnum.Picture).toBe('picture');
      expect(E.SmartArtCategoryEnum.Team).toBe('team');
      expect(E.SmartArtCategoryEnum.TextCard).toBe('textCard');
      expect(E.SmartArtCategoryEnum.Timeline).toBe('timeline');
      expect(SmartArtCategoryEnum.List).toBe('list');
      expect(SmartArtCategoryEnum.Hierarchy).toBe('hierarchy');

      expect(E.SmartArtDirectionEnum.LeftToRight).toBe('ltr');
      expect(E.SmartArtDirectionEnum.RightToLeft).toBe('rtl');
      expect(SmartArtDirectionEnum.Normal).toBeDefined();
      expect(SmartArtDirectionEnum.Reversed).toBeDefined();

      expect(E.SmartArtInsertPositionEnum.Above).toBe('above');
      expect(E.SmartArtInsertPositionEnum.Below).toBe('below');
      expect(E.SmartArtInsertPositionEnum.Assistant).toBe('assistant');
      expect(SmartArtInsertPositionEnum.Before).toBe('before');
      expect(SmartArtInsertPositionEnum.After).toBe('after');
      expect(SmartArtInsertPositionEnum.Child).toBe('child');

      expect(E.SmartArtNodeRoleEnum.Content).toBe('content');
      expect(E.SmartArtNodeRoleEnum.Node).toBe('node');
      expect(E.SmartArtNodeRoleEnum.Assistant).toBe('assistant');

      expect(E.SmartArtTextFontSizeModeEnum.Manual).toBe('manual');
      expect(E.SmartArtTextFontSizeModeEnum.Auto).toBe('auto');
      expect(E.SmartArtTextFontSizeModeEnum.Fixed).toBe('fixed');

      // Event.FormulaShapeResultChanged reactive emission
      expect(univerAPI.Event.FormulaShapeResultChanged).toBe('FormulaShapeResultChanged');

      const wb = univerAPI.createWorkbook(createTwoSheetSalesWorkbook());
      const sheet = wb.getSheetByName('EastSales')!;
      const events: Array<{ shapeId: string; text: string; previousText?: string }> = [];
      const disp = univerAPI.addEvent(
        univerAPI.Event.FormulaShapeResultChanged,
        (params) => {
          events.push({
            shapeId: params.shapeId,
            text: params.text,
            previousText: params.previousText,
          });
        }
      );

      const fShape = sheet.insertShape({
        shapeType: ShapeTypeEnum.RoundRect,
        formula: '=C2',
      }) as FSheetShape;
      expect(events.length).toBeGreaterThanOrEqual(1);
      expect(events[events.length - 1].shapeId).toBe(fShape.getId());
      expect(events[events.length - 1].text).toBe('200');

      // Mutate referenced cell C2 -> shape display result updates & fires FormulaShapeResultChanged
      sheet.getRange('C2').setValue(350);
      expect(events[events.length - 1].text).toBe('350');
      expect(events[events.length - 1].previousText).toBe('200');

      // SmartArt insert position support for Assistant / Above
      const smart = sheet.insertShape({
        shapeType: ShapeTypeEnum.SmartArt,
      }) as FSheetShape;
      smart.setSmartArtData({
        layoutId: 'orgChart',
        nodes: [{ id: 'ceo', text: 'CEO' }],
      });
      smart.insertSmartArtNode({
        targetNodeId: 'ceo',
        position: SmartArtInsertPositionEnum.Assistant,
        node: { id: 'ea-1' },
        text: 'EA',
      });
      const insertedAsst = smart
        .getSmartArtData()
        ?.nodes.find((n: { id: string }) => n.id === 'ea-1');
      expect(insertedAsst?.role).toBe(SmartArtNodeRoleEnum.Assistant);

      disp.dispose();
    } finally {
      univer.dispose();
    }
  });

  it('3. shifts relative, mixed, absolute, sheet-qualified, quoted, and out-of-bounds formulas via FFormula.moveFormulaRefOffset', () => {
    const { univer, univerAPI } = createDeepParityEnv();
    try {
      const fFormula = univerAPI.getFormula();
      expect(typeof fFormula.moveFormulaRefOffset).toBe('function');

      // Relative references with and without '='
      expect(fFormula.moveFormulaRefOffset('=A1+B2', 1, 2)).toBe('=B3+C4');
      expect(fFormula.moveFormulaRefOffset('A1:B3', 2, 1)).toBe('C2:D4');

      // Mixed and absolute anchors ($A1, A$1, $A$1)
      expect(fFormula.moveFormulaRefOffset('=$A1+A$1+$A$1', 2, 3)).toBe('=$A4+C$1+$A$1');

      // ignoreAbsolute = true shifts $-anchored coordinates while preserving '$' markers
      expect(fFormula.moveFormulaRefOffset('=$A1+A$1+$A$1', 2, 3, true)).toBe(
        '=$C4+C$4+$C$4'
      );

      // Sheet-qualified ranges (unquoted and quoted sheet names with escaped quotes)
      expect(
        fFormula.moveFormulaRefOffset(
          "=SUM(Sheet1!A1:B5, 'Q1 Sales'!$C$2:D10)",
          1,
          2,
          false
        )
      ).toBe("=SUM(Sheet1!B3:C7, 'Q1 Sales'!$C$2:E12)");
      expect(
        fFormula.moveFormulaRefOffset("='My ''Main'' Sheet'!$A$1:B2", 2, 1, true)
      ).toBe("='My ''Main'' Sheet'!$C$2:D3");

      // String literals and digit-containing function names (LOG10, ATAN2) remain untouched
      expect(
        fFormula.moveFormulaRefOffset(
          '=IF(A1="A1+$B$2", LOG10(B2)+ATAN2(C3, D4), "Sheet1!A1")',
          1,
          1
        )
      ).toBe('=IF(B2="A1+$B$2", LOG10(C3)+ATAN2(D4, E5), "Sheet1!A1")');

      // Out-of-bounds (< col 0 or < row 1) turns that endpoint/ref into #REF!
      expect(fFormula.moveFormulaRefOffset('=A1+C3', -1, 0)).toBe('=#REF!+B3');
      expect(fFormula.moveFormulaRefOffset('=B2+D4', 0, -2)).toBe('=#REF!+D2');
      expect(fFormula.moveFormulaRefOffset('=Sheet1!A2:C4', -1, 0)).toBe(
        '=Sheet1!#REF!:B4'
      );
    } finally {
      univer.dispose();
    }
  });

  it('4. manages independent FSheetFilterView per worksheet, mixes enterprise helpers onto FWorkbook, and round-trips OOXML <customSheetViews> across sheets', async () => {
    const { univer, univerAPI } = createDeepParityEnv();
    try {
      const wb = univerAPI.createWorkbook(createTwoSheetSalesWorkbook());
      const eastSheet = wb.getSheetByName('EastSales')!;
      const westSheet = wb.getSheetByName('WestOps')!;

      // FWorkbook enterprise convenience methods work directly without manual wrapping
      expect(wb.asEnterpriseWorkbook().getId()).toBe(wb.getId());
      expect(typeof wb.deduplicateRows).toBe('function');
      expect(typeof wb.splitTextToColumns).toBe('function');
      expect(typeof wb.trimRangeWhitespace).toBe('function');

      // Create two independent filter views on EastSales and one on WestOps
      const eastView = eastSheet.createFilterView({
        id: 'fv-east-high',
        name: 'East High Revenue',
        range: 'A1:D5',
        createdBy: 'analyst-a',
      });
      expect(eastView).toBeInstanceOf(FBase);
      expect(eastView).toBeInstanceOf(FSheetFilterView);
      expect(eastView.getId()).toBe('fv-east-high');
      expect(eastView.getName()).toBe('East High Revenue');
      expect(eastView.getRange()).toEqual({
        startRow: 0,
        startColumn: 0,
        endRow: 4,
        endColumn: 3,
      });

      eastView
        .setColumnCriteria(0, { values: ['East'] })
        .setColumnCriteria(2, { operator: '>=', threshold: 200 })
        .setSortSpec({ colIndex: 2, order: 'desc' });

      expect(eastView.getColumnCriteria(0)).toEqual({ values: ['East'] });
      expect(eastView.getVisibleRows()).toEqual([1, 3]);
      expect(eastView.getSortSpec()?.order).toBe('desc');

      const northView = eastSheet.createFilterView({
        id: 'fv-north-all',
        name: 'North Focus',
        range: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 3 },
      });
      northView.setName('North Region Only').setColumnCriteria(0, ['North']);
      expect(northView.getName()).toBe('North Region Only');

      const westView = westSheet.createFilterView({
        id: 'fv-west-top',
        name: 'Top West Teams',
        range: 'A1:B3',
      });
      westView.setColumnCriteria(1, { operator: '>', threshold: 80 }).activate();

      // Activate eastView on EastSales
      expect(eastSheet.getActiveFilterView()).toBeNull();
      expect(eastView.activate()).toBe(true);
      expect(eastSheet.getActiveFilterView()?.getId()).toBe('fv-east-high');
      expect(westSheet.getActiveFilterView()?.getId()).toBe('fv-west-top');
      expect(eastSheet.getFilterViews().map((v) => v.getId())).toEqual([
        'fv-east-high',
        'fv-north-all',
      ]);
      expect(westSheet.getFilterViews().map((v) => v.getId())).toEqual(['fv-west-top']);

      // Encode to .xlsx and inspect raw worksheet OOXML entries
      const xlsxBytes = await wb.exportXlsx();
      const zipEntries = extractStoreZipEntries(xlsxBytes);
      const sheet1Xml = zipEntries['xl/worksheets/sheet1.xml'] ?? '';
      const sheet2Xml = zipEntries['xl/worksheets/sheet2.xml'] ?? '';

      expect(sheet1Xml).toContain('<customSheetViews>');
      expect(sheet1Xml).toContain('<customSheetView guid=');
      expect(sheet1Xml).toContain('East High Revenue');
      expect(sheet1Xml).toContain('North Region Only');
      expect(sheet1Xml).not.toContain('Top West Teams');

      expect(sheet2Xml).toContain('<customSheetViews>');
      expect(sheet2Xml).toContain('Top West Teams');
      expect(sheet2Xml).not.toContain('East High Revenue');

      // Ensure root worksheet XML has no stray root <autoFilter> when only customSheetViews were added
      const sheet1RootWithoutCustomViews = sheet1Xml.replace(
        /<customSheetViews>[\s\S]*?<\/customSheetViews>/g,
        ''
      );
      expect(sheet1RootWithoutCustomViews).not.toContain('<autoFilter');

      // Decode .xlsx into a fresh workbook and verify 100% round-trip fidelity
      const decodedSnapshot = await decodeXlsx(xlsxBytes);
      const wbRestored = univerAPI.createWorkbook({
        ...decodedSnapshot,
        id: 'wb-restored-16303',
      });
      const restoredEast = wbRestored.getSheetByName('EastSales')!;
      const restoredWest = wbRestored.getSheetByName('WestOps')!;

      expect(restoredEast.getFilterViews()).toHaveLength(2);
      expect(restoredWest.getFilterViews()).toHaveLength(1);
      expect(restoredEast.getActiveFilterView()?.getId()).toBe('fv-east-high');
      expect(restoredWest.getActiveFilterView()?.getId()).toBe('fv-west-top');

      const restoredEastHigh = restoredEast.getFilterView('fv-east-high')!;
      expect(restoredEastHigh.getName()).toBe('East High Revenue');
      expect(restoredEastHigh.getRangeA1()).toBe('A1:D5');
      expect(restoredEastHigh.getColumnCriteria(0)).toEqual({ values: ['East'] });
      expect(restoredEastHigh.getSortSpec()).toMatchObject({
        colIndex: 2,
        order: 'desc',
      });
      expect(restoredEastHigh.toJSON().createdBy).toBe('analyst-a');

      // Switch to default view (null) and delete filter view
      expect(restoredEast.setActiveFilterView(null)).toBe(true);
      expect(restoredEast.getActiveFilterView()).toBeNull();
      expect(restoredEastHigh.removeColumnCriteria(0).getColumnCriteria(0)).toBeUndefined();
      expect(restoredEast.deleteFilterView('fv-north-all')).toBe(true);
      expect(restoredEast.getFilterViews().map((v) => v.getId())).toEqual(['fv-east-high']);

      // Also verify encodeXlsx(wb.save()) direct snapshot path preserves filter views
      const directBytes = await encodeXlsx(wbRestored.save());
      const directDecoded = await decodeXlsx(directBytes);
      const wbDirect = univerAPI.createWorkbook({ ...directDecoded, id: 'wb-direct-16303' });
      expect(wbDirect.getSheetByName('EastSales')!.getFilterViews()).toHaveLength(1);
      expect(wbDirect.getSheetByName('WestOps')!.getActiveFilterView()?.getId()).toBe(
        'fv-west-top'
      );
    } finally {
      univer.dispose();
    }
  });

  it('5. exports valid PNG with exact IHDR dimensions from FSheetChart.exportImage, forwards CustomDataFieldManager in Pivot, and scopes trendline/waterfall selectors', async () => {
    const { univer, univerAPI } = createDeepParityEnv();
    try {
      const wb = univerAPI.createWorkbook(createTwoSheetSalesWorkbook());
      const sheet = wb.getSheetByName('EastSales')!;

      // 5a. FSheetChart.exportImage PNG & SVG dimensions
      const builder = sheet
        .newChart(ChartTypeString.Column)
        .setSource('A1:D5')
        .setTitle('East Revenue')
        .setSize(480, 280);
      const chart = await sheet.insertChart(builder.build());

      const svgDataUri = await chart.exportImage({
        format: 'svg',
        width: 640,
        height: 360,
      });
      expect(svgDataUri.startsWith('data:image/svg+xml;charset=utf-8,')).toBe(true);
      const decodedSvg = decodeURIComponent(svgDataUri.split(',')[1]);
      expect(decodedSvg).toContain('width="640"');
      expect(decodedSvg).toContain('height="360"');

      const pngDataUri = await chart.exportImage({
        format: 'png',
        width: 640,
        height: 360,
      });
      expect(pngDataUri.startsWith('data:image/png;base64,')).toBe(true);
      const pngBytes = decodeBase64ToBytes(pngDataUri.slice('data:image/png;base64,'.length));
      // Exact PNG 8-byte signature: \x89PNG\r\n\x1a\n
      expect(Array.from(pngBytes.slice(0, 8))).toEqual([
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
      ]);
      // IHDR ASCII tag at bytes 12..15
      const ihdrTag = String.fromCharCode(
        pngBytes[12],
        pngBytes[13],
        pngBytes[14],
        pngBytes[15]
      );
      expect(ihdrTag).toBe('IHDR');
      const view = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength);
      expect(view.getUint32(16, false)).toBe(640);
      expect(view.getUint32(20, false)).toBe(360);

      // 5b. FChartBuilderBase.removeTrendline(selector, trendline?) & FWaterfallChartBuilder per-series styles
      const lineBuilder = sheet.newChart(ChartTypeString.Line);
      expect(lineBuilder).toBeInstanceOf(FChartBuilderBase);
      lineBuilder
        .addTrendline(0, { id: 'tl-lin', type: 'linear' })
        .addTrendline(0, { id: 'tl-exp', type: 'exponential' })
        .setTrendline(1, { id: 'tl-s1', type: 'polynomial', order: 2 });

      // Non-matching trendline matcher on series 1 preserves series 1's polynomial trendline
      lineBuilder.removeTrendline(1, { type: 'linear' });
      expect(lineBuilder.getTrendlines(1)).toEqual({
        id: 'tl-s1',
        type: 'polynomial',
        order: 2,
      });

      // Removing only 'tl-lin' on series 0 keeps 'tl-exp' on series 0 and leaves series 1 untouched
      lineBuilder.removeTrendline(0, { id: 'tl-lin' });
      expect(lineBuilder.getTrendlines(0)).toEqual([{ id: 'tl-exp', type: 'exponential' }]);
      expect(lineBuilder.getTrendlines(1)).toBeDefined();

      // Removing series 1 trendline completely leaves series 0 intact
      lineBuilder.removeTrendline(1);
      expect(lineBuilder.getTrendlines(1)).toBeUndefined();
      expect(lineBuilder.getTrendlines(0)).toHaveLength(1);

      const waterfallBuilder = sheet.newChart(
        ChartTypeString.Waterfall
      ) as unknown as FWaterfallChartBuilder;
      expect(waterfallBuilder).toBeInstanceOf(FWaterfallChartBuilder);
      waterfallBuilder
        .setPositiveStyle({ color: '#16A34A' })
        .setPositiveStyle(0, { color: '#059669' })
        .setPositiveStyle(1, { color: '#2563EB' })
        .setNegativeStyle(0, { color: '#DC2626' })
        .setSubtotalStyle({ color: '#475569' })
        .setSubtotalStyle(1, { color: '#7C3AED' });

      expect(waterfallBuilder.getPositiveStyle(0)).toEqual({ color: '#059669' });
      expect(waterfallBuilder.getPositiveStyle(1)).toEqual({ color: '#2563EB' });
      expect(waterfallBuilder.getPositiveStyle(2)).toEqual({ color: '#16A34A' });
      waterfallBuilder.clearPositiveStyle(0);
      // Series 0 falls back to chart-level positiveStyle while Series 1 keeps its override
      expect(waterfallBuilder.getPositiveStyle(0)).toEqual({ color: '#16A34A' });
      expect(waterfallBuilder.getPositiveStyle(1)).toEqual({ color: '#2563EB' });
      expect(waterfallBuilder.getSubtotalStyle(1)).toEqual({ color: '#7C3AED' });
      expect(waterfallBuilder.getSubtotalStyle(0)).toEqual({ color: '#475569' });

      // 5c. CustomDataFieldManager forwarding in newGenericPivotTable / generatePivotTable and FPivotTable
      const rawTable = [
        ['Region', 'Revenue', 'Profit'],
        ['East', 200, 80],
        ['East', 400, 160],
        ['North', 120, 30],
      ];
      const customMgr = new CustomDataFieldManager();
      customMgr.addCustomDataField({
        name: 'MarginRatio',
        formula: 'Profit / Revenue',
      });

      const genericPivot = univerAPI.newGenericPivotTable(rawTable, customMgr);
      genericPivot.addFieldWithName('Region', PivotTableFiledAreaEnum.Row);
      genericPivot.addValueFieldWithName('Revenue');
      // Also add a second calculated field directly via genericPivot.getCustomDataFieldManager()
      genericPivot
        .getCustomDataFieldManager()
        .addCustomDataField('NetDouble', 'Profit * 2');

      const calcRes = genericPivot.getResultByCalculate({ showRowGrandTotal: true });
      expect(calcRes.dataArr[0]).toEqual(['Region', 'Revenue', 'MarginRatio', 'NetDouble']);
      // East: Revenue=600, Profit=240 -> MarginRatio=0.4, NetDouble=480
      expect(calcRes.dataArr[1]).toEqual(['East', 600, 0.4, 480]);
      // North: Revenue=120, Profit=30 -> MarginRatio=0.25, NetDouble=60
      expect(calcRes.dataArr[2]).toEqual(['North', 120, 0.25, 60]);

      const genPivot = univerAPI.generatePivotTable(rawTable, customMgr);
      genPivot.addFieldWithName('Region', PivotTableFiledAreaEnum.Row);
      const genRes = genPivot.getResultByCalculate();
      expect(genRes.dataArr[0]).toContain('MarginRatio');

      // Live FPivotTable.getCustomDataFieldManager().addCustomDataField(...)
      const livePivot = await wb.addPivotTable(
        {
          subUnitId: sheet.getSheetId(),
          range: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 3 },
        },
        PositionTypeEnum.Existing,
        {
          subUnitId: sheet.getSheetId(),
          row: 8,
          col: 0,
        }
      );
      expect(livePivot).toBeDefined();
      await livePivot!.addField('Region', PivotTableFiledAreaEnum.Row);
      await livePivot!.addField('Revenue', PivotTableFiledAreaEnum.Value);
      livePivot!
        .getCustomDataFieldManager()
        .addCustomDataField({ name: 'MarginPct', formula: '(Profit / Revenue) * 100' });

      expect(livePivot!.getConfig().calculatedFields).toEqual([
        { name: 'MarginPct', formula: '(Profit / Revenue) * 100' },
      ]);
      // Verify anchor-rendered cells on sheet include 'MarginPct' header at C9 (row 8, col 2) and East = 40 at C10
      expect(sheet.getRange('C9').getValue()).toBe('MarginPct');
      expect(sheet.getRange('C10').getValue()).toBe(40);
    } finally {
      univer.dispose();
    }
  });
});
