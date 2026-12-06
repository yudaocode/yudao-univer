import {
  CellValueType,
  type IWorkbookData,
  LocaleType,
  SheetTypes,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import '@univerjs/engine-formula/facade';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import { describe, expect, it } from 'vitest';
import {
  FConnectorShape,
  FGenericPivotTable,
  FPivotTable,
  FShapeText,
  FSheetChart,
  FSheetPivotChart,
  FSheetShape,
  FSheetSlicer,
  FSheetTimeline,
  FSparkline,
  FSparklineGroup,
} from '../facade';
import {
  BUILT_IN_SLICER_STYLE_NAMES,
  BUILT_IN_TIMELINE_STYLE_NAMES,
  ChartTypeString,
  compileTimelineCondition,
  compileTimelineRange,
  DateSystem,
  diagnoseRangeFormulaErrors,
  diagnoseWorkbookFormulaErrors,
  DimensionOutlineAxis,
  DimensionOutlineErrorReason,
  ExchangeFormat,
  FilterSelectionMode,
  FormulaReferenceType,
  FormulaShapeResultStatus,
  getHostExternalReferences,
  ISheetsOutlineErrorService,
  normalizeChartTypeString,
  parseStoredA1Reference,
  PivotChartSourceKind,
  PivotDataFieldDataTypeEnum,
  PivotDataFieldSortOperatorEnum,
  PivotDateGroupingMode,
  PivotExcelDateGroupUnit,
  PivotFilterOperatorEnum,
  PivotLayoutTypeEnum,
  PivotShowAsTypeEnum,
  PivotSubtotalTypeEnum,
  PivotTableFiledAreaEnum,
  PositionTypeEnum,
  RecordValueType,
  renderSheetChartSvg,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeLineDashEnum,
  ShapeTypeEnum,
  SheetDrawingAnchorType,
  SparklineTypeEnum,
  TimelineLevel,
  UniverExchangeClientPlugin,
  UniverProFormulaEnginePlugin,
  UniverRangePreprocessPlugin,
  UniverSheetSparklinePlugin,
  UniverSheetsChartPlugin,
  UniverSheetsExchangeClientPlugin,
  UniverSheetsExtPlugin,
  UniverSheetsOutlinePlugin,
  UniverSheetsPivotChartPlugin,
  UniverSheetsPivotTablePlugin,
  UniverSheetsPrintPlugin,
  UniverSheetsShapePlugin,
  UniverSheetsSlicerPlugin,
} from '../index';

function createProParityEnv() {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function createSampleAnalyticsWorkbookData(): Partial<IWorkbookData> {
  return {
    id: 'wb-pro-16302',
    name: 'Global Revenue Workbook',
    sheetOrder: ['sheet-sales', 'sheet-notes'],
    sheets: {
      'sheet-sales': {
        id: 'sheet-sales',
        name: 'Sales',
        rowCount: 60,
        columnCount: 16,
        cellData: {
          0: {
            0: { v: 'Region', t: CellValueType.STRING },
            1: { v: 'Segment', t: CellValueType.STRING },
            2: { v: 'OrderDate', t: CellValueType.STRING },
            3: { v: 'Revenue', t: CellValueType.NUMBER },
            4: { v: 'Units', t: CellValueType.NUMBER },
          },
          1: {
            0: { v: 'EMEA', t: CellValueType.STRING },
            1: { v: 'Enterprise', t: CellValueType.STRING },
            2: { v: '2026-01-15', t: CellValueType.STRING },
            3: { v: 1200, t: CellValueType.NUMBER },
            4: { v: 12, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: 'EMEA', t: CellValueType.STRING },
            1: { v: 'SMB', t: CellValueType.STRING },
            2: { v: '2026-04-20', t: CellValueType.STRING },
            3: { v: 800, t: CellValueType.NUMBER },
            4: { v: 8, t: CellValueType.NUMBER },
          },
          3: {
            0: { v: 'APAC', t: CellValueType.STRING },
            1: { v: 'Enterprise', t: CellValueType.STRING },
            2: { v: '2026-02-11', t: CellValueType.STRING },
            3: { v: 2400, t: CellValueType.NUMBER },
            4: { v: 24, t: CellValueType.NUMBER },
          },
          4: {
            0: { v: 'AMER', t: CellValueType.STRING },
            1: { v: 'Enterprise', t: CellValueType.STRING },
            2: { v: '2026-07-09', t: CellValueType.STRING },
            3: { v: 3600, t: CellValueType.NUMBER },
            4: { v: 30, t: CellValueType.NUMBER },
          },
          5: {
            0: { v: 'AMER', t: CellValueType.STRING },
            1: { v: 'SMB', t: CellValueType.STRING },
            2: { v: '2026-10-03', t: CellValueType.STRING },
            3: { v: 950, t: CellValueType.NUMBER },
            4: { v: 10, t: CellValueType.NUMBER },
          },
        },
      },
      'sheet-notes': {
        id: 'sheet-notes',
        name: 'Dashboard',
        rowCount: 40,
        columnCount: 14,
        cellData: {
          0: {
            0: { v: 'KPI Banner', t: CellValueType.STRING },
            1: { v: 8950, t: CellValueType.NUMBER },
          },
        },
      },
    },
  };
}

describe('Univer Pro 1.6.3 Sheets & Sheets-UI Clean-Room Parity', () => {
  it('1. registers all Pro Enums, Events, and canonical Plugin classes across sheets and sheets-ui', () => {
    const { univer, univerAPI } = createProParityEnv();

    expect(univerAPI.Enum.ChartTypeString.Donut).toBe('donut');
    expect(univerAPI.Enum.ChartTypeString.Combination).toBe('combination');
    expect(univerAPI.Enum.ChartTypeString.WordCloud).toBe('wordCloud');
    expect(univerAPI.Enum.ChartTypeString.Column3D).toBe('column3D');
    expect(univerAPI.Enum.DimensionOutlineAxis.ROW).toBe('row');
    expect(univerAPI.Enum.DimensionOutlineErrorReason.CROSSING).toBe('CROSSING');
    expect(univerAPI.Enum.FormulaReferenceType.SHEET_RANGE).toBe('sheetRange');
    expect(univerAPI.Enum.PivotTableFiledAreaEnum.Row).toBe(2);
    expect(univerAPI.Enum.PivotShowAsTypeEnum.percentOfGrandTotal).toBe('percentOfGrandTotal');
    expect(univerAPI.Enum.PositionTypeEnum.Existing).toBe('existing');
    expect(univerAPI.Enum.PrintPaperSize.A4).toBe('A4');
    expect(univerAPI.Enum.ShapeTypeEnum.RoundRect).toBe('roundRect');
    expect(univerAPI.Enum.SheetDrawingAnchorType.Position).toBe('0');
    expect(univerAPI.Enum.SparklineTypeEnum.LINE_CHART).toBe('LINE_CHART');
    expect(univerAPI.Enum.TimelineLevel.Month).toBe('month');
    expect(univerAPI.Enum.FilterSelectionMode.Include).toBe('include');
    expect(univerAPI.Enum.RecordValueType.String).toBe('string');
    expect(univerAPI.Enum.DateSystem.Date1900).toBe('1900');

    expect(univerAPI.Event.BeforeSheetPrintOpen).toBe('BeforeSheetPrintOpen');
    expect(univerAPI.Event.SheetPrintOpen).toBe('SheetPrintOpen');
    expect(univerAPI.Event.SheetPrintConfirmed).toBe('SheetPrintConfirmed');
    expect(univerAPI.Event.SheetPrintCanceled).toBe('SheetPrintCanceled');
    expect(univerAPI.Event.ChartAdded).toBe('ChartAdded');
    expect(univerAPI.Event.PivotTableAdded).toBe('PivotTableAdded');
    expect(univerAPI.Event.SlicerAdded).toBe('SlicerAdded');
    expect(univerAPI.Event.TimelineAdded).toBe('TimelineAdded');
    expect(univerAPI.Event.SheetSparklineChanged).toBe('SheetSparklineChanged');

    const corePlugins = [
      UniverSheetsChartPlugin,
      UniverSheetsOutlinePlugin,
      UniverSheetsPivotTablePlugin,
      UniverSheetsPivotChartPlugin,
      UniverSheetsPrintPlugin,
      UniverSheetsShapePlugin,
      UniverSheetsSlicerPlugin,
      UniverSheetSparklinePlugin,
      UniverRangePreprocessPlugin,
      UniverProFormulaEnginePlugin,
      UniverExchangeClientPlugin,
      UniverSheetsExchangeClientPlugin,
    ];
    for (const PluginCtor of corePlugins) {
      expect(typeof PluginCtor).toBe('function');
      expect((PluginCtor as { pluginName?: string }).pluginName).toBeTruthy();
    }

    univer.dispose();
  });

  it('2. normalizes all Pro ChartTypeString values and renders distinct SVG geometries + custom themes', () => {
    expect(normalizeChartTypeString('donut')).toBe('doughnut');
    expect(normalizeChartTypeString('combination')).toBe('combo');
    expect(normalizeChartTypeString('wordCloud')).toBe('wordcloud');
    expect(normalizeChartTypeString('Column3D')).toBe('column3d');
    expect(normalizeChartTypeString('ColumnStacked3D')).toBe('columnStacked3d');
    expect(normalizeChartTypeString('Bar3D')).toBe('bar3d');
    expect(normalizeChartTypeString('Line3D')).toBe('line3d');
    expect(normalizeChartTypeString('Area3D')).toBe('area3d');
    expect(normalizeChartTypeString('Pie3D')).toBe('pie3d');

    const { univer, univerAPI } = createProParityEnv();
    univerAPI.registerTheme('corporateNeon', {
      colors: ['#FF2D55', '#5856D6', '#00C7BE', '#FF9500'],
    });

    const sampleSeries = {
      categories: ['Q1', 'Q2', 'Q3'],
      series: [
        { name: 'Net', values: [120, 240, 180] },
        { name: 'Gross', values: [180, 310, 260] },
      ],
    };

    const donutSvg = renderSheetChartSvg(
      {
        id: 'c-donut',
        chartType: 'donut' as any,
        title: 'Donut Breakdown',
        categoryRange: 'A2:A4',
        valueRange: 'B2:B4',
        theme: 'corporateNeon',
        left: 0,
        top: 0,
        width: 400,
        height: 260,
      },
      sampleSeries
    );
    expect(donutSvg).toContain('<svg');
    expect(donutSvg).toContain('#FF2D55');

    const col3dSvg = renderSheetChartSvg(
      {
        id: 'c-3d',
        chartType: 'Column3D' as any,
        title: '3D Revenue',
        categoryRange: 'A2:A4',
        valueRange: 'B2:C4',
        left: 0,
        top: 0,
        width: 420,
        height: 280,
      },
      sampleSeries
    );
    expect(col3dSvg).toContain('polygon');

    const wordCloudSvg = renderSheetChartSvg(
      {
        id: 'c-wc',
        chartType: 'wordCloud' as any,
        title: 'Terms',
        categoryRange: 'A2:A4',
        valueRange: 'B2:B4',
        left: 0,
        top: 0,
        width: 400,
        height: 240,
      },
      sampleSeries
    );
    expect(wordCloudSvg).toContain('Q2');

    univer.dispose();
  });

  it('3. extends official FWorksheet with typed Chart builders, FSheetChart mutations, comments, z-order, moveTo, and FWorkbook.insertChartSheet', async () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;
    const dashSheet = workbook.getSheetByName('Dashboard')!;

    expect(salesSheet.getSheetType()).toBe(SheetTypes.GRID);
    expect(salesSheet.getPrimaryChart()).toBeNull();

    const addedEvents: string[] = [];
    const subAdd = univerAPI.addEvent(univerAPI.Event.ChartAdded, (ev: any) => {
      addedEvents.push(ev.chartId);
    });

    const chartInfo = salesSheet
      .newChart(ChartTypeString.Donut)
      .setSource({
        range: 'Sales!A1:E6',
        orientation: univerAPI.Enum.ChartSourceOrientation.Columns,
        hasHeader: true,
      })
      .setTitle('Revenue Share')
      .setSubtitle('FY 2026')
      .setLegend({ visible: true, position: 'bottom' })
      .setPalette(['#0EA5E9', '#8B5CF6', '#10B981'])
      .setCategoryField(0)
      .setValueFields([3])
      .setPosition('G2')
      .setSize(460, 300)
      .build();

    const chart = await salesSheet.insertChart(chartInfo);
    expect(chart).toBeInstanceOf(FSheetChart);
    expect(addedEvents).toContain(chart.getChartId());
    expect(salesSheet.getCharts().length).toBe(1);
    expect(salesSheet.getChart(chart.getChartId())?.getTitle()).toBe('Revenue Share');
    expect(chart.isPrimary()).toBe(false);

    chart
      .setSubtitle('Updated Subtitle')
      .setPlotVisibleOnly(false)
      .setAppearance({ backgroundColor: '#F8FAFC', borderRadius: 8 })
      .setSeriesToCategory(true)
      .setErrorBars({ seriesIndex: 0, type: 'both', valueType: 'percentage', value: 5 });
    expect(chart.getPlotVisibleOnly()).toBe(false);
    expect(chart.getSubtitle()).toBe('Updated Subtitle');

    const imgUrl = await chart.exportImage();
    expect(imgUrl.startsWith('data:image/svg+xml')).toBe(true);

    const cmtOk = await chart.createCommentAsync({
      content: 'Verify APAC spike',
      authorId: 'Analyst',
    });
    expect(cmtOk).toBe(true);
    expect(chart.getComments().length).toBe(1);
    expect((await chart.listCommentsAsync()).length).toBe(1);

    const rebuilt = chart
      .toBuilder(ChartTypeString.Line)
      .setTitle('Revenue Share v2')
      .build();
    await chart.update(rebuilt);
    expect(chart.getTitle()).toBe('Revenue Share v2');
    chart.setSeriesToCategory({ 3: [2] });

    // Move embedded chart to Dashboard sheet
    await chart.moveTo(dashSheet);
    expect(salesSheet.getCharts().length).toBe(0);
    expect(dashSheet.getCharts().length).toBe(1);

    // Chart Sheet creation via FWorkbook.insertChartSheet
    const primaryInfo = salesSheet
      .newChart(ChartTypeString.Column3D)
      .setDataRange('Sales!A1:D6')
      .setTitle('Executive Chart Sheet')
      .build();
    const chartSheet = await workbook.insertChartSheet(primaryInfo, {
      name: 'ExecChart',
      index: 1,
    });
    expect(chartSheet.getSheetType()).toBe(SheetTypes.CHART);
    const primary = chartSheet.getPrimaryChart();
    expect(primary).not.toBeNull();
    expect(primary!.isPrimary()).toBe(true);

    // Secondary floating chart on a Chart Sheet must have isPrimary() === false
    const overlayChart = await chartSheet.insertChart(
      chartSheet.newChart(ChartTypeString.Line).setDataRange('Sales!A1:D6').setTitle('Overlay').build()
    );
    expect(overlayChart.isPrimary()).toBe(false);
    overlayChart.bringToFront().sendToBack().setZOrder(0);

    subAdd.dispose();
    univer.dispose();
  });

  it('4. implements FWorksheet dimension outlines with bounds, crossing, max-depth, and partial-clear validation', () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const sheet = workbook.getSheetByName('Sales')!;
    const outlineErrSvc = univer.__getInjector().get(ISheetsOutlineErrorService);
    const recordedReasons: DimensionOutlineErrorReason[] = [];
    const errSub = outlineErrSvc.error$.subscribe((err) => {
      recordedReasons.push(err.reason);
    });

    // Valid nested row outlines & column outline
    expect(sheet.addRowOutline(2, 6)).toBe(sheet);
    expect(sheet.addRowOutline(3, 2)).toBe(sheet);
    expect(sheet.addColumnOutline(1, 3)).toBe(sheet);

    const allOutlines = sheet.getDimensionOutlines();
    expect(allOutlines.length).toBe(3);
    const rowOutlines = sheet.getDimensionOutlines(DimensionOutlineAxis.ROW);
    expect(rowOutlines.length).toBe(2);
    expect(rowOutlines.some((o) => o.level === 2)).toBe(true);

    // Crossing outline [5..9] crosses [2..7] -> rejected with CROSSING
    sheet.addRowOutline(5, 5);
    expect(recordedReasons).toContain(DimensionOutlineErrorReason.CROSSING);

    // Out-of-bounds outline -> rejected with OUT_OF_BOUNDS
    sheet.addRowOutline(0, 500);
    expect(recordedReasons).toContain(DimensionOutlineErrorReason.OUT_OF_BOUNDS);

    // Collapse & expand
    const outerId = rowOutlines[0].id;
    sheet.setDimensionOutlineCollapsed(outerId, true);
    expect(
      sheet.getDimensionOutlines(DimensionOutlineAxis.ROW).find((o) => o.id === outerId)?.collapsed
    ).toBe(true);

    // Partial clear [2..4] does not fully cover [2..7] -> rejected with CLEAR_RANGE_NOT_CONTAIN_OUTLINE
    sheet.clearDimensionOutlines(DimensionOutlineAxis.ROW, 2, 4);
    expect(recordedReasons).toContain(DimensionOutlineErrorReason.CLEAR_RANGE_NOT_CONTAIN_OUTLINE);

    // Full clear [2..7] removes both nested row outlines
    sheet.clearDimensionOutlines(DimensionOutlineAxis.ROW, 2, 7);
    expect(sheet.getDimensionOutlines(DimensionOutlineAxis.ROW).length).toBe(0);

    const colId = sheet.getDimensionOutlines(DimensionOutlineAxis.COLUMN)[0].id;
    sheet.removeDimensionOutline(colId);
    expect(sheet.getDimensionOutlines().length).toBe(0);

    errSub.unsubscribe();
    univer.dispose();
  });

  it('5. supports FSheetShape, FShapeText, formula-bound shapes, SmartArt nodes, and FConnectorShape endpoint bindings', () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const sheet = workbook.getSheetByName('Dashboard')!;

    const boxA = sheet.insertShape({
      shapeType: ShapeTypeEnum.RoundRect,
      left: 40,
      top: 40,
      width: 180,
      height: 72,
      text: 'Total Revenue',
    }) as FSheetShape;
    expect(boxA).toBeInstanceOf(FSheetShape);

    const boxB = sheet.insertShape({
      shapeType: ShapeTypeEnum.Rect,
      left: 320,
      top: 140,
      width: 180,
      height: 72,
    }) as FSheetShape;
    expect(sheet.getShapes().length).toBe(2);

    // Rich FShape styling & FShapeText formatting
    boxA
      .setSolidFill('#1E293B', 0.95)
      .setStrokeColor('#38BDF8')
      .setStrokeWidth(2)
      .setStrokeLineDashType(ShapeLineDashEnum.Dash)
      .setRotation(5);
    expect(boxA.getFillType()).toBe(ShapeFillEnum.SolidFill);
    expect(boxA.getRotation()).toBe(5);

    boxB.setGradientFill(
      ShapeGradientTypeEnum.Linear,
      [
        { position: 0, color: '#6366F1' },
        { position: 1, color: '#EC4899' },
      ],
      { angle: 45 }
    );
    expect(boxB.getFillType()).toBe(ShapeFillEnum.GradientFill);

    const textHandle = boxA.getText() as FShapeText;
    expect(textHandle).toBeInstanceOf(FShapeText);
    textHandle
      .setText('Headline KPI')
      .setBold(true)
      .setItalic(true)
      .setFontSize(16)
      .setColor('#FFFFFF');
    expect(textHandle.getPlainText()).toBe('Headline KPI');
    expect(textHandle.isBold()).toBe(true);

    // Formula binding on boxB pointing to Dashboard!B1 (8950)
    boxB.setFormula({ formula: '=B1' });
    expect(boxB.isFormulaShape()).toBe(true);
    expect(boxB.getFormula()).toBe('=B1');
    const fRes = boxB.getFormulaResult();
    expect(fRes?.status).toBe(FormulaShapeResultStatus.SUCCESS);
    expect(fRes?.displayText).toBe('8950');
    boxB.removeFormula();
    expect(boxB.isFormulaShape()).toBe(false);

    // Placement & anchored positioning
    boxA.setPosition(2, 1, 6, 8);
    const plc = boxA.getPlacement();
    expect(plc?.kind).toBe(SheetDrawingAnchorType.Position);

    // Connector binding between boxA and boxB
    const connector = sheet.insertShape({
      shapeType: ShapeTypeEnum.BentConnector3,
      left: 220,
      top: 76,
      width: 100,
      height: 80,
    }) as FConnectorShape;
    expect(connector).toBeInstanceOf(FConnectorShape);
    expect(connector.isConnectorShape()).toBe(true);

    connector
      .bindStart(boxA.getId(), 1)
      .bindEnd(boxB.getId(), 3)
      .setStartArrow(ShapeArrowTypeEnum.OvalArrow, ShapeArrowSizeEnum.Small)
      .setEndArrow(ShapeArrowTypeEnum.Arrow, ShapeArrowSizeEnum.Large);

    expect(connector.getStartEndpoint()?.binding?.shapeId).toBe(boxA.getId());
    expect(connector.getEndEndpoint()?.binding?.shapeId).toBe(boxB.getId());
    expect(connector.getEndArrow()?.type).toBe(ShapeArrowTypeEnum.Arrow);
    expect((connector.getRoutePoints() ?? []).length).toBeGreaterThanOrEqual(2);

    connector.unbindStart().setStartPoint({ x: 200, y: 80 });
    expect(connector.getStartEndpoint()?.binding).toBeNull();

    univer.dispose();
  });

  it('6. implements FPivotTable Pro APIs, FGenericPivotTable headless engine, and FSheetPivotChart', async () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    // Add Pivot Table on a new sheet via FWorkbook.addPivotTable
    const pivot = await workbook.addPivotTable(
      {
        unitId: workbook.getId(),
        subUnitId: salesSheet.getSheetId(),
        range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 4 },
      },
      PositionTypeEnum.New,
      { row: 0, col: 0 }
    );
    expect(pivot).toBeInstanceOf(FPivotTable);
    const pivotId = pivot!.getPivotTableId();
    expect(workbook.getPivotTableById(pivotId)).toBeDefined();

    const srcFields = pivot!.getSourceFieldsInfo();
    expect(srcFields.map((f) => f.name)).toEqual([
      'Region',
      'Segment',
      'OrderDate',
      'Revenue',
      'Units',
    ]);

    await pivot!.addField('Region', PivotTableFiledAreaEnum.Row, 0);
    await pivot!.addField('Segment', PivotTableFiledAreaEnum.Column, 0);
    await pivot!.addField('Revenue', PivotTableFiledAreaEnum.Value, 0);

    await pivot!.setLayout(PivotLayoutTypeEnum.tabular);
    expect(pivot!.getLayout()).toBe(PivotLayoutTypeEnum.tabular);

    await pivot!.setOptions({ showRowGrandTotal: true, showColumnGrandTotal: true });
    expect(pivot!.getOptions().showRowGrandTotal).toBe(true);

    await pivot!.setShowDataAs('Revenue', {
      type: PivotShowAsTypeEnum.percentOfGrandTotal,
    });
    expect(pivot!.getShowDataAs('Revenue')?.type).toBe(PivotShowAsTypeEnum.percentOfGrandTotal);
    await pivot!.resetShowDataAs('Revenue');
    expect(pivot!.getShowDataAs('Revenue')).toBeUndefined();

    await pivot!.setSubtotalType('Revenue', PivotSubtotalTypeEnum.sum);
    await pivot!.setLabelSort('Region', { type: PivotDataFieldSortOperatorEnum.ascending });
    await pivot!.clearLabelSort('Region');
    await pivot!.setValueFilter('Region', {
      operator: PivotFilterOperatorEnum.valueGreaterThan,
      expected: 500,
    });
    expect(pivot!.getValueFilters().length).toBe(1);
    await pivot!.clearValueFilter('Region');

    await pivot!.setDateGroupingMode('OrderDate', PivotDateGroupingMode.ExcelLike);
    expect(pivot!.getDateGroupingMode('OrderDate')).toBe(PivotDateGroupingMode.ExcelLike);
    await pivot!.setExcelDateGroup('OrderDate', [
      PivotExcelDateGroupUnit.Year,
      PivotExcelDateGroupUnit.Quarter,
    ]);
    await pivot!.setNumberGroup('Units', { start: 0, end: 50, by: 10 });

    const pivRange = pivot!.getPivotTableRangeInfo();
    const hitByCell = workbook.getPivotTableByCell(
      workbook.getId(),
      pivRange.subUnitId,
      pivRange.range.startRow,
      pivRange.range.startColumn
    );
    expect(hitByCell?.getPivotTableId()).toBe(pivotId);

    // Linked PivotChart via pivot.newChart() + sheet.insertPivotChart()
    const pcInfo = pivot!
      .newChart(ChartTypeString.Column)
      .setTitle('Linked Pivot Revenue')
      .setControls({ showFieldButtons: true, showValueFieldButtons: false })
      .setPosition('F2')
      .build();
    const pivotChart = await salesSheet.insertPivotChart(pcInfo);
    expect(pivotChart).toBeInstanceOf(FSheetPivotChart);
    expect(pivotChart.getSourceKind()).toBe(PivotChartSourceKind.PivotTable);
    expect(workbook.getPivotChartById(pivotChart.getPivotChartId())).not.toBeNull();
    expect(salesSheet.getPivotCharts().length).toBe(1);

    // Headless FGenericPivotTable via univerAPI.generatePivotTable(...)
    const rawMatrix = [
      ['Dept', 'Quarter', 'Spend'],
      ['R&D', 'Q1', 300],
      ['R&D', 'Q2', 450],
      ['Marketing', 'Q1', 200],
      ['Marketing', 'Q2', 250],
    ];
    const generic = univerAPI.generatePivotTable(rawMatrix);
    expect(generic).toBeInstanceOf(FGenericPivotTable);
    expect(generic.getFieldDataTypeByFieldName('Spend')).toBe(PivotDataFieldDataTypeEnum.number);
    generic.addFieldWithName('Dept', PivotTableFiledAreaEnum.Row);
    generic.addFieldWithName('Quarter', PivotTableFiledAreaEnum.Column);
    generic.addValueFieldWithName('Spend', { subtotal: PivotSubtotalTypeEnum.sum, name: 'TotalSpend' });
    const calc = generic.getResultByCalculate({
      showRowGrandTotal: true,
      showColumnGrandTotal: true,
    });
    expect(calc.dataArr.length).toBeGreaterThanOrEqual(4);
    expect(JSON.stringify(calc.dataArr)).toContain('1200');
    generic.reset();
    expect(generic.getDimensionInfo()).toBeUndefined();
    generic.remove();

    univer.dispose();
  });

  it('7. supports Pro Slicer & Timeline builders, built-in styles, typed selection, and whole-day timeline compilation', async () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    expect(workbook.getSlicerStyleNames()).toEqual([...BUILT_IN_SLICER_STYLE_NAMES]);
    expect(workbook.getTimelineStyleNames()).toEqual([...BUILT_IN_TIMELINE_STYLE_NAMES]);

    const slicerInfo = salesSheet
      .newSlicer('Region')
      .setSourceRange('Sales!A1:E6')
      .setName('RegionFilterControl')
      .setCaption('Filter by Region')
      .setStyle('SlicerStyleDark1')
      .setColumnCount(2)
      .setPosition('G2')
      .setSize(240, 220)
      .build();

    const slicer = await salesSheet.insertSlicer(slicerInfo);
    expect(slicer).toBeInstanceOf(FSheetSlicer);
    expect(workbook.getSlicerById(slicer.getId())?.getName()).toBe('RegionFilterControl');

    // Duplicate control name across workbook must throw
    await expect(
      salesSheet.insertSlicer({
        name: 'RegionFilterControl',
        caption: 'Dup',
        sourceRange: 'Sales!A1:E6',
      })
    ).rejects.toThrow();

    const windowRes = await slicer.getItems({ start: 0, count: 10 });
    expect(windowRes.total).toBe(3);
    expect(windowRes.members.map((m) => m.label).sort()).toEqual(['AMER', 'APAC', 'EMEA']);

    const selOk = await slicer.setSelection({
      mode: FilterSelectionMode.Include,
      values: [{ type: RecordValueType.String, value: 'EMEA' }],
    });
    expect(selOk).toBe(true);
    expect(slicer.getSelection()?.mode).toBe(FilterSelectionMode.Include);
    expect(await slicer.clearFilter()).toBe(true);
    expect(slicer.getSelection()?.mode).toBe(FilterSelectionMode.All);

    // Timeline control & whole-day date range compilation
    const timelineInfo = salesSheet
      .newTimeline('OrderDate')
      .setSourceRange('Sales!A1:E6')
      .setName('OrderDateTimeline')
      .setCaption('Order Period')
      .setStyle('TimeSlicerStyleLight2')
      .setLevel(TimelineLevel.Quarter)
      .setPosition('G14')
      .build();

    const timeline = await salesSheet.insertTimeline(timelineInfo);
    expect(timeline).toBeInstanceOf(FSheetTimeline);
    expect(workbook.getTimelineById(timeline.getId())?.getLevel()).toBe(TimelineLevel.Quarter);

    await timeline.setDateRange({
      startDate: '2026-01-01',
      endDate: '2026-06-30',
      useWholeDay: true,
    });
    expect(timeline.hasSelection()).toBe(true);

    const compiledRange = compileTimelineRange(
      { startDate: '2026-01-15', endDate: '2026-04-20', useWholeDay: true },
      { dateSystem: DateSystem.Date1900 }
    );
    expect(compiledRange).toBeDefined();
    expect(compiledRange!.matches('2026-02-11')).toBe(true);
    expect(compiledRange!.matches('2026-07-09')).toBe(false);

    const compiledCond = compileTimelineCondition({
      operator: 'Q2' as any,
      useWholeDay: true,
    });
    expect(compiledCond?.matches('2026-04-20')).toBe(true);
    expect(compiledCond?.matches('2026-01-15')).toBe(false);

    await timeline.clearSelection();
    expect(timeline.hasSelection()).toBe(false);

    univer.dispose();
  });

  it('8. implements FWorksheet Sparklines (addSparkline, compose/unCompose, FSparkline, FSparklineGroup)', () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    let sparklineEvents = 0;
    const sub = univerAPI.addEvent(univerAPI.Event.SheetSparklineChanged, () => {
      sparklineEvents++;
    });

    const grp1 = salesSheet.addSparkline(
      [{ startRow: 1, endRow: 1, startColumn: 3, endColumn: 4 }],
      [{ startRow: 1, endRow: 1, startColumn: 6, endColumn: 6 }],
      SparklineTypeEnum.LINE_CHART
    );
    const grp2 = salesSheet.addSparkline(
      [{ startRow: 2, endRow: 2, startColumn: 3, endColumn: 4 }],
      [{ startRow: 2, endRow: 2, startColumn: 6, endColumn: 6 }],
      SparklineTypeEnum.BAR_CHART
    );
    expect(grp1).toBeInstanceOf(FSparklineGroup);
    expect(grp2).toBeInstanceOf(FSparklineGroup);
    expect(salesSheet.getAllSubSparkline()?.size).toBe(2);

    // Compose G2:G3 into a single group, then unCompose back into 2 groups
    salesSheet.composeSparkline([{ startRow: 1, endRow: 2, startColumn: 6, endColumn: 6 }]);
    expect(salesSheet.getAllSubSparkline()?.size).toBe(1);

    salesSheet.unComposeSparkline([{ startRow: 1, endRow: 2, startColumn: 6, endColumn: 6 }]);
    expect(salesSheet.getAllSubSparkline()?.size).toBe(2);

    const cellSpark = salesSheet.getSparklineByCell(1, 6);
    expect(cellSpark).toBeInstanceOf(FSparkline);
    cellSpark!.changeDataSource(
      { startRow: 3, endRow: 3, startColumn: 3, endColumn: 4 },
      { startRow: 1, endRow: 1, startColumn: 6, endColumn: 6 }
    );
    expect(cellSpark!.getConfig().dataRange).toBe('D4:E4');

    const cellGroup = salesSheet.getSparklineGroupByCell(2, 6);
    expect(cellGroup).toBeInstanceOf(FSparklineGroup);
    cellGroup!.setConfig({ colorSeries: '#EF4444', markers: true });
    expect(cellGroup!.getFirstSparklineConfig()?.colorSeries).toBe('#EF4444');

    cellSpark!.removeSparkline();
    expect(salesSheet.getSparklineByCell(1, 6)).toBeUndefined();
    cellGroup!.removeSparklineGroup();
    expect(salesSheet.getAllSubSparkline()?.size).toBe(0);
    expect(sparklineEvents).toBeGreaterThanOrEqual(4);

    sub.dispose();
    univer.dispose();
  });

  it('9. implements FRange.getScreenshot, FWorkbook Print lifecycle/events, saveScreenshotToClipboard, and getPreprocessRanges', async () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    const range = salesSheet.getRange('A1:D4');
    const plainShot = range.getScreenshot();
    expect(typeof plainShot).toBe('string');
    expect((plainShot as string).startsWith('data:image/svg+xml;base64,')).toBe(true);

    const headerShot = range.getScreenshot({ includeHeaders: true }) as string;
    const decodedHeaderSvg = Buffer.from(
      headerShot.replace('data:image/svg+xml;base64,', ''),
      'base64'
    ).toString('utf8');
    expect(decodedHeaderSvg).toContain('data-include-headers="true"');
    expect(decodedHeaderSvg).toContain('data-col-header="A"');
    expect(decodedHeaderSvg).toContain('EMEA');

    const printPhases: string[] = [];
    const d1 = univerAPI.addEvent(univerAPI.Event.BeforeSheetPrintOpen, () => {
      printPhases.push('beforeOpen');
    });
    const d2 = univerAPI.addEvent(univerAPI.Event.SheetPrintOpen, () => {
      printPhases.push('open');
    });
    const d3 = univerAPI.addEvent(univerAPI.Event.SheetPrintConfirmed, () => {
      printPhases.push('confirmed');
    });
    const d4 = univerAPI.addEvent(univerAPI.Event.SheetPrintCanceled, () => {
      printPhases.push('canceled');
    });

    expect(
      workbook.updatePrintConfig({
        paperSize: 'A4',
        orientation: 'landscape',
      })
    ).toBe(workbook);
    expect(workbook.updatePrintRenderConfig({ gridlines: true, hCentered: true })).toBe(workbook);

    expect(await workbook.openPrintDialog()).toBe(true);
    workbook.print();
    workbook.closePrintDialog();
    expect(printPhases).toEqual(['beforeOpen', 'open', 'confirmed', 'canceled']);

    expect(typeof (await workbook.saveScreenshotToClipboard())).toBe('boolean');

    const preprocess = workbook.getPreprocessRanges();
    expect(preprocess['sheet-sales']?.length).toBeGreaterThan(0);
    expect(preprocess['sheet-sales'][0].range).toEqual({
      startRow: 0,
      endRow: 5,
      startColumn: 0,
      endColumn: 4,
    });

    d1.dispose();
    d2.dispose();
    d3.dispose();
    d4.dispose();
    univer.dispose();
  });

  it('10. extends FFormula with Cross-Workbook External Reference APIs, parseStoredA1Reference, and formula error diagnostics', () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const formula = univerAPI.getFormula();
    const hostId = workbook.getId();

    // Local sheet range reference
    const localRef = formula.buildReference({
      hostUnitId: hostId,
      unit: { unitId: hostId, formulaQualifier: 'Self' },
      target: {
        kind: FormulaReferenceType.SHEET_RANGE,
        sheetName: 'Q1 Sales',
        range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 },
      },
    });
    expect(localRef).toBe("'Q1 Sales'!A1:C5");

    // Cross-workbook reference auto-registers external binding
    const extRef = formula.buildReference({
      hostUnitId: hostId,
      unit: { unitId: 'wb-source-budget', formulaQualifier: 'Budget 2026' },
      target: {
        kind: FormulaReferenceType.SHEET_RANGE,
        sheetName: 'Summary',
        range: { startRow: 1, endRow: 9, startColumn: 1, endColumn: 1 },
      },
    });
    expect(extRef).toBe("'[Budget 2026]Summary'!B2:B10");
    expect(getHostExternalReferences(hostId).length).toBe(1);

    // Table column cross-workbook reference
    const extTableRef = formula.buildReference({
      hostUnitId: hostId,
      unit: { unitId: 'wb-source-orders', formulaQualifier: 'OrdersBook' },
      target: {
        kind: FormulaReferenceType.TABLE_COLUMN,
        tableName: 'OrdersTable',
        columnName: 'NetAmount',
      },
    });
    expect(extTableRef).toBe('[OrdersBook]!OrdersTable[NetAmount]');

    // Reject reserved positive-integer qualifier
    expect(
      formula.upsertExternalReference({
        unitId: hostId,
        qualifier: '1',
        sourceUnitId: 'wb-bad',
      })
    ).toBe(false);

    expect(
      formula.removeExternalReference({
        unitId: hostId,
        qualifier: 'Budget 2026',
      })
    ).toBe(true);

    // Stored A1 reference parser
    const parsedExt = parseStoredA1Reference("'[Budget 2026]Summary'!B2:D10");
    expect(parsedExt?.isExternal).toBe(true);
    expect(parsedExt?.qualifier).toBe('Budget 2026');
    expect(parsedExt?.sheetName).toBe('Summary');

    const parsedSpill = parseStoredA1Reference('Sales!C3#');
    expect(parsedSpill?.isSpill).toBe(true);

    const parsed3d = parseStoredA1Reference('Jan:Mar!A1:B2');
    expect(parsed3d?.sheetName).toBe('Jan');
    expect(parsed3d?.endSheetName).toBe('Mar');

    // Formula error diagnostics (including shared formula `si` propagation, ignoring non-formula cached errors)
    const diagWb: Partial<IWorkbookData> = {
      id: 'wb-diag',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'CalcSheet',
          cellData: {
            0: {
              0: { f: '=1/0', v: '#DIV/0!', si: 'sf1' },
              1: { si: 'sf1', v: '#DIV/0!' },
              2: { v: '#N/A' }, // cached error without formula -> ignored
            },
          },
        } as any,
      },
    };
    const errors = diagnoseWorkbookFormulaErrors(diagWb);
    expect(errors.length).toBe(2);
    expect(errors[0].errorType).toBe('#DIV/0!');
    expect(errors[1].formula).toBe('=1/0');
    expect(
      diagnoseRangeFormulaErrors(diagWb.sheets!.s1!, {
        startRow: 0,
        endRow: 0,
        startColumn: 0,
        endColumn: 0,
      }).length
    ).toBe(1);

    univer.dispose();
  });

  it('11. implements FUniver Exchange APIs (XLSX/CSV/TSV import & export, Snapshot block JSON round-trip, downloadFile)', async () => {
    const { univer, univerAPI } = createProParityEnv();
    const workbook = univerAPI.createWorkbook(createSampleAnalyticsWorkbookData());
    const snap = workbook.save();

    // Snapshot block JSON round-trip
    const blockJson = await univerAPI.transformWorkbookDataToSnapshotJsonAsync(snap);
    expect(blockJson.blocks['sheet-sales']?.data).toBeTruthy();
    const restoredSnap = await univerAPI.transformSnapshotJsonToWorkbookDataAsync(blockJson);
    expect(restoredSnap.sheets['sheet-sales']?.cellData?.[1]?.[0]?.v).toBe('EMEA');
    expect(restoredSnap.sheets['sheet-sales']?.cellData?.[4]?.[3]?.v).toBe(3600);

    // Export by unitId & snapshot across XLSX, CSV, TSV
    const xlsxFile = await univerAPI.exportSheetByUnitIdAsync(
      workbook.getId(),
      ExchangeFormat.XLSX
    );
    expect(xlsxFile).toBeInstanceOf(File);
    expect(xlsxFile!.name.endsWith('.xlsx')).toBe(true);

    const tsvFile = await univerAPI.exportSheetBySnapshotAsync(
      snap,
      ExchangeFormat.TSV,
      'sheet-sales'
    );
    expect(tsvFile).toBeInstanceOf(File);
    const tsvText = await tsvFile!.text();
    expect(tsvText).toContain('Region\tSegment\tOrderDate\tRevenue\tUnits');

    const csvFile = await univerAPI.exportSheetBySnapshotAsync(
      snap,
      ExchangeFormat.CSV,
      'sheet-sales'
    );
    expect(csvFile).toBeInstanceOf(File);

    // Import XLSX File back into snapshot and into live Univer instance
    const importedSnapshot = await univerAPI.importSheetToSnapshotAsync(xlsxFile!);
    expect(importedSnapshot?.sheets).toBeDefined();

    const importedTsvUnitId = await univerAPI.importSheetToUnitIdAsync(tsvFile!);
    expect(typeof importedTsvUnitId).toBe('string');

    expect(() => univerAPI.downloadFile(tsvFile!, 'sales-export', 'tsv')).not.toThrow();

    univer.dispose();
  });
});
