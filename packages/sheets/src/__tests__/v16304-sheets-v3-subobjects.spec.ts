import {
  CellValueType,
  ImageSourceType,
  type IWorkbookData,
  LocaleType,
  SheetTypes,
  Univer,
} from '@univerjs/core';
import { FBase, FUniver } from '@univerjs/core/facade';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import '@univerjs/engine-formula/facade';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import '@univerjs/sheets/facade';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { FOverGridImage } from '@univerjs/sheets-drawing/facade';
import { describe, expect, it } from 'vitest';
import {
  FAxisThreeDChartBuilder,
  FPivotChart,
  FPivotTable,
  FSheetChart,
  FSheetImageThreadCommentMixin,
  FSheetPivotChart,
  FSheetSlicerBuilder,
  FSheetTimelineBuilder,
  type IFormulaShapeResultChangedEventParams,
} from '../facade';
import {
  ChartTypeString,
  DateSystem,
  FormulaShapeResultStatus,
  isoDateToExcelSerial,
  PivotChartSourceKind,
  PivotDateGroupFieldDateTypeEnum,
  PivotShowAsTypeEnum,
  PivotSubtotalTypeEnum,
  PivotTableFiledAreaEnum,
  PositionTypeEnum,
  ShapeTypeEnum,
  TimelineLevel,
  UniverSheetsExtPlugin,
  YUDAO_SHEETS_DRAWING_COMMENTS,
} from '../index';

function createV3SubObjectsEnv() {
  const univer = new Univer({ locale: LocaleType.EN_US });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverDrawingPlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsDrawingPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function createHierarchySalesWorkbookData(extra?: Record<string, unknown>): Partial<IWorkbookData> {
  return {
    id: 'wb-v16304-subobjects',
    name: 'V3 SubObjects Parity Workbook',
    sheetOrder: ['sheet-sales', 'sheet-dashboard'],
    sheets: {
      'sheet-sales': {
        id: 'sheet-sales',
        name: 'Sales',
        rowCount: 40,
        columnCount: 16,
        cellData: {
          0: {
            0: { v: 'Region', t: CellValueType.STRING },
            1: { v: 'City', t: CellValueType.STRING },
            2: { v: 'OrderDate', t: CellValueType.STRING },
            3: { v: 'Units', t: CellValueType.STRING },
            4: { v: 'Revenue', t: CellValueType.STRING },
          },
          1: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'Shanghai', t: CellValueType.STRING },
            2: { v: '2026-01-15', t: CellValueType.STRING },
            3: { v: 10, t: CellValueType.NUMBER },
            4: { v: 120, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'Suzhou', t: CellValueType.STRING },
            2: { v: '2026-02-10', t: CellValueType.STRING },
            3: { v: 15, t: CellValueType.NUMBER },
            4: { v: 180, t: CellValueType.NUMBER },
          },
          3: {
            0: { v: 'West', t: CellValueType.STRING },
            1: { v: 'Chengdu', t: CellValueType.STRING },
            2: { v: '2026-04-20', t: CellValueType.STRING },
            3: { v: 20, t: CellValueType.NUMBER },
            4: { v: 250, t: CellValueType.NUMBER },
          },
          4: {
            0: { v: 'West', t: CellValueType.STRING },
            1: { v: 'Chongqing', t: CellValueType.STRING },
            2: { v: '2026-06-05', t: CellValueType.STRING },
            3: { v: 12, t: CellValueType.NUMBER },
            4: { v: 150, t: CellValueType.NUMBER },
          },
        },
      },
      'sheet-dashboard': {
        id: 'sheet-dashboard',
        name: 'Dashboard',
        rowCount: 40,
        columnCount: 16,
        cellData: {},
      },
    },
    ...(extra ?? {}),
  };
}

describe('v1.6.304 Sheets V3 Sub-Objects & Image Comments Parity', () => {
  it('1. exposes all 73+ 1.6.3 members on FSheetPivotChart / FPivotChart, zero-arg newPivotChart(), hierarchy setCollapse/setCategoryLevel, visual controls, and pre-bound Slicer/Timeline builders', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;
    const dashSheet = workbook.getSheetByName('Dashboard')!;

    expect(FPivotChart).toBe(FSheetPivotChart);

    // Zero-arg worksheet.newPivotChart() defaults cleanly to 'column'
    const zeroArgInfo = salesSheet
      .newPivotChart()
      .setSource('Sales!A1:E5')
      .setPosition('G2')
      .setSize(520, 320)
      .setTitle('Regional Hierarchy PivotChart')
      .build();
    expect(zeroArgInfo.chartType).toBe('column');

    const ownedChart = await salesSheet.insertPivotChart(zeroArgInfo);
    expect(ownedChart).toBeInstanceOf(FSheetPivotChart);
    expect(ownedChart).toBeInstanceOf(FPivotChart);
    expect(ownedChart).toBeInstanceOf(FBase);

    // Readonly identity properties
    expect(ownedChart.unitId).toBe(workbook.getId());
    expect(ownedChart.subUnitId).toBe(salesSheet.getSheetId());
    expect(ownedChart.pivotChartId).toBe(ownedChart.getId());

    // Standalone range-backed PivotChart has no PivotTable reference
    expect(ownedChart.getSourceKind()).toBe(PivotChartSourceKind.Range);
    expect(ownedChart.isLinkedToPivotTable()).toBe(false);
    expect(ownedChart.getPivotTableReference()).toBeUndefined();
    expect(ownedChart.getPivotTable()).toBeNull();

    // Verify all 73+ 1.6.3 public members are exposed on FSheetPivotChart
    const requiredMembers = [
      'unitId',
      'subUnitId',
      'pivotChartId',
      'getId',
      'getType',
      'getInfo',
      'toBuilder',
      'update',
      'getSourceKind',
      'isLinkedToPivotTable',
      'getSourceRangeInfo',
      'setSourceRange',
      'getPivotTableReference',
      'getPivotTable',
      'getFieldsConfig',
      'getSourceFieldsInfo',
      'getFieldSetting',
      'getFieldIdsByArea',
      'setFieldsConfig',
      'resetFields',
      'addField',
      'removeField',
      'updateFieldPosition',
      'updateValuePosition',
      'setFieldSetting',
      'renameField',
      'getShowDataAs',
      'setShowDataAs',
      'resetShowDataAs',
      'setLabelSort',
      'clearLabelSort',
      'setLabelManualFilter',
      'getOptions',
      'setOptions',
      'setDateFilter',
      'getValueFilter',
      'getValueFilters',
      'setValueFilter',
      'clearValueFilter',
      'setDateGroupType',
      'setCollapse',
      'setCategoryLevel',
      'getControls',
      'setType',
      'setTitle',
      'clearTitle',
      'setSubtitle',
      'clearSubtitle',
      'setLegend',
      'clearLegend',
      'setTheme',
      'clearTheme',
      'setPalette',
      'clearPalette',
      'setAppearance',
      'clearAppearance',
      'setAutoGradientFill',
      'resetAutoGradientFill',
      'setInvalidValueStrategy',
      'resetInvalidValueStrategy',
      'setControls',
      'setFieldButtonsVisible',
      'setExpandCollapseButtonsVisible',
      'setPosition',
      'setAbsolutePosition',
      'setSize',
      'bringToFront',
      'bringForward',
      'sendBackward',
      'sendToBack',
      'setZOrder',
      'remove',
      'newSlicer',
      'newTimeline',
    ] as const;
    expect(requiredMembers.length).toBeGreaterThanOrEqual(73);
    for (const member of requiredMembers) {
      expect(member in ownedChart, `Missing member ${member} on FSheetPivotChart`).toBe(true);
    }

    // Source range info & setSourceRange
    const initialSrc = ownedChart.getSourceRangeInfo();
    expect(initialSrc?.subUnitId).toBe(salesSheet.getSheetId());
    expect(initialSrc?.range).toEqual({
      startRow: 0,
      endRow: 4,
      startColumn: 0,
      endColumn: 4,
    });
    expect(
      await ownedChart.setSourceRange({
        unitId: workbook.getId(),
        subUnitId: salesSheet.getSheetId(),
        sheetName: 'Sales',
        range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 },
      })
    ).toBe(true);

    // Source fields, addField, getFieldSetting, setFieldSetting, getOptions, setOptions
    const srcFields = ownedChart.getSourceFieldsInfo();
    expect(srcFields.map((f) => f.name)).toEqual([
      'Region',
      'City',
      'OrderDate',
      'Units',
      'Revenue',
    ]);
    const regionField = srcFields[0];
    const cityField = srcFields[1];
    const dateField = srcFields[2];
    const revenueField = srcFields[4];

    await ownedChart.addField(regionField.id, PivotTableFiledAreaEnum.Row, 0);
    await ownedChart.addField(cityField.id, PivotTableFiledAreaEnum.Row, 1);
    await ownedChart.addField(revenueField.id, PivotTableFiledAreaEnum.Value, 0);

    const valFieldId = ownedChart.getFieldIdsByArea(PivotTableFiledAreaEnum.Value)[0];
    expect(ownedChart.getFieldSetting(regionField.id)?.sourceName).toBe('Region');
    expect(
      await ownedChart.setFieldSetting(valFieldId, {
        displayName: 'Total Revenue',
        subtotalType: PivotSubtotalTypeEnum.sum,
        numberFormat: '$#,##0',
        showDataAs: { type: PivotShowAsTypeEnum.normal },
      })
    ).toBe(true);
    expect(ownedChart.getFieldSetting(valFieldId)?.displayName).toBe('Total Revenue');

    expect(await ownedChart.setOptions({ showGrandTotals: false, compactLayout: true })).toBe(true);
    expect(ownedChart.getOptions()?.compactLayout).toBe(true);

    // Multi-level hierarchy SVG initially shows expanded Region / City pairs
    const expandedSvg = ownedChart.exportSvg();
    expect(expandedSvg).toContain('East / Shanghai');
    expect(expandedSvg).toContain('East / Suzhou');
    expect(expandedSvg).toContain('West / Chengdu');

    // Collapse only 'East' item -> 'East' rolls up (120 + 180 = 300), 'West / Chengdu' stays expanded
    expect(await ownedChart.setCollapse(regionField.id, true, 'East')).toBe(true);
    const eastCollapsedSvg = ownedChart.exportSvg();
    expect(eastCollapsedSvg).not.toContain('East / Shanghai');
    expect(eastCollapsedSvg).toContain('data-category="East"');
    expect(eastCollapsedSvg).toContain('West / Chengdu');
    expect(ownedChart.getInfo().config.pivotResolvedData).toEqual({
      categories: ['East', 'West / Chengdu', 'West / Chongqing'],
      series: [{ name: 'Total Revenue', values: [300, 250, 150] }],
    });

    // setCategoryLevel(regionField.id) collapses all rows to Region level
    expect(await ownedChart.setCategoryLevel(regionField.id)).toBe(true);
    const regionLevelSvg = ownedChart.exportSvg();
    expect(regionLevelSvg).not.toContain('West / Chengdu');
    expect(regionLevelSvg).toContain('East');
    expect(regionLevelSvg).toContain('West');

    // setCategoryLevel(cityField.id) expands hierarchy back through City level
    expect(await ownedChart.setCategoryLevel(cityField.id)).toBe(true);
    const reExpandedSvg = ownedChart.exportSvg();
    expect(reExpandedSvg).toContain('East / Shanghai');
    expect(reExpandedSvg).toContain('West / Chengdu');

    // setDateGroupType groups dates by Quarter when OrderDate is on Row area
    expect(
      await ownedChart.setFieldsConfig({
        row: [dateField.id],
        column: [],
        value: [revenueField.id],
      })
    ).toBe(true);
    expect(
      await ownedChart.setDateGroupType(dateField.id, PivotDateGroupFieldDateTypeEnum.Quarter)
    ).toBe(true);
    const quarterSvg = ownedChart.exportSvg();
    expect(quarterSvg).toContain('2026-Q1');
    expect(quarterSvg).toContain('2026-Q2');

    // Visual controls: setFieldButtonsVisible & setExpandCollapseButtonsVisible + source-locked toBuilder/update
    ownedChart.setFieldButtonsVisible(false).setExpandCollapseButtonsVisible(false);
    expect(ownedChart.getControls().fieldButtonsVisible).toBe(false);
    expect(ownedChart.getControls().showFieldButtons).toBe(false);
    expect(ownedChart.getControls().expandCollapseButtonsVisible).toBe(false);
    expect(ownedChart.getControls().showExpandCollapseButtons).toBe(false);

    const boundBuilder = ownedChart.toBuilder(ChartTypeString.Line);
    expect(() => boundBuilder.setSource('Sales!A1:B2')).toThrow();
    const updatedInfo = boundBuilder
      .setFieldButtonsVisible(true)
      .setTitle('Updated Line PivotChart')
      .build();
    const updatedChart = await ownedChart.update(updatedInfo);
    expect(updatedChart).toBe(ownedChart);
    expect(ownedChart.getType()).toBe(ChartTypeString.Line);
    expect(ownedChart.getTitle()).toBe('Updated Line PivotChart');
    expect(ownedChart.getControls().fieldButtonsVisible).toBe(true);

    // Pre-bound newSlicer(fieldId) and newTimeline(fieldId) on standalone FSheetPivotChart
    const boundSlicerBuilder = ownedChart.newSlicer(regionField.id);
    expect(() => boundSlicerBuilder.setTableReference({ tableId: 'tbl1' })).toThrow();
    const boundSlicer = await dashSheet.insertSlicer(
      boundSlicerBuilder.setPosition('B2').build()
    );
    expect(boundSlicer.getSource()?.pivotChartId).toBe(ownedChart.getId());

    const boundTimelineBuilder = ownedChart.newTimeline(dateField.id);
    expect(() => boundTimelineBuilder.setPivotTableReference({ pivotTableId: 'other' })).toThrow();
    const boundTimeline = await dashSheet.insertTimeline(
      boundTimelineBuilder.setPosition('B12').build()
    );
    expect(boundTimeline.getSource()?.pivotChartId).toBe(ownedChart.getId());

    // Linked FPivotTable + two linked FSheetPivotCharts sharing hierarchy collapse
    const pivotTable = await workbook.addPivotTable(
      {
        unitId: workbook.getId(),
        subUnitId: salesSheet.getSheetId(),
        sheetName: 'Sales',
        range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 },
      },
      PositionTypeEnum.Existing,
      {
        unitId: workbook.getId(),
        subUnitId: dashSheet.getSheetId(),
        sheetName: 'Dashboard',
        row: 0,
        col: 0,
      }
    );
    expect(pivotTable).toBeInstanceOf(FPivotTable);
    expect(pivotTable).toBeInstanceOf(FBase);
    expect(pivotTable!.pivotTableId).toBe(pivotTable!.getPivotTableId());
    expect(pivotTable!.unitId).toBe(workbook.getId());
    expect(pivotTable!.subUnitId).toBe(dashSheet.getSheetId());

    await pivotTable!.addField(regionField.id, PivotTableFiledAreaEnum.Row, 0);
    await pivotTable!.addField(cityField.id, PivotTableFiledAreaEnum.Row, 1);
    await pivotTable!.addField(revenueField.id, PivotTableFiledAreaEnum.Value, 0);

    const linked1 = await dashSheet.insertPivotChart(
      pivotTable!.newChart(ChartTypeString.Column).setPosition('F2').build()
    );
    const linked2 = await dashSheet.insertPivotChart(
      pivotTable!.newChart(ChartTypeString.Bar).setPosition('F18').build()
    );
    expect(linked1.isLinkedToPivotTable()).toBe(true);
    expect(linked1.getPivotTableReference()).toEqual({
      pivotTableId: pivotTable!.pivotTableId,
      subUnitId: dashSheet.getSheetId(),
    });

    // Linked PivotChart newSlicer normalizes to owner PivotTable
    const linkedSlicerInfo = linked1.newSlicer(regionField.id).setPosition('M2').build();
    expect(linkedSlicerInfo.source.pivotTableId).toBe(pivotTable!.pivotTableId);

    // Collapsing on linked1 immediately updates linked2's shared report series
    expect(linked2.exportSvg()).toContain('East / Shanghai');
    await linked1.setCollapse(regionField.id, true);
    expect(linked2.exportSvg()).not.toContain('East / Shanghai');
    expect(linked2.exportSvg()).toContain('East');

    // Removing the linked PivotTable retains getPivotTableReference() while report reads/writes degrade safely
    const expectedRef = linked1.getPivotTableReference();
    pivotTable!.remove();
    expect(linked1.getPivotTable()).toBeNull();
    expect(linked1.getPivotTableReference()).toEqual(expectedRef);
    expect(linked1.getFieldsConfig()).toBeUndefined();
    expect(await linked1.resetFields()).toBe(false);
    expect(linked1.setTheme('default')).toBe(linked1);

    univer.dispose();
  });

  it('2. supports zero-arg worksheet.newSlicer() & newTimeline() with full 18/19 builder methods + unitId, and FSheetTimeline minDate/maxDate/dateSystem', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    // Zero-arg newSlicer()
    const slicerBuilder = salesSheet.newSlicer();
    expect(slicerBuilder).toBeInstanceOf(FSheetSlicerBuilder);
    expect(slicerBuilder.unitId).toBe(workbook.getId());

    const requiredSlicerBuilderMethods = [
      'build',
      'clearStyle',
      'setAbsolutePosition',
      'setCaption',
      'setColumnCount',
      'setLockedPosition',
      'setName',
      'setPivotChart',
      'setPivotChartReference',
      'setPivotTable',
      'setPivotTableReference',
      'setPosition',
      'setRowHeight',
      'setShowCaption',
      'setSize',
      'setStartItem',
      'setStyle',
      'setTableReference',
      'setFieldId',
      'setFieldName',
    ] as const;
    for (const fn of requiredSlicerBuilderMethods) {
      expect(typeof (slicerBuilder as any)[fn], `Missing ${fn} on FSheetSlicerBuilder`).toBe(
        'function'
      );
    }

    const slicerInfo = slicerBuilder
      .setSourceRange('Sales!A1:E5')
      .setFieldName('Region')
      .setName('ZeroArgRegionSlicer')
      .setCaption('Region Filter')
      .setColumnCount(2)
      .setRowHeight(26)
      .setShowCaption(true)
      .setLockedPosition(false)
      .setStartItem(0)
      .setStyle('SlicerStyleLight1')
      .setPosition(1, 6, 0, 0)
      .setSize(240, 200)
      .build();
    const slicer = await salesSheet.insertSlicer(slicerInfo);
    expect(slicer).toBeInstanceOf(FBase);
    expect(slicer.getSettings()?.columnCount).toBe(2);
    const updatedSlicer = await slicer.update(
      slicer.toBuilder().setCaption('Updated Region').build()
    );
    expect(updatedSlicer).toBe(slicer);
    expect(slicer.getSettings()?.caption).toBe('Updated Region');

    // Zero-arg newTimeline()
    const timelineBuilder = salesSheet.newTimeline();
    expect(timelineBuilder).toBeInstanceOf(FSheetTimelineBuilder);
    expect(timelineBuilder.unitId).toBe(workbook.getId());

    const requiredTimelineBuilderMethods = [
      'build',
      'clearStyle',
      'setAbsolutePosition',
      'setCaption',
      'setLevel',
      'setName',
      'setPivotChart',
      'setPivotChartReference',
      'setPivotTable',
      'setPivotTableReference',
      'setPosition',
      'setScrollPosition',
      'setSelectionLevel',
      'setShowHeader',
      'setShowHorizontalScrollbar',
      'setShowSelectionLabel',
      'setShowTimeLevel',
      'setSize',
      'setStyle',
      'setFieldId',
      'setFieldName',
      'setLockedPosition',
      'setShowCaption',
    ] as const;
    for (const fn of requiredTimelineBuilderMethods) {
      expect(typeof (timelineBuilder as any)[fn], `Missing ${fn} on FSheetTimelineBuilder`).toBe(
        'function'
      );
    }

    const timelineInfo = timelineBuilder
      .setSourceRange('Sales!A1:E5')
      .setFieldName('OrderDate')
      .setName('ZeroArgOrderTimeline')
      .setCaption('Order Date')
      .setLevel(TimelineLevel.Month)
      .setSelectionLevel(TimelineLevel.Day)
      .setScrollPosition(46037)
      .setShowHeader(true)
      .setShowSelectionLabel(true)
      .setShowTimeLevel(true)
      .setShowHorizontalScrollbar(true)
      .setStyle('TimeSlicerStyleLight1')
      .setPosition(8, 6, 0, 0)
      .setSize(380, 140)
      .build();
    const timeline = await salesSheet.insertTimeline(timelineInfo);
    expect(timeline).toBeInstanceOf(FBase);

    const expectedMin = isoDateToExcelSerial('2026-01-15')!;
    const expectedMax = isoDateToExcelSerial('2026-06-05')!;
    expect(timeline.dateSystem).toBe(DateSystem.Date1900);
    expect(timeline.minDate).toBe(expectedMin);
    expect(timeline.maxDate).toBe(expectedMax);

    const bounds = await timeline.getDateBounds();
    expect(bounds.dateSystem).toBe(DateSystem.Date1900);
    expect(bounds.minDate).toBe(expectedMin);
    expect(bounds.maxDate).toBe(expectedMax);

    // Date1904 workbook dateSystem check
    const wb1904 = univerAPI.createWorkbook(
      createHierarchySalesWorkbookData({ id: 'wb-1904', date1904: true })
    );
    const sh1904 = wb1904.getSheetByName('Sales')!;
    const tl1904 = await sh1904.insertTimeline(
      sh1904.newTimeline('OrderDate').setSourceRange('Sales!A1:E5').build()
    );
    expect(tl1904.dateSystem).toBe(DateSystem.Date1904);
    expect(tl1904.minDate).toBe(expectedMin - 1462);
    expect(tl1904.maxDate).toBe(expectedMax - 1462);

    univer.dispose();
  });

  it('3. implements FSheetChart.getWorksheet(), Chart Sheet primary moveTo lifecycle, zero-arg sh.newChart().addRange().setPosition(1,5,0,0).build(), and FAxisThreeDChartBuilder dataPoints', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;
    const dashSheet = workbook.getSheetByName('Dashboard')!;

    // Exact fluent chain: sh.newChart().addRange('A1:D5').setPosition(1, 5, 0, 0).build()
    const quickChartInfo = salesSheet
      .newChart()
      .addRange('A1:E5')
      .setPosition(1, 5, 0, 0)
      .build();
    expect(quickChartInfo.chartType).toBe('column');
    expect(quickChartInfo.dataRange).toBe('A1:E5');

    const chart = await salesSheet.insertChart(quickChartInfo);
    expect(chart).toBeInstanceOf(FSheetChart);
    expect(chart).toBeInstanceOf(FBase);
    expect(chart.getWorksheet()?.getSheetId()).toBe(salesSheet.getSheetId());

    // Move embedded chart to Dashboard -> getWorksheet() updates to Dashboard
    await chart.moveTo(dashSheet);
    expect(chart.getWorksheet()?.getSheetId()).toBe(dashSheet.getSheetId());

    // Chart Sheet primary chart moveTo lifecycle
    const chartSheet = await workbook.insertChartSheet(
      salesSheet.newChart(ChartTypeString.Line).addRange('Sales!A1:E5').setTitle('Primary').build(),
      { name: 'ExecChartSheet' }
    );
    expect(chartSheet.getSheetType()).toBe(SheetTypes.CHART);
    const primaryChart = chartSheet.getPrimaryChart()!;
    expect(primaryChart.isPrimary()).toBe(true);
    expect(primaryChart.getWorksheet()?.getSheetId()).toBe(chartSheet.getSheetId());

    // Move embedded chart into Chart Sheet -> becomes child (isPrimary() === false)
    await chart.moveTo(chartSheet);
    expect(chart.isPrimary()).toBe(false);
    expect(chart.getWorksheet()?.getSheetId()).toBe(chartSheet.getSheetId());

    // Primary chart cannot leave while child chart remains
    await expect(primaryChart.moveTo(dashSheet)).rejects.toThrow();

    // Move child chart back out, then move primary chart out -> deletes vacated Chart Sheet
    const vacatedChartSheetId = chartSheet.getSheetId();
    await chart.moveTo(dashSheet);
    await primaryChart.moveTo(dashSheet);
    expect(primaryChart.isPrimary()).toBe(false);
    expect(primaryChart.getWorksheet()?.getSheetId()).toBe(dashSheet.getSheetId());
    expect(workbook.getSheetBySheetId(vacatedChartSheetId)).toBeNull();

    // Removed chart returns null from getWorksheet()
    await chart.remove();
    expect(chart.getWorksheet()).toBeNull();

    // FAxisThreeDChartBuilder dataPoints support in setSeriesStyle & builder options
    const threeDBuilder = salesSheet.newChart(
      ChartTypeString.Column3D
    ) as FAxisThreeDChartBuilder;
    expect(threeDBuilder).toBeInstanceOf(FAxisThreeDChartBuilder);
    const threeDInfo = threeDBuilder
      .addRange('Sales!A1:E5')
      .setSeriesStyle(0, {
        color: '#2563EB',
        fillOpacity: 0.9,
        dataPoints: {
          0: { color: '#EF4444', fillOpacity: 1 },
          2: { color: '#10B981', fillOpacity: 0.65 },
        },
      })
      .setPosition(2, 4, 4, 8)
      .build();

    expect(threeDInfo.series?.[0]?.dataPoints).toEqual({
      0: { color: '#EF4444', fillOpacity: 1 },
      2: { color: '#10B981', fillOpacity: 0.65 },
    });
    expect(threeDBuilder.getSeriesStyle(0)?.dataPoints?.[2]?.color).toBe('#10B981');

    univer.dispose();
  });

  it('4. extends FOverGridImage (@univerjs/sheets-drawing/facade) with createCommentAsync, getComments, listCommentsAsync, and snapshot round-trip persistence', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    expect(typeof FOverGridImage.prototype.createCommentAsync).toBe('function');
    expect(typeof FOverGridImage.prototype.getComments).toBe('function');
    expect(typeof FOverGridImage.prototype.listCommentsAsync).toBe('function');
    expect(typeof FSheetImageThreadCommentMixin.prototype.createCommentAsync).toBe('function');

    const onePixelPngBase64 =
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
    const sheetImage = await salesSheet
      .newOverGridImage()
      .setSource(onePixelPngBase64, ImageSourceType.BASE64)
      .setColumn(2)
      .setRow(2)
      .setWidth(180)
      .setHeight(120)
      .buildAsync();
    salesSheet.insertImages([sheetImage]);

    const images = salesSheet.getImages();
    expect(images.length).toBe(1);
    const fImage = images[0];
    expect(fImage).toBeInstanceOf(FOverGridImage);
    expect(fImage.getComments()).toEqual([]);

    // Empty comment content throws TypeError per 1.6.3 spec
    await expect(fImage.createCommentAsync('   ')).rejects.toThrow(TypeError);

    // Create plain-text and rich IDocumentBody comments anchored to drawingId
    const ok1 = await fImage.createCommentAsync('Replace placeholder product banner.', {
      id: 'cmt-img-1',
      personId: 'designer-1',
      attachments: ['asset-spec.pdf'],
      dateTime: '2026-06-10T09:30:00.000Z',
    });
    expect(ok1).toBe(true);

    const ok2 = await fImage.createCommentAsync(
      { dataStream: 'Approved for Q2 release.\r\n' },
      { id: 'cmt-img-2', personId: 'reviewer-2' }
    );
    expect(ok2).toBe(true);

    const localComments = fImage.getComments();
    expect(localComments.length).toBe(2);
    expect(localComments[0].threadId).toBe('cmt-img-1');
    expect(localComments[0].anchor).toEqual({
      kind: 'sheet-drawing',
      elementId: fImage.getId(),
    });
    expect(localComments[0].root.personId).toBe('designer-1');
    expect(localComments[0].root.text.dataStream).toBe('Replace placeholder product banner.\r\n');
    expect(localComments[0].root.attachments).toEqual(['asset-spec.pdf']);

    const syncedComments = await fImage.listCommentsAsync();
    expect(syncedComments.length).toBe(2);

    // Save workbook snapshot and reload into a brand-new Univer instance to verify persistence
    const savedSnapshot = workbook.save();
    expect(
      savedSnapshot.resources?.some((r) => r.name === YUDAO_SHEETS_DRAWING_COMMENTS)
    ).toBe(true);

    const env2 = createV3SubObjectsEnv();
    const reloadedWb = env2.univerAPI.createWorkbook(savedSnapshot);
    const reloadedSheet = reloadedWb.getSheetByName('Sales')!;
    const reloadedImage = reloadedSheet.getImageById(fImage.getId())!;
    expect(reloadedImage).not.toBeNull();
    const reloadedComments = reloadedImage.getComments();
    expect(reloadedComments.length).toBe(2);
    expect(reloadedComments[0].root.text.dataStream).toBe(
      'Replace placeholder product banner.\r\n'
    );
    expect((await reloadedImage.listCommentsAsync()).length).toBe(2);

    env2.univer.dispose();
    univer.dispose();
  });

  it('5. fires FormulaShapeResultChanged with live shape facade, shapeRef ({ unitId, subUnitId, shapeId }), result, and previousResult', () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    const events: IFormulaShapeResultChangedEventParams[] = [];
    const sub = univerAPI.addEvent(univerAPI.Event.FormulaShapeResultChanged, (payload) => {
      events.push(payload);
    });

    const shape = salesSheet.insertShape({
      id: 'kpi-formula-shape',
      shapeType: ShapeTypeEnum.RoundRect,
      left: 320,
      top: 40,
      width: 200,
      height: 80,
      formula: '=SUM(E2:E5)',
    })!;
    expect(shape).not.toBeNull();
    expect(shape.isFormulaShape()).toBe(true);

    // Initial formula evaluation event
    expect(events.length).toBe(1);
    expect(events[0].shape.getId()).toBe('kpi-formula-shape');
    expect(events[0].shapeRef).toEqual({
      unitId: workbook.getId(),
      subUnitId: salesSheet.getSheetId(),
      shapeId: 'kpi-formula-shape',
    });
    expect(events[0].previousResult).toEqual({
      status: FormulaShapeResultStatus.EMPTY,
      value: null,
      displayText: '',
    });
    expect(events[0].result).toEqual({
      status: FormulaShapeResultStatus.SUCCESS,
      value: 700,
      displayText: '700',
    });

    // Update referenced cell E2 from 120 -> 220 -> sum becomes 800
    salesSheet.getRange('E2').setValue(220);
    expect(events.length).toBe(2);
    expect(events[1].shapeRef).toEqual({
      unitId: workbook.getId(),
      subUnitId: salesSheet.getSheetId(),
      shapeId: 'kpi-formula-shape',
    });
    expect(events[1].previousResult).toEqual({
      status: FormulaShapeResultStatus.SUCCESS,
      value: 700,
      displayText: '700',
    });
    expect(events[1].result).toEqual({
      status: FormulaShapeResultStatus.SUCCESS,
      value: 800,
      displayText: '800',
    });

    // Update number format on Formula Shape -> displayText changes to '$800.00'
    shape.setFormulaNumberFormat('$#,##0.00');
    expect(events.length).toBe(3);
    expect(events[2].previousResult.displayText).toBe('800');
    expect(events[2].result.displayText).toBe('$800.00');
    expect(events[2].result.value).toBe(800);
    expect(events[2].result.status).toBe(FormulaShapeResultStatus.SUCCESS);

    sub.dispose();
    univer.dispose();
  });

  it('6. supports partial-area PivotChart resetFields(area), multi-range chart builder addRange/setRange/setDataSource, and 3D builder constructor/allSeries dataPoints', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    const pc = await salesSheet.insertPivotChart(
      salesSheet.newPivotChart().setSource('Sales!A1:E5').setPosition(2, 6, 0, 0).build()
    );
    const fields = pc.getSourceFieldsInfo();
    await pc.addField(fields[0].id, PivotTableFiledAreaEnum.Row, 0);
    await pc.addField(fields[1].id, PivotTableFiledAreaEnum.Column, 0);
    await pc.addField(fields[4].id, PivotTableFiledAreaEnum.Value, 0);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Column).length).toBe(1);

    // Partial area reset clears only Column area while preserving Row & Value
    expect(await pc.resetFields(PivotTableFiledAreaEnum.Column)).toBe(true);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Column)).toEqual([]);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Row).length).toBe(1);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Value).length).toBe(1);

    // Full reset clears all areas
    expect(await pc.resetFields()).toBe(true);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Row)).toEqual([]);
    expect(pc.getFieldIdsByArea(PivotTableFiledAreaEnum.Value)).toEqual([]);

    // Multi-call addRange separating category range & value range, plus setRange / setDataSource
    const multiRangeInfo = salesSheet
      .newChart()
      .addRange('A1:A5')
      .addRange('D1:E5')
      .setPosition(3, 7, 2, 4)
      .build();
    expect(multiRangeInfo.categoryRange).toBe('A2:A5');
    expect(multiRangeInfo.valueRange).toBe('D2:E5');

    const fRange = salesSheet.getRange('A1:E5');
    const fromFRangeInfo = salesSheet.newChart().setRange(fRange).setPosition('H2').build();
    expect(fromFRangeInfo.dataRange).toBe('A1:E5');

    const fromDataSourceInfo = salesSheet
      .newChart()
      .setDataSource({ range: 'A1:E5', hasHeader: true })
      .build();
    expect(fromDataSourceInfo.dataRange).toBe('A1:E5');

    // FAxisThreeDChartBuilder constructor options + setAllSeriesStyle dataPoints merging & clearSeriesStyle
    const direct3d = new FAxisThreeDChartBuilder(
      ChartTypeString.Bar3D,
      undefined,
      salesSheet.getSheetId(),
      undefined,
      {
        seriesStyle: {
          fillOpacity: 0.75,
          dataPoints: { 1: { color: '#F59E0B', fillOpacity: 0.8 } },
        },
        seriesStyles: {
          0: { dataPoints: { 3: { color: '#8B5CF6', fillOpacity: 0.95 } } },
        },
      }
    );
    const built3d = direct3d.addRange('A1:E5').build();
    expect(built3d.series?.[0]?.dataPoints).toEqual({
      1: { color: '#F59E0B', fillOpacity: 0.8 },
      3: { color: '#8B5CF6', fillOpacity: 0.95 },
    });
    direct3d.clearSeriesStyle(0);
    expect(direct3d.getSeriesStyle(0)).toBeUndefined();

    univer.dispose();
  });

  it('7. enforces source-locking on slicer.toBuilder() / timeline.toBuilder(), supports timeline.setDateRange(undefined), and isolates comments per image drawingId', async () => {
    const { univer, univerAPI } = createV3SubObjectsEnv();
    const workbook = univerAPI.createWorkbook(createHierarchySalesWorkbookData());
    const salesSheet = workbook.getSheetByName('Sales')!;

    const slicer = await salesSheet.insertSlicer(
      salesSheet.newSlicer().setSourceRange('Sales!A1:E5').setFieldName('City').build()
    );
    const lockedSlicerBuilder = slicer.toBuilder();
    expect(() => lockedSlicerBuilder.setTableReference({ tableId: 't1' })).toThrow();
    expect(() => lockedSlicerBuilder.setPivotTableReference({ pivotTableId: 'p1' })).toThrow();

    const timeline = await salesSheet.insertTimeline(
      salesSheet.newTimeline().setSourceRange('Sales!A1:E5').setFieldName('OrderDate').build()
    );
    const lockedTimelineBuilder = timeline.toBuilder();
    expect(() => lockedTimelineBuilder.setPivotTableReference({ pivotTableId: 'p1' })).toThrow();
    expect(() => lockedTimelineBuilder.setPivotChartReference({ pivotChartId: 'c1' })).toThrow();

    const jan15 = isoDateToExcelSerial('2026-01-15')!;
    const mar01 = isoDateToExcelSerial('2026-03-01')!;
    expect(await timeline.setDateRange({ startDate: jan15, endDate: mar01 })).toBe(true);
    expect(timeline.getDateRange()).toEqual(
      expect.objectContaining({ startDate: jan15, endDate: mar01 })
    );
    expect(await timeline.setDateRange(undefined)).toBe(true);
    expect(timeline.getDateRange()).toBeUndefined();

    // Two distinct FOverGridImage instances keep isolated comment threads keyed by drawingId
    const onePx =
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
    const imgA = await salesSheet
      .newOverGridImage()
      .setSource(onePx, ImageSourceType.BASE64)
      .setColumn(1)
      .setRow(10)
      .setWidth(100)
      .setHeight(80)
      .buildAsync();
    const imgB = await salesSheet
      .newOverGridImage()
      .setSource(onePx, ImageSourceType.BASE64)
      .setColumn(4)
      .setRow(10)
      .setWidth(100)
      .setHeight(80)
      .buildAsync();
    salesSheet.insertImages([imgA, imgB]);

    const fImgA = salesSheet.getImageById(imgA.drawingId)!;
    const fImgB = salesSheet.getImageById(imgB.drawingId)!;
    await fImgA.createCommentAsync('Only for Image A');
    expect(fImgA.getComments().length).toBe(1);
    expect(fImgB.getComments().length).toBe(0);

    // FSheetChart V3 members: unitId, subUnitId, chartId, getRange(), setHeader()
    const sheetChart = await salesSheet.insertChart(
      salesSheet
        .newChart(ChartTypeString.Column)
        .setSource('Sales!A1:B5')
        .setTitle('Sales Chart')
        .build()
    );
    expect(sheetChart.unitId).toBe(workbook.getId());
    expect(sheetChart.subUnitId).toBe(salesSheet.getSheetId());
    expect(sheetChart.chartId).toBe(sheetChart.getId());
    sheetChart.setHeader({ 0: 'Region Name', 1: 'City Name' });
    const rangeSpec = sheetChart.getRange();
    expect(rangeSpec?.rangeInfo.unitId).toBe(workbook.getId());
    expect(rangeSpec?.rangeInfo.subUnitId).toBe(salesSheet.getSheetId());
    expect(rangeSpec?.rangeInfo.range).toEqual({
      startRow: 0,
      endRow: 4,
      startColumn: 0,
      endColumn: 1,
    });
    expect(rangeSpec?.header?.titles).toEqual({ 0: 'Region Name', 1: 'City Name' });

    univer.dispose();
  });
});
