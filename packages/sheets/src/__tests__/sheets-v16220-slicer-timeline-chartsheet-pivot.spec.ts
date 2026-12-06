import {
  CellValueType,
  type IWorkbookData,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import {
  FChart,
  FChartBuilder,
  FPivotTable,
  FSheetPivotChart,
  FSheetShape,
  FSheetSlicer,
  FSheetSlicerBuilder,
  FSheetTimeline,
  FSheetTimelineBuilder,
  FSparklineGroup,
} from '../facade';
import {
  buildChartSheetWorksheetData,
  buildPivotTableSheetData,
  buildXlsxChartPartXmlWithResult,
  exportXlsxBytes,
  getCellYudaoMeta,
  parseXlsxBytesToWorkbookData,
  parseXlsxChartPart,
  renderSheetChartSvg,
  resolveSheetChartData,
  UniverSheetsExtPlugin,
  YUDAO_SHEETS_NAMED_FUNCTIONS,
  YUDAO_SHEETS_SLICERS,
  YUDAO_SHEETS_SPARKLINES,
  YUDAO_SHEETS_TIMELINES,
} from '../index';

function extractStoreZipEntries(zipBytes: Uint8Array): Record<string, string> {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder();
  const out: Record<string, string> = {};
  let pos = 0;
  while (pos + 30 <= zipBytes.byteLength) {
    const sig = view.getUint32(pos, true);
    if (sig !== 0x04034b50) break;
    const compSize = view.getUint32(pos + 18, true);
    const nameLen = view.getUint16(pos + 26, true);
    const extraLen = view.getUint16(pos + 28, true);
    const name = decoder.decode(zipBytes.subarray(pos + 30, pos + 30 + nameLen));
    const dataStart = pos + 30 + nameLen + extraLen;
    if (name.endsWith('.xml') || name.endsWith('.rels')) {
      out[name] = decoder.decode(zipBytes.subarray(dataStart, dataStart + compSize));
    }
    pos = dataStart + compSize;
  }
  return out;
}

function createV16220Env() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function createSalesAnalyticsWorkbookData(): Partial<IWorkbookData> {
  return {
    id: 'wb-v16220-sales',
    name: 'Enterprise Sales Analytics',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'SalesData',
        rowCount: 40,
        columnCount: 12,
        cellData: {
          0: {
            0: { v: 'Region', t: CellValueType.STRING },
            1: { v: 'City', t: CellValueType.STRING },
            2: { v: 'Quarter', t: CellValueType.STRING },
            3: { v: 'OrderDate', t: CellValueType.STRING },
            4: { v: 'Revenue', t: CellValueType.NUMBER },
          },
          1: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'Shanghai', t: CellValueType.STRING },
            2: { v: 'Q1', t: CellValueType.STRING },
            3: { v: '2026-01-15', t: CellValueType.STRING },
            4: { v: 100, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: 'East', t: CellValueType.STRING },
            1: { v: 'Hangzhou', t: CellValueType.STRING },
            2: { v: 'Q2', t: CellValueType.STRING },
            3: { v: '2026-04-20', t: CellValueType.STRING },
            4: { v: 1000, t: CellValueType.NUMBER },
          },
          3: {
            0: { v: 'South', t: CellValueType.STRING },
            1: { v: 'Shenzhen', t: CellValueType.STRING },
            2: { v: 'Q1', t: CellValueType.STRING },
            3: { v: '2026-02-10', t: CellValueType.STRING },
            4: { v: 10000, t: CellValueType.NUMBER },
          },
          4: {
            0: { v: 'South', t: CellValueType.STRING },
            1: { v: 'Guangzhou', t: CellValueType.STRING },
            2: { v: 'Q2', t: CellValueType.STRING },
            3: { v: '2026-05-18', t: CellValueType.STRING },
            4: { v: 500, t: CellValueType.NUMBER },
          },
          5: {
            0: { v: 'North', t: CellValueType.STRING },
            1: { v: 'Beijing', t: CellValueType.STRING },
            2: { v: 'Q3', t: CellValueType.STRING },
            3: { v: '2026-08-09', t: CellValueType.STRING },
            4: { v: 2000, t: CellValueType.NUMBER },
          },
          6: {
            0: { v: 'West', t: CellValueType.STRING },
            1: { v: 'Chengdu', t: CellValueType.STRING },
            2: { v: 'Q4', t: CellValueType.STRING },
            3: { v: '2025-11-25', t: CellValueType.STRING },
            4: { v: 400, t: CellValueType.NUMBER },
          },
        },
      } as any,
    },
  };
}

describe('v1.6.220 First-Class Slicer, Timeline, Chart Facade, ChartSheet Round-Trip & Pivot ShowValuesAs', () => {
  it('1. supports FSheetSlicer & FSheetSlicerBuilder (getItems pagination/search, include/exclude filtering, clearFilter, update & remove)', () => {
    const { univer, univerAPI } = createV16220Env();
    const wb = univerAPI.createEnterpriseWorkbook(createSalesAnalyticsWorkbookData());

    wb.registerStructuredTable({
      id: 'tbl_sales',
      name: 'SalesTable',
      sheetId: 's1',
      range: 'A1:E7',
      hasHeader: true,
      hasTotalsRow: false,
      columns: ['Region', 'City', 'Quarter', 'OrderDate', 'Revenue'],
    });

    const builder = wb.newSlicer();
    expect(builder).toBeInstanceOf(FSheetSlicerBuilder);

    const slicer = builder
      .setId('slicer_city')
      .setTitle('City Slicer')
      .setTableId('tbl_sales')
      .setFieldName('City')
      .setPosition(480, 32, 240, 180)
      .setColumns(2)
      .setSelectionMode('include')
      .insert();

    expect(slicer).toBeInstanceOf(FSheetSlicer);
    expect(slicer.getId()).toBe('slicer_city');
    expect(slicer.getTitle()).toBe('City Slicer');
    expect(slicer.getFieldColumn()).toBe(1);
    expect(slicer.getConfig().columns).toBe(2);
    expect(wb.getSlicers('s1')).toHaveLength(1);
    expect(wb.getSlicerById('slicer_city')?.getTitle()).toBe('City Slicer');

    // Pagination & case-insensitive search in `getItems`
    const page1 = slicer.getItems({ start: 0, count: 3 });
    expect(page1.total).toBe(6);
    expect(page1.items).toHaveLength(3);
    expect(page1.items.map((i) => i.value)).toEqual(['Shanghai', 'Hangzhou', 'Shenzhen']);
    expect(page1.items.every((i) => i.selected && i.count === 1)).toBe(true);

    const page2 = slicer.getItems({ start: 3, count: 5 });
    expect(page2.total).toBe(6);
    expect(page2.items.map((i) => i.value)).toEqual(['Guangzhou', 'Beijing', 'Chengdu']);

    const zhouSearch = slicer.getItems({ search: 'zhou' });
    expect(zhouSearch.total).toBe(2);
    expect(zhouSearch.items.map((i) => i.value)).toEqual(['Hangzhou', 'Guangzhou']);

    // `include` mode: only Shanghai (row 1) & Shenzhen (row 3) stay visible
    expect(slicer.setSelection({ mode: 'include', values: ['Shanghai', 'Shenzhen'] })).toBe(true);
    let snap = wb.save();
    expect(snap.sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(snap.sheets.s1.rowData?.[2]?.hd).toBe(1);
    expect(snap.sheets.s1.rowData?.[3]?.hd ?? 0).toBe(0);
    expect(snap.sheets.s1.rowData?.[4]?.hd).toBe(1);
    expect(snap.sheets.s1.rowData?.[5]?.hd).toBe(1);
    expect(snap.sheets.s1.rowData?.[6]?.hd).toBe(1);

    // `exclude` mode: hide only Beijing (row 5) & Chengdu (row 6), keep rows 1..4 visible
    expect(slicer.setSelection({ mode: 'exclude', values: ['Beijing', 'Chengdu'] })).toBe(true);
    expect(slicer.getConfig().selectionMode).toBe('exclude');
    const afterExcludeItems = slicer.getItems();
    expect(afterExcludeItems.items.find((i) => i.value === 'Beijing')?.selected).toBe(false);
    expect(afterExcludeItems.items.find((i) => i.value === 'Shanghai')?.selected).toBe(true);

    snap = wb.save();
    expect(snap.sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(snap.sheets.s1.rowData?.[2]?.hd ?? 0).toBe(0);
    expect(snap.sheets.s1.rowData?.[5]?.hd).toBe(1);
    expect(snap.sheets.s1.rowData?.[6]?.hd).toBe(1);

    // `clearFilter` restores all rows
    expect(slicer.clearFilter()).toBe(true);
    snap = wb.save();
    for (let r = 1; r <= 6; r++) {
      expect(snap.sheets.s1.rowData?.[r]?.hd ?? 0).toBe(0);
    }

    expect(slicer.setPosition(500, 48, 260, 200)).toBe(true);
    expect(slicer.getConfig().width).toBe(260);
    expect(slicer.update({ title: 'Updated City Filter' })).toBe(true);
    expect(slicer.getTitle()).toBe('Updated City Filter');

    expect(slicer.remove()).toBe(true);
    expect(wb.getSlicers()).toHaveLength(0);

    univer.dispose();
  });

  it('2. supports FSheetTimeline & FSheetTimelineBuilder (YEAR/QUARTER/MONTH/DAY buckets, setRange, clearFilter & linked Pivot refresh)', () => {
    const { univer, univerAPI } = createV16220Env();
    const wb = univerAPI.createEnterpriseWorkbook(createSalesAnalyticsWorkbookData());

    expect(
      wb.generatePivotTable({
        id: 'piv_region',
        sourceSheetId: 's1',
        sourceRange: 'A1:E7',
        targetSheetId: 's_piv',
        rowDimCols: [0],
        colDimCols: [],
        valueCol: 4,
        aggFunc: 'SUM',
      })
    ).toBe(true);

    const tlBuilder = wb.newTimeline();
    expect(tlBuilder).toBeInstanceOf(FSheetTimelineBuilder);

    const timeline = tlBuilder
      .setId('tl_order_date')
      .setTitle('Order Timeline')
      .setPivotId('piv_region')
      .setDateFieldName('OrderDate')
      .setGranularity('YEAR')
      .setPosition(480, 240, 300, 116)
      .insert();

    expect(timeline).toBeInstanceOf(FSheetTimeline);
    expect(timeline.getId()).toBe('tl_order_date');
    expect(timeline.getGranularity()).toBe('YEAR');
    expect(wb.getTimelines('s1')).toHaveLength(1);
    expect(wb.getTimelineById('tl_order_date')?.getId()).toBe('tl_order_date');

    // YEAR buckets: 2025 (1 record) and 2026 (5 records)
    const yearBuckets = timeline.getBuckets();
    expect(yearBuckets.map((b) => ({ key: b.key, count: b.recordCount }))).toEqual([
      { key: '2025', count: 1 },
      { key: '2026', count: 5 },
    ]);

    // Switch to QUARTER granularity
    expect(timeline.setGranularity('QUARTER')).toBe(true);
    expect(timeline.getGranularity()).toBe('QUARTER');
    const quarterBuckets = timeline.getBuckets();
    expect(quarterBuckets.map((b) => b.key)).toEqual([
      '2025-Q4',
      '2026-Q1',
      '2026-Q2',
      '2026-Q3',
    ]);
    expect(quarterBuckets.find((b) => b.key === '2026-Q1')?.recordCount).toBe(2);

    // Switch to MONTH granularity
    expect(timeline.setGranularity('MONTH')).toBe(true);
    expect(timeline.getBuckets().map((b) => b.key)).toEqual([
      '2025-11',
      '2026-01',
      '2026-02',
      '2026-04',
      '2026-05',
      '2026-08',
    ]);

    // Switch to DAY granularity
    expect(timeline.setGranularity('DAY')).toBe(true);
    expect(timeline.getBuckets()).toHaveLength(6);

    // Filter to Q1 2026 (`2026-01-01` .. `2026-03-31`) -> only rows 1 (East 100) & 3 (South 10000) remain visible
    expect(timeline.setGranularity('QUARTER')).toBe(true);
    expect(timeline.setRange('2026-01-01', '2026-03-31')).toBe(true);
    expect(timeline.getRange().startIso).toBe('2026-01-01');
    expect(timeline.getRange().endIso).toBe('2026-03-31');

    const activeQBuckets = timeline.getBuckets();
    expect(activeQBuckets.find((b) => b.key === '2026-Q1')?.active).toBe(true);
    expect(activeQBuckets.find((b) => b.key === '2026-Q2')?.active).toBe(false);

    const filteredSnap = wb.save();
    expect(filteredSnap.sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(filteredSnap.sheets.s1.rowData?.[2]?.hd).toBe(1);
    expect(filteredSnap.sheets.s1.rowData?.[3]?.hd ?? 0).toBe(0);
    expect(filteredSnap.sheets.s1.rowData?.[6]?.hd).toBe(1);

    // Linked PivotTable (`s_piv`) automatically recomputes from visible rows (100 + 10000 = 10100)
    const pivCells = filteredSnap.sheets.s_piv.cellData ?? {};
    const flatVals = Object.values(pivCells).flatMap((r) =>
      Object.values((r ?? {}) as Record<string, any>).map((c) => c?.v)
    );
    expect(flatVals).toContain(10100);

    // `clearFilter` restores all rows
    expect(timeline.clearFilter()).toBe(true);
    expect(timeline.getRange().startDate).toBeUndefined();
    const restoredSnap = wb.save();
    expect(restoredSnap.sheets.s1.rowData?.[2]?.hd ?? 0).toBe(0);
    expect(restoredSnap.sheets.s1.rowData?.[6]?.hd ?? 0).toBe(0);

    expect(timeline.remove()).toBe(true);
    expect(wb.getTimelines()).toHaveLength(0);

    univer.dispose();
  });

  it('3. supports FChart / FChartBuilder, logarithmic axis (<c:logBase>), multi-level category brackets, and standalone <chartsheet> + Slicer/Timeline/NamedFunction .xlsx round-trip', async () => {
    const { univer, univerAPI } = createV16220Env();
    const wb = univerAPI.createEnterpriseWorkbook(createSalesAnalyticsWorkbookData());

    // Register Slicer, Timeline, and Named Function on the workbook
    wb.newSlicer()
      .setId('sl_region')
      .setTitle('Region Filter')
      .setSourceRange('A1:E7')
      .setFieldName('Region')
      .setSelectionMode('include')
      .setSelectedValues(['East', 'South'])
      .insert();

    wb.newTimeline()
      .setId('tl_quarter')
      .setTitle('Quarter Filter')
      .setSourceRange('A1:E7')
      .setDateFieldName('OrderDate')
      .setGranularity('QUARTER')
      .setDateRange('2026-01-01', '2026-06-30')
      .insert();

    wb.registerNamedFunction({
      name: 'NET_MARGIN',
      params: ['rev', 'cost'],
      bodyExpr: '(rev - cost) / rev',
      description: 'Computes net margin ratio',
    });

    // Floating chart with logarithmic axis (`valueAxisScale: 'log'`, base 10) and multi-level categories (`A2:B5`)
    const chartBuilder = wb.newChart();
    expect(chartBuilder).toBeInstanceOf(FChartBuilder);

    const floatingChart = chartBuilder
      .setId('ch_multi_log')
      .setTitle('Regional City Revenue (Log10)')
      .setChartType('column')
      .setDataRange({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 })
      .setCategoryRange('A2:B5')
      .setValueRange('E2:E5')
      .setLogAxis(true, 10)
      .setMultiLevelCategory(true)
      .setThreeD({ rotX: 15, rotY: 20 })
      .setPosition(500, 30, 420, 260)
      .insert();

    expect(floatingChart).toBeInstanceOf(FChart);
    expect(floatingChart.getConfig().valueAxisScale).toBe('log');
    expect(floatingChart.getConfig().valueAxisLogBase).toBe(10);
    expect(floatingChart.getConfig().multiLevelCategories).toBe(true);
    expect(wb.getChartById('ch_multi_log')?.getTitle()).toBe('Regional City Revenue (Log10)');

    // Verify `resolveSheetChartData` & `renderSheetChartSvg` multi-level brackets + log ticks
    const resolved = resolveSheetChartData(
      wb.save().sheets.s1,
      { ...floatingChart.getConfig(), plotVisibleOnly: false },
      wb.save()
    );
    expect(resolved.categoryGroups).toEqual([
      { label: 'East', startIndex: 0, endIndex: 1, children: ['Shanghai', 'Hangzhou'] },
      { label: 'South', startIndex: 2, endIndex: 3, children: ['Shenzhen', 'Guangzhou'] },
    ]);

    const svg = floatingChart.exportSvg();
    expect(svg).toContain('data-y-scale="log"');
    expect(svg).toContain('data-log-base="10"');
    expect(svg).toContain('data-log-ticks="true"');
    expect(svg).toContain('data-multi-level-axis="true"');
    expect(svg).toContain('data-parent-category="East"');
    expect(svg).toContain('data-parent-category="South"');

    // Verify OOXML `<c:scaling><c:logBase val="10"/></c:scaling>` bidirectional export & import
    const ooxmlRes = buildXlsxChartPartXmlWithResult(
      floatingChart.getConfig(),
      wb.save().sheets.s1,
      wb.save()
    );
    expect(ooxmlRes.ok).toBe(true);
    if (ooxmlRes.ok) {
      expect(ooxmlRes.xml).toContain('<c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling>');
      expect(ooxmlRes.xml).toContain('<c:multiLvlStrRef>');
      const parsedChart = parseXlsxChartPart(ooxmlRes.xml);
      expect(parsedChart?.valueAxisScale).toBe('log');
      expect(parsedChart?.valueAxisLogBase).toBe(10);
      expect(parsedChart?.multiLevelCategories).toBe(true);
    }

    // Insert a standalone Chart Sheet via `FChartBuilder.insertAsChartSheet`
    const standaloneChart = wb
      .newChart()
      .setId('ch_standalone')
      .setTitle('Standalone Log Revenue Sheet')
      .setChartType('line')
      .setSourceSheetId('s1')
      .setCategoryRange("'SalesData'!A2:B5")
      .setValueRange("'SalesData'!E2:E5")
      .setLogAxis(true, 10)
      .setMultiLevelCategory(true)
      .insertAsChartSheet('RevenueChartTab');

    expect(standaloneChart.getConfig().isChartSheet).toBe(true);
    const csSheetId = standaloneChart.getChartSheetId()!;
    expect(csSheetId).toBeTruthy();
    expect(wb.save().sheets[csSheetId]?.custom).toMatchObject({
      isChartSheet: true,
      chartId: 'ch_standalone',
    });

    // Export `.xlsx` and verify `<chartsheet>` (`xl/chartsheets/sheet2.xml`) + custom metadata
    const xlsxBytes = exportXlsxBytes(wb.save());
    const zipEntries = extractStoreZipEntries(xlsxBytes);
    expect(zipEntries['xl/chartsheets/sheet2.xml']).toContain('<chartsheet ');
    expect(zipEntries['xl/_rels/workbook.xml.rels']).toContain('/relationships/chartsheet');
    expect(zipEntries['[Content_Types].xml']).toContain(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml'
    );

    // Round-trip via `parseXlsxBytesToWorkbookData`
    const imported = (await parseXlsxBytesToWorkbookData(xlsxBytes)) as IWorkbookData &
      Record<string, any>;
    expect(imported.sheetOrder).toHaveLength(2);
    const importedCsId = imported.sheetOrder[1];
    expect(imported.sheets[importedCsId]?.name).toBe('RevenueChartTab');
    expect((imported.sheets[importedCsId]?.custom as any)?.isChartSheet).toBe(true);

    const roundTripCsChart = imported.__templateMetadata?.charts?.find(
      (c: any) => c.id === 'ch_standalone'
    );
    expect(roundTripCsChart).toBeDefined();
    expect(roundTripCsChart.isChartSheet).toBe(true);
    expect(roundTripCsChart.chartType).toBe('line');
    expect(roundTripCsChart.valueAxisScale).toBe('log');
    expect(roundTripCsChart.valueAxisLogBase).toBe(10);
    expect(roundTripCsChart.multiLevelCategories).toBe(true);
    expect(roundTripCsChart.sourceSheetId).toBe('sheet-1');

    // Verify Slicer, Timeline, and Named Functions round-tripped in `resources` and `__templateMetadata`
    expect(imported.resources?.some((r) => r.name === YUDAO_SHEETS_SLICERS)).toBe(true);
    expect(imported.resources?.some((r) => r.name === YUDAO_SHEETS_TIMELINES)).toBe(true);
    expect(imported.resources?.some((r) => r.name === YUDAO_SHEETS_NAMED_FUNCTIONS)).toBe(true);
    expect(imported.__templateMetadata?.slicers?.[0]).toMatchObject({
      id: 'sl_region',
      sheetId: 'sheet-1',
      selectedValues: ['East', 'South'],
    });
    expect(imported.__templateMetadata?.timelines?.[0]).toMatchObject({
      id: 'tl_quarter',
      sheetId: 'sheet-1',
      granularity: 'quarter',
      startDate: '2026-01-01',
      endDate: '2026-06-30',
    });
    expect(imported.__templateMetadata?.namedFunctions?.[0]).toMatchObject({
      name: 'NET_MARGIN',
      params: ['rev', 'cost'],
    });

    // Also verify standalone `buildChartSheetWorksheetData` snapshot round-trip without live Univer
    const rawDirectSnap: IWorkbookData = {
      id: 'wb-direct-cs',
      name: 'Direct ChartSheet',
      appVersion: '1.6.220',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['data-tab', 'cs-tab'],
      sheets: {
        'data-tab': createSalesAnalyticsWorkbookData().sheets!.s1 as any,
        'cs-tab': buildChartSheetWorksheetData('cs-tab', 'StandaloneBar', {
          id: 'c_direct',
          sheetId: 'cs-tab',
          sourceSheetId: 'data-tab',
          isChartSheet: true,
          title: 'Direct Bar ChartSheet',
          chartType: 'bar',
          categoryRange: "'SalesData'!A2:A5",
          valueRange: "'SalesData'!E2:E5",
          valueAxisScale: 'log',
          valueAxisLogBase: 2,
          left: 24,
          top: 24,
          width: 640,
          height: 380,
        }) as any,
      },
    };
    const directRoundTrip = (await parseXlsxBytesToWorkbookData(
      exportXlsxBytes(rawDirectSnap)
    )) as any;
    expect(directRoundTrip.sheets['sheet-2']?.custom?.isChartSheet).toBe(true);
    expect(directRoundTrip.__templateMetadata?.charts?.[0]?.valueAxisLogBase).toBe(2);

    univer.dispose();
  });

  it('4. computes PivotTable showValuesAs (percentOfGrandTotal, percentOfRowTotal, percentOfColumnTotal, runningTotal, rankAsc, rankDesc, diffFromPrev) and calculatedItems', () => {
    const srcSheet = {
      id: 'src',
      name: 'PivotSrc',
      cellData: {
        0: {
          0: { v: 'Region', t: CellValueType.STRING },
          1: { v: 'Quarter', t: CellValueType.STRING },
          2: { v: 'Amount', t: CellValueType.STRING },
        },
        1: { 0: { v: 'East' }, 1: { v: 'Q1' }, 2: { v: 100 } },
        2: { 0: { v: 'East' }, 1: { v: 'Q2' }, 2: { v: 300 } },
        3: { 0: { v: 'South' }, 1: { v: 'Q1' }, 2: { v: 200 } },
        4: { 0: { v: 'South' }, 1: { v: 'Q2' }, 2: { v: 400 } },
        5: { 0: { v: 'North' }, 1: { v: 'Q1' }, 2: { v: 50 } },
        6: { 0: { v: 'North' }, 1: { v: 'Q2' }, 2: { v: 150 } },
      },
    };

    // 4a. `percentOfGrandTotal`, `percentOfRowTotal`, `percentOfColumnTotal` with `0.00%` number format
    // Layout: row 0 = banner, row 1 = column headers, rows 2..4 = East / South / North, row 5 = Grand Total
    // East: Q1=100, Q2=300 (Row=400); South: Q1=200, Q2=400 (Row=600); North: Q1=50, Q2=150 (Row=200); Grand=1200
    const pctGrandSheet = buildPivotTableSheetData(srcSheet, {
      rowFields: ['Region'],
      columnFields: ['Quarter'],
      valueFields: [{ field: 'Amount', aggFunc: 'SUM', showValuesAs: 'percentOfGrandTotal' }],
    });
    expect(pctGrandSheet.cellData?.[2]?.[1]?.v).toBeCloseTo(100 / 1200, 4);
    expect((pctGrandSheet.cellData?.[2]?.[1]?.s as any)?.n?.pattern).toBe('0.00%');
    expect(pctGrandSheet.cellData?.[5]?.[3]?.v).toBeCloseTo(1, 4);

    const pctRowSheet = buildPivotTableSheetData(srcSheet, {
      rowFields: ['Region'],
      columnFields: ['Quarter'],
      valueFields: [{ field: 'Amount', aggFunc: 'SUM', showValuesAs: 'percentOfRowTotal' }],
    });
    // East (row 2): Q1 / East Total = 100 / 400 = 0.25; Q2 / East Total = 300 / 400 = 0.75
    expect(pctRowSheet.cellData?.[2]?.[1]?.v).toBeCloseTo(0.25, 4);
    expect(pctRowSheet.cellData?.[2]?.[2]?.v).toBeCloseTo(0.75, 4);
    expect(pctRowSheet.cellData?.[2]?.[3]?.v).toBeCloseTo(1, 4);

    const pctColSheet = buildPivotTableSheetData(srcSheet, {
      rowFields: ['Region'],
      columnFields: ['Quarter'],
      valueFields: [{ field: 'Amount', aggFunc: 'SUM', showValuesAs: 'percentOfColumnTotal' }],
    });
    // Q1 column total = 100 + 200 + 50 = 350 -> South (row 3) Q1 = 200 / 350
    expect(pctColSheet.cellData?.[3]?.[1]?.v).toBeCloseTo(200 / 350, 4);
    expect(pctColSheet.cellData?.[5]?.[1]?.v).toBeCloseTo(1, 4);

    // 4b. Multi-value fields in single PivotTable: normal + runningTotal + rankDesc + rankAsc + diffFromPrev
    const multiShowAsSheet = buildPivotTableSheetData(srcSheet, {
      rowFields: ['Region'],
      valueFields: [
        { field: 'Amount', aggFunc: 'SUM', name: 'Total', showValuesAs: 'normal' },
        { field: 'Amount', aggFunc: 'SUM', name: 'Running', showValuesAs: 'runningTotal' },
        { field: 'Amount', aggFunc: 'SUM', name: 'RankDesc', showValuesAs: 'rankDesc' },
        { field: 'Amount', aggFunc: 'SUM', name: 'RankAsc', showValuesAs: 'rankAsc' },
        { field: 'Amount', aggFunc: 'SUM', name: 'DiffPrev', showValuesAs: 'diffFromPrev' },
      ],
    });
    // Body rows 2, 3, 4: East (400), South (600), North (200)
    expect(multiShowAsSheet.cellData?.[2]?.[1]?.v).toBe(400);
    expect(multiShowAsSheet.cellData?.[3]?.[1]?.v).toBe(600);
    expect(multiShowAsSheet.cellData?.[4]?.[1]?.v).toBe(200);

    // Running Total: 400 -> 1000 -> 1200
    expect(multiShowAsSheet.cellData?.[2]?.[2]?.v).toBe(400);
    expect(multiShowAsSheet.cellData?.[3]?.[2]?.v).toBe(1000);
    expect(multiShowAsSheet.cellData?.[4]?.[2]?.v).toBe(1200);

    // Rank Desc: South(600)=1, East(400)=2, North(200)=3
    expect(multiShowAsSheet.cellData?.[2]?.[3]?.v).toBe(2);
    expect(multiShowAsSheet.cellData?.[3]?.[3]?.v).toBe(1);
    expect(multiShowAsSheet.cellData?.[4]?.[3]?.v).toBe(3);

    // Rank Asc: North(200)=1, East(400)=2, South(600)=3
    expect(multiShowAsSheet.cellData?.[2]?.[4]?.v).toBe(2);
    expect(multiShowAsSheet.cellData?.[3]?.[4]?.v).toBe(3);
    expect(multiShowAsSheet.cellData?.[4]?.[4]?.v).toBe(1);

    // Diff From Prev: East=0, South=600-400=+200, North=200-600=-400
    expect(multiShowAsSheet.cellData?.[2]?.[5]?.v).toBe(0);
    expect(multiShowAsSheet.cellData?.[3]?.[5]?.v).toBe(200);
    expect(multiShowAsSheet.cellData?.[4]?.[5]?.v).toBe(-400);

    // 4c. `calculatedItems` on Column Dimension (`Quarter`: `H1 Total = Q1 + Q2`, `Q2 Delta = Q2 - Q1`)
    // AND Row Dimension (`Region`: `Coast Combined = East + South`)
    const calcItemSheet = buildPivotTableSheetData(srcSheet, {
      rowFields: ['Region'],
      columnFields: ['Quarter'],
      valueFields: [{ field: 'Amount', aggFunc: 'SUM' }],
      calculatedItems: [
        { fieldColumn: 'Quarter', itemName: 'H1 Total', formula: 'Q1 + Q2' },
        { fieldColumn: 'Quarter', itemName: 'Q2 Delta', formula: 'Q2 - Q1' },
        { fieldColumn: 'Region', itemName: 'Coast Combined', formula: 'East + South' },
      ],
    });

    // Header row (row 1): Region | Q1 | Q2 | H1 Total | Q2 Delta | 行汇总
    expect(calcItemSheet.cellData?.[1]?.[1]?.v).toBe('Q1');
    expect(calcItemSheet.cellData?.[1]?.[2]?.v).toBe('Q2');
    expect(calcItemSheet.cellData?.[1]?.[3]?.v).toBe('H1 Total');
    expect(calcItemSheet.cellData?.[1]?.[4]?.v).toBe('Q2 Delta');

    // East (row 2): Q1=100, Q2=300 -> H1 Total=400, Q2 Delta=200, Row Total (base cols)=400
    expect(calcItemSheet.cellData?.[2]?.[3]?.v).toBe(400);
    expect(calcItemSheet.cellData?.[2]?.[4]?.v).toBe(200);
    expect(calcItemSheet.cellData?.[2]?.[5]?.v).toBe(400);

    // Coast Combined (row 5 = East + South): Q1=300, Q2=700, H1 Total=1000, Q2 Delta=400
    expect(calcItemSheet.cellData?.[5]?.[0]?.v).toBe('Coast Combined');
    expect(calcItemSheet.cellData?.[5]?.[1]?.v).toBe(300);
    expect(calcItemSheet.cellData?.[5]?.[2]?.v).toBe(700);
    expect(calcItemSheet.cellData?.[5]?.[3]?.v).toBe(1000);
    expect(calcItemSheet.cellData?.[5]?.[4]?.v).toBe(400);
  });

  it('5. supports FPivotTable & FSheetPivotChart Facade classes (getters, refresh, drillDown, createLinkedChart, setChartType, exportSvg & remove)', async () => {
    const { univer, univerAPI } = createV16220Env();
    const wb = univerAPI.createEnterpriseWorkbook(createSalesAnalyticsWorkbookData());

    expect(
      wb.generatePivotTable({
        id: 'piv_sales_qtr',
        name: 'Regional Quarterly Revenue',
        sourceSheetId: 's1',
        sourceRange: 'A1:E7',
        targetSheetId: 's_piv_qtr',
        rowFields: ['Region'],
        columnFields: ['Quarter'],
        valueFields: [{ field: 'Revenue', aggFunc: 'SUM', name: 'TotalRevenue' }],
        withPivotChart: false,
      })
    ).toBe(true);

    const pivots = wb.getPivotTables();
    expect(pivots).toHaveLength(1);
    expect(pivots[0]).toBeInstanceOf(FPivotTable);

    const pivot = wb.getPivotTableById('piv_sales_qtr')!;
    expect(pivot).toBeInstanceOf(FPivotTable);
    expect(pivot.getId()).toBe('piv_sales_qtr');
    expect(pivot.getConfig().name).toBe('Regional Quarterly Revenue');
    expect(pivot.getSourceRange()).toBe('A1:E7');
    expect(pivot.getRowFields()).toEqual(['Region']);
    expect(pivot.getColumnFields()).toEqual(['Quarter']);
    expect(pivot.getValueFields()).toEqual([
      { field: 'Revenue', aggFunc: 'SUM', name: 'TotalRevenue' },
    ]);

    // Initially East Q1 (row 2, col 1) = 100
    expect(wb.save().sheets.s_piv_qtr.cellData?.[2]?.[1]?.v).toBe(100);

    // Update source cell E2 (row 1, col 4) from 100 -> 650 and refresh pivot
    wb.getWorkbook().getSheetBySheetId('s1')!.getConfig().cellData[1][4] = {
      v: 650,
      t: CellValueType.NUMBER,
    };
    expect(pivot.refresh()).toBe(true);
    expect(wb.save().sheets.s_piv_qtr.cellData?.[2]?.[1]?.v).toBe(650);

    // Drill down into East Q1 cell (row 2, col 1) -> spawns a detail sheet with Shanghai row
    const detailSheetId = pivot.drillDown(2, 1);
    expect(detailSheetId).toBeTruthy();
    const detailCells = wb.save().sheets[detailSheetId!]?.cellData ?? {};
    expect(detailCells[0]?.[1]?.v).toBe('City');
    expect(detailCells[1]?.[1]?.v).toBe('Shanghai');
    expect(detailCells[1]?.[4]?.v).toBe(650);
    expect(pivot.drillDown(35, 10)).toBeNull();

    // Create linked PivotChart via FPivotTable.createLinkedChart
    expect(wb.getPivotCharts()).toHaveLength(0);
    const pivotChart = pivot.createLinkedChart('column');
    expect(pivotChart).toBeInstanceOf(FSheetPivotChart);
    expect(pivotChart.getId()).toBe('pivot_chart_piv_sales_qtr');
    expect(pivotChart.getPivotId()).toBe('piv_sales_qtr');
    expect(pivotChart.getChartType()).toBe('column');
    expect(wb.getPivotCharts()).toHaveLength(1);
    expect(wb.getPivotCharts('s_piv_qtr')).toHaveLength(1);

    expect(pivotChart.setChartType('line')).toBe(true);
    expect(pivotChart.getChartType()).toBe('line');

    const chartSvg = pivotChart.exportSvg();
    expect(chartSvg).toContain('<svg');
    expect(chartSvg).toContain('East');

    await univerAPI.undo();
    expect(pivotChart.getChartType()).toBe('column');
    await univerAPI.redo();
    expect(pivotChart.getChartType()).toBe('line');

    expect(pivotChart.remove()).toBe(true);
    expect(wb.getPivotCharts()).toHaveLength(0);

    univer.dispose();
  });

  it('6. supports FSparklineGroup Facade class (getSparklineGroups, getId, getType, setType, getConfigs, setColor, Undo/Redo & OOXML sync)', async () => {
    const { univer, univerAPI } = createV16220Env();
    const wbData = createSalesAnalyticsWorkbookData();
    wbData.resources = [
      {
        name: YUDAO_SHEETS_SPARKLINES,
        data: JSON.stringify({
          s1: [
            {
              type: 'line',
              dataRange: 'E2:E4',
              location: 'F2',
              colorSeries: '#2563EB',
              markers: true,
            },
            {
              type: 'line',
              dataRange: 'E3:E5',
              location: 'F3',
              colorSeries: '#2563EB',
              markers: true,
            },
            {
              type: 'column',
              dataRange: 'E4:E7',
              location: 'F4',
              colorSeries: '#10B981',
            },
          ],
        }),
      },
    ];
    const wb = univerAPI.createEnterpriseWorkbook(wbData);

    const groups = wb.getSparklineGroups('s1');
    expect(groups).toHaveLength(2);
    expect(groups[0]).toBeInstanceOf(FSparklineGroup);
    expect(groups[1]).toBeInstanceOf(FSparklineGroup);

    const lineGroup = groups[0];
    const colGroup = groups[1];
    expect(lineGroup.getId()).toBe('spgrp_s1_F2_F3');
    expect(lineGroup.getType()).toBe('line');
    expect(lineGroup.getConfigs()).toHaveLength(2);
    expect(colGroup.getType()).toBe('column');
    expect(colGroup.getConfigs()).toHaveLength(1);

    // Mutate sparkline group type & color via command-backed methods
    expect(lineGroup.setType('winloss')).toBe(true);
    expect(lineGroup.getType()).toBe('winloss');
    expect(lineGroup.getConfigs().every((c) => c.type === 'winloss')).toBe(true);

    expect(lineGroup.setColor('#DC2626')).toBe(true);
    expect(
      lineGroup.getConfigs().every((c) => c.color === '#DC2626' && c.colorSeries === '#DC2626')
    ).toBe(true);

    // Cell yudaoMeta.sparkline and workbook resources stay synchronized
    const saved = wb.save();
    expect(getCellYudaoMeta(saved.sheets.s1.cellData?.[1]?.[5])?.sparkline?.type).toBe('winloss');
    expect(getCellYudaoMeta(saved.sheets.s1.cellData?.[2]?.[5])?.sparkline?.color).toBe('#DC2626');
    const sheetXml = extractStoreZipEntries(exportXlsxBytes(saved))['xl/worksheets/sheet1.xml'] ?? '';
    expect(sheetXml).toContain('type="stacked"');
    expect(sheetXml).toContain('rgb="FFDC2626"');

    // Undo / Redo restores group state cleanly
    await univerAPI.undo();
    expect(lineGroup.getConfigs()[0].colorSeries).toBe('#2563EB');
    await univerAPI.undo();
    expect(lineGroup.getType()).toBe('line');
    await univerAPI.redo();
    expect(lineGroup.getType()).toBe('winloss');

    univer.dispose();
  });

  it('7. supports FSheetShape Facade class (insertShape, getShapes, getShapeById, getText/setText, getFormula/setFormula, setPosition, update & remove)', async () => {
    const { univer, univerAPI } = createV16220Env();
    const wb = univerAPI.createEnterpriseWorkbook(createSalesAnalyticsWorkbookData());

    const shape = wb.insertShape({
      id: 'shp_revenue_kpi',
      sheetId: 's1',
      shapeType: 'callout',
      text: 'Revenue KPI: {value}',
      formula: '=SUM(E2:E7)',
      fillColor: '#EFF6FF',
      strokeColor: '#2563EB',
      left: 480,
      top: 40,
      width: 180,
      height: 64,
    });

    expect(shape).toBeInstanceOf(FSheetShape);
    expect(shape.getId()).toBe('shp_revenue_kpi');
    expect(shape.getShapeType()).toBe('callout');
    expect(shape.getText()).toBe('Revenue KPI: {value}');
    expect(shape.getFormula()).toBe('=SUM(E2:E7)');
    expect(shape.getDisplayText()).toBe('Revenue KPI: 14000');
    expect(wb.getShapes('s1')).toHaveLength(1);
    expect(wb.getShapeById('shp_revenue_kpi')?.getId()).toBe('shp_revenue_kpi');

    expect(shape.setText('East Top: {value}')).toBe(true);
    expect(shape.getText()).toBe('East Top: {value}');

    expect(shape.setFormula('=E3')).toBe(true);
    expect(shape.getFormula()).toBe('=E3');
    expect(shape.getDisplayText()).toBe('East Top: 1000');

    expect(shape.setPosition(520, 96, 220, 76)).toBe(true);
    expect(shape.getConfig()).toMatchObject({
      left: 520,
      top: 96,
      width: 220,
      height: 76,
    });

    expect(shape.update({ shapeType: 'roundRect', rotation: 15 })).toBe(true);
    expect(shape.getShapeType()).toBe('roundRect');
    expect(shape.getConfig().rotation).toBe(15);

    await univerAPI.undo();
    expect(shape.getShapeType()).toBe('callout');
    await univerAPI.redo();
    expect(shape.getShapeType()).toBe('roundRect');

    expect(shape.remove()).toBe(true);
    expect(wb.getShapes('s1')).toHaveLength(0);
    expect(wb.getShapeById('shp_revenue_kpi')).toBeUndefined();

    univer.dispose();
  });
});
