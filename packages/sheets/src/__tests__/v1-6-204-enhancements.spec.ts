import {
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { InsertSheetCommand, SetRangeValuesCommand, UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  bindWorkbookToHtml,
  buildPivotTableSheetData,
  compareWorkbooks,
  exportSheetToCsv,
  exportWorkbookToPdfBytes,
  extractSlicerMembers,
  importCsvToWorkbook,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  renderSheetChartSvg,
  resolveShapeDisplayText,
  resolveSheetChartData,
  type SheetFloatingChartType,
  type SheetPivotAggFunc,
  UniverSheetsExtPlugin,
} from '../index';

function createTestEnv() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

class MockHtmlElement {
  tagName: string;
  attributes = new Map<string, string>();
  children: MockHtmlElement[] = [];
  textContent = '';
  value = '';
  type = 'text';
  checked = false;
  private _listeners = new Map<string, Set<() => void>>();

  constructor(tagName: string, attrs: Record<string, string> = {}) {
    this.tagName = tagName.toUpperCase();
    for (const [k, v] of Object.entries(attrs)) {
      this.attributes.set(k, v);
    }
  }

  getAttribute(name: string): string | null {
    return this.attributes.get(name) ?? null;
  }

  setAttribute(name: string, val: string): void {
    this.attributes.set(name, val);
  }

  appendChild(child: MockHtmlElement): MockHtmlElement {
    this.children.push(child);
    return child;
  }

  querySelectorAll(selector: string): MockHtmlElement[] {
    const attrMatch = selector.match(/^\[([a-zA-Z0-9_-]+)\]$/);
    const targetAttr = attrMatch?.[1];
    const results: MockHtmlElement[] = [];
    const visit = (node: MockHtmlElement) => {
      for (const ch of node.children) {
        if (targetAttr && ch.attributes.has(targetAttr)) {
          results.push(ch);
        }
        visit(ch);
      }
    };
    visit(this);
    return results;
  }

  addEventListener(event: string, cb: () => void): void {
    let set = this._listeners.get(event);
    if (!set) {
      set = new Set();
      this._listeners.set(event, set);
    }
    set.add(cb);
  }

  removeEventListener(event: string, cb: () => void): void {
    this._listeners.get(event)?.delete(cb);
  }

  dispatchEvent(event: string): void {
    for (const cb of this._listeners.get(event) ?? []) {
      cb();
    }
  }
}

describe('v1.6.204 deep enterprise spreadsheet & BI analytics enhancements', () => {
  it('1. filters rows dynamically via Slicers & Date Timelines (AND intersection), updates linked charts, and supports full Undo/Redo', async () => {
    const { univer, univerAPI } = createTestEnv();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-slicer-tl',
      name: 'Regional Sales BI',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '销售明细',
          rowCount: 30,
          columnCount: 10,
          cellData: {
            0: { 0: { v: '大区' }, 1: { v: '品类' }, 2: { v: '签单日期' }, 3: { v: '营收' } },
            1: { 0: { v: '华东' }, 1: { v: '云平台' }, 2: { v: '2026-01-15' }, 3: { v: 120 } },
            2: { 0: { v: '华南' }, 1: { v: '数据中台' }, 2: { v: '2026-02-20' }, 3: { v: 200 } },
            3: { 0: { v: '华北' }, 1: { v: '智能报表' }, 2: { v: '2026-03-10' }, 3: { v: 150 } },
            4: { 0: { v: '华东' }, 1: { v: '协同门户' }, 2: { v: '2026-05-18' }, 3: { v: 300 } },
            5: { 0: { v: '华南' }, 1: { v: '风控引擎' }, 2: { v: '2026-08-09' }, 3: { v: 260 } },
          },
        },
      },
    });

    const floatingChart: ISheetFloatingChart = {
      id: 'chart-sales',
      sheetId: 's1',
      title: '品类营收对比',
      chartType: 'bar',
      categoryRange: 'B2:B6',
      valueRange: 'D2:D6',
      left: 420,
      top: 40,
      width: 300,
      height: 180,
    };
    wb.addOrUpdateChart(floatingChart);

    expect(
      extractSlicerMembers(wb.save().sheets.s1, { sourceRange: 'A1:D6', columnIndex: 0 })
    ).toEqual(['华东', '华南', '华北']);

    expect(
      wb.addOrUpdateSlicer({
        id: 'sl-region',
        sheetId: 's1',
        title: '大区切片器',
        sourceRange: 'A1:D6',
        columnIndex: 0,
        left: 420,
        top: 240,
        width: 200,
        height: 120,
        linkedChartId: 'chart-sales',
      })
    ).toBe(true);
    expect(wb.getSlicers()).toHaveLength(1);

    // Filter to 华东 + 华南 -> row 3 (华北) becomes hidden (`hd === 1`)
    expect(wb.applySlicerSelection('sl-region', ['华东', '华南'])).toBe(true);
    let sheetSnap = wb.save().sheets.s1;
    expect(sheetSnap.rowData?.[1]?.hd).toBe(0);
    expect(sheetSnap.rowData?.[2]?.hd).toBe(0);
    expect(sheetSnap.rowData?.[3]?.hd).toBe(1);
    expect(sheetSnap.rowData?.[4]?.hd).toBe(0);
    expect(sheetSnap.rowData?.[5]?.hd).toBe(0);

    // Chart data skips hidden row 3 (`智能报表`: 150)
    let chartData = resolveSheetChartData(sheetSnap, floatingChart);
    expect(chartData.categories).toEqual(['云平台', '数据中台', '协同门户', '风控引擎']);
    expect(chartData.series[0].values).toEqual([120, 200, 300, 260]);

    // Add Date Timeline & filter to Q1..Q2 2026 -> AND intersection hides row 5 (2026-08-09 Q3)
    expect(
      wb.addOrUpdateTimeline({
        id: 'tl-quarter',
        sheetId: 's1',
        title: '签单季度时间轴',
        sourceRange: 'A1:D6',
        dateColumnIndex: 2,
        granularity: 'quarter',
        left: 420,
        top: 380,
        width: 240,
        height: 90,
      })
    ).toBe(true);
    expect(wb.getTimelines()).toHaveLength(1);
    expect(wb.applyTimelineFilter('tl-quarter', '2026-Q1', '2026-Q2')).toBe(true);

    sheetSnap = wb.save().sheets.s1;
    expect(sheetSnap.rowData?.[1]?.hd).toBe(0); // 华东 + Q1
    expect(sheetSnap.rowData?.[2]?.hd).toBe(0); // 华南 + Q1
    expect(sheetSnap.rowData?.[3]?.hd).toBe(1); // 华北 (filtered by slicer)
    expect(sheetSnap.rowData?.[4]?.hd).toBe(0); // 华东 + Q2
    expect(sheetSnap.rowData?.[5]?.hd).toBe(1); // 华南 + Q3 (filtered by timeline)

    chartData = resolveSheetChartData(sheetSnap, floatingChart);
    expect(chartData.categories).toEqual(['云平台', '数据中台', '协同门户']);
    expect(chartData.series[0].values).toEqual([120, 200, 300]);

    // Undo timeline filter -> row 5 becomes visible again
    await univerAPI.undo();
    expect(wb.save().sheets.s1.rowData?.[5]?.hd).toBe(0);
    expect(wb.getTimelines()[0].startDate).toBeUndefined();

    // Redo timeline filter -> row 5 hidden again
    await univerAPI.redo();
    expect(wb.save().sheets.s1.rowData?.[5]?.hd).toBe(1);
    expect(wb.getTimelines()[0].endDate).toBe('2026-Q2');

    // Remove slicer & timeline -> all rows restored to visible (`hd === 0`)
    expect(wb.removeTimeline('tl-quarter')).toBe(true);
    expect(wb.removeSlicer('sl-region')).toBe(true);
    expect(wb.getSlicers()).toHaveLength(0);
    expect(wb.getTimelines()).toHaveLength(0);
    sheetSnap = wb.save().sheets.s1;
    for (let r = 1; r <= 5; r++) {
      expect(sheetSnap.rowData?.[r]?.hd).toBe(0);
    }

    univer.dispose();
  });

  it('2. manages nested Row & Column Outlines (levels 1..8), +/- toggling, Excel 1/2/3 level expansion, and Undo/Redo', async () => {
    const { univer, univerAPI } = createTestEnv();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-outlines',
      name: 'Financial Statement Outlines',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '科目汇总',
          rowCount: 25,
          columnCount: 12,
          cellData: {
            0: { 0: { v: '科目' }, 1: { v: '1月' }, 2: { v: '2月' }, 3: { v: '3月' }, 4: { v: 'Q1合计' } },
            1: { 0: { v: '研发费用-华东' }, 1: { v: 10 }, 2: { v: 12 }, 3: { v: 15 }, 4: { v: 37 } },
            2: { 0: { v: '人工薪酬' }, 1: { v: 6 }, 2: { v: 7 }, 3: { v: 9 }, 4: { v: 22 } },
            3: { 0: { v: '服务器折旧' }, 1: { v: 4 }, 2: { v: 5 }, 3: { v: 6 }, 4: { v: 15 } },
            4: { 0: { v: '市场费用' }, 1: { v: 8 }, 2: { v: 9 }, 3: { v: 11 }, 4: { v: 28 } },
          },
        },
      },
    });

    const outerRowId = wb.groupRows(1, 6);
    const midRowId = wb.groupRows(2, 5);
    const innerRowId = wb.groupRows(2, 3);
    const colGroupId = wb.groupColumns(1, 3);

    const rowOutlines = wb.getOutlines('s1').filter((o) => o.dimension === 'row');
    expect(rowOutlines.find((o) => o.id === outerRowId)?.level).toBe(1);
    expect(rowOutlines.find((o) => o.id === midRowId)?.level).toBe(2);
    expect(rowOutlines.find((o) => o.id === innerRowId)?.level).toBe(3);

    // Level 1 button: collapses all groups with level >= 1 (rows 1..6 hidden)
    expect(wb.expandOutlineToLevel('row', 1)).toBe(true);
    let s1 = wb.save().sheets.s1;
    expect(s1.rowData?.[1]?.hd).toBe(1);
    expect(s1.rowData?.[2]?.hd).toBe(1);
    expect(s1.rowData?.[6]?.hd).toBe(1);

    // Level 2 button: expands level 1, keeps level >= 2 collapsed (rows 2..5 hidden, rows 1 & 6 visible)
    expect(wb.expandOutlineToLevel('row', 2)).toBe(true);
    s1 = wb.save().sheets.s1;
    expect(s1.rowData?.[1]?.hd).toBe(0);
    expect(s1.rowData?.[2]?.hd).toBe(1);
    expect(s1.rowData?.[5]?.hd).toBe(1);
    expect(s1.rowData?.[6]?.hd).toBe(0);

    // Level 4 button: expands all levels < 4 (all rows 1..6 visible)
    expect(wb.expandOutlineToLevel('row', 4)).toBe(true);
    s1 = wb.save().sheets.s1;
    for (let r = 1; r <= 6; r++) {
      expect(s1.rowData?.[r]?.hd).toBe(0);
    }

    // Column outline collapse + Undo/Redo + ungroup
    expect(wb.toggleOutlineGroup(colGroupId, true)).toBe(true);
    expect(wb.save().sheets.s1.columnData?.[1]?.hd).toBe(1);
    expect(wb.save().sheets.s1.columnData?.[3]?.hd).toBe(1);
    expect(wb.save().sheets.s1.columnData?.[4]?.hd).toBeUndefined();

    await univerAPI.undo();
    expect(wb.save().sheets.s1.columnData?.[1]?.hd).toBe(0);

    await univerAPI.redo();
    expect(wb.save().sheets.s1.columnData?.[1]?.hd).toBe(1);

    expect(wb.ungroupOutline(colGroupId)).toBe(true);
    expect(wb.save().sheets.s1.columnData?.[1]?.hd).toBe(0);
    expect(wb.getOutlines('s1').some((o) => o.id === colGroupId)).toBe(false);

    univer.dispose();
  });

  it('3. computes 11 Pivot aggregations (case-insensitive), Show-Value-As modes, Date/Number grouping, and cell Drill-Down', () => {
    const rawSheet: IWorkbookData['sheets'][string] = {
      id: 'src',
      name: '订单源表',
      rowCount: 30,
      columnCount: 8,
      cellData: {
        0: { 0: { v: '部门' }, 1: { v: '日期' }, 2: { v: '单价' }, 3: { v: '数量' }, 4: { v: '备注' } },
        1: { 0: { v: '研发' }, 1: { v: '2026-02-10' }, 2: { v: 45 }, 3: { v: 2 }, 4: { v: '首批' } },
        2: { 0: { v: '研发' }, 1: { v: '2026年02月25日' }, 2: { v: 85 }, 3: { v: 4 }, 4: { v: '追加' } },
        3: { 0: { v: '市场' }, 1: { v: '2026-11-05' }, 2: { v: 150 }, 3: { v: 3 }, 4: { v: 'Q4活动' } },
        4: { 0: { v: '市场' }, 1: { v: '2026-11-19' }, 2: { v: 240 }, 3: { v: 5 }, 4: { v: '年终采购' } },
      },
    };

    // 3a. Verify all 11 aggregations (including lowercase normalization)
    // Values for 研发 col 3 = [2, 4], 市场 col 3 = [3, 5]
    const expectedFirstRowByAgg: Array<[SheetPivotAggFunc, number]> = [
      ['SUM', 6],
      ['sum', 6],
      ['COUNT', 2],
      ['COUNTA', 2],
      ['AVG', 3],
      ['MAX', 4],
      ['MIN', 2],
      ['PRODUCT', 8],
      ['VAR', 2], // sample variance of [2, 4]: ((2-3)^2 + (4-3)^2) / 1 = 2
      ['VARP', 1], // population variance of [2, 4]: ((2-3)^2 + (4-3)^2) / 2 = 1
      ['STDEV', 1.4142], // sqrt(2)
      ['STDEVP', 1], // sqrt(1)
    ];

    for (const [fn, expectedVal] of expectedFirstRowByAgg) {
      const piv = buildPivotTableSheetData(rawSheet, {
        rowDimCols: [0],
        colDimCols: [],
        valueCol: 3,
        aggFunc: fn,
      });
      expect(piv.cellData?.[2]?.[1]?.v).toBeCloseTo(expectedVal, 3);
    }

    // COUNTA counts non-numeric text column (col 4: '首批', '追加'), whereas COUNT skips non-numeric text
    const countaPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 4,
      aggFunc: 'counta',
    });
    expect(countaPiv.cellData?.[2]?.[1]?.v).toBe(2);

    const countTextPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 4,
      aggFunc: 'COUNT',
    });
    expect(countTextPiv.cellData?.[2]?.[1]?.v).toBe(0);

    // 3b. Show Value As (`percentOfGrandTotal`, `percentOfRow`, `percentOfColumn`, `runningTotal`, `rankDesc`)
    // 研发 SUM = 6, 市场 SUM = 8, Grand Total = 14
    const pctGrand = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      valueShowAs: 'percentOfGrandTotal',
    });
    expect(pctGrand.cellData?.[2]?.[1]?.v).toBeCloseTo(6 / 14, 3);
    expect(pctGrand.cellData?.[3]?.[1]?.v).toBeCloseTo(8 / 14, 3);
    expect(pctGrand.cellData?.[4]?.[1]?.v).toBe(1);

    const pctCol = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      valueShowAs: 'percentOfColumn',
    });
    expect(pctCol.cellData?.[2]?.[1]?.v).toBeCloseTo(6 / 14, 3);
    expect(pctCol.cellData?.[4]?.[1]?.v).toBe(1);

    const pctRow = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [1],
      valueCol: 3,
      aggFunc: 'SUM',
      valueShowAs: 'percentOfRow',
    });
    // Row total of percentOfRow is 1 (100%)
    const lastColIdx = Object.keys(pctRow.cellData?.[2] ?? {}).length - 1;
    expect(pctRow.cellData?.[2]?.[lastColIdx]?.v).toBe(1);

    const runningPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      valueShowAs: 'runningTotal',
    });
    expect(runningPiv.cellData?.[2]?.[1]?.v).toBe(6);
    expect(runningPiv.cellData?.[3]?.[1]?.v).toBe(14);

    const rankPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      valueShowAs: 'rankDesc',
    });
    expect(rankPiv.cellData?.[2]?.[1]?.v).toBe(2); // 研发 (6) -> rank 2
    expect(rankPiv.cellData?.[3]?.[1]?.v).toBe(1); // 市场 (8) -> rank 1

    // 3c. Date Grouping (`year`, `quarter`, `month`) & Numeric Bucketing (`0-100`, `100-200`, `200-300`)
    const quarterPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [1],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      dateGroupBy: 'quarter',
    });
    expect(quarterPiv.cellData?.[2]?.[0]?.v).toBe('2026-Q1');
    expect(quarterPiv.cellData?.[2]?.[1]?.v).toBe(6);
    expect(quarterPiv.cellData?.[3]?.[0]?.v).toBe('2026-Q4');
    expect(quarterPiv.cellData?.[3]?.[1]?.v).toBe(8);

    const monthPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [1],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      dateGroupBy: 'month',
    });
    expect(monthPiv.cellData?.[2]?.[0]?.v).toBe('2026-02');
    expect(monthPiv.cellData?.[3]?.[0]?.v).toBe('2026-11');

    const yearPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [1],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      dateGroupBy: 'year',
    });
    expect(yearPiv.cellData?.[2]?.[0]?.v).toBe('2026年');

    const numBucketPiv = buildPivotTableSheetData(rawSheet, {
      rowDimCols: [2],
      colDimCols: [],
      valueCol: 3,
      aggFunc: 'SUM',
      numberGroup: { start: 0, end: 300, step: 100 },
    });
    expect(numBucketPiv.cellData?.[2]?.[0]?.v).toBe('0-100'); // 45, 85 -> 2 + 4 = 6
    expect(numBucketPiv.cellData?.[2]?.[1]?.v).toBe(6);
    expect(numBucketPiv.cellData?.[3]?.[0]?.v).toBe('100-200'); // 150 -> 3
    expect(numBucketPiv.cellData?.[3]?.[1]?.v).toBe(3);
    expect(numBucketPiv.cellData?.[4]?.[0]?.v).toBe('200-300'); // 240 -> 5
    expect(numBucketPiv.cellData?.[4]?.[1]?.v).toBe(5);

    // 3d. Live Workbook Pivot Provenance & Cell Drill-Down
    const { univer, univerAPI } = createTestEnv();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-pivot-drill',
      name: 'Pivot Drill Workbook',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['src'],
      sheets: { src: rawSheet },
    });

    expect(
      wb.generatePivotTable({
        rowDimCols: [0],
        colDimCols: [],
        valueCol: 3,
        aggFunc: 'SUM',
      })
    ).toBe(true);

    const pivSheetId = wb.save().sheetOrder[1];
    expect(wb.getTemplateMetadata().pivotSources?.[pivSheetId]?.sourceSheetId).toBe('src');

    // Drill down on header row (row 1) returns null
    expect(wb.drillDownPivotCell(pivSheetId, 1, 1)).toBeNull();

    // Drill down on 市场 measure cell (row 3, col 1 -> 2 matching source rows: 150 & 240)
    const detailSheetId = wb.drillDownPivotCell(pivSheetId, 3, 1);
    expect(detailSheetId).toBeTruthy();
    const detailSheet = wb.save().sheets[detailSheetId!];
    expect(detailSheet.cellData?.[0]?.[0]?.v).toBe('部门');
    expect(detailSheet.cellData?.[1]?.[0]?.v).toBe('市场');
    expect(detailSheet.cellData?.[1]?.[2]?.v).toBe(150);
    expect(detailSheet.cellData?.[2]?.[2]?.v).toBe(240);
    expect(detailSheet.cellData?.[3]).toBeUndefined();

    univer.dispose();
  });

  it('4. renders Win/Loss Sparklines in PDF vector output, evaluates Formula-Backed Shapes, and renders all 18 SVG Chart types', async () => {
    const { univer, univerAPI } = createTestEnv();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-visuals-204',
      name: 'Visual Analytics',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '大屏看板',
          rowCount: 25,
          columnCount: 10,
          cellData: {
            0: {
              0: { v: 'M1' },
              1: { v: 'M2' },
              2: { v: 'M3' },
              3: { v: 'M4' },
              4: { v: 'M5' },
              5: { v: 'M6' },
              6: { v: '盈亏走势' },
              7: { v: '总计' },
            },
            1: {
              0: { v: 100 },
              1: { v: 120 },
              2: { v: -45 },
              3: { v: 210 },
              4: { v: -15 },
              5: { v: 80 },
              6: {
                v: '',
                custom: {
                  yudaoMeta: {
                    sparkline: {
                      type: 'winLoss',
                      dataRange: 'A2:F2',
                      color: '#2C53F1',
                      negativeColor: '#7D8698',
                      showHighPoint: true,
                      showLowPoint: true,
                      showFirstPoint: true,
                      showLastPoint: true,
                    },
                  },
                },
              },
              7: { f: '=SUM(A2:F2)', v: 450, t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    // 4a. PDF Vector Sparkline Export (`winLoss` + positive/negative + point markers)
    const pdfBytes = exportWorkbookToPdfBytes(wb.save());
    const pdfRaw = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfRaw.startsWith('%PDF-1.4')).toBe(true);
    expect(pdfRaw).toContain('0.173 0.325 0.945 rg'); // #2C53F1 positive bar (M2: 120)
    expect(pdfRaw).toContain('0.49 0.525 0.596 rg'); // #7D8698 negative bar (M5: -15)
    expect(pdfRaw).toContain('0.106 0.11 0.122 rg'); // #1B1C1F high/low/first/last marker

    // 4b. Formula-Backed Floating Shapes (`=H2` and `=SUM(A2:C2)`) + Undo/Redo
    const kpiShape: ISheetFloatingShape = {
      id: 'shape-kpi',
      sheetId: 's1',
      shapeType: 'callout',
      formula: '=SUM(A2:C2)',
      fillColor: '#F3F5FF',
      strokeColor: '#2C53F1',
      textColor: '#1B1C1F',
      left: 320,
      top: 80,
      width: 160,
      height: 64,
    };
    expect(wb.addOrUpdateShape(kpiShape)).toBe(true);
    expect(wb.getShapes()).toHaveLength(1);
    expect(resolveShapeDisplayText(wb.save().sheets.s1, kpiShape)).toBe('175');
    expect(
      resolveShapeDisplayText(wb.save().sheets.s1, {
        ...kpiShape,
        formula: '=H2',
        text: '全年净额: {value}',
      })
    ).toBe('全年净额: 450');

    await univerAPI.undo();
    expect(wb.getShapes()).toHaveLength(0);
    await univerAPI.redo();
    expect(wb.getShapes()).toHaveLength(1);
    expect(wb.removeShape('shape-kpi')).toBe(true);
    expect(wb.getShapes()).toHaveLength(0);

    // 4c. Verify all 18 Chart Types render clean vector SVG
    const all18ChartTypes: SheetFloatingChartType[] = [
      'bar',
      'stackedBar',
      'horizontalBar',
      'line',
      'area',
      'dualAxis',
      'pie',
      'doughnut',
      'rose',
      'funnel',
      'radar',
      'gauge',
      'histogram',
      'boxplot',
      'pareto',
      'treemap',
      'sankey',
      'heatmap',
    ];
    expect(all18ChartTypes).toHaveLength(18);

    const sampleChartData = {
      categories: ['华东', '华南', '华北', '西南'],
      series: [
        { name: '2025营收', values: [120, 260, 90, 180] },
        { name: '2026营收', values: [160, 310, 130, 220] },
      ],
    };

    for (const cType of all18ChartTypes) {
      const svg = renderSheetChartSvg(
        {
          id: `c-${cType}`,
          title: cType,
          chartType: cType,
          categoryRange: 'A1:A4',
          valueRange: 'B1:C4',
          left: 0,
          top: 0,
          width: 280,
          height: 160,
        },
        sampleChartData
      );
      expect(svg).toContain(`data-chart-type="${cType}"`);
      expect(svg.startsWith('<svg ')).toBe(true);
      expect(svg.endsWith('</svg>')).toBe(true);
    }

    univer.dispose();
  });

  it('5a. performs Range Preprocessing (trimWhitespace, deduplicateRows, splitTextToColumns) with Undo/Redo and RFC 4180 CSV/TSV round-trip', async () => {
    const { univer, univerAPI } = createTestEnv();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-preprocess',
      name: 'Data Cleansing',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '清洗表',
          rowCount: 25,
          columnCount: 10,
          cellData: {
            0: { 0: { v: '客户编码' }, 1: { v: '大区' } },
            1: { 0: { v: '  C001  ' }, 1: { v: ' 华东   大区 ' } },
            2: { 0: { v: 'C002' }, 1: { v: '华南大区' } },
            3: { 0: { v: 'C001' }, 1: { v: '华东 大区' } },
            4: { 0: { v: '研发部|上海|1200' } },
            5: { 0: { v: '市场部|深圳|980' } },
          },
        },
      },
    });

    // 1. Trim whitespace on A2:B4 -> trims 2 dirty cells in row 1 so row 1 matches row 3!
    expect(wb.trimRangeWhitespace('A2:B4')).toBe(2);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('C001');
    expect(wb.save().sheets.s1.cellData?.[1]?.[1]?.v).toBe('华东 大区');

    // 2. Deduplicate A1:B4 (`hasHeader: true`, key offset `[0]`) -> removes duplicate row 3
    expect(wb.deduplicateRows('A1:B4', [0], true)).toBe(1);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('C001');
    expect(wb.save().sheets.s1.cellData?.[2]?.[0]?.v).toBe('C002');
    expect(wb.save().sheets.s1.cellData?.[3]?.[0]).toBeUndefined();

    await univerAPI.undo();
    expect(wb.save().sheets.s1.cellData?.[3]?.[0]?.v).toBe('C001');
    await univerAPI.redo();
    expect(wb.save().sheets.s1.cellData?.[3]?.[0]).toBeUndefined();

    // 3. Split text to columns on A5:A6 with '|' delimiter
    expect(wb.splitTextToColumns('A5:A6', '|')).toBe(2);
    expect(wb.save().sheets.s1.cellData?.[4]?.[0]?.v).toBe('研发部');
    expect(wb.save().sheets.s1.cellData?.[4]?.[1]?.v).toBe('上海');
    expect(wb.save().sheets.s1.cellData?.[4]?.[2]?.v).toBe(1200);
    expect(wb.save().sheets.s1.cellData?.[5]?.[1]?.v).toBe('深圳');

    // 4. RFC 4180 CSV & TSV round-trip with quoted commas, double-quotes, embedded newlines, leading zeros, and formulas
    const complexCsvInput = [
      '编码,产品说明,数量',
      '0088,"企业级套件, ""旗舰版""\r\n含技术支持",15',
      '0099,标准分析包,25',
      '合计,,=SUM(C2:C3)',
    ].join('\r\n');

    const importedWb = importCsvToWorkbook(complexCsvInput, { sheetName: '报价单' });
    const sCells = importedWb.sheets.sheet1.cellData!;
    expect(sCells[1]?.[0]?.v).toBe('0088'); // preserves leading zero string
    expect(sCells[1]?.[1]?.v).toBe('企业级套件, "旗舰版"\r\n含技术支持');
    expect(sCells[1]?.[2]?.v).toBe(15);
    expect(sCells[3]?.[2]?.f).toBe('=SUM(C2:C3)');
    expect(sCells[3]?.[2]?.v).toBe(40);

    const exportedCsv = exportSheetToCsv(importedWb);
    expect(exportedCsv).toContain('"企业级套件, ""旗舰版""\r\n含技术支持"');

    const exportedTsv = exportSheetToCsv(importedWb, { delimiter: '\t' });
    const reimportedFromTsv = importCsvToWorkbook(exportedTsv, { delimiter: '\t' });
    expect(reimportedFromTsv.sheets.sheet1.cellData?.[1]?.[1]?.v).toBe(
      '企业级套件, "旗舰版"\r\n含技术支持'
    );

    univer.dispose();
  });

  it('5b. compares workbooks structurally and syncs declaratively via two-way HTML binding', () => {
    const { univer, univerAPI } = createTestEnv();

    const baseSnap: IWorkbookData = {
      id: 'wb-diff-base',
      name: 'Base',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 'legacySheet'],
      sheets: {
        s1: {
          id: 's1',
          name: '预算表',
          rowCount: 20,
          columnCount: 8,
          cellData: {
            0: { 0: { v: '项目' }, 1: { v: '预算' } },
            1: { 0: { v: '研发' }, 1: { v: 100, f: '=50*2' } },
            2: { 0: { v: '旧条目' }, 1: { v: 40 } },
          },
        },
        legacySheet: {
          id: 'legacySheet',
          name: '历史归档',
          rowCount: 10,
          columnCount: 5,
          cellData: { 0: { 0: { v: '归档' } } },
        },
      },
    };

    const targetWb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-diff-target',
      name: 'Target',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '预算表',
          rowCount: 20,
          columnCount: 8,
          cellData: {
            0: { 0: { v: '项目' }, 1: { v: '预算' } },
            1: { 0: { v: '研发' }, 1: { v: 150, f: '=50*3' } }, // modified value + formula
            2: { 0: { v: '市场推广' }, 1: { v: 80 } },
            3: { 0: { v: '新增专线' }, 1: { v: 60 } }, // inserted row + added cells
          },
        },
      },
    });

    // Add a new sheet `summarySheet` to targetWb
    univer.__getInjector().get(ICommandService).syncExecuteCommand(InsertSheetCommand.id, {
      unitId: targetWb.getId(),
      index: 1,
      sheet: {
        id: 'summarySheet',
        name: '汇总页',
        rowCount: 10,
        columnCount: 5,
        cellData: { 0: { 0: { v: '总览' } } },
      },
    });

    const diff = compareWorkbooks(baseSnap, targetWb.save());
    expect(diff.hasChanges).toBe(true);
    expect(diff.addedSheets).toEqual(['summarySheet']);
    expect(diff.removedSheets).toEqual(['legacySheet']);
    expect(diff.rowChanges.some((r) => r.sheetId === 's1' && r.type === 'inserted')).toBe(true);

    const modB2 = diff.cellChanges.find((c) => c.sheetId === 's1' && c.cellRef === 'B2');
    expect(modB2).toMatchObject({
      changeType: 'modified',
      color: '#2C53F1',
      beforeValue: 100,
      afterValue: 150,
      beforeFormula: '=50*2',
      afterFormula: '=50*3',
    });

    const addedA4 = diff.cellChanges.find((c) => c.sheetId === 's1' && c.cellRef === 'A4');
    expect(addedA4?.changeType).toBe('added');
    expect(addedA4?.color).toBe('#16A34A');

    // Verify `workbook.compareWith` convenience method
    const reverseDiff = targetWb.compareWith(baseSnap);
    expect(reverseDiff.addedSheets).toEqual(['legacySheet']);
    expect(reverseDiff.removedSheets).toEqual(['summarySheet']);

    // Declarative HTML Two-Way Binding (`[data-univer-cell-text]` & `[data-univer-cell-model]`)
    const liveWb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-html-bind',
      name: 'Live Calculator',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['calc'],
      sheets: {
        calc: {
          id: 'calc',
          name: '测算表',
          rowCount: 15,
          columnCount: 6,
          cellData: {
            0: { 0: { v: '单价' }, 1: { v: 20, t: CellValueType.NUMBER } },
            1: { 0: { v: '数量' }, 1: { v: 5, t: CellValueType.NUMBER } },
            2: { 0: { v: '总金额' }, 1: { f: '=B1*B2', v: 100, t: CellValueType.NUMBER } },
          },
        },
      },
    });

    const root = new MockHtmlElement('div');
    const priceInput = root.appendChild(
      new MockHtmlElement('input', { 'data-univer-cell-model': 'calc:B1' })
    );
    const qtyInput = root.appendChild(
      new MockHtmlElement('input', { 'data-univer-cell-model': 'B2' })
    );
    const totalSpan = root.appendChild(
      new MockHtmlElement('span', { 'data-univer-cell-text': 'calc:B3' })
    );

    const binding = bindWorkbookToHtml(liveWb, root as unknown as HTMLElement);
    expect(priceInput.value).toBe('20');
    expect(qtyInput.value).toBe('5');
    expect(totalSpan.textContent).toBe('100');

    // HTML -> Workbook: edit `priceInput` to 35 -> updates `B1` AND live formula `B3` (`35 * 5 = 175`)
    priceInput.value = '35';
    priceInput.dispatchEvent('input');
    expect(liveWb.save().sheets.calc.cellData?.[0]?.[1]?.v).toBe(35);
    expect(totalSpan.textContent).toBe('175');

    // Workbook -> HTML: programmatic command updates `B2` to 10 -> updates `qtyInput` and `totalSpan` (`350`)
    univer.__getInjector().get(ICommandService).syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId: liveWb.getId(),
      subUnitId: 'calc',
      range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
      value: { v: 10, t: CellValueType.NUMBER },
    });
    expect(qtyInput.value).toBe('10');
    expect(totalSpan.textContent).toBe('350');

    // Dispose binding -> further DOM input events no longer mutate workbook
    binding.dispose();
    priceInput.value = '999';
    priceInput.dispatchEvent('input');
    expect(liveWb.save().sheets.calc.cellData?.[0]?.[1]?.v).toBe(35);

    univer.dispose();
  });
});
