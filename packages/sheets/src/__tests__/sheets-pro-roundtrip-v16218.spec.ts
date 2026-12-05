import {
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleType,
  Univer,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  ArrayValueObject,
  IFunctionService,
  NumberValueObject,
  StringValueObject,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula';
import { SetRangeValuesCommand, UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import {
  AddSheetOutlineGroupCommand,
  ApplyImportedWorkbookDataCommand,
  buildWatchWindowSnapshot,
  evaluateFormulaSteps,
  executeSheetQuery,
  ExpandSheetOutlineToLevelCommand,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  extractStoreZipEntries,
  GenerateSheetPivotCommand,
  getCellYudaoMeta,
  importXlsxToSnapshot,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetOutlineGroup,
  type ISheetPivotConfig,
  type ISheetSparklineEntry,
  ISheetTemplateService,
  NATIVE_XLSX_CHART_TYPES,
  parseXlsxBytesWithReport,
  RefreshSheetPivotCommand,
  RemoveSheetChartCommand,
  renderSheetChartSvg,
  resolveSheetChartData,
  ToggleSheetOutlineCollapseCommand,
  UniverSheetsExtPlugin,
  UpdateSheetChartCommand,
  UpdateSheetShapeCommand,
  XLSX_FIDELITY_DECLARATION,
  YUDAO_SHEETS_CHARTS,
  YUDAO_SHEETS_OUTLINES,
  YUDAO_SHEETS_PIVOTS,
  YUDAO_SHEETS_SHAPES,
  YUDAO_SHEETS_SPARKLINES,
} from '../index';

function createBaseWorkbook(
  overrides?: Partial<IWorkbookData>,
  resources?: Array<{ name: string; data: string }>
): IWorkbookData {
  return {
    id: 'wb-v16218',
    name: 'Enterprise Workbook v16218',
    appVersion: '1.6.218',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet1'],
    sheets: {
      sheet1: {
        id: 'sheet1',
        name: '销售总表',
        rowCount: 30,
        columnCount: 14,
        cellData: {
          0: {
            0: { v: '区域', t: CellValueType.STRING },
            1: { v: 'Q1', t: CellValueType.STRING },
            2: { v: 'Q2', t: CellValueType.STRING },
            3: { v: 'Q3', t: CellValueType.STRING },
            4: { v: 'Q4', t: CellValueType.STRING },
          },
          1: {
            0: { v: '华东', t: CellValueType.STRING },
            1: { v: 120, t: CellValueType.NUMBER },
            2: { v: 150, t: CellValueType.NUMBER },
            3: { v: 180, t: CellValueType.NUMBER },
            4: { v: 210, t: CellValueType.NUMBER },
          },
          2: {
            0: { v: '华南', t: CellValueType.STRING },
            1: { v: 90, t: CellValueType.NUMBER },
            2: { v: -30, t: CellValueType.NUMBER },
            3: { v: 140, t: CellValueType.NUMBER },
            4: { v: 165, t: CellValueType.NUMBER },
          },
          3: {
            0: { v: '华北', t: CellValueType.STRING },
            1: { v: 10, t: CellValueType.NUMBER },
            2: { v: -15, t: CellValueType.NUMBER },
            3: { v: 25, t: CellValueType.NUMBER },
            4: { v: -5, t: CellValueType.NUMBER },
          },
        },
      } as any,
    },
    ...(resources ? { resources } : {}),
    ...overrides,
  };
}

function readResourceJson<T>(wb: Partial<IWorkbookData>, name: string): T | undefined {
  const entry = wb.resources?.find((r) => r.name === name);
  if (!entry?.data) return undefined;
  return JSON.parse(entry.data) as T;
}

describe('Enterprise Spreadsheet v1.6.218 Bidirectional OOXML Round-Trip & Formula Engine Suite', () => {
  describe('1. Native .xlsx Sparklines (<x14:sparklineGroups>) Bidirectional Round-Trip', () => {
    it('exports line, column, and winloss sparklines to x14:sparklineGroups XML and re-imports into YUDAO_SHEETS_SPARKLINES + cell yudaoMeta', async () => {
      const sparklines: Record<string, ISheetSparklineEntry[]> = {
        sheet1: [
          {
            type: 'line',
            dataRange: '销售总表!B2:E2',
            location: 'F2',
            colorSeries: '#2563EB',
            colorMarkers: '#F59E0B',
            markers: true,
            displayXAxis: true,
            showHighPoint: true,
            showLowPoint: true,
          },
          {
            type: 'column',
            dataRange: 'B3:E3',
            location: 'F3',
            colorSeries: '#10B981',
            colorNegative: '#EF4444',
          },
          {
            type: 'winloss',
            dataRange: 'B4:E4',
            location: 'F4',
            colorSeries: '#6366F1',
            colorNegative: '#DC2626',
            displayXAxis: true,
          },
        ],
      };

      const wb = createBaseWorkbook(undefined, [
        { name: YUDAO_SHEETS_SPARKLINES, data: JSON.stringify(sparklines) },
      ]);

      const xlsxBytes = exportXlsxBytes(wb);
      const zipEntries = extractStoreZipEntries(xlsxBytes);
      const sheetXml = zipEntries['xl/worksheets/sheet1.xml'] ?? '';

      expect(sheetXml).toContain('<extLst>');
      expect(sheetXml).toContain('uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"');
      expect(sheetXml).toContain('xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"');
      expect(sheetXml).toContain('xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"');
      expect(sheetXml).toContain('<x14:sparklineGroups');
      expect(sheetXml).toContain('type="column"');
      expect(sheetXml).toContain('type="stacked"');
      expect(sheetXml).toContain('markers="1"');
      expect(sheetXml).toContain('displayXAxis="1"');
      expect(sheetXml).toContain('rgb="FF2563EB"');
      expect(sheetXml).toContain('rgb="FFEF4444"');
      expect(sheetXml).toContain('rgb="FFF59E0B"');
      expect(sheetXml).toContain('<xm:sqref>F2</xm:sqref>');
      expect(sheetXml).toContain('<xm:sqref>F3</xm:sqref>');
      expect(sheetXml).toContain('<xm:sqref>F4</xm:sqref>');

      const reimported = await importXlsxToSnapshot(xlsxBytes);
      const importedSparkMap = readResourceJson<Record<string, ISheetSparklineEntry[]>>(
        reimported,
        YUDAO_SHEETS_SPARKLINES
      );
      expect(importedSparkMap).toBeDefined();

      const importedSheetId = reimported.sheetOrder![0];
      const list = importedSparkMap?.[importedSheetId] ?? [];
      expect(list).toHaveLength(3);

      const sLine = list.find((s) => s.location === 'F2')!;
      expect(sLine.type).toBe('line');
      expect(sLine.markers).toBe(true);
      expect(sLine.displayXAxis).toBe(true);
      expect(sLine.showHighPoint).toBe(true);
      expect(sLine.showLowPoint).toBe(true);
      expect(sLine.colorSeries?.toUpperCase()).toBe('#2563EB');
      expect(sLine.colorMarkers?.toUpperCase()).toBe('#F59E0B');

      const sCol = list.find((s) => s.location === 'F3')!;
      expect(sCol.type).toBe('column');
      expect(sCol.colorSeries?.toUpperCase()).toBe('#10B981');
      expect(sCol.colorNegative?.toUpperCase()).toBe('#EF4444');

      const sWin = list.find((s) => s.location === 'F4')!;
      expect(sWin.type).toBe('winloss');
      expect(sWin.displayXAxis).toBe(true);

      // Cell yudaoMeta.sparkline is hydrated for overlay rendering
      const f2Meta = getCellYudaoMeta(reimported.sheets![importedSheetId]?.cellData?.[1]?.[5]);
      expect(f2Meta?.sparkline?.type).toBe('line');
    });
  });

  describe('2. Native .xlsx Row & Column Outline Grouping (outlineLevel & collapsed) Round-Trip & Commands', () => {
    it('round-trips multi-level row and column outlineLevel + collapsed + hidden attributes through sheet1.xml', async () => {
      const outlines: ISheetOutlineGroup[] = [
        {
          id: 'og-row-l1',
          sheetId: 'sheet1',
          dimension: 'row',
          startIndex: 1,
          endIndex: 5,
          level: 1,
          collapsed: false,
        },
        {
          id: 'og-row-l2',
          sheetId: 'sheet1',
          dimension: 'row',
          startIndex: 2,
          endIndex: 3,
          level: 2,
          collapsed: true,
        },
        {
          id: 'og-col-l1',
          sheetId: 'sheet1',
          dimension: 'column',
          startIndex: 1,
          endIndex: 4,
          level: 1,
          collapsed: false,
        },
        {
          id: 'og-col-l2',
          sheetId: 'sheet1',
          dimension: 'column',
          startIndex: 2,
          endIndex: 3,
          level: 2,
          collapsed: true,
        },
      ];

      const wb = createBaseWorkbook(undefined, [
        { name: YUDAO_SHEETS_OUTLINES, data: JSON.stringify(outlines) },
      ]);
      const xlsxBytes = exportXlsxBytes(wb);
      const sheetXml = extractStoreZipEntries(xlsxBytes)['xl/worksheets/sheet1.xml'] ?? '';

      expect(sheetXml).toContain('outlineLevelRow="2"');
      expect(sheetXml).toContain('outlineLevelCol="2"');
      expect(sheetXml).toMatch(/<row[^>]*outlineLevel="2"[^>]*hidden="1"/);
      expect(sheetXml).toMatch(/<row[^>]*collapsed="1"/);
      expect(sheetXml).toMatch(/<col[^>]*outlineLevel="2"[^>]*hidden="1"/);
      expect(sheetXml).toMatch(/<col[^>]*collapsed="1"/);

      const reimported = await importXlsxToSnapshot(xlsxBytes);
      const importedOutlines = readResourceJson<ISheetOutlineGroup[]>(
        reimported,
        YUDAO_SHEETS_OUTLINES
      );
      expect(importedOutlines).toBeDefined();

      const rowGroups = (importedOutlines ?? []).filter((g) => g.dimension === 'row');
      const colGroups = (importedOutlines ?? []).filter((g) => g.dimension === 'column');
      expect(rowGroups.some((g) => g.level === 1 && g.startIndex === 1 && g.endIndex === 5)).toBe(true);
      expect(
        rowGroups.some(
          (g) => g.level === 2 && g.startIndex === 2 && g.endIndex === 3 && g.collapsed === true
        )
      ).toBe(true);
      expect(colGroups.some((g) => g.level === 1 && g.startIndex === 1 && g.endIndex === 4)).toBe(true);
      expect(
        colGroups.some(
          (g) => g.level === 2 && g.startIndex === 2 && g.endIndex === 3 && g.collapsed === true
        )
      ).toBe(true);

      const importedSheet = reimported.sheets![reimported.sheetOrder![0]]!;
      expect(importedSheet.rowData?.[2]?.hd).toBe(1);
      expect(importedSheet.rowData?.[3]?.hd).toBe(1);
      expect(importedSheet.columnData?.[2]?.hd).toBe(1);
      expect(importedSheet.columnData?.[3]?.hd).toBe(1);
    });

    it('executes AddSheetOutlineGroupCommand, ToggleSheetOutlineCollapseCommand, and ExpandSheetOutlineToLevelCommand cleanly', () => {
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);
      const injector = univer.__getInjector();
      const cmd = injector.get(ICommandService);
      const tpl = injector.get(ISheetTemplateService);

      const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        createBaseWorkbook()
      );
      const unitId = workbook.getUnitId();

      expect(
        cmd.syncExecuteCommand(AddSheetOutlineGroupCommand.id, {
          unitId,
          sheetId: 'sheet1',
          dimension: 'row',
          startIndex: 1,
          endIndex: 3,
        })
      ).toBe(true);

      const groupsAfterAdd = tpl.getOutlines(unitId);
      expect(groupsAfterAdd).toHaveLength(1);
      expect(groupsAfterAdd[0].level).toBe(1);

      expect(
        cmd.syncExecuteCommand(ToggleSheetOutlineCollapseCommand.id, {
          unitId,
          groupId: groupsAfterAdd[0].id,
          collapsed: true,
        })
      ).toBe(true);
      expect(tpl.getOutlines(unitId)[0].collapsed).toBe(true);
      expect(workbook.save().sheets.sheet1?.rowData?.[1]?.hd).toBe(1);

      expect(
        cmd.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
          unitId,
          sheetId: 'sheet1',
          dimension: 'row',
          maxExpandedLevel: 2,
        })
      ).toBe(true);
      expect(tpl.getOutlines(unitId)[0].collapsed).toBe(false);

      univer.dispose();
    });
  });

  describe('3. Native .xlsx Floating Shapes (<xdr:sp> & <xdr:cxnSp>) Bidirectional Round-Trip & Commands', () => {
    it('exports rect, ellipse, diamond, arrow, callout, and line/connector shapes with rotation & text and re-imports accurately', async () => {
      const shapes: ISheetFloatingShape[] = [
        {
          id: 'sp-rect',
          sheetId: 'sheet1',
          shapeType: 'rect',
          text: '输入节点',
          fillColor: '#DBEAFE',
          strokeColor: '#2563EB',
          textColor: '#1E3A8A',
          fontSize: 12,
          left: 40,
          top: 30,
          width: 120,
          height: 52,
        },
        {
          id: 'sp-ellipse',
          sheetId: 'sheet1',
          shapeType: 'ellipse',
          text: '核心引擎',
          fillColor: '#ECFDF5',
          strokeColor: '#059669',
          rotation: 45,
          left: 220,
          top: 30,
          width: 110,
          height: 56,
        },
        {
          id: 'sp-diamond',
          sheetId: 'sheet1',
          shapeType: 'diamond',
          text: '条件分支',
          fillColor: '#FEF3C7',
          strokeColor: '#D97706',
          rotation: 15,
          left: 380,
          top: 28,
          width: 116,
          height: 60,
        },
        {
          id: 'sp-arrow',
          sheetId: 'sheet1',
          shapeType: 'arrow',
          text: '流向',
          fillColor: '#E0E7FF',
          strokeColor: '#4F46E5',
          left: 40,
          top: 120,
          width: 100,
          height: 44,
        },
        {
          id: 'sp-callout',
          sheetId: 'sheet1',
          shapeType: 'callout',
          text: '审批说明',
          fillColor: '#FCE7F3',
          strokeColor: '#DB2777',
          left: 180,
          top: 120,
          width: 132,
          height: 54,
        },
        {
          id: 'sp-conn',
          sheetId: 'sheet1',
          shapeType: 'connector',
          strokeColor: '#DC2626',
          strokeWidth: 2,
          arrowEnd: true,
          startShapeId: 'sp-rect',
          endShapeId: 'sp-ellipse',
          left: 160,
          top: 56,
          width: 60,
          height: 24,
        },
      ];

      const wb = createBaseWorkbook(undefined, [
        { name: YUDAO_SHEETS_SHAPES, data: JSON.stringify(shapes) },
      ]);

      const xlsxBytes = exportXlsxBytes(wb);
      const entries = extractStoreZipEntries(xlsxBytes);
      const drawingXml = entries['xl/drawings/drawing1.xml'] ?? '';

      expect(drawingXml).toContain('<a:prstGeom prst="rect">');
      expect(drawingXml).toContain('<a:prstGeom prst="ellipse">');
      expect(drawingXml).toContain('<a:prstGeom prst="diamond">');
      expect(drawingXml).toContain('<a:prstGeom prst="rightArrow">');
      expect(drawingXml).toContain('<a:prstGeom prst="wedgeRoundRectCallout">');
      expect(drawingXml).toContain('<xdr:cxnSp');
      expect(drawingXml).toContain('<a:tailEnd type="triangle"/>');
      expect(drawingXml).toContain('rot="2700000"'); // 45 deg * 60000
      expect(drawingXml).toContain('输入节点');
      expect(drawingXml).toContain('核心引擎');

      const reimported = await importXlsxToSnapshot(xlsxBytes);
      const importedShapes = readResourceJson<ISheetFloatingShape[]>(
        reimported,
        YUDAO_SHEETS_SHAPES
      );
      expect(importedShapes).toBeDefined();
      expect(importedShapes).toHaveLength(6);

      const byType = new Map((importedShapes ?? []).map((s) => [s.shapeType, s]));
      expect(byType.get('rect')?.text).toBe('输入节点');
      expect(byType.get('rect')?.fillColor?.toUpperCase()).toBe('#DBEAFE');
      expect(byType.get('ellipse')?.rotation).toBe(45);
      expect(byType.get('diamond')?.rotation).toBe(15);
      expect(byType.get('arrow')?.text).toBe('流向');
      expect(byType.get('callout')?.text).toBe('审批说明');

      const conn = byType.get('connector') ?? byType.get('line');
      expect(conn).toBeDefined();
      expect(conn?.arrowEnd).toBe(true);
      expect(conn?.startShapeId).toBe('sp-rect');
      expect(conn?.endShapeId).toBe('sp-ellipse');
    });

    it('updates shape geometry, rotation, and connector anchors via UpdateSheetShapeCommand', () => {
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);
      const injector = univer.__getInjector();
      const cmd = injector.get(ICommandService);
      const tpl = injector.get(ISheetTemplateService);

      const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        createBaseWorkbook()
      );
      const unitId = workbook.getUnitId();

      expect(
        cmd.syncExecuteCommand(UpdateSheetShapeCommand.id, {
          unitId,
          shape: {
            id: 'sp-1',
            sheetId: 'sheet1',
            shapeType: 'diamond',
            text: '网关',
            left: 100,
            top: 80,
            width: 120,
            height: 60,
            rotation: 60,
          },
        })
      ).toBe(true);

      const stored = tpl.getShapes(unitId);
      expect(stored).toHaveLength(1);
      expect(stored[0].rotation).toBe(60);
      expect(stored[0].width).toBe(120);

      univer.dispose();
    });
  });

  describe('4. Extended Native Charts (scatter, bubble, radar, combo dual-axis, trendline, errorBars) Round-Trip & SVG', () => {
    it('declares scatter, bubble, radar, and combo as native OOXML chart types while keeping funnel warning intact', async () => {
      expect(NATIVE_XLSX_CHART_TYPES).toEqual(
        expect.arrayContaining(['scatter', 'bubble', 'radar', 'combo'])
      );
      expect(XLSX_FIDELITY_DECLARATION.charts).toEqual(
        expect.arrayContaining(['scatter', 'bubble', 'radar', 'combo'])
      );

      const wbFunnel = createBaseWorkbook();
      const funnelExport = await exportXlsxBytesWithReport(wbFunnel, {
        charts: [
          {
            id: 'c-funnel',
            sheetId: 'sheet1',
            title: '转化漏斗',
            chartType: 'funnel',
            categoryRange: 'A2:A4',
            valueRange: 'B2:B4',
            left: 400,
            top: 40,
            width: 300,
            height: 180,
          },
        ],
      });
      expect(funnelExport.warnings.some((w) => w.code === 'UNSUPPORTED_CHART')).toBe(true);
    });

    it('round-trips scatter (poly trendline + percentage errorBars), bubble, radar, and dual-axis combo charts cleanly', async () => {
      const charts: ISheetFloatingChart[] = [
        {
          id: 'c-scatter',
          sheetId: 'sheet1',
          title: '散点回归分析',
          chartType: 'scatter',
          categoryRange: 'B2:B4',
          valueRange: 'C2:C4',
          trendline: {
            type: 'polynomial',
            order: 3,
            displayEquation: true,
            displayRSqr: true,
          },
          errorBars: {
            type: 'percentage',
            value: 12,
          },
          legendPosition: 'b',
          left: 420,
          top: 20,
          width: 320,
          height: 200,
        },
        {
          id: 'c-bubble',
          sheetId: 'sheet1',
          title: '三维气泡分布',
          chartType: 'bubble',
          categoryRange: 'B2:B4',
          valueRange: 'C2:D4',
          left: 420,
          top: 240,
          width: 320,
          height: 200,
        },
        {
          id: 'c-radar',
          sheetId: 'sheet1',
          title: '区域多维雷达',
          chartType: 'radar',
          categoryRange: 'A2:A4',
          valueRange: 'B2:C4',
          legendPosition: 't',
          left: 760,
          top: 20,
          width: 320,
          height: 200,
        },
        {
          id: 'c-combo',
          sheetId: 'sheet1',
          title: '柱线双轴组合图',
          chartType: 'combo',
          categoryRange: 'A2:A4',
          valueRange: 'B2:C4',
          comboLineSeriesIndices: [1],
          secondarySeriesIndices: [1],
          trendline: {
            type: 'movingAvg',
            period: 2,
          },
          errorBars: {
            type: 'fixedVal',
            value: 8,
          },
          showDataLabels: true,
          left: 760,
          top: 240,
          width: 340,
          height: 210,
        },
      ];

      const wb = createBaseWorkbook();
      const exportRes = await exportXlsxBytesWithReport(wb, { charts });
      expect(exportRes.warnings).toHaveLength(0);
      const bytes = exportRes.bytes;

      const zip = extractStoreZipEntries(bytes);
      const chart1Xml = zip['xl/charts/chart1.xml'] ?? '';
      const chart2Xml = zip['xl/charts/chart2.xml'] ?? '';
      const chart3Xml = zip['xl/charts/chart3.xml'] ?? '';
      const chart4Xml = zip['xl/charts/chart4.xml'] ?? '';

      expect(chart1Xml).toContain('<c:scatterChart>');
      expect(chart1Xml).toContain('<c:xVal>');
      expect(chart1Xml).toContain('<c:yVal>');
      expect(chart1Xml).toContain('<c:trendlineType val="poly"/>');
      expect(chart1Xml).toContain('<c:order val="3"/>');
      expect(chart1Xml).toContain('<c:dispEq val="1"/>');
      expect(chart1Xml).toContain('<c:dispRSqr val="1"/>');
      expect(chart1Xml).toContain('<c:errValType val="percentage"/>');
      expect(chart1Xml).toContain('<c:legendPos val="b"/>');

      expect(chart2Xml).toContain('<c:bubbleChart>');
      expect(chart2Xml).toContain('<c:bubbleSize>');

      expect(chart3Xml).toContain('<c:radarChart>');
      expect(chart3Xml).toContain('<c:legendPos val="t"/>');

      expect(chart4Xml).toContain('<c:barChart>');
      expect(chart4Xml).toContain('<c:lineChart>');
      expect(chart4Xml).toContain('<c:axPos val="r"/>');
      expect(chart4Xml).toContain('<c:crosses val="max"/>');
      expect(chart4Xml).toContain('<c:trendlineType val="movAvg"/>');
      expect(chart4Xml).toContain('<c:period val="2"/>');
      expect(chart4Xml).toContain('<c:errValType val="fixedVal"/>');

      const { workbookData: reimported, warnings: importWarnings } =
        await parseXlsxBytesWithReport(bytes);
      expect(importWarnings).toHaveLength(0);

      const importedCharts =
        (reimported as any).__templateMetadata?.charts ??
        readResourceJson<ISheetFloatingChart[]>(reimported, YUDAO_SHEETS_CHARTS) ??
        [];
      expect(importedCharts).toHaveLength(4);

      const impScatter = importedCharts.find((c: ISheetFloatingChart) => c.chartType === 'scatter')!;
      expect(impScatter).toBeDefined();
      expect(typeof impScatter.trendline === 'object' ? impScatter.trendline.type : '').toBe(
        'polynomial'
      );
      expect(typeof impScatter.trendline === 'object' ? impScatter.trendline.order : 0).toBe(3);

      const impBubble = importedCharts.find((c: ISheetFloatingChart) => c.chartType === 'bubble')!;
      expect(impBubble).toBeDefined();

      const impRadar = importedCharts.find((c: ISheetFloatingChart) => c.chartType === 'radar')!;
      expect(impRadar).toBeDefined();

      const impCombo = importedCharts.find((c: ISheetFloatingChart) => c.chartType === 'combo')!;
      expect(impCombo).toBeDefined();
      expect(impCombo.secondarySeriesIndices).toEqual([1]);
      expect(impCombo.comboLineSeriesIndices).toEqual([1]);

      // Vector SVG renderer handles combo + trendline + errorBars + radar + bubble cleanly
      for (const c of charts) {
        const resolved = resolveSheetChartData(wb.sheets.sheet1, c);
        const svg = renderSheetChartSvg(c, resolved);
        expect(svg).toContain('<svg');
        expect(svg).toContain('</svg>');
      }
      const comboSvg = renderSheetChartSvg(
        charts[3],
        resolveSheetChartData(wb.sheets.sheet1, charts[3])
      );
      expect(comboSvg).toContain('stroke-dasharray');

      // Verify UpdateSheetChartCommand and RemoveSheetChartCommand
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);
      const injector = univer.__getInjector();
      const cmd = injector.get(ICommandService);
      const tpl = injector.get(ISheetTemplateService);
      const liveWb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        wb
      );
      expect(
        cmd.syncExecuteCommand(UpdateSheetChartCommand.id, {
          unitId: liveWb.getUnitId(),
          chart: charts[3],
        })
      ).toBe(true);
      expect(tpl.getCharts(liveWb.getUnitId())).toHaveLength(1);
      expect(
        cmd.syncExecuteCommand(RemoveSheetChartCommand.id, {
          unitId: liveWb.getUnitId(),
          chartId: charts[3].id,
        })
      ).toBe(true);
      expect(tpl.getCharts(liveWb.getUnitId())).toHaveLength(0);
      univer.dispose();
    });
  });

  describe('5. Native .xlsx PivotTable (pivotTable1.xml + pivotCache) Round-Trip & PivotChart Dynamic Linkage', () => {
    it('exports PivotTable OOXML parts + materialized cells, re-imports into YUDAO_SHEETS_PIVOTS without warnings, and refreshes linked PivotChart', async () => {
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);
      const injector = univer.__getInjector();
      const cmd = injector.get(ICommandService);
      const tpl = injector.get(ISheetTemplateService);

      const salesWb: IWorkbookData = {
        id: 'wb-pivot-rt',
        name: 'Pivot Sales Workbook',
        appVersion: '1.6.218',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['src-sheet'],
        sheets: {
          'src-sheet': {
            id: 'src-sheet',
            name: '订单明细',
            rowCount: 25,
            columnCount: 10,
            cellData: {
              0: {
                0: { v: '大区', t: CellValueType.STRING },
                1: { v: '季度', t: CellValueType.STRING },
                2: { v: '产线', t: CellValueType.STRING },
                3: { v: '销售额', t: CellValueType.STRING },
                4: { v: '毛利', t: CellValueType.STRING },
              },
              1: {
                0: { v: '华东', t: CellValueType.STRING },
                1: { v: 'Q1', t: CellValueType.STRING },
                2: { v: '软件', t: CellValueType.STRING },
                3: { v: 200, t: CellValueType.NUMBER },
                4: { v: 80, t: CellValueType.NUMBER },
              },
              2: {
                0: { v: '华东', t: CellValueType.STRING },
                1: { v: 'Q2', t: CellValueType.STRING },
                2: { v: '云服务', t: CellValueType.STRING },
                3: { v: 300, t: CellValueType.NUMBER },
                4: { v: 150, t: CellValueType.NUMBER },
              },
              3: {
                0: { v: '华南', t: CellValueType.STRING },
                1: { v: 'Q1', t: CellValueType.STRING },
                2: { v: '软件', t: CellValueType.STRING },
                3: { v: 150, t: CellValueType.NUMBER },
                4: { v: 60, t: CellValueType.NUMBER },
              },
              4: {
                0: { v: '华北', t: CellValueType.STRING },
                1: { v: 'Q1', t: CellValueType.STRING },
                2: { v: '硬件', t: CellValueType.STRING },
                3: { v: 500, t: CellValueType.NUMBER },
                4: { v: 100, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
      };

      const liveWb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        salesWb
      );
      const unitId = liveWb.getUnitId();

      expect(
        cmd.syncExecuteCommand(GenerateSheetPivotCommand.id, {
          unitId,
          sourceSubUnitId: 'src-sheet',
          pivotConfig: {
            sourceRange: 'A1:E5',
            rowDimCols: [0],
            rowFields: [0],
            colDimCols: [1],
            columnFields: [1],
            valueCol: 3,
            aggFunc: 'SUM',
            valueFields: [
              { colIndex: 3, aggFunc: 'sum', name: '销售额汇总' },
              { colIndex: 4, aggFunc: 'max', name: '最高毛利' },
            ],
            filterFields: [{ colIndex: 2, selectedValues: ['软件', '云服务'] }],
            calculatedFields: [{ name: '毛利率', formula: '毛利 / 销售额' }],
            targetSheetName: '区域透视汇总',
            withPivotChart: true,
            pivotChartType: 'column',
          },
        })
      ).toBe(true);

      const pivots = tpl.getPivots(unitId);
      expect(pivots).toHaveLength(1);
      expect(pivots[0].id).toBeTruthy();

      const charts = tpl.getCharts(unitId);
      expect(charts).toHaveLength(1);
      expect(charts[0].pivotId).toBe(pivots[0].id);

      const expRes = await exportXlsxBytesWithReport(liveWb.save(), {
        pivots,
        charts,
      });
      expect(expRes.warnings).toHaveLength(0);
      const bytes = expRes.bytes;

      const zip = extractStoreZipEntries(bytes);
      expect(Boolean(zip['xl/pivotTables/pivotTable1.xml'])).toBe(true);
      expect(Boolean(zip['xl/pivotCache/pivotCacheDefinition1.xml'])).toBe(true);
      expect(Boolean(zip['xl/pivotCache/pivotCacheRecords1.xml'])).toBe(true);
      expect(zip['xl/workbook.xml']).toContain('<pivotCaches>');
      expect(zip['[Content_Types].xml']).toContain('pivotTable+xml');
      expect(zip['[Content_Types].xml']).toContain('pivotCacheDefinition+xml');

      const ptXml = zip['xl/pivotTables/pivotTable1.xml'] ?? '';
      const pcXml = zip['xl/pivotCache/pivotCacheDefinition1.xml'] ?? '';
      expect(ptXml).toContain('<rowFields');
      expect(ptXml).toContain('<colFields');
      expect(ptXml).toContain('<dataFields');
      expect(ptXml).toContain('<pageFields');
      expect(pcXml).toContain('formula="毛利 / 销售额"');

      // Re-import the exported .xlsx bytes
      const { workbookData: reimported, warnings: impWarnings } =
        await parseXlsxBytesWithReport(bytes);
      expect(impWarnings.some((w) => w.code === 'UNSUPPORTED_PIVOT')).toBe(false);

      const importedPivots = readResourceJson<ISheetPivotConfig[]>(reimported, YUDAO_SHEETS_PIVOTS);
      expect(importedPivots).toBeDefined();
      expect(importedPivots).toHaveLength(1);
      expect(importedPivots![0].valueFields?.length).toBe(2);
      expect(importedPivots![0].filterFields?.[0]?.selectedValues).toEqual(['软件', '云服务']);
      expect(importedPivots![0].calculatedFields?.[0]?.name).toBe('毛利率');

      const importedCharts =
        (reimported as any).__templateMetadata?.charts ??
        readResourceJson<ISheetFloatingChart[]>(reimported, YUDAO_SHEETS_CHARTS) ??
        [];
      expect(importedCharts[0]?.pivotId).toBeTruthy();

      // Dynamic Pivot + PivotChart refresh when source data changes (add new row matching filter)
      expect(
        cmd.syncExecuteCommand(SetRangeValuesCommand.id, {
          unitId,
          subUnitId: 'src-sheet',
          range: { startRow: 4, endRow: 4, startColumn: 2, endColumn: 3 },
          value: {
            4: {
              2: { v: '软件', t: CellValueType.STRING },
              3: { v: 600, t: CellValueType.NUMBER },
            },
          },
        })
      ).toBe(true);

      expect(
        cmd.syncExecuteCommand(RefreshSheetPivotCommand.id, {
          unitId,
          pivotId: pivots[0].id,
        })
      ).toBe(true);

      const pivotTargetId = pivots[0].targetSheetId!;
      const refreshedPivotCells = liveWb.save().sheets[pivotTargetId]?.cellData ?? {};
      const flatText = Object.values(refreshedPivotCells)
        .flatMap((r) =>
          Object.values((r ?? {}) as Record<string, { v?: unknown }>).map((c) => String(c?.v ?? ''))
        )
        .join('|');
      // 华北 row (previously filtered out as '硬件') now appears after changing to '软件'!
      expect(flatText).toContain('华北');

      // Also verify ApplyImportedWorkbookDataCommand restores imported pivots & shapes & outlines & sparklines
      expect(
        cmd.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
          unitId,
          workbookData: reimported,
        })
      ).toBe(true);
      expect(tpl.getPivots(unitId)).toHaveLength(1);

      univer.dispose();
    });
  });

  describe('6. =QUERY() SQL-like Formula, executeSheetQuery, Step Evaluator & Watch Window', () => {
    const sampleTable: unknown[][] = [
      ['区域', '品类', '渠道', '销售额', '订单数'],
      ['华东上海', '软件', '直销', 320, 8],
      ['华东杭州', '云服务', '伙伴', 260, 5],
      ['华南深圳', '软件', '直销', 410, 10],
      ['华北北京', '硬件', '直销', 90, 3],
      ['华东苏州', '软件', '伙伴', 180, 4],
      ['华南广州', '云服务', null, 220, 6],
    ];

    it('evaluates SELECT, SUM/AVG/COUNT, WHERE (CONTAINS, IS NOT NULL, AND/OR), GROUP BY, ORDER BY, LIMIT, OFFSET, and LABEL', () => {
      const res = executeSheetQuery(
        sampleTable,
        "SELECT B, SUM(D), AVG(E), COUNT(A) WHERE D > 100 AND (A CONTAINS '华东' OR A STARTS WITH '华南') AND C IS NOT NULL GROUP BY B ORDER BY SUM(D) DESC LIMIT 5 OFFSET 0 LABEL SUM(D) '销售总额', AVG(E) '平均单数'",
        1
      );

      expect(res[0]).toEqual(['品类', '销售总额', '平均单数', 'count 区域']);
      expect(res).toHaveLength(3);
      // 软件: 320 + 410 + 180 = 910, AVG(8, 10, 4) = 22/3, COUNT = 3
      expect(res[1][0]).toBe('软件');
      expect(res[1][1]).toBe(910);
      expect(Number(res[1][2])).toBeCloseTo(22 / 3, 5);
      expect(res[1][3]).toBe(3);
      // 云服务 (华南广州 excluded by C IS NOT NULL): 260, AVG(5) = 5, COUNT = 1
      expect(res[2]).toEqual(['云服务', 260, 5, 1]);
    });

    it('supports Col1/Col2 syntax and GROUP BY ... PIVOT cross-tabulation', () => {
      const pivoted = executeSheetQuery(
        sampleTable,
        "SELECT Col2, SUM(Col4) WHERE Col3 IS NOT NULL GROUP BY Col2 PIVOT Col3 ORDER BY Col2 ASC",
        1
      );
      expect(pivoted[0]).toEqual(['品类', '伙伴', '直销']);
      const swRow = pivoted.find((r) => r[0] === '软件')!;
      expect(swRow).toEqual(['软件', 180, 730]);
    });

    it('registers =QUERY(range, queryText, headers) in Univer IFunctionService and spills dynamic 2D array results', () => {
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverFormulaEnginePlugin);
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);

      const injector = univer.__getInjector();
      const fnService = injector.get(IFunctionService);
      expect(fnService.hasExecutor('QUERY')).toBe(true);

      const exec = fnService.getExecutor('QUERY')!;
      expect(exec).toBeDefined();

      const inputArr = ArrayValueObject.createByArray([
        ['部门', '金额'],
        ['研发', 150],
        ['销售', 280],
        ['研发', 170],
      ]);
      const calcRes = exec.calculate(
        inputArr,
        StringValueObject.create("SELECT A, SUM(B) GROUP BY A ORDER BY SUM(B) DESC LABEL SUM(B) '部门总额'"),
        NumberValueObject.create(1)
      );
      expect(calcRes.isArray()).toBe(true);
      const spilled = (calcRes as ArrayValueObject).toValue();
      expect(spilled).toEqual([
        ['部门', '部门总额'],
        ['研发', 320],
        ['销售', 280],
      ]);
      const wb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        {
          id: 'wb-query-fn',
          name: 'Query Formula Test',
          locale: LocaleType.ZH_CN,
          styles: {},
          sheetOrder: ['s1'],
          sheets: {
            s1: {
              id: 's1',
              name: 'Sheet1',
              rowCount: 20,
              columnCount: 10,
              cellData: {
                0: {
                  0: { v: '部门', t: CellValueType.STRING },
                  1: { v: '金额', t: CellValueType.STRING },
                },
                1: {
                  0: { v: '研发', t: CellValueType.STRING },
                  1: { v: 150, t: CellValueType.NUMBER },
                },
                2: {
                  0: { v: '销售', t: CellValueType.STRING },
                  1: { v: 280, t: CellValueType.NUMBER },
                },
                3: {
                  0: { v: '研发', t: CellValueType.STRING },
                  1: { v: 170, t: CellValueType.NUMBER },
                },
              },
            } as any,
          },
        }
      );
      expect(wb.getUnitId()).toBe('wb-query-fn');
      univer.dispose();
    });

    it('steps through nested formula sub-expressions and builds live cross-sheet Watch Window snapshots', () => {
      const wb: IWorkbookData = {
        id: 'wb-eval-watch',
        name: 'Evaluator & Watch Workbook',
        appVersion: '1.6.218',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: {
            id: 's1',
            name: '预算表',
            cellData: {
              0: {
                0: { v: 120, t: CellValueType.NUMBER },
                1: { v: 180, t: CellValueType.NUMBER },
                2: { v: 90, t: CellValueType.NUMBER },
              },
              1: {
                0: {
                  f: '=IF(SUM(A1:C1)>300, ROUND((A1+B1)*1.1, 1), 0)',
                  v: 330,
                  t: CellValueType.NUMBER,
                },
              },
            },
          } as any,
          s2: {
            id: 's2',
            name: '汇总表',
            cellData: {
              0: {
                0: { f: '=预算表!A2*2', v: 660, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
      };

      const steps = evaluateFormulaSteps(wb, 's1', 1, 0);
      expect(steps.length).toBeGreaterThanOrEqual(5);
      expect(steps[0]).toBe('=IF(SUM(A1:C1)>300, ROUND((A1+B1)*1.1, 1), 0)');
      expect(steps.some((s) => s.includes('390'))).toBe(true);
      expect(steps.some((s) => s.includes('300'))).toBe(true);
      expect(steps[steps.length - 1]).toBe('330');

      const watches = buildWatchWindowSnapshot(wb, [
        { id: 'w1', sheetId: 's1', row: 1, col: 0, cellRef: 'A2' },
        { id: 'w2', sheetId: 's2', row: 0, col: 0, cellRef: 'A1' },
      ]);
      expect(watches).toHaveLength(2);
      expect(watches[0]).toMatchObject({
        sheetName: '预算表',
        cellRef: 'A2',
        value: 330,
      });
      expect(watches[1]).toMatchObject({
        sheetName: '汇总表',
        cellRef: 'A1',
        value: 660,
      });
    });
  });
});
