import {
  CellValueType,
  ICommandService,
  IUndoRedoService,
  type IWorkbookData,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { InsertSheetCommand, UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  ALL_45_SHEET_CHART_TYPES,
  applyNamedFunctionsToSheet,
  canMutateWorkbookStructure,
  checkSpillBlockers,
  computeWhatIfDataTable,
  decodeBiffRkNumber,
  encodeWorkbookToBiff8XlsBytes,
  evaluateConditionalFormatChain,
  evaluateFormulaSteps,
  expandNamedFunctionsInFormula,
  exportWorkbookToLegacyXlsBytes,
  exportXlsxBytes,
  importLegacyXlsToWorkbook,
  type ISheetConditionalRule,
  type ISheetFloatingChart,
  type ISheetNamedFunction,
  type ISheetStructuredTable,
  parseXlsxBytesWithReport,
  registerNamedFunction,
  renderSheetChartSvg,
  resolveExternalWorkbookLinks,
  resolveSheetChartData,
  resolveSpillReferenceFormula,
  resolveStructuredTableFormula,
  SHEET_CHART_TYPE_GROUPS,
  setExternalWorkbookCache,
  traceFormulaDependents,
  traceFormulaPrecedents,
  UniverSheetsExtPlugin,
} from '../index';

function createWave2Env() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function buildBiffRecord(id: number, payload: Uint8Array): Uint8Array {
  const out = new Uint8Array(4 + payload.length);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, id, true);
  dv.setUint16(2, payload.length, true);
  out.set(payload, 4);
  return out;
}

function concatUint8(chunks: Uint8Array[]): Uint8Array {
  const total = chunks.reduce((s, c) => s + c.length, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const ch of chunks) {
    out.set(ch, off);
    off += ch.length;
  }
  return out;
}

/**
 * Wraps a raw BIFF8 Workbook stream inside a minimal valid 512-byte-sector OLE2 Compound File Binary
 * (`0xD0 0xCF 0x11 0xE0`) container so `importLegacyXlsToWorkbook` exercises full OLE2 FAT + Directory parsing.
 */
function wrapBiff8InMinimalOle2Cfb(workbookStream: Uint8Array): Uint8Array {
  const paddedLen = Math.max(4096, Math.ceil(workbookStream.length / 512) * 512);
  const wbSecCount = paddedLen / 512;
  // Sector 0: Directory, Sector 1: FAT, Sectors 2..(2 + wbSecCount - 1): Workbook stream
  const totalSectors = 2 + wbSecCount;
  const fileBytes = new Uint8Array((1 + totalSectors) * 512);
  const dv = new DataView(fileBytes.buffer);

  // Header (512 bytes)
  fileBytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  dv.setUint16(24, 0x003e, true);
  dv.setUint16(26, 0x0003, true);
  dv.setUint16(28, 0xfffe, true);
  dv.setUint16(30, 9, true); // 512-byte sectors
  dv.setUint16(32, 6, true); // 64-byte mini sectors
  dv.setUint32(44, 1, true); // 1 FAT sector
  dv.setUint32(48, 0, true); // Directory starts at sector 0
  dv.setUint32(56, 4096, true); // miniStreamCutoff
  dv.setInt32(60, -2, true); // ENDOFCHAIN
  dv.setUint32(64, 0, true);
  dv.setInt32(68, -2, true); // no DIFAT
  dv.setUint32(72, 0, true);
  dv.setInt32(76, 1, true); // DIFAT[0] -> sector 1 (FAT)
  for (let i = 1; i < 109; i++) {
    dv.setInt32(76 + i * 4, -1, true);
  }

  // Sector 0 (offset 512): Directory (Root Entry + Workbook Entry)
  const dirOffset = 512;
  const writeDirName = (entryOff: number, name: string) => {
    for (let i = 0; i < name.length; i++) {
      dv.setUint16(entryOff + i * 2, name.charCodeAt(i), true);
    }
    dv.setUint16(entryOff + name.length * 2, 0, true);
    dv.setUint16(entryOff + 64, (name.length + 1) * 2, true);
  };
  writeDirName(dirOffset, 'Root Entry');
  fileBytes[dirOffset + 66] = 5;
  fileBytes[dirOffset + 67] = 1;
  dv.setInt32(dirOffset + 68, -1, true);
  dv.setInt32(dirOffset + 72, -1, true);
  dv.setInt32(dirOffset + 76, 1, true);
  dv.setInt32(dirOffset + 116, -2, true);

  const wbEntryOff = dirOffset + 128;
  writeDirName(wbEntryOff, 'Workbook');
  fileBytes[wbEntryOff + 66] = 2; // stream
  fileBytes[wbEntryOff + 67] = 1;
  dv.setInt32(wbEntryOff + 68, -1, true);
  dv.setInt32(wbEntryOff + 72, -1, true);
  dv.setInt32(wbEntryOff + 76, -1, true);
  dv.setInt32(wbEntryOff + 116, 2, true); // start sector 2
  dv.setUint32(wbEntryOff + 120, paddedLen, true); // >= 4096 so regular FAT chain is used

  // Sector 1 (offset 1024): FAT
  const fatOff = 1024;
  for (let i = 0; i < 128; i++) {
    dv.setInt32(fatOff + i * 4, -1, true);
  }
  dv.setInt32(fatOff + 0 * 4, -2, true); // Dir end
  dv.setInt32(fatOff + 1 * 4, -3, true); // FAT sector
  for (let s = 0; s < wbSecCount; s++) {
    const secId = 2 + s;
    dv.setInt32(fatOff + secId * 4, s === wbSecCount - 1 ? -2 : secId + 1, true);
  }

  // Sectors 2..N (offset 1536): Workbook BIFF8 bytes
  fileBytes.set(workbookStream, 1536);
  return fileBytes;
}

describe('v1.6.204 Wave 2: 45-Type Chart Engine, Conditional & Filter Views, Formula Auditing & Legacy .xls', () => {
  it('1. renders all 45 chart types to valid pure SVG with trendlines, error bars, log scale, 3D view, plotVisibleOnly, and Chart Sheets', () => {
    expect(SHEET_CHART_TYPE_GROUPS.length).toBe(8);
    expect(ALL_45_SHEET_CHART_TYPES.length).toBe(45);

    const { univer, univerAPI } = createWave2Env();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-wave2-charts',
      name: 'Chart Engine Suite',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Metrics',
          rowData: {
            3: { hd: 1 }, // Row 4 (Q3) is hidden to test plotVisibleOnly
          },
          cellData: {
            0: {
              0: { v: 'Region', t: CellValueType.STRING },
              1: { v: 'Quarter', t: CellValueType.STRING },
              2: { v: 'Open', t: CellValueType.STRING },
              3: { v: 'High', t: CellValueType.STRING },
              4: { v: 'Low', t: CellValueType.STRING },
              5: { v: 'Close', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 'Q1', t: CellValueType.STRING },
              2: { v: 120, t: CellValueType.NUMBER },
              3: { v: 165, t: CellValueType.NUMBER },
              4: { v: 105, t: CellValueType.NUMBER },
              5: { v: 150, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 'Q2', t: CellValueType.STRING },
              2: { v: 150, t: CellValueType.NUMBER },
              3: { v: 195, t: CellValueType.NUMBER },
              4: { v: 140, t: CellValueType.NUMBER },
              5: { v: 180, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 'West', t: CellValueType.STRING },
              1: { v: 'Q3', t: CellValueType.STRING },
              2: { v: 180, t: CellValueType.NUMBER },
              3: { v: 230, t: CellValueType.NUMBER },
              4: { v: 160, t: CellValueType.NUMBER },
              5: { v: 210, t: CellValueType.NUMBER },
            },
            4: {
              0: { v: 'West', t: CellValueType.STRING },
              1: { v: 'Q4', t: CellValueType.STRING },
              2: { v: 210, t: CellValueType.NUMBER },
              3: { v: 270, t: CellValueType.NUMBER },
              4: { v: 195, t: CellValueType.NUMBER },
              5: { v: 255, t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    const snap = wb.save();
    const s1 = snap.sheets.s1;

    // plotVisibleOnly defaults to true (skips hidden row 3 -> 3 categories: Q1, Q2, Q4)
    const visibleOnlyChart: ISheetFloatingChart = {
      id: 'ch-vis',
      title: 'Visible Only',
      chartType: 'column',
      categoryRange: 'B2:B5',
      valueRange: 'C2:F5',
      left: 0,
      top: 0,
      width: 300,
      height: 180,
    };
    const visData = resolveSheetChartData(s1, visibleOnlyChart, snap);
    expect(visData.categories).toEqual(['Q1', 'Q2', 'Q4']);

    // plotVisibleOnly: false includes hidden rows (hd === 1) + multi-level category fields
    const allRowsChart: ISheetFloatingChart = {
      ...visibleOnlyChart,
      plotVisibleOnly: false,
      categoryFields: [0, 1],
      multiLevelCategoryAxis: true,
    };
    const fullData = resolveSheetChartData(s1, allRowsChart, snap);
    expect(fullData.categories).toEqual(['East / Q1', 'East / Q2', 'West / Q3', 'West / Q4']);
    expect(fullData.series.length).toBe(4);

    // Every single one of the 45 chart types renders non-empty, valid, NaN-free SVG
    for (const cType of ALL_45_SHEET_CHART_TYPES) {
      const cfg: ISheetFloatingChart = {
        id: `c-${cType}`,
        title: `Chart ${cType}`,
        chartType: cType,
        categoryRange: 'B2:B5',
        valueRange: 'C2:F5',
        left: 10,
        top: 10,
        width: 320,
        height: 200,
      };
      const svg = renderSheetChartSvg(cfg, fullData);
      expect(svg.startsWith('<svg '), `Invalid start for ${cType}`).toBe(true);
      expect(svg.endsWith('</svg>'), `Invalid end for ${cType}`).toBe(true);
      expect(svg).toContain(`data-chart-type="${cType}"`);
      expect(svg).toContain('data-series-index="0"');
      expect(svg).not.toContain('NaN');
      if (cType.endsWith('3d')) {
        expect(svg).toContain('data-3d="true"');
      }
    }

    // Specific rich chart structures: pieOfPie / barOfPie connectors, trendlines, errorBars, log axis, circle radar
    const pieOfPieSvg = renderSheetChartSvg(
      { ...visibleOnlyChart, chartType: 'pieOfPie' },
      fullData
    );
    expect(pieOfPieSvg).toContain('data-connector="top"');
    expect(pieOfPieSvg).toContain('data-sub-slice="0"');

    const barOfPieSvg = renderSheetChartSvg(
      { ...visibleOnlyChart, chartType: 'barOfPie' },
      fullData
    );
    expect(barOfPieSvg).toContain('data-connector="bottom"');
    expect(barOfPieSvg).toContain('data-sub-bar="0"');

    for (const tl of ['linear', 'movingAverage', 'exponential'] as const) {
      const tlSvg = renderSheetChartSvg(
        {
          ...visibleOnlyChart,
          chartType: 'line',
          trendline: tl,
          errorBars: [
            { seriesIndex: 0, valueType: 'percentage', value: 10 },
            { seriesIndex: 1, valueType: 'stdev', value: 1 },
          ],
        },
        fullData
      );
      expect(tlSvg).toContain(`data-trendline="${tl}"`);
      expect(tlSvg).toContain('data-error-bars="true"');
      expect(tlSvg).not.toContain('NaN');
    }

    // Logarithmic Y-axis with non-positive points skipped cleanly
    const logSvg = renderSheetChartSvg(
      {
        ...visibleOnlyChart,
        chartType: 'scatter',
        yAxisScale: 'log',
        logBase: 2,
        threeD: { rotX: 15, rotY: 20 },
      },
      {
        categories: ['A', 'B', 'C', 'D'],
        series: [{ name: 'LogSeries', values: [-5, 0, 8, 64] }],
      }
    );
    expect(logSvg).toContain('data-y-scale="log"');
    expect(logSvg).toContain('data-log-base="2"');
    expect(logSvg).toContain('data-3d="true"');
    expect(logSvg).not.toContain('NaN');

    const circleRadarSvg = renderSheetChartSvg(
      { ...visibleOnlyChart, chartType: 'radar', radarShape: 'circle', radarFill: false },
      fullData
    );
    expect(circleRadarSvg).toContain('<circle ');
    expect(circleRadarSvg).toContain('fill="none"');

    // Dedicated Chart Sheet creation & cross-sheet SVG export
    const chartSheetId = wb.insertChartSheet(
      {
        title: 'Annual Candlestick',
        chartType: 'candlestick',
        sourceSheetId: 's1',
        categoryRange: 'B2:B5',
        valueRange: 'C2:F5',
        plotVisibleOnly: false,
      },
      { name: 'KLineChartSheet' }
    );
    expect(chartSheetId).toBeTruthy();
    const meta = wb.getTemplateMetadata();
    expect(meta.chartSheets?.[chartSheetId!]?.isChartSheet).toBe(true);
    expect(meta.chartSheets?.[chartSheetId!]?.sourceSheetId).toBe('s1');

    const exportedSvg = wb.exportChartSvg(chartSheetId!);
    expect(exportedSvg).toContain('data-chart-type="candlestick"');
    expect(exportedSvg).not.toContain('NaN');

    univer.dispose();
  });

  it('2. evaluates Conditional Format priority + stopIfTrue (with .xlsx round-trip), independent Filter Views, Color Sort/Filter, and Structured Tables', async () => {
    const { univer, univerAPI } = createWave2Env();
    const undoRedo = univer.__getInjector().get(IUndoRedoService);
    const cmdSvc = univer.__getInjector().get(ICommandService);

    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-wave2-cf',
      name: 'Conditional & Views',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {
        stRedBg: { bg: { rgb: '#FEE2E2' }, cl: { rgb: '#991B1B' } },
        stBlueBg: { bg: { rgb: '#E9EDFF' }, cl: { rgb: '#2C53F1' } },
      },
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'SalesSheet',
          cellData: {
            0: {
              0: { v: 'Dept', t: CellValueType.STRING },
              1: { v: 'Revenue', t: CellValueType.STRING },
              2: { v: 'Status', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'North', t: CellValueType.STRING },
              1: { v: 80, t: CellValueType.NUMBER, s: 'stBlueBg' },
              2: { v: 'Normal', t: CellValueType.STRING },
            },
            2: {
              0: { v: 'South', t: CellValueType.STRING },
              1: { v: 260, t: CellValueType.NUMBER, s: 'stRedBg' },
              2: { v: 'VIP Urgent', t: CellValueType.STRING },
            },
            3: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 150, t: CellValueType.NUMBER, s: 'stBlueBg' },
              2: { v: 'Normal', t: CellValueType.STRING },
            },
            4: {
              0: { v: 'West', t: CellValueType.STRING },
              1: { v: 310, t: CellValueType.NUMBER, s: 'stRedBg' },
              2: { v: 'VIP Core', t: CellValueType.STRING },
            },
            5: {
              0: { v: 'Total', t: CellValueType.STRING },
              1: { v: 800, f: '=SUM(B2:B5)', t: CellValueType.NUMBER },
              2: { v: '', t: CellValueType.STRING },
            },
          },
        },
      },
    });

    // 2a. Conditional Format priority + stopIfTrue chain
    const rules: ISheetConditionalRule[] = [
      {
        id: 'cf-low-prio',
        range: 'B2:B5',
        priority: 30,
        ruleType: 'cellIs',
        operator: 'greaterThan',
        value: 100,
        style: { italic: true, fg: '#1B1C1F' },
      },
      {
        id: 'cf-top-prio-stop',
        range: 'B2:B5',
        priority: 10,
        stopIfTrue: true,
        ruleType: 'cellIs',
        operator: 'greaterThanOrEqual',
        value: 250,
        style: { bg: '#F3F5FF', bold: true },
      },
      {
        id: 'cf-mid-prio',
        range: 'B2:B5',
        priority: 20,
        stopIfTrue: false,
        ruleType: 'cellIs',
        operator: 'greaterThan',
        value: 120,
        style: { bg: '#E9EDFF', fg: '#2C53F1' },
      },
    ];
    wb.setConditionalRules('s1', rules);

    // Row 2 (South = 260): matches priority 10 which has stopIfTrue: true -> halts before priority 20 & 30!
    const evalSouth = wb.evaluateConditionalFormat('s1', 2, 1);
    expect(evalSouth.matchedRuleIds).toEqual(['cf-top-prio-stop']);
    expect(evalSouth.stoppedByRuleId).toBe('cf-top-prio-stop');
    expect(evalSouth.style).toEqual({ bg: '#F3F5FF', bold: true });

    // Row 3 (East = 150): skips prio 10 (<250), matches prio 20 (stopIfTrue=false) AND merges prio 30 (italic, non-overwriting fg)!
    const evalEast = wb.evaluateConditionalFormat('s1', 3, 1);
    expect(evalEast.matchedRuleIds).toEqual(['cf-mid-prio', 'cf-low-prio']);
    expect(evalEast.style.bg).toBe('#E9EDFF');
    expect(evalEast.style.fg).toBe('#2C53F1'); // preserved from higher-priority prio 20
    expect(evalEast.style.italic).toBe(true); // merged from prio 30

    // .xlsx <cfRule priority="..." stopIfTrue="1"> round-trip
    const xlsxBytes = await wb.exportXlsx();
    const parsedCf = await parseXlsxBytesWithReport(xlsxBytes);
    const rtRules = (parsedCf.workbookData as any).conditionalRules?.['sheet-1'] as
      | ISheetConditionalRule[]
      | undefined;
    expect(rtRules?.length).toBeGreaterThanOrEqual(3);
    const stopRule = rtRules?.find((r) => r.stopIfTrue === true);
    expect(stopRule).toBeDefined();
    expect(stopRule?.priority).toBe(10);

    // 2b. Independent Collaborative Filter Views (non-mutating evaluation + optional apply with Undo)
    expect(
      wb.saveFilterView({
        id: 'fv-vip',
        name: 'VIP Deals Over 200',
        sheetId: 's1',
        range: 'A1:C5',
        criteriaByCol: {
          1: { operator: 'gt', value: 200 },
          2: { operator: 'contains', value: 'VIP' },
        },
        sortSpec: { colIndex: 1, ascending: false },
      })
    ).toBe(true);
    expect(wb.getFilterViews('s1').length).toBe(1);

    const viewEval = wb.evaluateFilterViewVisibleRows('fv-vip');
    expect(viewEval.visibleRows).toEqual([2, 4]);
    expect(viewEval.hiddenRows).toEqual([1, 3]);
    expect(viewEval.sortedVisibleRows).toEqual([4, 2]); // 310 desc then 260
    // Evaluating a collaborator's filter view MUST NOT mutate shared worksheet rowData!
    expect(wb.save().sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);

    expect(wb.applyFilterView('fv-vip')).toBe(true);
    expect(wb.save().sheets.s1.rowData?.[1]?.hd).toBe(1);
    expect(wb.save().sheets.s1.rowData?.[2]?.hd ?? 0).toBe(0);
    await cmdSvc.executeCommand(UndoCommand.id);
    expect(wb.save().sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(wb.removeFilterView('fv-vip')).toBe(true);
    expect(wb.getFilterViews('s1').length).toBe(0);

    // 2c. Sort & Filter by Cell/Font Color (with Undo/Redo)
    expect(wb.sortRangeByColor('s1', 'A2:C5', 1, 'bg', '#FEE2E2')).toBe(true);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('South');
    expect(wb.save().sheets.s1.cellData?.[2]?.[0]?.v).toBe('West');
    await cmdSvc.executeCommand(UndoCommand.id);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('North');

    expect(wb.filterRowsByColor('s1', 'A2:C5', 1, 'fg', '#991B1B')).toBe(true);
    expect(wb.save().sheets.s1.rowData?.[1]?.hd).toBe(1); // North hidden
    expect(wb.save().sheets.s1.rowData?.[2]?.hd ?? 0).toBe(0); // South visible
    await cmdSvc.executeCommand(UndoCommand.id);
    expect(wb.save().sheets.s1.rowData?.[1]?.hd ?? 0).toBe(0);
    expect(undoRedo).toBeDefined();

    // 2d. Structured Table References
    const salesTable: ISheetStructuredTable = {
      id: 'tbl-1',
      name: 'SalesTbl',
      sheetId: 's1',
      range: 'A1:C6',
      hasHeader: true,
      hasTotalsRow: true,
      columns: ['Dept', 'Revenue', 'Status'],
    };
    wb.registerStructuredTable(salesTable);
    expect(wb.getStructuredTables('s1').length).toBe(1);
    expect(wb.resolveStructuredTableFormula('=SUM(SalesTbl[Revenue])', 2)).toBe(
      '=SUM(SalesSheet!B2:B5)'
    );
    expect(wb.resolveStructuredTableFormula('=SalesTbl[@Revenue]*1.1', 2)).toBe(
      '=SalesSheet!B3*1.1'
    );
    expect(wb.resolveStructuredTableFormula('=COUNTA(SalesTbl[#Headers])', 2)).toBe(
      '=COUNTA(SalesSheet!A1:C1)'
    );
    expect(wb.resolveStructuredTableFormula('=SalesTbl[#Totals]', 2)).toBe('=SalesSheet!A6:C6');
    expect(wb.resolveStructuredTableFormula('=SalesTbl[#All]', 2)).toBe('=SalesSheet!A1:C6');

    univer.dispose();
  });

  it('3. supports <definedNames> & CSE OOXML round-trip, Named LAMBDA expansion, A1# spill, Formula Auditing, Watch Window, External Cache, Goal Seek & What-If', async () => {
    const { univer, univerAPI } = createWave2Env();
    const cmdSvc = univer.__getInjector().get(ICommandService);

    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-wave2-formula',
      name: 'Formula Auditing & What-If',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Model',
          cellData: {
            0: {
              0: { v: 'Price', t: CellValueType.STRING },
              1: { v: 50, t: CellValueType.NUMBER },
            },
            1: {
              0: { v: 'Qty', t: CellValueType.STRING },
              1: { v: 10, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'Cost', t: CellValueType.STRING },
              1: { v: 300, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 'Revenue', t: CellValueType.STRING },
              1: { v: 500, f: '=B1*B2', t: CellValueType.NUMBER },
            },
            4: {
              0: { v: 'Profit', t: CellValueType.STRING },
              1: { v: 200, f: '=B4-B3', t: CellValueType.NUMBER },
            },
            5: {
              0: { v: 'ArrayOut', t: CellValueType.STRING },
              2: {
                v: 500,
                f: '=B1:B2*10',
                t: CellValueType.NUMBER,
                custom: { arrayFormulaRef: 'C6:C7' },
              },
            },
          },
        },
        s2: {
          id: 's2',
          name: 'Summary',
          cellData: {
            0: {
              0: { v: 'NetAfterTax', t: CellValueType.STRING },
              1: { v: 150, f: '=Model!B5*0.75', t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    // 3a. <definedNames> & CSE <f t="array" ref="C6:C7"> OOXML round-trip
    wb.setDefinedNames([
      { name: 'TAX_RATE', refersTo: '=Model!$B$1', comment: 'Global rate' },
      { name: 'LOCAL_QTY', refersTo: '=Model!$B$2', localSheetId: 0 },
    ]);
    expect(wb.getDefinedNames().length).toBe(2);

    const xlsxBytes = await wb.exportXlsx();
    const importedPkg = await parseXlsxBytesWithReport(xlsxBytes);
    const rtNames = (importedPkg.workbookData as any).definedNames;
    expect(rtNames).toEqual([
      { name: 'TAX_RATE', refersTo: '=Model!$B$1', comment: 'Global rate' },
      { name: 'LOCAL_QTY', refersTo: '=Model!$B$2', localSheetId: 0 },
    ]);
    const cseCell = importedPkg.workbookData.sheets?.['sheet-1']?.cellData?.[5]?.[2];
    expect((cseCell?.custom as any)?.arrayFormulaRef).toBe('C6:C7');

    // 3b. Named LAMBDA Function Registry + recursive substitution
    const fns: ISheetNamedFunction[] = registerNamedFunction(
      {
        name: 'MY_MARGIN',
        params: ['rev', 'cost'],
        bodyExpr: '(rev - cost) / rev',
        description: 'Gross margin ratio',
      },
      []
    );
    registerNamedFunction(
      {
        name: 'SCALED_MARGIN',
        params: ['r', 'c'],
        bodyExpr: 'MY_MARGIN(r, c) * 100',
      },
      fns
    );
    expect(expandNamedFunctionsInFormula('=MY_MARGIN(B2, C2)', fns)).toBe('=((B2 - C2) / B2)');
    expect(expandNamedFunctionsInFormula('=SCALED_MARGIN(B4, B3)', fns)).toBe(
      '=(((B4 - B3) / B4) * 100)'
    );
    expect(expandNamedFunctionsInFormula('=LAMBDA(x, y, x + y * 2)(10, 4)', [])).toBe(
      '=(10 + 4 * 2)'
    );

    const appliedSheet = applyNamedFunctionsToSheet(
      {
        id: 'lam',
        name: 'Lam',
        cellData: {
          0: {
            0: { v: 500, t: CellValueType.NUMBER },
            1: { v: 300, t: CellValueType.NUMBER },
            2: { f: '=MY_MARGIN(A1, B1)' },
          },
        },
      },
      fns
    );
    expect(appliedSheet.cellData?.[0]?.[2]?.f).toBe('=((A1 - B1) / A1)');
    expect(appliedSheet.cellData?.[0]?.[2]?.v).toBeCloseTo(0.4, 6);

    // 3c. Dynamic Spill Operator `A2#` & `#SPILL!` collision detection
    const spillRanges = [
      {
        sheetId: 's1',
        originRef: 'A2',
        spilledRange: 'A2:D5',
      },
    ];
    expect(resolveSpillReferenceFormula('=SUM(A2#)', spillRanges, 's1')).toBe('=SUM(A2:D5)');
    const clearReport = checkSpillBlockers(
      { cellData: { 1: { 0: { v: 10, f: '=SEQUENCE(4,4)' } } } },
      'A2:D5'
    );
    expect(clearReport.hasCollision).toBe(false);

    const blockedReport = checkSpillBlockers(
      {
        cellData: {
          1: { 0: { v: 10, f: '=SEQUENCE(4,4)' } },
          3: { 2: { v: 'Blocker!' } },
        },
      },
      'A2:D5'
    );
    expect(blockedReport.hasCollision).toBe(true);
    expect(blockedReport.errorCode).toBe('#SPILL!');
    expect(blockedReport.blockers.map((b) => b.cellRef)).toEqual(['C4']);

    // 3d. Formula Auditing (Precedents, Dependents across sheets, Step-by-Step Evaluation) & Watch Window
    const precedents = traceFormulaPrecedents(wb.save(), 's2', 0, 1);
    const precRefs = precedents.map((p) => p.qualifiedRef);
    expect(precRefs).toContain('Model!B5'); // direct depth 1
    expect(precRefs).toContain('Model!B4'); // transitive depth 2
    expect(precRefs).toContain('Model!B1'); // transitive depth 3

    const dependents = traceFormulaDependents(wb.save(), 's1', 0, 1); // B1 (Price)
    const depRefs = dependents.map((d) => d.qualifiedRef);
    expect(depRefs).toContain('Model!B4'); // Revenue = B1*B2
    expect(depRefs).toContain('Model!B5'); // Profit = B4-B3
    expect(depRefs).toContain('Summary!B1'); // Cross-sheet NetAfterTax = Model!B5*0.75

    const steps = wb.evaluateFormulaSteps(4, 1, 's1'); // B5: =B4-B3 -> 500-300 -> 200
    expect(steps.length).toBeGreaterThanOrEqual(2);
    expect(steps[0]).toBe('=B4-B3');
    expect(steps[steps.length - 1]).toBe('200');

    const watchId = wb.addWatchCell('s1', 4, 1);
    const watches = wb.getWatchWindowSnapshot();
    expect(watches.length).toBe(1);
    expect(watches[0]).toMatchObject({
      id: watchId,
      sheetId: 's1',
      sheetName: 'Model',
      cellRef: 'B5',
      formula: '=B4-B3',
      value: 200,
    });
    expect(wb.removeWatchCell(watchId)).toBe(true);
    expect(wb.getWatchWindowSnapshot().length).toBe(0);

    // 3e. External Workbook Link Cache (`[Budget2026.xlsx]Sheet1!C5` and path-qualified SUM)
    const extCache = setExternalWorkbookCache('Budget2026.xlsx', {
      Sheet1: { C2: 100, C3: 150, C4: 250, C5: 500 },
    });
    const extWb = resolveExternalWorkbookLinks(
      {
        id: 'wb-ext',
        name: 'ExtTest',
        appVersion: '1.6.204',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Main',
            cellData: {
              0: { 0: { f: "='[Budget2026.xlsx]Sheet1'!C5 + 25" } },
              1: { 0: { f: "='C:\\Data\\[Budget2026.xlsx]Sheet1'!SUM(C2:C5)" } },
            },
          },
        },
      },
      extCache
    );
    expect(extWb.sheets.s1.cellData?.[0]?.[0]?.v).toBe(525);
    expect(extWb.sheets.s1.cellData?.[1]?.[0]?.v).toBe(1000);

    // 3f. Goal Seek (with Undo/Redo), 1-var & 2-var What-If Data Table, and Scenario Manager
    // Currently Profit (B5) = Price(50) * Qty(10) - Cost(300) = 200. Solve Qty (B2) for Profit = 700 -> Qty = 20!
    const gsResult = wb.goalSeek({
      sheetId: 's1',
      targetCell: 'B5',
      targetValue: 700,
      variableCell: 'B2',
    });
    expect(gsResult.converged).toBe(true);
    expect(gsResult.solution).toBeCloseTo(20, 4);
    expect(Number(wb.save().sheets.s1.cellData?.[1]?.[1]?.v)).toBeCloseTo(20, 4);

    await cmdSvc.executeCommand(UndoCommand.id);
    expect(Number(wb.save().sheets.s1.cellData?.[1]?.[1]?.v)).toBe(10);
    await cmdSvc.executeCommand(RedoCommand.id);
    expect(Number(wb.save().sheets.s1.cellData?.[1]?.[1]?.v)).toBeCloseTo(20, 4);

    // 1-variable & 2-variable What-If Data Table: vary Price (B1: [40, 60]) x Qty (B2: [10, 20]) -> Profit (B5 = B1*B2 - 300)
    const oneVarTable = computeWhatIfDataTable(wb.save(), {
      sheetId: 's1',
      resultCell: 'B5',
      rowInputCell: 'B1',
      rowInputValues: [40, 60],
    });
    expect(oneVarTable.mode).toBe('1var');
    expect(oneVarTable.values).toEqual([[500, 900]]); // Qty is 20 -> 40*20-300=500, 60*20-300=900

    const twoVarTable = computeWhatIfDataTable(wb.save(), {
      sheetId: 's1',
      resultCell: 'B5',
      rowInputCell: 'B1',
      rowInputValues: [40, 60],
      colInputCell: 'B2',
      colInputValues: [10, 20],
    });
    expect(twoVarTable.mode).toBe('2var');
    expect(twoVarTable.values).toEqual([
      [100, 300], // col B2=10: B1=40 -> 100, B1=60 -> 300
      [500, 900], // col B2=20: B1=40 -> 500, B1=60 -> 900
    ]);

    wb.saveScenario({
      id: 'sc-optimistic',
      name: 'Optimistic Q4',
      sheetId: 's1',
      cells: { B1: 80, B2: 25, B3: 400 },
    });
    expect(wb.getScenarios('s1').length).toBe(1);
    expect(wb.applyScenario('sc-optimistic')).toBe(true);
    expect(wb.save().sheets.s1.cellData?.[4]?.[1]?.v).toBe(1600); // 80*25 - 400 = 1600

    univer.dispose();
  });

  it('4. computes Pivot calculatedFields, enforces Workbook Structure Lock, round-trips Cell Notes, and imports/exports Legacy .xls (SpreadsheetML, HTML, and OLE2/BIFF8)', async () => {
    const { univer, univerAPI } = createWave2Env();
    const cmdSvc = univer.__getInjector().get(ICommandService);

    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-wave2-pivot-xls',
      name: 'Pivot & Legacy XLS',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Ledger',
          mergeData: [{ startRow: 5, endRow: 5, startColumn: 0, endColumn: 3 }],
          cellData: {
            0: {
              0: { v: 'Region', t: CellValueType.STRING },
              1: { v: 'Revenue', t: CellValueType.STRING },
              2: { v: 'Cost', t: CellValueType.STRING },
              3: { v: 'Profit', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 1000, t: CellValueType.NUMBER },
              2: { v: 600, t: CellValueType.NUMBER },
              3: { v: 400, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'East', t: CellValueType.STRING },
              1: { v: 500, t: CellValueType.NUMBER },
              2: { v: 300, t: CellValueType.NUMBER },
              3: { v: 200, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 'West', t: CellValueType.STRING },
              1: { v: 800, t: CellValueType.NUMBER },
              2: { v: 600, t: CellValueType.NUMBER },
              3: { v: 200, t: CellValueType.NUMBER },
            },
            5: {
              0: { v: 'Footer Note', t: CellValueType.STRING },
            },
          },
        },
      },
    });

    // 4a. Pivot Table Calculated Fields (`Profit / Revenue` and `Revenue - Cost`)
    const pivotCreated = wb.generatePivotTable({
      sourceRange: 'A1:D4',
      rowDimCols: [0],
      colDimCols: [],
      valueCol: 1,
      aggFunc: 'SUM',
      showSubtotals: false,
      targetSheetName: 'CalcPivot',
      calculatedFields: [
        { name: 'MarginRatio', formula: 'Profit / Revenue' },
        { name: 'NetDiff', formula: 'Revenue - Cost' },
      ],
    });
    expect(pivotCreated).toBe(true);
    const pivotSheet = Object.values(wb.save().sheets).find((s) => s.name === 'CalcPivot')!;
    expect(pivotSheet).toBeDefined();
    // Row 0 = Pivot banner, Row 1 = Headers ([Region, Revenue (SUM), MarginRatio, NetDiff]), Row 2 = East, Row 3 = West
    expect(pivotSheet.cellData?.[1]?.[2]?.v).toBe('MarginRatio');
    expect(pivotSheet.cellData?.[1]?.[3]?.v).toBe('NetDiff');
    // East: Revenue = 1500, Cost = 900, Profit = 600 -> MarginRatio = 0.4, NetDiff = 600
    expect(Number(pivotSheet.cellData?.[2]?.[2]?.v)).toBeCloseTo(0.4, 4);
    expect(Number(pivotSheet.cellData?.[2]?.[3]?.v)).toBe(600);
    // West: Revenue = 800, Cost = 600, Profit = 200 -> MarginRatio = 0.25, NetDiff = 200
    expect(Number(pivotSheet.cellData?.[3]?.[2]?.v)).toBeCloseTo(0.25, 4);
    expect(Number(pivotSheet.cellData?.[3]?.[3]?.v)).toBe(200);

    // 4b. Static Cell Notes + Workbook Structure Lock + .xlsx round-trip
    expect(wb.setCellNote('s1', 1, 1, 'Audited Q1 East invoice')).toBe(true);
    expect(wb.getCellNote('s1', 1, 1)).toBe('Audited Q1 East invoice');
    expect(wb.getCellNotes('s1').length).toBe(1);

    expect(wb.setWorkbookStructureLocked(true)).toBe(true);
    expect(wb.isWorkbookStructureLocked()).toBe(true);
    expect(canMutateWorkbookStructure(wb.getTemplateMetadata())).toBe(false);

    // Attempting to insert a new sheet or Chart Sheet while locked is blocked!
    const blockedChartSheet = wb.insertChartSheet({
      chartType: 'column',
      categoryRange: 'A2:A4',
      valueRange: 'B2:B4',
    });
    expect(blockedChartSheet).toBeNull();
    const sheetCountBefore = wb.save().sheetOrder.length;
    const blockedInsert = await cmdSvc.executeCommand(InsertSheetCommand.id, {
      unitId: wb.getId(),
      index: 0,
      sheet: { id: 'blocked-s', name: 'Blocked' } as any,
    });
    expect(blockedInsert).toBe(false);
    expect(wb.save().sheetOrder.length).toBe(sheetCountBefore);

    // Verify <workbookProtection lockStructure="1"/> and xl/comments1.xml round-trip in .xlsx
    const lockedXlsx = await wb.exportXlsx();
    const parsedLocked = await parseXlsxBytesWithReport(lockedXlsx);
    expect((parsedLocked.workbookData as any).workbookStructureLocked).toBe(true);
    const rtNotes = (parsedLocked.workbookData as any).cellNotes as Array<{
      cellRef: string;
      text: string;
    }>;
    expect(rtNotes?.some((n) => n.cellRef === 'B2' && n.text.includes('Audited Q1 East invoice'))).toBe(
      true
    );

    // Unlock structure and verify mutation works again
    expect(wb.setWorkbookStructureLocked(false)).toBe(true);
    expect(canMutateWorkbookStructure(wb.getTemplateMetadata())).toBe(true);

    // 4c. Legacy .xls Export & Import: (1) Excel 2003 SpreadsheetML XML
    const xlsXmlBytes = await wb.exportLegacyXls();
    const xlsXmlText = new TextDecoder().decode(xlsXmlBytes);
    expect(xlsXmlText).toContain('urn:schemas-microsoft-com:office:spreadsheet');
    const fromXmlXls = importLegacyXlsToWorkbook(xlsXmlBytes, 'RoundTripXml');
    expect(fromXmlXls.sheetOrder.length).toBeGreaterThanOrEqual(2);
    const firstXmlSheet = fromXmlXls.sheets[fromXmlXls.sheetOrder[0]];
    expect(firstXmlSheet.cellData?.[1]?.[0]?.v).toBe('East');
    expect(firstXmlSheet.cellData?.[1]?.[1]?.v).toBe(1000);
    expect(firstXmlSheet.mergeData?.length).toBeGreaterThanOrEqual(1);

    // (2) HTML-table .xls with colspan/rowspan and formula attribute
    const htmlXls = new TextEncoder().encode(
      `<html><body><table data-sheet-name="HtmlReport">
        <tr><th colspan="2" style="background:#F3F5FF;color:#2C53F1">Header Span</th><th>Total</th></tr>
        <tr><td>Item A</td><td>125.5</td><td data-formula="=B2*2">251</td></tr>
      </table></body></html>`
    );
    const fromHtmlXls = importLegacyXlsToWorkbook(htmlXls);
    const htmlSheet = fromHtmlXls.sheets[fromHtmlXls.sheetOrder[0]];
    expect(htmlSheet.name).toBe('HtmlReport');
    expect(htmlSheet.mergeData?.[0]).toEqual({
      startRow: 0,
      endRow: 0,
      startColumn: 0,
      endColumn: 1,
    });
    expect(htmlSheet.cellData?.[1]?.[1]?.v).toBe(125.5);
    expect(htmlSheet.cellData?.[1]?.[2]?.f).toBe('=B2*2');

    // (3) Binary OLE2 CFB (`0xD0 0xCF 0x11 0xE0`) + BIFF8 (`BOUNDSHEET`, `SST`, `LABELSST`, `NUMBER`, `DIMENSION`)
    const biffCfbBytes = encodeWorkbookToBiff8XlsBytes(wb.save());
    expect(Array.from(biffCfbBytes.slice(0, 4))).toEqual([0xd0, 0xcf, 0x11, 0xe0]);
    const fromBiffCfb = importLegacyXlsToWorkbook(biffCfbBytes);
    const biffSheet = fromBiffCfb.sheets[fromBiffCfb.sheetOrder[0]];
    expect(biffSheet.name).toBe('Ledger');
    expect(biffSheet.cellData?.[1]?.[0]?.v).toBe('East');
    expect(biffSheet.cellData?.[1]?.[1]?.v).toBe(1000);

    // (4) Synthetic OLE2 CFB + BIFF8 with `LABEL` (0x0204), `RK` (0x027E), and `MULRK` (0x00BD) records
    const bofGlobals = buildBiffRecord(
      0x0809,
      new Uint8Array([0x00, 0x06, 0x05, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00])
    );
    const eofRec = buildBiffRecord(0x000a, new Uint8Array(0));
    // BOUNDSHEET placeholder (8-byte payload: 4B bofOffset + 2B flags + 1B len + 1B latin1 flag + 'RKTest')
    const bsPayload = new Uint8Array(8 + 6);
    const bsDv = new DataView(bsPayload.buffer);
    bsPayload[6] = 6;
    bsPayload[7] = 0; // compressed Latin1
    bsPayload.set(new TextEncoder().encode('RKTest'), 8);
    const boundsheetRec = buildBiffRecord(0x0085, bsPayload);
    const sheetBofOffset = bofGlobals.length + boundsheetRec.length + eofRec.length;
    bsDv.setUint32(0, sheetBofOffset, true);

    const bofSheet = buildBiffRecord(
      0x0809,
      new Uint8Array([0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00])
    );
    // LABEL (0x0204) at R0C0 = "Metric"
    const labelStr = new TextEncoder().encode('Metric');
    const labelPayload = new Uint8Array(9 + labelStr.length);
    const lblDv = new DataView(labelPayload.buffer);
    lblDv.setUint16(0, 0, true); // row 0
    lblDv.setUint16(2, 0, true); // col 0
    lblDv.setUint16(4, 0, true); // xf
    lblDv.setUint16(6, labelStr.length, true);
    labelPayload[8] = 0; // 8-bit Latin1
    labelPayload.set(labelStr, 9);
    const labelRec = buildBiffRecord(0x0204, labelPayload);

    // RK (0x027E) at R1C0: integer RK (flag bit 1 = 1 -> (42 << 2) | 0x02) -> 42; plus div-100 flag (bit 0 = 1) -> 0.42
    const rkVal42 = (42 << 2) | 0x02;
    expect(decodeBiffRkNumber(rkVal42)).toBe(42);
    const rkPayload = new Uint8Array(10);
    const rkDv = new DataView(rkPayload.buffer);
    rkDv.setUint16(0, 1, true); // row 1
    rkDv.setUint16(2, 0, true); // col 0
    rkDv.setUint16(4, 0, true); // xf
    rkDv.setUint32(6, rkVal42 >>> 0, true);
    const rkRec = buildBiffRecord(0x027E, rkPayload);

    // MULRK (0x00BD) at R1, C1..C2: two RK values [125 (int), 3.75 (int 375 / 100)]
    const mulrkPayload = new Uint8Array(4 + 2 * 6 + 2);
    const mrkDv = new DataView(mulrkPayload.buffer);
    mrkDv.setUint16(0, 1, true); // row 1
    mrkDv.setUint16(2, 1, true); // firstCol 1
    mrkDv.setUint16(4, 0, true); // xf1
    mrkDv.setUint32(6, ((125 << 2) | 0x02) >>> 0, true);
    mrkDv.setUint16(10, 0, true); // xf2
    mrkDv.setUint32(12, ((375 << 2) | 0x03) >>> 0, true); // 375 / 100 = 3.75
    mrkDv.setUint16(16, 2, true); // lastCol 2
    const mulrkRec = buildBiffRecord(0x00bd, mulrkPayload);

    const syntheticStream = concatUint8([
      bofGlobals,
      boundsheetRec,
      eofRec,
      bofSheet,
      labelRec,
      rkRec,
      mulrkRec,
      eofRec,
    ]);
    const syntheticCfb = wrapBiff8InMinimalOle2Cfb(syntheticStream);
    const parsedRkWb = importLegacyXlsToWorkbook(syntheticCfb);
    const rkSheet = parsedRkWb.sheets[parsedRkWb.sheetOrder[0]];
    expect(rkSheet.name).toBe('RKTest');
    expect(rkSheet.cellData?.[0]?.[0]?.v).toBe('Metric');
    expect(rkSheet.cellData?.[1]?.[0]?.v).toBe(42);
    expect(rkSheet.cellData?.[1]?.[1]?.v).toBe(125);
    expect(Number(rkSheet.cellData?.[1]?.[2]?.v)).toBeCloseTo(3.75, 4);

    univer.dispose();
  });
});
