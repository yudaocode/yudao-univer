import fs from 'node:fs';
import path from 'node:path';
import {
  CellValueType,
  type IWorkbookData,
  LocaleType,
  Univer,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import {
  anchorCellToSheetPx,
  applyOoxmlColorTransforms,
  decodeXlsx,
  decodeXlsxWithReport,
  DEFAULT_XLSX_THEME_COLORS,
  encodeXlsx,
  exportSheetFromUnit,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  extractStoreZipEntries,
  getSheetIoCapabilities,
  importXlsxToSnapshot,
  importXlsxToSnapshotWithReport,
  inspectWorkbookExportCapabilities,
  inspectXlsx,
  ISheetIoService,
  type ISheetPrintConfig,
  type IXlsxSheetGeometry,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  parseXlsxChartPartXml,
  parseXlsxThemeColors,
  SheetIoService,
  sheetPxToAnchorCell,
  UniverSheetsExtPlugin,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
} from '../index';

function createStoreZipBytes(entries: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array): number => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  };

  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = enc.encode(entry.name);
    const data = typeof entry.content === 'string' ? enc.encode(entry.content) : entry.content;
    const crc = crc32(data);

    const local = new Uint8Array(30 + nameBytes.length + data.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x5821, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    local.set(nameBytes, 30);
    local.set(data, 30 + nameBytes.length);
    localParts.push(local);

    const central = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x5821, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    central.set(nameBytes, 46);
    centralParts.push(central);

    offset += local.length;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const out = new Uint8Array(offset + centralSize + 22);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.length;
  }
  for (const p of centralParts) {
    out.set(p, pos);
    pos += p.length;
  }
  out.set(eocd, pos);
  return out;
}

describe('v1.6.216 Sheets Codec, Chart, Print, IO & Pagination Fidelity Suite', () => {
  describe('D2 — XLSX Chart Missing Sheet Ref & Skipped Chart Handling', () => {
    function buildChartTestWorkbook(): IWorkbookData & Record<string, any> {
      return {
        id: 'wb-d2',
        name: 'D2 Chart Guard',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s-owner'],
        sheets: {
          's-owner': {
            id: 's-owner',
            name: 'OwnerSheet',
            cellData: {
              0: {
                0: { v: 'Month', t: CellValueType.STRING },
                1: { v: 'Sales', t: CellValueType.STRING },
              },
              1: { 0: { v: 'Jan', t: CellValueType.STRING }, 1: { v: 100, t: CellValueType.NUMBER } },
              2: { 0: { v: 'Feb', t: CellValueType.STRING }, 1: { v: 200, t: CellValueType.NUMBER } },
              3: { 0: { v: 'Mar', t: CellValueType.STRING }, 1: { v: 300, t: CellValueType.NUMBER } },
              4: { 0: { v: 'Apr', t: CellValueType.STRING }, 1: { v: 400, t: CellValueType.NUMBER } },
            },
          } as any,
        },
        __templateMetadata: {
          charts: [
            {
              id: 'chart-valid',
              sheetId: 's-owner',
              chartType: 'column',
              title: 'Valid Sales',
              categoryRange: "'OwnerSheet'!$A$2:$A$5",
              valueRange: "'OwnerSheet'!$B$2:$B$5",
              left: 240,
              top: 20,
              width: 360,
              height: 220,
            },
            {
              id: 'chart-missing-val',
              sheetId: 's-owner',
              chartType: 'line',
              title: 'Missing Value Sheet',
              categoryRange: "'OwnerSheet'!$A$2:$A$5",
              valueRange: "'不存在'!$B$2:$B$5",
              series: [{ name: 'Broken', valueRange: "'不存在'!$B$2:$B$5" }],
              left: 240,
              top: 260,
              width: 360,
              height: 220,
            },
            {
              id: 'chart-empty-spec',
              sheetId: 's-owner',
              chartType: 'bar',
              title: 'Empty Spec',
              valueRange: '',
              left: 240,
              top: 500,
              width: 360,
              height: 220,
            },
            {
              id: 'chart-unsupported-funnel',
              sheetId: 's-owner',
              chartType: 'funnel' as any,
              title: 'Funnel Chart',
              categoryRange: 'A2:A5',
              valueRange: 'B2:B5',
              left: 620,
              top: 20,
              width: 360,
              height: 220,
            },
          ],
        },
      };
    }

    it('never rewrites missing sheet refs to baseSheet, reports accurate capabilities, skips by default with warnings, and throws XlsxExportError in strict mode', async () => {
      const wb = buildChartTestWorkbook();

      const caps = inspectWorkbookExportCapabilities(wb);
      expect(caps.nativeChartCount).toBe(1);
      expect(caps.skippedChartCount).toBe(2);
      expect(caps.unsupportedChartCount).toBe(3); // 1 unsupported radar + 2 skipped
      expect(caps.structuredWarnings.map((w) => w.code)).toEqual(
        expect.arrayContaining(['CHART_REF_SHEET_MISSING', 'CHART_BUILD_SKIPPED', 'UNSUPPORTED_CHART'])
      );
      const missingWarn = caps.structuredWarnings.find((w) => w.code === 'CHART_REF_SHEET_MISSING');
      expect(missingWarn?.ref).toBe("'不存在'!$B$2:$B$5");

      // Default mode: skips invalid/unsupported charts, keeps valid chart, never rewrites missing sheet to OwnerSheet
      const report = await exportXlsxBytesWithReport(wb);
      expect(report.bytes.byteLength).toBeGreaterThan(200);
      expect(report.warnings.map((w) => w.code)).toEqual(
        expect.arrayContaining(['CHART_REF_SHEET_MISSING', 'CHART_BUILD_SKIPPED', 'UNSUPPORTED_CHART'])
      );

      const zipEntries = extractStoreZipEntries(report.bytes);
      const chartFiles = Object.keys(zipEntries).filter((k) => /^xl\/charts\/chart\d+\.xml$/.test(k));
      expect(chartFiles).toHaveLength(1);
      expect(zipEntries[chartFiles[0]]).toContain("<c:f>'OwnerSheet'!$B$2:$B$5</c:f>");
      expect(zipEntries[chartFiles[0]]).not.toContain('Broken');
      expect(zipEntries[chartFiles[0]]).not.toContain('不存在');

      // Also verify missing sheet on categoryRange, nameRef, and dataRange
      for (const fieldPatch of [
        { categoryRange: "'MissingCat'!$A$2:$A$5", valueRange: "'OwnerSheet'!$B$2:$B$5" },
        {
          categoryRange: "'OwnerSheet'!$A$2:$A$5",
          valueRange: "'OwnerSheet'!$B$2:$B$5",
          series: [{ nameRef: "'MissingName'!$B$1", valueRange: "'OwnerSheet'!$B$2:$B$5" }],
        },
        { dataRange: "'MissingData'!$A$1:$B$5", valueRange: '' },
      ]) {
        const singleBrokenWb: IWorkbookData & Record<string, any> = {
          ...wb,
          __templateMetadata: {
            charts: [
              {
                id: 'c-single',
                sheetId: 's-owner',
                chartType: 'column',
                ...fieldPatch,
              },
            ],
          },
        };
        const singleRep = await exportXlsxBytesWithReport(singleBrokenWb);
        expect(singleRep.warnings[0]?.code).toBe('CHART_REF_SHEET_MISSING');

        expect(() => exportXlsxBytes(singleBrokenWb, undefined, { strictCharts: true })).toThrowError(
          XlsxExportError
        );
        try {
          await exportXlsxBytesWithReport(singleBrokenWb, { strict: true });
          expect.unreachable('Expected strict export to throw XlsxExportError');
        } catch (err) {
          expect(err).toBeInstanceOf(XlsxExportError);
          expect((err as XlsxExportError).code).toBe('CHART_REF_SHEET_MISSING');
        }
      }
    });
  });

  describe('D3 — XLSX Chart Theme Colors (schemeClr, prstClr, sysClr + lumMod/lumOff/tint/shade)', () => {
    it('parses xl/theme/theme1.xml clrScheme + aliases, resolves srgbClr/schemeClr/prstClr/sysClr transforms, falls back to Office theme, and warns on unresolved solidFill', async () => {
      const customThemeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom Theme">
  <a:themeElements>
    <a:clrScheme name="Corporate">
      <a:dk1><a:sysClr val="windowText" lastClr="111827"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="F9FAFB"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2>
      <a:lt2><a:srgbClr val="E5E7EB"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="DC2626"/></a:accent2>
      <a:accent3><a:srgbClr val="16A34A"/></a:accent3>
      <a:accent4><a:srgbClr val="D97706"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5>
      <a:accent6><a:srgbClr val="0891B2"/></a:accent6>
      <a:hlink><a:srgbClr val="0284C7"/></a:hlink>
      <a:folHlink><a:srgbClr val="9333EA"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>`;

      const themeMap = parseXlsxThemeColors(customThemeXml);
      expect(themeMap.dk1).toBe('#111827');
      expect(themeMap.tx1).toBe('#111827');
      expect(themeMap.lt1).toBe('#F9FAFB');
      expect(themeMap.bg1).toBe('#F9FAFB');
      expect(themeMap.tx2).toBe('#1F2937');
      expect(themeMap.bg2).toBe('#E5E7EB');
      expect(themeMap.accent1).toBe('#2563EB');

      // Direct transform math check (Office accent1 #4472C4 + lumMod 60000 + lumOff 40000 -> #8FAADC)
      expect(
        applyOoxmlColorTransforms(DEFAULT_XLSX_THEME_COLORS.accent1, {
          lumMod: 60000,
          lumOff: 40000,
        })
      ).toBe('#8FAADC');
      expect(applyOoxmlColorTransforms('#4080C0', { shade: 50000 })).toBe('#204060');
      expect(applyOoxmlColorTransforms('#000000', { tint: 50000 })).toBe('#808080');

      // Build an XLSX archive with theme1.xml, series schemeClr/prstClr/sysClr + pie dPt colors + one unsupported scrgbClr
      const baseWb: IWorkbookData & Record<string, any> = {
        id: 'wb-d3',
        name: 'Theme Workbook',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Data',
            cellData: {
              0: {
                0: { v: 'Cat', t: CellValueType.STRING },
                1: { v: 'S1', t: CellValueType.STRING },
                2: { v: 'S2', t: CellValueType.STRING },
                3: { v: 'S3', t: CellValueType.STRING },
              },
              1: {
                0: { v: 'A', t: CellValueType.STRING },
                1: { v: 10, t: CellValueType.NUMBER },
                2: { v: 20, t: CellValueType.NUMBER },
                3: { v: 30, t: CellValueType.NUMBER },
              },
              2: {
                0: { v: 'B', t: CellValueType.STRING },
                1: { v: 40, t: CellValueType.NUMBER },
                2: { v: 50, t: CellValueType.NUMBER },
                3: { v: 60, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
        __templateMetadata: {
          charts: [
            {
              id: 'c1',
              sheetId: 's1',
              chartType: 'column',
              categoryRange: 'A2:A3',
              valueRange: 'B2:D3',
            },
            {
              id: 'c2',
              sheetId: 's1',
              chartType: 'pie',
              categoryRange: 'A2:A3',
              valueRange: 'B2:B3',
            },
          ],
        },
      };

      const rawBytes = exportXlsxBytes(baseWb);
      const rawEntries = extractStoreZipEntries(rawBytes);
      rawEntries['xl/theme/theme1.xml'] = customThemeXml;
      rawEntries['xl/charts/chart1.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:v>Series 1</c:v></c:tx>
          <c:spPr><a:solidFill><a:schemeClr val="tx1"><a:tint val="50000"/></a:schemeClr></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef></c:val>
        </c:ser>
        <c:ser>
          <c:idx val="1"/><c:order val="1"/>
          <c:tx><c:v>Series 2</c:v></c:tx>
          <c:spPr><a:solidFill><a:prstClr val="coral"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>'Data'!$C$2:$C$3</c:f></c:numRef></c:val>
        </c:ser>
        <c:ser>
          <c:idx val="2"/><c:order val="2"/>
          <c:tx><c:v>Series 3</c:v></c:tx>
          <c:spPr><a:solidFill><a:scrgbClr r="50000" g="20000" b="10000"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>'Data'!$D$2:$D$3</c:f></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;
      rawEntries['xl/charts/chart2.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:plotArea>
      <c:pieChart>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:dPt>
          <c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:sysClr val="windowText" lastClr="334155"><a:shade val="50000"/></a:sysClr></a:solidFill></c:spPr></c:dPt>
          <c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef></c:val>
        </c:ser>
      </c:pieChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;

      const patchedZip = createStoreZipBytes(
        Object.entries(rawEntries).map(([name, content]) => ({ name, content }))
      );

      const { workbookData, warnings } = await decodeXlsxWithReport(patchedZip);
      expect(warnings.some((w) => w.code === 'CHART_THEME_COLOR_DROPPED')).toBe(true);

      const charts = (workbookData as Record<string, any>).__templateMetadata?.charts;
      expect(charts).toHaveLength(2);
      const colChart = charts[0];
      expect(colChart.palette[0]).toBe(applyOoxmlColorTransforms('#111827', { tint: 50000 }));
      expect(colChart.palette[1]).toBe('#FF7F50');
      expect(colChart.series[0].color).toBe(applyOoxmlColorTransforms('#111827', { tint: 50000 }));
      expect(colChart.series[1].color).toBe('#FF7F50'); // coral preset

      const pieChart = charts[1];
      expect(pieChart.palette[0]).toBe('#2563EB'); // custom theme accent1
      expect(pieChart.palette[1]).toBe(applyOoxmlColorTransforms('#334155', { shade: 50000 }));

      // Also verify fallback to standard Office theme when theme1.xml is omitted + SheetIoService warning propagation
      delete rawEntries['xl/theme/theme1.xml'];
      const zipWithoutTheme = createStoreZipBytes(
        Object.entries(rawEntries).map(([name, content]) => ({ name, content }))
      );
      const fallbackDecoded = await inspectXlsx(zipWithoutTheme);
      const fallbackPie = (fallbackDecoded.workbookData as Record<string, any>).__templateMetadata
        .charts[1];
      expect(fallbackPie.palette[0]).toBe('#4472C4'); // Standard Office accent1

      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverRenderEnginePlugin);
      univer.registerPlugin(UniverFormulaEnginePlugin);
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);
      const ioService = univer.__getInjector().get(ISheetIoService);
      const outcome = await ioService.importSheetWithReport(
        new File([patchedZip as BlobPart], 'theme-chart.xlsx'),
        { target: 'browser' }
      );
      expect(outcome.warnings.some((w) => w.code === 'CHART_THEME_COLOR_DROPPED')).toBe(true);
      univer.dispose();
    });
  });

  describe('D5 — XLSX Print Settings Full Round-Trip & ECMA-376 Element Sequence', () => {
    it('exports exact OOXML tags for A4 + landscape + fitWidth + repeatHeaderRow=1 + printArea=A1:E20 and restores all on importXlsxToSnapshot', async () => {
      const printCfg: Partial<ISheetPrintConfig> = {
        paperOrientation: 'landscape',
        scaleMode: 'fitWidth',
        repeatHeaderRow: 1,
        paperSize: 'A4',
        printArea: 'A1:E20',
        horizontalCentered: true,
        verticalCentered: false,
        showGridlines: true,
        headings: true,
        margins: {
          left: 12.7,
          right: 12.7,
          top: 19.05,
          bottom: 19.05,
          header: 7.62,
          footer: 7.62,
          unit: 'mm',
        },
        rowBreaks: [10, 20],
        colBreaks: [5],
      };

      const wb: IWorkbookData = {
        id: 'wb-d5-1',
        name: 'Print RoundTrip',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s-print'],
        sheets: {
          's-print': {
            id: 's-print',
            name: 'Summary',
            cellData: {
              0: { 0: { v: 'Header', t: CellValueType.STRING } },
              1: { 0: { v: 'Row 1', t: CellValueType.STRING } },
            },
            mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }],
          } as any,
        },
        resources: [
          {
            name: 'YUDAO_SHEETS_PRINT_CONFIG',
            data: JSON.stringify(printCfg),
          },
          {
            name: 'SHEET_AUTO_FILTER_PLUGIN',
            data: JSON.stringify({ 's-print': { ref: 'A1:E10' } }),
          },
        ],
      };

      const bytes = exportXlsxBytes(wb);
      const entries = extractStoreZipEntries(bytes);
      const sheetXml = entries['xl/worksheets/sheet1.xml'];
      const wbXml = entries['xl/workbook.xml'];

      expect(sheetXml).toContain('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
      expect(sheetXml).toContain(
        '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
      );
      expect(sheetXml).toContain(
        '<printOptions horizontalCentered="1" verticalCentered="0" gridLines="1" gridLinesSet="1" headings="1"/>'
      );
      expect(sheetXml).toContain(
        '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
      );
      expect(sheetXml).toContain(
        '<rowBreaks count="2" manualBreakCount="2"><brk id="10" max="16383" man="1"/><brk id="20" max="16383" man="1"/></rowBreaks>'
      );
      expect(sheetXml).toContain(
        '<colBreaks count="1" manualBreakCount="1"><brk id="5" max="1048575" man="1"/></colBreaks>'
      );
      expect(wbXml).toContain(
        `<definedName name="_xlnm.Print_Area" localSheetId="0">'Summary'!$A$1:$E$20</definedName>`
      );
      expect(wbXml).toContain(
        `<definedName name="_xlnm.Print_Titles" localSheetId="0">'Summary'!$1:$1</definedName>`
      );

      // Verify strict ECMA-376 child element sequence inside <worksheet>
      const expectedOrder = [
        '<sheetPr>',
        '<sheetData>',
        '<autoFilter ',
        '<mergeCells ',
        '<printOptions ',
        '<pageMargins ',
        '<pageSetup ',
        '<rowBreaks ',
        '<colBreaks ',
      ];
      let prevPos = -1;
      for (const token of expectedOrder) {
        const pos = sheetXml.indexOf(token);
        expect(pos).toBeGreaterThan(prevPos);
        prevPos = pos;
      }

      // Import back via importXlsxToSnapshot and verify full restoration
      const restored = await importXlsxToSnapshot(bytes);
      const printRes = restored.resources?.find((r) => r.name === 'YUDAO_SHEETS_PRINT_CONFIG');
      expect(printRes).toBeDefined();
      const restoredPrint = JSON.parse(printRes!.data) as ISheetPrintConfig;
      expect(restoredPrint.paperSize).toBe('A4');
      expect(restoredPrint.orientation).toBe('landscape');
      expect(restoredPrint.paperOrientation).toBe('landscape');
      expect(restoredPrint.scaleMode).toBe('fitWidth');
      expect(restoredPrint.fitToWidth).toBe(1);
      expect(restoredPrint.fitToHeight).toBe(0);
      expect(restoredPrint.repeatHeaderRow).toBe(1);
      expect(restoredPrint.printArea).toBe('A1:E20');
      expect(restoredPrint.horizontalCentered).toBe(true);
      expect(restoredPrint.verticalCentered).toBe(false);
      expect(restoredPrint.showGridlines).toBe(true);
      expect(restoredPrint.headings).toBe(true);
      expect(restoredPrint.rowBreaks).toEqual([10, 20]);
      expect(restoredPrint.colBreaks).toEqual([5]);
      expect(restoredPrint.margins?.left).toBeCloseTo(12.7, 6);
      expect(restoredPrint.margins?.top).toBeCloseTo(19.05, 6);
      expect(restoredPrint.pageMargins?.left).toBeCloseTo(0.5, 6);
    });

    it('round-trips multi-sheet bySheetId print settings across paper sizes (A3/A5/Letter/Legal/B5), fitHeight, fitPage, custom zoom scale, px margins, and repeatHeaderCol', async () => {
      const wb: IWorkbookData = {
        id: 'wb-d5-multi',
        name: 'Multi Sheet Print',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1', 's2', 's3'],
        sheets: {
          s1: {
            id: 's1',
            name: 'WideOps',
            cellData: { 0: { 0: { v: 'W', t: CellValueType.STRING } } },
          } as any,
          s2: {
            id: 's2',
            name: 'TallLedger',
            cellData: { 0: { 0: { v: 'T', t: CellValueType.STRING } } },
          } as any,
          s3: {
            id: 's3',
            name: 'ActualZoom',
            cellData: { 0: { 0: { v: 'Z', t: CellValueType.STRING } } },
          } as any,
        },
        resources: [
          {
            name: 'YUDAO_SHEETS_PRINT_CONFIG',
            data: JSON.stringify({
              paperSize: 'A3',
              paperOrientation: 'landscape',
              scaleMode: 'fitPage',
              bySheetId: {
                s1: {
                  paperSize: 'A3',
                  paperOrientation: 'landscape',
                  scaleMode: 'fitPage',
                  repeatHeaderRow: 2,
                  repeatHeaderCol: '$A:$B',
                  printArea: 'A1:H50',
                  margins: { left: 48, right: 48, top: 72, bottom: 72, header: 24, footer: 24, unit: 'px' },
                },
                s2: {
                  paperSize: 'Legal',
                  paperOrientation: 'portrait',
                  scaleMode: 'fitHeight',
                },
                s3: {
                  paperSize: 'B5',
                  paperOrientation: 'portrait',
                  scaleMode: 'actual',
                  scale: 85,
                },
              },
            } satisfies Partial<ISheetPrintConfig>),
          },
        ],
      };

      const bytes = exportXlsxBytes(wb);
      const entries = extractStoreZipEntries(bytes);
      expect(entries['xl/worksheets/sheet1.xml']).toContain(
        '<pageSetup paperSize="8" orientation="landscape" fitToWidth="1" fitToHeight="1"/>'
      );
      expect(entries['xl/worksheets/sheet2.xml']).toContain(
        '<pageSetup paperSize="5" orientation="portrait" fitToWidth="0" fitToHeight="1"/>'
      );
      expect(entries['xl/worksheets/sheet3.xml']).toContain(
        '<pageSetup paperSize="13" scale="85" orientation="portrait"/>'
      );
      expect(entries['xl/worksheets/sheet3.xml']).not.toContain('fitToPage="1"');
      expect(entries['xl/workbook.xml']).toContain(
        `<definedName name="_xlnm.Print_Titles" localSheetId="0">'WideOps'!$A:$B,'WideOps'!$1:$2</definedName>`
      );

      const restored = await importXlsxToSnapshot(bytes);
      const printRes = JSON.parse(
        restored.resources!.find((r) => r.name === 'YUDAO_SHEETS_PRINT_CONFIG')!.data
      ) as ISheetPrintConfig;
      const importedOrder = restored.sheetOrder!;
      expect(printRes.bySheetId?.[importedOrder[0]]?.paperSize).toBe('A3');
      expect(printRes.bySheetId?.[importedOrder[0]]?.scaleMode).toBe('fitPage');
      expect(printRes.bySheetId?.[importedOrder[0]]?.repeatHeaderRow).toBe(2);
      expect(printRes.bySheetId?.[importedOrder[0]]?.repeatHeaderCol).toBe('$A:$B');
      expect(printRes.bySheetId?.[importedOrder[0]]?.pageMargins?.left).toBeCloseTo(0.5, 6); // 48px / 96dpi = 0.5in

      expect(printRes.bySheetId?.[importedOrder[1]]?.paperSize).toBe('Legal');
      expect(printRes.bySheetId?.[importedOrder[1]]?.scaleMode).toBe('fitHeight');

      expect(printRes.bySheetId?.[importedOrder[2]]?.paperSize).toBe('B5');
      expect(printRes.bySheetId?.[importedOrder[2]]?.scaleMode).toBe('actual');
      expect(printRes.bySheetId?.[importedOrder[2]]?.scale).toBe(85);
    });
  });

  describe('D6 — paginateWorkbookSnapshot Multi-Sheet Semantics, Cross-Page Merge Carry, Auxiliary Shift & paginateAllWorksheets', () => {
    function buildRows(count: number, prefix: string) {
      const cells: Record<number, Record<number, any>> = {};
      for (let r = 0; r < count; r++) {
        cells[r] = {
          0: { v: `${prefix}-R${r}`, t: CellValueType.STRING },
          1: { v: r * 10, t: CellValueType.NUMBER },
        };
      }
      return cells;
    }

    it('paginates ONLY the active worksheet when sheetId is omitted, leaving all other worksheets 100% intact', () => {
      const wb: IWorkbookData = {
        id: 'wb-d6-multi',
        name: 'Multi Sheet Pagination',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['sheet1', 'sheet2'],
        sheets: {
          sheet1: {
            id: 'sheet1',
            name: 'Sheet1',
            cellData: buildRows(30, 'S1'),
          } as any,
          sheet2: {
            id: 'sheet2',
            name: 'Sheet2',
            cellData: buildRows(100, 'S2'),
          } as any,
        },
      };

      const paged = paginateWorkbookSnapshot(wb, { pageSize: 10, headerRows: 0 });
      expect(paged.totalPages).toBe(3);
      expect(paged.pages).toHaveLength(3);

      paged.pages!.forEach((pageSnap, idx) => {
        const s1Rows = Object.keys(pageSnap.sheets.sheet1.cellData ?? {});
        const s2Rows = Object.keys(pageSnap.sheets.sheet2.cellData ?? {});
        expect(s1Rows).toHaveLength(10);
        expect(pageSnap.sheets.sheet1.cellData?.[0]?.[0]?.v).toBe(`S1-R${idx * 10}`);
        // sheet2 MUST keep all 100 rows untouched!
        expect(s2Rows).toHaveLength(100);
        expect(pageSnap.sheets.sheet2.cellData?.[0]?.[0]?.v).toBe('S2-R0');
        expect(pageSnap.sheets.sheet2.cellData?.[99]?.[0]?.v).toBe('S2-R99');
      });

      // Paginating all worksheets independently with paginateAllWorksheets
      const allPaged = paginateAllWorksheets(wb, { pageSize: 10, headerRows: 0 });
      expect(allPaged.sheetOrder).toEqual(['sheet1', 'sheet2']);
      expect(allPaged.activeSheetId).toBe('sheet1');
      expect(allPaged.bySheetId.sheet1.totalPages).toBe(3);
      expect(allPaged.bySheetId.sheet1.rowRanges).toEqual([
        { startRow: 0, endRow: 9 },
        { startRow: 10, endRow: 19 },
        { startRow: 20, endRow: 29 },
      ]);
      expect(allPaged.bySheetId.sheet2.totalPages).toBe(10);
      expect(allPaged.bySheetId.sheet2.pages).toHaveLength(10);
      expect(allPaged.bySheetId.sheet2.rowRanges[9]).toEqual({ startRow: 90, endRow: 99 });
    });

    it('carries cross-page merged cell origin value & style onto continuation pages and shifts drawings, conditional formatting, and auto-filter', () => {
      const cells = buildRows(20, 'Row');
      // Merged range A9:A12 -> 0-based rows 8..11
      cells[8][0] = {
        v: 'MERGED_GROUP_ALPHA',
        t: CellValueType.STRING,
        s: 'style-bold-header',
        custom: { badge: 'carry-meta' },
      };
      delete cells[9][0];
      delete cells[10][0];
      delete cells[11][0];

      const wb: IWorkbookData & Record<string, any> = {
        id: 'wb-d6-merge-aux',
        name: 'Cross Page Merge & Aux',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {
          'style-bold-header': { bl: 1, bg: { rgb: '#EEF2FF' } },
        },
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Main',
            cellData: cells,
            mergeData: [{ startRow: 8, endRow: 11, startColumn: 0, endColumn: 0 }],
          } as any,
          s2: {
            id: 's2',
            name: 'Other',
            cellData: buildRows(5, 'Other'),
          } as any,
        },
        resources: [
          {
            name: 'SHEET_DRAWING_PLUGIN',
            data: JSON.stringify({
              s1: {
                data: {
                  'img-p1': {
                    drawingId: 'img-p1',
                    sheetTransform: {
                      from: { column: 2, row: 3, columnOffset: 0, rowOffset: 0 },
                      to: { column: 4, row: 5, columnOffset: 0, rowOffset: 0 },
                    },
                  },
                  'img-p2': {
                    drawingId: 'img-p2',
                    sheetTransform: {
                      from: { column: 2, row: 12, columnOffset: 0, rowOffset: 4 },
                      to: { column: 4, row: 15, columnOffset: 0, rowOffset: 0 },
                    },
                  },
                },
                order: ['img-p1', 'img-p2'],
              },
              s2: {
                data: {
                  'img-s2': {
                    drawingId: 'img-s2',
                    sheetTransform: { from: { column: 1, row: 2 } },
                  },
                },
                order: ['img-s2'],
              },
            }),
          },
          {
            name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
            data: JSON.stringify({
              s1: [
                {
                  cfId: 'cf-page1-only',
                  ranges: [{ startRow: 1, endRow: 4, startColumn: 1, endColumn: 1 }],
                },
                {
                  cfId: 'cf-spanning',
                  ranges: [{ startRow: 5, endRow: 14, startColumn: 1, endColumn: 1 }],
                },
                {
                  cfId: 'cf-page2-only',
                  ranges: [{ startRow: 13, endRow: 18, startColumn: 1, endColumn: 1 }],
                },
              ],
            }),
          },
          {
            name: 'SHEET_AUTO_FILTER_PLUGIN',
            data: JSON.stringify({
              s1: {
                ref: { startRow: 0, endRow: 19, startColumn: 0, endColumn: 1 },
              },
            }),
          },
        ],
        __templateMetadata: {
          charts: [
            {
              id: 'chart-p2',
              sheetId: 's1',
              chartType: 'column',
              valueRange: 'B1:B5',
              left: 120,
              top: 12 * 24, // row 12 on 24px default row height -> page 2 local row 2 (top = 48)
              width: 300,
              height: 72,
            },
          ],
        },
      };

      const paged = paginateWorkbookSnapshot(wb, { pageSize: 10, headerRows: 0 });
      expect(paged.totalPages).toBe(2);
      const [page1, page2] = paged.pages!;

      // Cross-page merge clipped cleanly on page 1 (rows 8..9) and page 2 (rows 0..1)
      expect(page1.sheets.s1.mergeData).toEqual([
        { startRow: 8, endRow: 9, startColumn: 0, endColumn: 0 },
      ]);
      expect(page2.sheets.s1.mergeData).toEqual([
        { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 },
      ]);

      // Continuation top-left cell on page 2 (A1 -> row 0, col 0) carries value, type, style & custom!
      expect(page2.sheets.s1.cellData?.[0]?.[0]?.v).toBe('MERGED_GROUP_ALPHA');
      expect(page2.sheets.s1.cellData?.[0]?.[0]?.t).toBe(CellValueType.STRING);
      expect(page2.sheets.s1.cellData?.[0]?.[0]?.s).toBe('style-bold-header');
      expect(page2.sheets.s1.cellData?.[0]?.[0]?.custom).toEqual({ badge: 'carry-meta' });

      // Drawings clipped & shifted per page
      const p1Drawings = JSON.parse(
        page1.resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data
      );
      const p2Drawings = JSON.parse(
        page2.resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data
      );
      expect(p1Drawings.s1.order).toEqual(['img-p1']);
      expect(p1Drawings.s1.data['img-p1'].sheetTransform.from.row).toBe(3);
      expect(p2Drawings.s1.order).toEqual(['img-p2']);
      expect(p2Drawings.s1.data['img-p2'].sheetTransform.from.row).toBe(2); // 12 -> 2
      expect(p2Drawings.s1.data['img-p2'].sheetTransform.to.row).toBe(5); // 15 -> 5
      expect(p2Drawings.s2.order).toEqual(['img-s2']); // s2 untouched

      // Template chart top shifted on page 2 and omitted on page 1
      expect((page1 as any).__templateMetadata.charts).toHaveLength(0);
      expect((page2 as any).__templateMetadata.charts).toHaveLength(1);
      expect((page2 as any).__templateMetadata.charts[0].top).toBe(2 * 24);

      // Conditional formatting intersected & shifted
      const p1Cf = JSON.parse(
        page1.resources!.find((r) => r.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN')!.data
      ).s1;
      const p2Cf = JSON.parse(
        page2.resources!.find((r) => r.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN')!.data
      ).s1;
      expect(p1Cf.map((c: any) => c.cfId)).toEqual(['cf-page1-only', 'cf-spanning']);
      expect(p1Cf[1].ranges[0]).toEqual({ startRow: 5, endRow: 9, startColumn: 1, endColumn: 1 });
      expect(p2Cf.map((c: any) => c.cfId)).toEqual(['cf-spanning', 'cf-page2-only']);
      expect(p2Cf[0].ranges[0]).toEqual({ startRow: 0, endRow: 4, startColumn: 1, endColumn: 1 });
      expect(p2Cf[1].ranges[0]).toEqual({ startRow: 3, endRow: 8, startColumn: 1, endColumn: 1 });

      // AutoFilter intersected & shifted
      const p2Af = JSON.parse(
        page2.resources!.find((r) => r.name === 'SHEET_AUTO_FILTER_PLUGIN')!.data
      ).s1;
      expect(p2Af.ref).toEqual({ startRow: 0, endRow: 9, startColumn: 0, endColumn: 1 });
    });
  });

  describe('D8 — Formula Error Cached Values (t="e")', () => {
    it('emits t="e" with <v>#DIV/0!</v> for standard Excel formula error cells and round-trips without FORCE_STRING', async () => {
      const errorTokens = [
        '#NULL!',
        '#DIV/0!',
        '#VALUE!',
        '#REF!',
        '#NAME?',
        '#NUM!',
        '#N/A',
        '#GETTING_DATA',
        '#CALC!',
        '#SPILL!',
      ];
      const rowCells: Record<number, any> = {};
      errorTokens.forEach((errToken, idx) => {
        rowCells[idx] = {
          f: '=1/0',
          v: errToken,
        };
      });
      // Literal forced string '#DIV/0!' (t: FORCE_STRING) must NOT be treated as error type
      rowCells[errorTokens.length] = {
        v: '#DIV/0!',
        t: CellValueType.FORCE_STRING,
      };

      const wb: IWorkbookData = {
        id: 'wb-d8',
        name: 'Formula Errors',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Errors',
            cellData: { 0: rowCells },
          } as any,
        },
      };

      const bytes = await encodeXlsx(wb);
      const sheetXml = extractStoreZipEntries(bytes)['xl/worksheets/sheet1.xml'];
      expect(sheetXml).toContain('<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>');
      expect(sheetXml).toContain('<c r="G1" t="e"><f>1/0</f><v>#N/A</v></c>');
      expect(sheetXml).toContain('<c r="J1" t="e"><f>1/0</f><v>#SPILL!</v></c>');

      const decoded = await decodeXlsx(bytes);
      const firstSid = decoded.sheetOrder![0];
      const decodedRow = decoded.sheets![firstSid].cellData![0];
      errorTokens.forEach((errToken, idx) => {
        const cell = decodedRow[idx];
        expect(cell.v).toBe(errToken);
        expect(cell.f).toBe('=1/0');
        expect(cell.t).not.toBe(CellValueType.FORCE_STRING);
        expect((cell.custom as any)?.__xlsxErrorValue).toBe(true);
      });

      // Re-encode and verify t="e" + <v>#DIV/0!</v> are still preserved
      const reEncoded = await encodeXlsx(decoded as IWorkbookData);
      const reSheetXml = extractStoreZipEntries(reEncoded)['xl/worksheets/sheet1.xml'];
      expect(reSheetXml).toContain('<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>');
    });
  });

  describe('D10 — Chart Data Labels (dLbls), Multi-Level Category Axis (multiLvlStrRef) & CHART_ELEMENT_DROPPED', () => {
    it('round-trips chart-level & series-level dLbls, exports/imports 2-column multiLvlStrRef with <c:lvl> caches, and warns on trendline/errBars', async () => {
      const wb: IWorkbookData & Record<string, any> = {
        id: 'wb-d10',
        name: 'D10 Chart Features',
        appVersion: '1.6.216',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'RegionData',
            cellData: {
              0: {
                0: { v: 'Quarter', t: CellValueType.STRING },
                1: { v: 'City', t: CellValueType.STRING },
                2: { v: 'Actual', t: CellValueType.STRING },
                3: { v: 'Plan', t: CellValueType.STRING },
              },
              1: {
                0: { v: 'Q1', t: CellValueType.STRING },
                1: { v: 'Beijing', t: CellValueType.STRING },
                2: { v: 120, t: CellValueType.NUMBER },
                3: { v: 100, t: CellValueType.NUMBER },
              },
              2: {
                1: { v: 'Shanghai', t: CellValueType.STRING },
                2: { v: 150, t: CellValueType.NUMBER },
                3: { v: 140, t: CellValueType.NUMBER },
              },
              3: {
                0: { v: 'Q2', t: CellValueType.STRING },
                1: { v: 'Shenzhen', t: CellValueType.STRING },
                2: { v: 180, t: CellValueType.NUMBER },
                3: { v: 160, t: CellValueType.NUMBER },
              },
              4: {
                1: { v: 'Guangzhou', t: CellValueType.STRING },
                2: { v: 170, t: CellValueType.NUMBER },
                3: { v: 165, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
        __templateMetadata: {
          charts: [
            {
              id: 'chart-d10',
              sheetId: 's1',
              chartType: 'column',
              title: 'MultiLevel Sales',
              categoryRange: "'RegionData'!$A$2:$B$5",
              valueRange: "'RegionData'!$C$2:$D$5",
              multiLevelCategoryAxis: true,
              dataLabels: {
                showVal: true,
                showCatName: false,
                showSerName: false,
                showPercent: false,
                showLegendKey: true,
                position: 'outEnd',
              },
              series: [
                {
                  nameRef: "'RegionData'!$C$1",
                  categoryRange: "'RegionData'!$A$2:$B$5",
                  valueRange: "'RegionData'!$C$2:$C$5",
                  dataLabels: {
                    showVal: true,
                    showSerName: true,
                    position: 'inEnd',
                  },
                },
                {
                  nameRef: "'RegionData'!$D$1",
                  categoryRange: "'RegionData'!$A$2:$B$5",
                  valueRange: "'RegionData'!$D$2:$D$5",
                },
              ],
              left: 280,
              top: 20,
              width: 460,
              height: 260,
            },
          ],
        },
      };

      const { bytes, warnings: expWarnings } = await exportXlsxBytesWithReport(wb);
      expect(expWarnings).toHaveLength(0);

      const entries = extractStoreZipEntries(bytes);
      const chartXml = entries['xl/charts/chart1.xml'];
      expect(chartXml).toContain(
        "<c:multiLvlStrRef><c:f>'RegionData'!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val=\"4\"/>"
      );
      // Innermost level (col B) first, outermost level (col A) second per OOXML spec
      expect(chartXml).toContain('<c:lvl><c:pt idx="0"><c:v>Beijing</c:v></c:pt>');
      expect(chartXml).toContain('<c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="2"><c:v>Q2</c:v></c:pt></c:lvl>');
      expect(chartXml).toContain('<c:dLblPos val="outEnd"/>');
      expect(chartXml).toContain('<c:dLblPos val="inEnd"/>');

      const { workbookData: importedWb } = await importXlsxToSnapshotWithReport(bytes);
      const importedChart = (importedWb as any).__templateMetadata.charts[0];
      expect(importedChart.categoryRange).toBe("'RegionData'!$A$2:$B$5");
      expect(importedChart.multiLevelCategoryAxis).toBe(true);
      expect(importedChart.dataLabels).toMatchObject({
        showVal: true,
        showLegendKey: true,
        position: 'outEnd',
      });
      expect(importedChart.series[0].dataLabels).toMatchObject({
        showVal: true,
        showSerName: true,
        position: 'inEnd',
      });

      // Inject unsupported <c:trendline> (log) and incomplete <c:errBars> into chart1.xml and verify CHART_ELEMENT_DROPPED warning
      entries['xl/charts/chart1.xml'] = chartXml.replace(
        '</c:ser>',
        '<c:trendline><c:trendlineType val="log"/></c:trendline><c:errBars><c:errBarType val="both"/></c:errBars></c:ser>'
      );
      const zipWithTrendline = createStoreZipBytes(
        Object.entries(entries).map(([name, content]) => ({ name, content }))
      );
      const { warnings: impWarnings } = await importXlsxToSnapshotWithReport(zipWithTrendline);
      const droppedWarn = impWarnings.find((w) => w.code === 'CHART_ELEMENT_DROPPED');
      expect(droppedWarn).toBeDefined();
      expect(droppedWarn!.count).toBeGreaterThanOrEqual(2);
    });
  });

  describe('U4 — Cross-Language Fixture packages/sheets/fixtures/xlsx-chart-fidelity-v1.json', () => {
    it('exposes fixture in package.json exports/files and passes all 5 cross-language chart fidelity cases', async () => {
      const pkgJsonPath = path.resolve(__dirname, '../../package.json');
      const fixturePath = path.resolve(__dirname, '../../fixtures/xlsx-chart-fidelity-v1.json');
      const pkgJson = JSON.parse(fs.readFileSync(pkgJsonPath, 'utf8'));
      expect(pkgJson.files).toContain('fixtures');
      expect(pkgJson.exports['./fixtures/xlsx-chart-fidelity-v1.json']).toBe(
        './fixtures/xlsx-chart-fidelity-v1.json'
      );

      const fixture = JSON.parse(fs.readFileSync(fixturePath, 'utf8'));
      expect(fixture.cases).toHaveLength(5);

      for (const testCase of fixture.cases) {
        if (testCase.inputThemeXml && testCase.inputChartXml) {
          const themeColors = parseXlsxThemeColors(testCase.inputThemeXml);
          const parsed = parseXlsxChartPartXml(testCase.inputChartXml, { themeColors });
          expect(parsed?.palette).toEqual(testCase.expected.expectedPalette);
        }

        const caps = inspectWorkbookExportCapabilities(testCase.inputSnapshot);
        if (typeof testCase.expected.nativeChartCount === 'number') {
          expect(caps.nativeChartCount).toBe(testCase.expected.nativeChartCount);
        }
        if (typeof testCase.expected.skippedChartCount === 'number') {
          expect(caps.skippedChartCount).toBe(testCase.expected.skippedChartCount);
        }

        const expReport = await exportXlsxBytesWithReport(testCase.inputSnapshot);
        if (typeof testCase.expected.warningsCount === 'number') {
          expect(expReport.warnings).toHaveLength(testCase.expected.warningsCount);
        }
        if (testCase.expected.expectedWarningCode) {
          const hit = expReport.warnings.find((w) => w.code === testCase.expected.expectedWarningCode);
          expect(hit).toBeDefined();
          if (testCase.expected.expectedRef) {
            expect(hit?.ref).toBe(testCase.expected.expectedRef);
          }
        }
        if (testCase.expected.expectedStrictErrorCode) {
          await expect(
            exportXlsxBytesWithReport(testCase.inputSnapshot, { strictCharts: true })
          ).rejects.toMatchObject({
            name: 'XlsxExportError',
            code: testCase.expected.expectedStrictErrorCode,
          });
        }

        const zipMap = extractStoreZipEntries(expReport.bytes);
        const allChartXml = Object.entries(zipMap)
          .filter(([k]) => /^xl\/charts\/chart\d+\.xml$/.test(k))
          .map(([, v]) => v)
          .join('\n');

        for (const snippet of testCase.expected.expectedXmlContains ?? []) {
          expect(allChartXml).toContain(snippet);
        }
        for (const forbidden of testCase.expected.expectedXmlNotContains ?? []) {
          expect(allChartXml).not.toContain(forbidden);
        }

        if (
          testCase.expected.roundTripCategoryRange ||
          testCase.expected.expectedMultiLevelCategoryAxis ||
          testCase.expected.expectedDataLabels
        ) {
          const rt = await importXlsxToSnapshot(expReport.bytes);
          const rtChart = (rt as any).__templateMetadata.charts[0];
          if (testCase.expected.roundTripCategoryRange) {
            expect(rtChart.categoryRange).toBe(testCase.expected.roundTripCategoryRange);
          }
          if (testCase.expected.roundTripValueRange) {
            expect(rtChart.valueRange).toBe(testCase.expected.roundTripValueRange);
          }
          if (testCase.expected.expectedMultiLevelCategoryAxis) {
            expect(rtChart.multiLevelCategoryAxis).toBe(true);
          }
          if (testCase.expected.expectedDataLabels) {
            expect(rtChart.dataLabels).toMatchObject(testCase.expected.expectedDataLabels);
          }
        }
      }
    });
  });

  describe('U5, U7 & U3 — XLSX Fidelity Declaration, Anchor Pixel Math & IO AbortSignal', () => {
    it('exposes XLSX_FIDELITY_DECLARATION on getSheetIoCapabilities and SheetIoService.getIoCapabilities()', () => {
      expect(XLSX_FIDELITY_DECLARATION.supportedChartTypes).toContain('column');
      expect(XLSX_FIDELITY_DECLARATION.supportedPrintFields).toEqual(
        expect.arrayContaining(['paperSize', 'scaleMode', 'printArea', 'repeatHeaderRow', 'rowBreaks'])
      );
      expect(XLSX_FIDELITY_DECLARATION.supportedFormulaFeatures).toContain('cachedErrorValues');
      expect(XLSX_FIDELITY_DECLARATION.supportedColorModes).toEqual(
        expect.arrayContaining(['srgbClr', 'schemeClr', 'prstClr', 'sysClr', 'lumMod', 'lumOff', 'tint', 'shade'])
      );
      expect(XLSX_FIDELITY_DECLARATION.knownLimitations.length).toBeGreaterThan(0);

      const standaloneCaps = getSheetIoCapabilities();
      expect(standaloneCaps.xlsxFidelity).toBe(XLSX_FIDELITY_DECLARATION);

      const ioSvc = new SheetIoService(undefined);
      expect(ioSvc.getIoCapabilities().xlsxFidelity).toBe(XLSX_FIDELITY_DECLARATION);
      ioSvc.dispose();
    });

    it('round-trips anchorCellToSheetPx and sheetPxToAnchorCell with custom widths, heights, and hidden tracks', () => {
      const sheetGeo: IXlsxSheetGeometry = {
        defaultColumnWidth: 88,
        defaultRowHeight: 24,
        columnData: {
          0: { w: 120 },
          1: { w: 60, hd: 1 }, // hidden column
          2: { w: 100 },
        },
        rowData: {
          0: { h: 32 },
          1: { h: 28 },
          2: { h: 40, hd: 1 }, // hidden row
          3: { h: 30 },
        },
      };

      const targetPx = { x: 155, y: 74 };
      const anchor = sheetPxToAnchorCell(sheetGeo, targetPx.x, targetPx.y);
      // Col 0 = 120px, Col 1 hidden (0px), Col 2 starts at 120px -> offset 35px -> 35 * 9525 EMU
      expect(anchor.col).toBe(2);
      expect(anchor.colOffEmu).toBe(35 * 9525);
      // Row 0 = 32px, Row 1 = 28px (sum 60px), Row 2 hidden (0px), Row 3 starts at 60px -> offset 14px
      expect(anchor.row).toBe(3);
      expect(anchor.rowOffEmu).toBe(14 * 9525);

      const roundTripPx = anchorCellToSheetPx(sheetGeo, anchor);
      expect(roundTripPx.x).toBeCloseTo(targetPx.x, 6);
      expect(roundTripPx.y).toBeCloseTo(targetPx.y, 6);
    });

    it('supports AbortSignal cancellation in importSheetWithReport, exportSheet, and exportSheetFromUnit with AbortError', async () => {
      const univer = new Univer({ locale: LocaleType.ZH_CN });
      univer.registerPlugin(UniverRenderEnginePlugin);
      univer.registerPlugin(UniverFormulaEnginePlugin);
      univer.registerPlugin(UniverSheetsPlugin);
      univer.registerPlugin(UniverSheetsExtPlugin);

      const workbook = univer.createUnit<Partial<IWorkbookData>, Workbook>(
        UniverInstanceType.UNIVER_SHEET,
        {
          id: 'wb-u3',
          name: 'Abort Test',
          sheetOrder: ['s1'],
          sheets: {
            s1: {
              id: 's1',
              name: 'Sheet1',
              cellData: { 0: { 0: { v: 'LIVE_CELL', t: CellValueType.STRING } } },
            } as any,
          },
        }
      );
      const ioService = univer.__getInjector().get(ISheetIoService);

      const sampleBytes = exportXlsxBytes(workbook.save());
      const sampleFile = new File([sampleBytes as BlobPart], 'sample.xlsx');

      // 1) Pre-aborted signal rejects immediately before invoking adapter
      const preAborted = new AbortController();
      preAborted.abort();
      let adapterCalled = false;
      ioService.setAdapter({
        name: 'slow-server',
        importSheet: async (_file, ctx) => {
          adapterCalled = true;
          expect(ctx.signal).toBeDefined();
          await new Promise((r) => setTimeout(r, 200));
          return { snapshot: workbook.save() };
        },
        exportSheet: async (ctx) => {
          adapterCalled = true;
          expect(ctx.signal).toBeDefined();
          await new Promise((r) => setTimeout(r, 200));
          return sampleBytes;
        },
      });

      await expect(
        ioService.importSheetWithReport(sampleFile, {
          target: 'server',
          signal: preAborted.signal,
        })
      ).rejects.toMatchObject({ name: 'AbortError' });
      expect(adapterCalled).toBe(false);

      await expect(
        exportSheetFromUnit(ioService, workbook.getUnitId(), {
          format: 'xlsx',
          target: 'server',
          signal: preAborted.signal,
        })
      ).rejects.toMatchObject({ name: 'AbortError' });
      expect(adapterCalled).toBe(false);

      // 2) Mid-flight abort rejects immediately without waiting for slow server promise
      const midImportCtrl = new AbortController();
      const importPromise = ioService.importSheetWithReport(sampleFile, {
        target: 'server',
        signal: midImportCtrl.signal,
      });
      setTimeout(() => midImportCtrl.abort(), 15);
      await expect(importPromise).rejects.toMatchObject({ name: 'AbortError' });

      const midExportCtrl = new AbortController();
      const exportPromise = ioService.exportSheetFromUnit(workbook.getUnitId(), {
        format: 'xlsx',
        target: 'server',
        signal: midExportCtrl.signal,
      });
      setTimeout(() => midExportCtrl.abort(), 15);
      await expect(exportPromise).rejects.toMatchObject({ name: 'AbortError' });

      univer.dispose();
    });
  });
});
