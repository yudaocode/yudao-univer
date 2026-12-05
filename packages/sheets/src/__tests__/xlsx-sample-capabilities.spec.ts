import { deflateRawSync } from 'node:zlib';
import {
  BorderStyleTypes,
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
import { describe, expect, it, vi } from 'vitest';
import {
  exportXlsxBytes,
  extractStoreZipBinaryEntries,
  extractStoreZipEntries,
  inspectWorkbookExportCapabilities,
  ISheetIoService,
  parseXlsxBytesWithReport,
  SHEET_IO_FORMAT_LIST,
  SheetIoService,
  SheetIoTargetError,
  UniverSheetsExtPlugin,
} from '../index';

function crc32Bytes(data: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    c ^= data[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildTestZip(
  entries: Array<{ name: string; content: string | Uint8Array; deflate?: boolean }>
): Uint8Array {
  const enc = new TextEncoder();
  const prepared = entries.map((e) => {
    const raw = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    const method = e.deflate ? 8 : 0;
    const comp = e.deflate ? new Uint8Array(deflateRawSync(raw)) : raw;
    return {
      nameBytes: enc.encode(e.name),
      raw,
      comp,
      method,
      crc: crc32Bytes(raw),
      offset: 0,
    };
  });

  let localSize = 0;
  for (const p of prepared) {
    p.offset = localSize;
    localSize += 30 + p.nameBytes.length + p.comp.length;
  }
  let cdSize = 0;
  for (const p of prepared) {
    cdSize += 46 + p.nameBytes.length;
  }

  const out = new Uint8Array(localSize + cdSize + 22);
  const view = new DataView(out.buffer);
  let pos = 0;
  for (const p of prepared) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 8, p.method, true);
    view.setUint32(pos + 14, p.crc, true);
    view.setUint32(pos + 18, p.comp.length, true);
    view.setUint32(pos + 22, p.raw.length, true);
    view.setUint16(pos + 26, p.nameBytes.length, true);
    pos += 30;
    out.set(p.nameBytes, pos);
    pos += p.nameBytes.length;
    out.set(p.comp, pos);
    pos += p.comp.length;
  }
  const cdStart = pos;
  for (const p of prepared) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 10, p.method, true);
    view.setUint32(pos + 16, p.crc, true);
    view.setUint32(pos + 20, p.comp.length, true);
    view.setUint32(pos + 24, p.raw.length, true);
    view.setUint16(pos + 28, p.nameBytes.length, true);
    view.setUint32(pos + 42, p.offset, true);
    pos += 46;
    out.set(p.nameBytes, pos);
    pos += p.nameBytes.length;
  }
  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 8, prepared.length, true);
  view.setUint16(pos + 10, prepared.length, true);
  view.setUint32(pos + 12, cdSize, true);
  view.setUint32(pos + 16, cdStart, true);
  return out;
}

describe('Empirical XLSX Sample Fidelity & Unified SheetIoService Capabilities', () => {
  it('1. round-trips floating PNG & JPEG images between SHEET_DRAWING_PLUGIN and xl/drawings + xl/media/*', async () => {
    const samplePngBytes = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
      0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02,
    ]);
    const sampleJpegBytes = new Uint8Array([
      0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46,
      0x49, 0x46, 0x00, 0x01, 0x01, 0x00, 0x00, 0x01,
      0xff, 0xd9,
    ]);
    const pngDataUri = `data:image/png;base64,${Buffer.from(samplePngBytes).toString('base64')}`;
    const jpegDataUri = `data:image/jpeg;base64,${Buffer.from(sampleJpegBytes).toString('base64')}`;

    const workbookSnap: IWorkbookData = {
      id: 'wb-images',
      name: 'Floating Media Sample',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['sheet-1'],
      resources: [
        {
          name: 'SHEET_DRAWING_PLUGIN',
          data: JSON.stringify({
            'sheet-1': {
              order: ['logo_png', 'banner_jpg'],
              data: {
                logo_png: {
                  unitId: 'wb-images',
                  subUnitId: 'sheet-1',
                  drawingId: 'logo_png',
                  drawingType: 0,
                  imageSourceType: 'BASE64',
                  source: pngDataUri,
                  sheetTransform: {
                    from: { column: 1, columnOffset: 6, row: 1, rowOffset: 4 },
                  },
                  transform: { width: 120, height: 80 },
                },
                banner_jpg: {
                  unitId: 'wb-images',
                  subUnitId: 'sheet-1',
                  drawingId: 'banner_jpg',
                  drawingType: 0,
                  imageSourceType: 'BASE64',
                  source: jpegDataUri,
                  sheetTransform: {
                    from: { column: 3, columnOffset: 8, row: 2, rowOffset: 5 },
                    to: { column: 6, columnOffset: 12, row: 7, rowOffset: 10 },
                  },
                  transform: { width: 260, height: 140 },
                },
              },
            },
          }),
        },
      ],
      sheets: {
        'sheet-1': {
          id: 'sheet-1',
          name: '图文看板',
          cellData: {
            0: { 0: { v: '浮动图片样例', t: CellValueType.STRING } },
          },
        } as any,
      },
    };

    const preCap = inspectWorkbookExportCapabilities(workbookSnap);
    expect(preCap.drawingImageCount).toBe(2);
    expect(preCap.chartCount).toBe(0);
    expect(preCap.warnings).toEqual([]);

    const xlsxBytes = exportXlsxBytes(workbookSnap);
    const zipText = extractStoreZipEntries(xlsxBytes);
    const zipBin = extractStoreZipBinaryEntries(xlsxBytes);

    expect(zipText['[Content_Types].xml']).toContain('Extension="png" ContentType="image/png"');
    expect(zipText['[Content_Types].xml']).toContain('Extension="jpg" ContentType="image/jpeg"');
    expect(zipText['xl/drawings/drawing1.xml']).toContain('<xdr:oneCellAnchor>');
    expect(zipText['xl/drawings/drawing1.xml']).toContain('<xdr:twoCellAnchor');
    expect(zipBin['xl/media/image1.png']).toEqual(samplePngBytes);
    expect(zipBin['xl/media/image2.jpg']).toEqual(sampleJpegBytes);

    const decoded = await parseXlsxBytesWithReport(xlsxBytes, 'Floating Media Sample');
    expect(decoded.warnings).toEqual([]);
    const drawingRes = decoded.workbookData.resources?.find((r) => r.name === 'SHEET_DRAWING_PLUGIN');
    expect(drawingRes).toBeDefined();
    const parsedDrawings = JSON.parse(drawingRes!.data)['sheet-1'];
    expect(parsedDrawings.order).toEqual(['logo_png', 'banner_jpg']);
    expect(parsedDrawings.data.logo_png.source).toBe(pngDataUri);
    expect(parsedDrawings.data.logo_png.sheetTransform.from).toEqual({
      column: 1,
      columnOffset: 6,
      row: 1,
      rowOffset: 4,
    });
    expect(parsedDrawings.data.logo_png.transform).toEqual({ width: 120, height: 80 });
    expect(parsedDrawings.data.banner_jpg.source).toBe(jpegDataUri);
    expect(parsedDrawings.data.banner_jpg.sheetTransform).toEqual({
      from: { column: 3, columnOffset: 8, row: 2, rowOffset: 5 },
      to: { column: 6, columnOffset: 12, row: 7, rowOffset: 10 },
    });
  });

  it('2. round-trips native OOXML bar/line/pie charts and emits UNSUPPORTED_CHART for 3D/radar/stock charts', async () => {
    const chartWorkbook: IWorkbookData & Record<string, any> = {
      id: 'wb-charts',
      name: 'Chart Sample',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['sheet-1'],
      __templateMetadata: {
        charts: [
          {
            id: 'c-bar',
            sheetId: 'sheet-1',
            chartType: 'bar',
            title: '区域营收横向对比',
            categoryRange: "'经营分析'!$A$2:$A$4",
            valueRange: "'经营分析'!$B$2:$C$4",
            left: 360,
            top: 24,
            width: 440,
            height: 260,
            anchorType: 'oneCell',
          },
          {
            id: 'c-line',
            sheetId: 'sheet-1',
            chartType: 'line',
            title: '月度毛利趋势',
            categoryRange: "'经营分析'!$A$2:$A$4",
            valueRange: "'经营分析'!$B$2:$B$4",
            left: 360,
            top: 312,
            width: 440,
            height: 240,
            anchorType: 'twoCell',
          },
          {
            id: 'c-pie',
            sheetId: 'sheet-1',
            chartType: 'pie',
            title: '营收构成占比',
            categoryRange: "'经营分析'!$A$2:$A$4",
            valueRange: "'经营分析'!$B$2:$B$4",
            left: 840,
            top: 24,
            width: 360,
            height: 260,
            anchorType: 'oneCell',
          },
        ],
      },
      sheets: {
        'sheet-1': {
          id: 'sheet-1',
          name: '经营分析',
          cellData: {
            0: {
              0: { v: '大区', t: CellValueType.STRING },
              1: { v: '营收', t: CellValueType.STRING },
              2: { v: '成本', t: CellValueType.STRING },
            },
            1: {
              0: { v: '华东', t: CellValueType.STRING },
              1: { v: 520, t: CellValueType.NUMBER },
              2: { v: 310, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: '华南', t: CellValueType.STRING },
              1: { v: 430, t: CellValueType.NUMBER },
              2: { v: 260, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: '华北', t: CellValueType.STRING },
              1: { v: 390, t: CellValueType.NUMBER },
              2: { v: 240, t: CellValueType.NUMBER },
            },
          },
        } as any,
      },
    };

    const supportedCap = inspectWorkbookExportCapabilities(chartWorkbook);
    expect(supportedCap.chartCount).toBe(0);
    expect(supportedCap.warnings).toEqual([]);

    const encodedBytes = exportXlsxBytes(chartWorkbook);
    const zipText = extractStoreZipEntries(encodedBytes);
    expect(zipText['xl/charts/chart1.xml']).toContain('<c:barChart>');
    expect(zipText['xl/charts/chart1.xml']).toContain('<c:barDir val="bar"/>');
    expect(zipText['xl/charts/chart2.xml']).toContain('<c:lineChart>');
    expect(zipText['xl/charts/chart3.xml']).toContain('<c:pieChart>');

    const roundTripped = await parseXlsxBytesWithReport(encodedBytes, 'Chart Sample');
    expect(roundTripped.warnings).toEqual([]);
    const restoredCharts = (roundTripped.workbookData as any).__templateMetadata?.charts ?? [];
    expect(restoredCharts).toHaveLength(3);
    expect(restoredCharts.map((c: any) => ({
      chartType: c.chartType,
      title: c.title,
      categoryRange: c.categoryRange,
      valueRange: c.valueRange,
      anchorType: c.anchorType,
    }))).toEqual([
      {
        chartType: 'bar',
        title: '区域营收横向对比',
        categoryRange: "'经营分析'!$A$2:$A$4",
        valueRange: "'经营分析'!$B$2:$C$4",
        anchorType: 'oneCell',
      },
      {
        chartType: 'line',
        title: '月度毛利趋势',
        categoryRange: "'经营分析'!$A$2:$A$4",
        valueRange: "'经营分析'!$B$2:$B$4",
        anchorType: 'twoCell',
      },
      {
        chartType: 'pie',
        title: '营收构成占比',
        categoryRange: "'经营分析'!$A$2:$A$4",
        valueRange: "'经营分析'!$B$2:$B$4",
        anchorType: 'oneCell',
      },
    ]);

    // Unsupported template charts (3D / radar / stock-candlestick) flagged by inspectWorkbookExportCapabilities
    const unsupportedTemplateSnap = {
      ...chartWorkbook,
      __templateMetadata: {
        charts: [
          ...chartWorkbook.__templateMetadata.charts,
          { ...chartWorkbook.__templateMetadata.charts[0], id: 'c-funnel', chartType: 'funnel' },
          { ...chartWorkbook.__templateMetadata.charts[0], id: 'c-stock', chartType: 'candlestick' },
        ],
      },
    };
    const mixedCap = inspectWorkbookExportCapabilities(unsupportedTemplateSnap);
    expect(mixedCap.chartCount).toBe(2);
    expect(mixedCap.warnings).toEqual(['图表 2 项在浏览器端导出将忽略']);

    // Native OOXML archive containing bar3DChart, radarChart, and stockChart emits UNSUPPORTED_CHART (count=3)
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const unsupportedChartsXlsx = buildTestZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${R}"><sheets><sheet name="高级图表测试" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        deflate: true,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
        deflate: true,
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet xmlns:r="${R}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>季度</t></is></c><c r="B1" t="inlineStr"><is><t>指标</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Q1</t></is></c><c r="B2"><v>88</v></c></row></sheetData><drawing r:id="rIdDrw1"/></worksheet>`,
        deflate: true,
      },
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: '<Relationships><Relationship Id="rIdDrw1" Target="../drawings/drawing1.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing1.xml',
        content: `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="${C}" xmlns:r="${R}">
          <xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="3600000" cy="2200000"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
          <xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="3600000" cy="2200000"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rIdC2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
          <xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>24</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="3600000" cy="2200000"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rIdC3"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
          <xdr:oneCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="3600000" cy="2200000"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rIdC4"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
        </xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content: `<Relationships>
          <Relationship Id="rIdC1" Target="../charts/chart1.xml"/>
          <Relationship Id="rIdC2" Target="../charts/chart2.xml"/>
          <Relationship Id="rIdC3" Target="../charts/chart3.xml"/>
          <Relationship Id="rIdC4" Target="../charts/chart4.xml"/>
        </Relationships>`,
      },
      {
        name: 'xl/charts/chart1.xml',
        content: `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/></c:bar3DChart></c:plotArea></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/charts/chart2.xml',
        content: `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:radarChart><c:radarStyle val="marker"/></c:radarChart></c:plotArea></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/charts/chart3.xml',
        content: `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:stockChart/></c:plotArea></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/charts/chart4.xml',
        content: `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:tx><c:strRef><c:f>'高级图表测试'!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'高级图表测试'!$A$2:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'高级图表测试'!$B$2:$B$2</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
      },
    ]);

    const unsupportedReport = await parseXlsxBytesWithReport(unsupportedChartsXlsx, '3D-Radar-Stock');
    expect(unsupportedReport.warnings).toEqual([
      expect.objectContaining({
        code: 'UNSUPPORTED_CHART',
        count: 3,
      }),
    ]);
    expect((unsupportedReport.workbookData as any).__templateMetadata?.charts).toHaveLength(1);
    expect((unsupportedReport.workbookData as any).__templateMetadata.charts[0].chartType).toBe('column');
  });

  it('3. preserves SUM, IF, cross-sheet Sheet2!A1, and shared formulas (both Univer si and OOXML t="shared") with calculated values', async () => {
    const formulaWorkbook: IWorkbookData = {
      id: 'wb-formulas',
      name: 'Formula Sample',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s-main', 's-rates'],
      sheets: {
        's-main': {
          id: 's-main',
          name: '结算主表',
          cellData: {
            0: {
              0: { v: '单价', t: CellValueType.STRING },
              1: { v: '数量', t: CellValueType.STRING },
              2: { v: '含税小计', t: CellValueType.STRING },
              3: { v: '评级', t: CellValueType.STRING },
            },
            1: {
              0: { v: 100, t: CellValueType.NUMBER },
              1: { v: 3, t: CellValueType.NUMBER },
              // Shared formula master with cross-sheet absolute ref
              2: { f: '=A2*B2*(1+Sheet2!$B$1)', si: 'sf_subtotal', v: 339, t: CellValueType.NUMBER },
              3: { f: '=IF(C2>=300,"优秀","合格")', v: '优秀', t: CellValueType.STRING },
            },
            2: {
              0: { v: 80, t: CellValueType.NUMBER },
              1: { v: 2, t: CellValueType.NUMBER },
              // Shared formula follower storing only `si` (Univer drag-fill pattern)
              2: { si: 'sf_subtotal', v: 180.8, t: CellValueType.NUMBER },
              3: { f: '=IF(C3>=300,"优秀","合格")', v: '合格', t: CellValueType.STRING },
            },
            3: {
              0: { v: '合计', t: CellValueType.STRING },
              2: { f: '=SUM(C2:C3)', v: 519.8, t: CellValueType.NUMBER },
              3: { f: '=Sheet2!A1', v: '增值税率13%', t: CellValueType.STRING },
            },
          },
        } as any,
        's-rates': {
          id: 's-rates',
          name: 'Sheet2',
          cellData: {
            0: {
              0: { v: '增值税率13%', t: CellValueType.STRING },
              1: { v: 0.13, t: CellValueType.NUMBER },
            },
          },
        } as any,
      },
    };

    const cap = inspectWorkbookExportCapabilities(formulaWorkbook);
    expect(cap.formulaCount).toBe(6);

    const encoded = exportXlsxBytes(formulaWorkbook);
    const parsed = await parseXlsxBytesWithReport(encoded, 'Formula Sample');
    const mainSheet = parsed.workbookData.sheets?.['sheet-1'];
    const rateSheet = parsed.workbookData.sheets?.['sheet-2'];

    expect(rateSheet?.name).toBe('Sheet2');
    expect(rateSheet?.cellData?.[0]?.[1]?.v).toBe(0.13);

    expect(mainSheet?.cellData?.[1]?.[2]?.f).toBe('=A2*B2*(1+Sheet2!$B$1)');
    expect(mainSheet?.cellData?.[1]?.[2]?.v).toBe(339);
    // Follower cell formula expanded cleanly on export and round-tripped with cached value
    expect(mainSheet?.cellData?.[2]?.[2]?.f).toBe('=A3*B3*(1+Sheet2!$B$1)');
    expect(mainSheet?.cellData?.[2]?.[2]?.v).toBe(180.8);
    expect(mainSheet?.cellData?.[1]?.[3]?.f).toBe('=IF(C2>=300,"优秀","合格")');
    expect(mainSheet?.cellData?.[1]?.[3]?.v).toBe('优秀');
    expect(mainSheet?.cellData?.[3]?.[2]?.f).toBe('=SUM(C2:C3)');
    expect(mainSheet?.cellData?.[3]?.[2]?.v).toBe(519.8);
    expect(mainSheet?.cellData?.[3]?.[3]?.f).toBe('=Sheet2!A1');
    expect(mainSheet?.cellData?.[3]?.[3]?.v).toBe('增值税率13%');

    // Also test native Excel/POI OOXML `<f t="shared" ref="C2:C4" si="0">...</f>` + self-closing `<f t="shared" si="0"/>`
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const nativeSharedXlsx = buildTestZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>`,
        deflate: true,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content:
          '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet><sheetData>
          <row r="2"><c r="A2"><v>10</v></c><c r="B2"><v>5</v></c><c r="C2"><f t="shared" ref="C2:C4" si="0">A2+B2+Sheet2!$A$1+Sheet2!B2</f><v>116</v></c></row>
          <row r="3"><c r="A3"><v>20</v></c><c r="B3"><v>7</v></c><c r="C3"><f t="shared" si="0"/><v>129</v></c></row>
          <row r="4"><c r="A4"><v>30</v></c><c r="B4"><v>9</v></c><c r="C4"><f t="shared" si="0"></f><v>142</v></c></row>
        </sheetData></worksheet>`,
        deflate: true,
      },
      {
        name: 'xl/worksheets/sheet2.xml',
        content: `<worksheet><sheetData>
          <row r="1"><c r="A1"><v>100</v></c></row>
          <row r="2"><c r="B2"><v>1</v></c></row>
          <row r="3"><c r="B3"><v>2</v></c></row>
          <row r="4"><c r="B4"><v>3</v></c></row>
        </sheetData></worksheet>`,
        deflate: true,
      },
    ]);

    const sharedParsed = await parseXlsxBytesWithReport(nativeSharedXlsx, 'NativeSharedFormulas');
    const sh1 = sharedParsed.workbookData.sheets?.['sheet-1'];
    expect(sh1?.cellData?.[1]?.[2]).toMatchObject({
      f: '=A2+B2+Sheet2!$A$1+Sheet2!B2',
      si: '0',
      v: 116,
    });
    expect(sh1?.cellData?.[2]?.[2]).toMatchObject({
      f: '=A3+B3+Sheet2!$A$1+Sheet2!B3',
      si: '0',
      v: 129,
    });
    expect(sh1?.cellData?.[3]?.[2]).toMatchObject({
      f: '=A4+B4+Sheet2!$A$1+Sheet2!B4',
      si: '0',
      v: 142,
    });
  });

  it('4. round-trips rich styles (fonts, fills, thin/medium borders, h/v alignment, wrap, #,##0.00 / yyyy-mm-dd, merges, row/col sizes, freeze panes, hidden sheets)', async () => {
    const styledWorkbook: IWorkbookData = {
      id: 'wb-styles',
      name: 'Rich Styles Sample',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {
        stTitle: {
          ff: 'PingFang SC',
          fs: 14,
          bl: 1,
          it: 1,
          cl: { rgb: '#1E3A8A' },
          bg: { rgb: '#DBEAFE' },
          ht: 2,
          vt: 1,
          tb: 3,
          bd: {
            t: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
            b: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
            l: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
            r: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
          },
        },
        stCurrency: {
          ff: 'Arial',
          fs: 11,
          ht: 3,
          vt: 3,
          n: { pattern: '#,##0.00' },
          bd: {
            b: { s: BorderStyleTypes.THIN, cl: { rgb: '#94A3B8' } },
          },
        },
        stDate: {
          ht: 1,
          vt: 2,
          n: { pattern: 'yyyy-mm-dd' },
        },
      },
      sheetOrder: ['s-visible', 's-hidden'],
      sheets: {
        's-visible': {
          id: 's-visible',
          name: '财务台账',
          freeze: { xSplit: 1, ySplit: 2, startColumn: 1, startRow: 2 },
          mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }],
          rowData: {
            0: { h: 40 },
            2: { h: 28 },
            4: { h: 20, hd: 1 },
          },
          columnData: {
            0: { w: 135 },
            1: { w: 165 },
            2: { w: 120 },
          },
          cellData: {
            0: {
              0: { v: '年度预算执行汇总\n（含自动换行）', s: 'stTitle', t: CellValueType.STRING },
              1: { v: '', s: 'stTitle' },
              2: { v: '', s: 'stTitle' },
            },
            2: {
              0: { v: 45658, s: 'stDate', t: CellValueType.NUMBER },
              1: { v: 128540.5, s: 'stCurrency', t: CellValueType.NUMBER },
            },
          },
        } as any,
        's-hidden': {
          id: 's-hidden',
          name: '内部底稿',
          hidden: 1,
          cellData: {
            0: { 0: { v: '保密参数', t: CellValueType.STRING } },
          },
        } as any,
      },
    };

    const xlsxBytes = exportXlsxBytes(styledWorkbook);
    const report = await parseXlsxBytesWithReport(xlsxBytes, 'Rich Styles Sample');
    expect(report.warnings).toEqual([]);

    const wb = report.workbookData;
    expect(wb.sheetOrder).toEqual(['sheet-1', 'sheet-2']);
    const vis = wb.sheets?.['sheet-1'];
    const hid = wb.sheets?.['sheet-2'];

    expect(vis?.name).toBe('财务台账');
    expect(hid?.name).toBe('内部底稿');
    expect(hid?.hidden).toBe(1);

    expect(vis?.freeze).toEqual({ xSplit: 1, ySplit: 2, startColumn: 1, startRow: 2 });
    expect(vis?.mergeData).toEqual([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }]);
    expect(vis?.rowData?.[0]?.h).toBe(40);
    expect(vis?.rowData?.[2]?.h).toBe(28);
    expect(vis?.rowData?.[4]?.hd).toBe(1);
    expect(vis?.columnData?.[0]?.w).toBe(135);
    expect(vis?.columnData?.[1]?.w).toBe(165);
    expect(vis?.columnData?.[2]?.w).toBe(120);

    const titleStyle = wb.styles?.[vis?.cellData?.[0]?.[0]?.s as string];
    expect(titleStyle).toMatchObject({
      ff: 'PingFang SC',
      fs: 14,
      bl: 1,
      it: 1,
      cl: { rgb: '#1E3A8A' },
      bg: { rgb: '#DBEAFE' },
      ht: 2,
      vt: 1,
      tb: 3,
      bd: {
        t: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
        b: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
        l: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
        r: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
      },
    });

    const dateStyle = wb.styles?.[vis?.cellData?.[2]?.[0]?.s as string];
    expect(dateStyle).toMatchObject({
      ht: 1,
      vt: 2,
      n: { pattern: 'yyyy-mm-dd' },
    });

    const currencyStyle = wb.styles?.[vis?.cellData?.[2]?.[1]?.s as string];
    expect(currencyStyle).toMatchObject({
      ff: 'Arial',
      fs: 11,
      ht: 3,
      vt: 3,
      n: { pattern: '#,##0.00' },
      bd: {
        b: { s: BorderStyleTypes.THIN, cl: { rgb: '#94A3B8' } },
      },
    });
  });

  it('5. emits UNSUPPORTED_PIVOT warning when importing OOXML with xl/pivotTables/pivotTable1.xml while preserving static values', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const pivotXlsx = buildTestZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${R}"><sheets><sheet name="透视汇总" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        deflate: true,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet><sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>产品线</t></is></c><c r="B1" t="inlineStr"><is><t>销售额汇总</t></is></c></row>
          <row r="2"><c r="A2" t="inlineStr"><is><t>企业版</t></is></c><c r="B2"><v>96000</v></c></row>
        </sheetData></worksheet>`,
        deflate: true,
      },
      {
        name: 'xl/pivotTables/pivotTable1.xml',
        content:
          '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1"/>',
        deflate: true,
      },
      {
        name: 'xl/pivotCache/pivotCacheDefinition1.xml',
        content:
          '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
        deflate: true,
      },
    ]);

    const report = await parseXlsxBytesWithReport(pivotXlsx, 'PivotSample');
    expect(report.warnings).toEqual([
      expect.objectContaining({
        code: 'UNSUPPORTED_PIVOT',
        count: 1,
      }),
    ]);
    const sheet = report.workbookData.sheets?.['sheet-1'];
    expect(sheet?.cellData?.[0]?.[0]?.v).toBe('产品线');
    expect(sheet?.cellData?.[1]?.[0]?.v).toBe('企业版');
    expect(sheet?.cellData?.[1]?.[1]?.v).toBe(96000);
  });

  it('6. enforces unified SheetIoService defaultIoTarget, per-format capabilities, staged non-mutating import, and zero silent fallback', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin, {
      defaultIoTarget: 'browser',
    });

    const liveWb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
      UniverInstanceType.UNIVER_SHEET,
      {
        id: 'wb-live',
        name: 'Live Designer Workbook',
        sheetOrder: ['live-s1'],
        sheets: {
          'live-s1': {
            id: 'live-s1',
            name: '原始设计表',
            cellData: { 0: { 0: { v: 'UNTOUCHED_LIVE_CELL', t: CellValueType.STRING } } },
          } as any,
        },
      }
    );

    const ioService = univer.__getInjector().get(ISheetIoService);
    expect(ioService.getDefaultIoTarget()).toBe('browser');

    const serverImportMock = vi.fn(async () => ({
      snapshot: {
        id: 'wb-from-server',
        name: 'Server Snapshot',
        sheetOrder: ['srv-1'],
        sheets: {
          'srv-1': {
            id: 'srv-1',
            name: '服务端解析页',
            cellData: { 0: { 0: { v: 'SERVER_VALUE', t: CellValueType.STRING } } },
          } as any,
        },
      },
      warnings: [
        '服务端已剥离 VBA 宏模块',
        { code: 'UNSUPPORTED_PIVOT', message: '透视表已转为静态值', count: 1 },
        { message: '外部链接已断开' },
      ],
    }));

    const serverExportMock = vi.fn(async () => new TextEncoder().encode('SERVER_EXPORT_BYTES'));

    ioService.setAdapter({
      name: 'enterprise-poi-gateway',
      serverFormats: {
        import: ['xlsx', 'xls'],
        export: ['xlsx', 'pdf'],
      },
      importSheet: serverImportMock,
      exportSheet: serverExportMock,
    });

    // Because plugin initialized defaultIoTarget='browser', defaultTarget stays 'browser' even with server adapter
    let caps = ioService.getIoCapabilities();
    expect(caps.defaultIoTarget).toBe('browser');
    expect(caps.recommendedDefaultTarget).toBe('browser');
    expect(Object.keys(caps.formats.import)).toEqual([...SHEET_IO_FORMAT_LIST]);
    expect(Object.keys(caps.formats.export)).toEqual([...SHEET_IO_FORMAT_LIST]);
    expect(caps.formats.import.xlsx).toEqual({
      browser: true,
      server: true,
      defaultTarget: 'browser',
    });
    expect(caps.formats.export.docx).toEqual({
      browser: true,
      server: false,
      defaultTarget: 'browser',
    });

    // Staged browser import respects defaultIoTarget='browser' when target is omitted/'auto' AND never mutates liveWb!
    const validXlsxBytes = exportXlsxBytes({
      id: 'wb-staged-local',
      name: 'Staged Local',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '本地暂存表',
          cellData: { 0: { 0: { v: 'BROWSER_STAGED', t: CellValueType.STRING } } },
        } as any,
      },
    });
    const localFile = new File([validXlsxBytes as BlobPart], 'quarterly-budget.xlsx');
    const stagedBrowser = await ioService.importSheetWithReport(localFile, {
      unitId: liveWb.getUnitId(),
    });
    expect(stagedBrowser.executedBy).toBe('browser');
    expect(stagedBrowser.fileName).toBe('quarterly-budget.xlsx');
    expect(stagedBrowser.snapshot).toBe(stagedBrowser.workbookData);
    expect(stagedBrowser.snapshot.sheets?.['sheet-1']?.cellData?.[0]?.[0]?.v).toBe('BROWSER_STAGED');
    expect(serverImportMock).not.toHaveBeenCalled();
    // Live workbook MUST remain completely untouched!
    expect(liveWb.save().sheets['live-s1'].cellData?.[0]?.[0]?.v).toBe('UNTOUCHED_LIVE_CELL');

    // Switch defaultIoTarget to 'auto': server-supported formats pick 'server', others pick 'browser'
    ioService.setDefaultIoTarget('auto');
    caps = ioService.getIoCapabilities();
    expect(caps.defaultIoTarget).toBe('auto');
    expect(caps.recommendedDefaultTarget).toBe('server');
    expect(caps.formats.import.xlsx).toEqual({ browser: true, server: true, defaultTarget: 'server' });
    expect(caps.formats.import.csv).toEqual({ browser: true, server: false, defaultTarget: 'browser' });
    expect(caps.formats.export.pdf).toEqual({ browser: true, server: true, defaultTarget: 'server' });
    expect(caps.formats.export.csv).toEqual({ browser: true, server: false, defaultTarget: 'browser' });

    // Server adapter envelope `{ snapshot, warnings }` normalizes warnings cleanly and keeps liveWb untouched
    const stagedServer = await ioService.importSheetWithReport(localFile, {
      unitId: liveWb.getUnitId(),
    });
    expect(stagedServer.executedBy).toBe('server');
    expect(stagedServer.fileName).toBe('quarterly-budget.xlsx');
    expect(stagedServer.snapshot.sheets?.['srv-1']?.cellData?.[0]?.[0]?.v).toBe('SERVER_VALUE');
    expect(stagedServer.warnings).toEqual([
      { code: 'IMPORT_WARNING', message: '服务端已剥离 VBA 宏模块' },
      { code: 'UNSUPPORTED_PIVOT', message: '透视表已转为静态值', count: 1 },
      { code: 'IMPORT_WARNING', message: '外部链接已断开' },
    ]);
    expect(liveWb.save().sheets['live-s1'].cellData?.[0]?.[0]?.v).toBe('UNTOUCHED_LIVE_CELL');

    // Explicit `target: 'server'` on unsupported format (`csv`) throws SheetIoTargetError with suggestedFallback='browser' (no silent browser fallback!)
    const csvFile = new File(['A,B\n1,2'], 'items.csv');
    await expect(
      ioService.importSheetWithReport(csvFile, { target: 'server' })
    ).rejects.toMatchObject({
      name: 'SheetIoTargetError',
      code: 'TARGET_FORMAT_UNSUPPORTED',
      target: 'server',
      suggestedFallback: 'browser',
    });

    // Server runtime error sets suggestedFallback='browser' without silently calling browser engine
    serverExportMock.mockRejectedValueOnce(new Error('POI Gateway Timeout 504'));
    await expect(
      ioService.exportSheet({
        unitId: liveWb.getUnitId(),
        snapshot: liveWb.save(),
        format: 'xlsx',
        target: 'server',
      })
    ).rejects.toMatchObject({
      message: 'POI Gateway Timeout 504',
      target: 'server',
      suggestedFallback: 'browser',
    });

    // Standalone SheetIoService with browserFormats: false throws SheetIoTargetError with suggestedFallback='server'
    const standaloneIo = new SheetIoService();
    standaloneIo.setAdapter({
      name: 'server-only-policy',
      defaultIoTarget: 'server',
      browserFormats: false,
    });
    expect(standaloneIo.getIoCapabilities().defaultIoTarget).toBe('server');
    expect(standaloneIo.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    await expect(
      standaloneIo.importSheetWithReport(localFile, { target: 'browser' })
    ).rejects.toBeInstanceOf(SheetIoTargetError);
    await expect(
      standaloneIo.importSheetWithReport(localFile, { target: 'browser' })
    ).rejects.toMatchObject({
      code: 'TARGET_FORMAT_UNSUPPORTED',
      target: 'browser',
      suggestedFallback: 'server',
    });

    standaloneIo.dispose();
    univer.dispose();
  });
});
