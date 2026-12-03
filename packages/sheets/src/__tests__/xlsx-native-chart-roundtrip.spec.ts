import { deflateRawSync } from 'node:zlib';
import { CellValueType, type IWorkbookData, LocaleType } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import {
  compileWorkbookWithDataset,
  exportXlsxBytes,
  extractStoreZipEntries,
  inspectWorkbookExportCapabilities,
  type ISheetFloatingChart,
  parseXlsxBytesWithReport,
  renderSheetChartSvg,
  resolveSheetChartData,
  type SheetChartLegendPosition,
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

function buildNativeXlsxZip(
  entries: Array<{ name: string; content: string | Uint8Array; deflate?: boolean }>
): Uint8Array {
  const enc = new TextEncoder();
  const prepared = entries.map((e) => {
    const raw = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    const method = e.deflate !== false ? 8 : 0;
    const comp = method === 8 ? new Uint8Array(deflateRawSync(raw)) : raw;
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

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

describe('Native Excel OOXML Chart Extensions: Smooth Line, Legend Positions, Series/Category Refs & Dataset Expansion', () => {
  it('1. round-trips smooth line charts (<c:smooth val="1"/> & <c:smooth/>, line + smooth:true & lineSmooth) vs straight line, caches, colors, and SVG cubic Bezier splines', async () => {
    // Build a standalone native Excel .xlsx containing:
    // - chart1: smooth line using <c:smooth val="1"/> + custom series colors + parenthesized range ref
    // - chart2: smooth stacked line using group-level shorthand <c:smooth/> without @val
    // - chart3: straight line with <c:smooth val="0"/>
    const nativeSmoothXlsx = buildNativeXlsxZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${REL_NS}"><sheets><sheet name="销售数据" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet xmlns:r="${REL_NS}"><sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>月份</t></is></c><c r="B1" t="inlineStr"><is><t>线上营收</t></is></c><c r="C1" t="inlineStr"><is><t>线下营收</t></is></c></row>
          <row r="2"><c r="A2" t="inlineStr"><is><t>1月</t></is></c><c r="B2"><v>120</v></c><c r="C2"><v>80</v></c></row>
          <row r="3"><c r="A3" t="inlineStr"><is><t>2月</t></is></c><c r="B3"><v>260</v></c><c r="C3"><v>140</v></c></row>
          <row r="4"><c r="A4" t="inlineStr"><is><t>3月</t></is></c><c r="B4"><v>190</v></c><c r="C4"><v>210</v></c></row>
          <row r="5"><c r="A5" t="inlineStr"><is><t>4月</t></is></c><c r="B5"><v>340</v></c><c r="C5"><v>250</v></c></row>
        </sheetData><drawing r:id="rIdDrw1"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: '<Relationships><Relationship Id="rIdDrw1" Target="../drawings/drawing1.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing1.xml',
        content: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${MAIN_NS}" xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}">
          <xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
          <xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
          <xdr:oneCellAnchor><xdr:from><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC3"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
        </xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content: `<Relationships>
          <Relationship Id="rIdC1" Target="../charts/chart1.xml"/>
          <Relationship Id="rIdC2" Target="../charts/chart2.xml"/>
          <Relationship Id="rIdC3" Target="../charts/chart3.xml"/>
        </Relationships>`,
      },
      {
        name: 'xl/charts/chart1.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${MAIN_NS}"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>平滑营收曲线</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'销售数据'!$B$1</c:f></c:strRef></c:tx><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="2C53F1"/></a:solidFill></a:ln></c:spPr><c:cat><c:strRef><c:f>('销售数据'!$A$2:$A$5)</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>('销售数据'!$B$2:$B$5)</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser>
          <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>'销售数据'!$C$1</c:f></c:strRef></c:tx><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="10B981"/></a:solidFill></a:ln></c:spPr><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$C$2:$C$5</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser>
          <c:marker val="1"/><c:smooth val="1"/></c:lineChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:legendPos val="t"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/charts/chart2.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${MAIN_NS}"><c:chart><c:title><c:tx><c:v>简写平滑堆积折线</c:v></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="stacked"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'销售数据'!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$B$2:$B$5</c:f></c:numRef></c:val><c:smooth/></c:ser>
          <c:marker val="1"/><c:smooth/></c:lineChart><c:catAx/><c:valAx/></c:plotArea><c:legend/></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/charts/chart3.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${MAIN_NS}"><c:chart><c:title><c:tx><c:v>标准折线对比</c:v></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'销售数据'!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$B$2:$B$5</c:f></c:numRef></c:val><c:smooth val="0"/></c:ser>
          <c:marker val="1"/><c:smooth val="0"/></c:lineChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>`,
      },
    ]);

    const imported = await parseXlsxBytesWithReport(nativeSmoothXlsx, 'smooth-sample.xlsx');
    expect(imported.warnings).toEqual([]);
    expect(inspectWorkbookExportCapabilities(imported.workbookData).warnings).toEqual([]);

    const charts = ((imported.workbookData as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(charts).toHaveLength(3);
    expect(charts[0]).toMatchObject({
      chartType: 'line',
      smooth: true,
      title: '平滑营收曲线',
      categoryRange: "'销售数据'!$A$2:$A$5",
      valueRange: "'销售数据'!$B$2:$C$5",
      palette: ['#2C53F1', '#10B981'],
      showLegend: true,
      legendPosition: 'top',
    });
    expect(charts[1]).toMatchObject({
      chartType: 'lineStacked',
      smooth: true,
      title: '简写平滑堆积折线',
      showLegend: true,
      legendPosition: 'right',
    });
    expect(charts[2].chartType).toBe('line');
    expect(Boolean(charts[2].smooth)).toBe(false);

    // Also add a chart configured via `chartType: 'lineSmooth'` and a rich-text category cell to verify both representations
    const sheet1 = imported.workbookData.sheets?.['sheet-1']!;
    sheet1.cellData![1][0] = {
      p: {
        id: 'doc-a2',
        body: { dataStream: '1月(富文本)\r\n' },
        documentStyle: {},
      } as any,
    };
    const withLineSmoothVariant: IWorkbookData & Record<string, any> = {
      ...(imported.workbookData as IWorkbookData),
      __templateMetadata: {
        charts: [
          ...charts,
          {
            id: 'c-line-smooth-enum',
            sheetId: 'sheet-1',
            chartType: 'lineSmooth',
            title: '枚举平滑折线',
            categoryRange: "'销售数据'!$A$2:$A$5",
            valueRange: "'销售数据'!$B$2:$B$5",
            left: 400,
            top: 520,
            width: 420,
            height: 240,
          } satisfies ISheetFloatingChart,
          {
            id: 'c-area-stacked',
            sheetId: 'sheet-1',
            chartType: 'areaStacked',
            title: '堆积面积图',
            categoryRange: "'销售数据'!$A$2:$A$5",
            valueRange: "'销售数据'!$B$2:$C$5",
            left: 840,
            top: 520,
            width: 420,
            height: 240,
          } satisfies ISheetFloatingChart,
        ],
      },
    };

    const cap = inspectWorkbookExportCapabilities(withLineSmoothVariant);
    expect(cap.chartCount).toBe(0);
    expect(cap.warnings).toEqual([]);

    // Verify SVG smooth cubic Bezier (<path d="M ... C ..."/>) vs straight (<polyline .../>)
    const data0 = resolveSheetChartData(sheet1, charts[0], withLineSmoothVariant);
    expect(data0.categories[0]).toBe('1月(富文本)');
    const smoothSvg1 = renderSheetChartSvg(charts[0], data0);
    expect(smoothSvg1).toMatch(/<path[^>]*data-smooth="true"[^>]*d="M [^"]+ C [^"]+"/);
    expect(smoothSvg1).toContain('stroke="#2C53F1"');
    expect(smoothSvg1).toContain('stroke="#10B981"');

    const smoothSvgEnum = renderSheetChartSvg(
      withLineSmoothVariant.__templateMetadata.charts[3],
      data0
    );
    expect(smoothSvgEnum).toMatch(/<path[^>]*data-smooth="true"[^>]*d="M [^"]+ C [^"]+"/);

    const straightSvg = renderSheetChartSvg(charts[2], data0);
    expect(straightSvg).toContain('<polyline ');
    expect(straightSvg).not.toContain('data-smooth="true"');

    // Export back to native .xlsx and inspect generated OOXML chart parts
    const exportedBytes = exportXlsxBytes(withLineSmoothVariant);
    const zipEntries = extractStoreZipEntries(exportedBytes);

    const chart1Xml = zipEntries['xl/charts/chart1.xml'];
    expect(chart1Xml).toContain('<c:smooth val="1"/>');
    expect(chart1Xml).toContain('<a:srgbClr val="2C53F1"/>');
    expect(chart1Xml).toContain('<a:srgbClr val="10B981"/>');
    expect(chart1Xml).toContain('<c:pt idx="0"><c:v>1月(富文本)</c:v></c:pt>');
    expect(chart1Xml).toContain('<c:pt idx="0"><c:v>120</c:v></c:pt>');
    // Verify ECMA-376 CT_LineChart order: <c:marker> -> <c:smooth> -> <c:axId>
    expect(chart1Xml.indexOf('<c:marker val="1"/>')).toBeLessThan(
      chart1Xml.lastIndexOf('<c:smooth val="1"/>')
    );
    expect(chart1Xml.lastIndexOf('<c:smooth val="1"/>')).toBeLessThan(
      chart1Xml.indexOf('<c:axId ')
    );

    const chart3Xml = zipEntries['xl/charts/chart3.xml'];
    expect(chart3Xml).toContain('<c:smooth val="0"/>');
    expect(chart3Xml).not.toContain('<c:smooth val="1"/>');

    const chart4Xml = zipEntries['xl/charts/chart4.xml'];
    expect(chart4Xml).toContain('<c:smooth val="1"/>');

    const chart5Xml = zipEntries['xl/charts/chart5.xml'];
    expect(chart5Xml).toContain('<c:areaChart><c:grouping val="stacked"/>');

    // Reopen exported .xlsx and confirm 0 warnings + lossless chart state
    const reopened = await parseXlsxBytesWithReport(exportedBytes, 'reopened-smooth.xlsx');
    expect(reopened.warnings).toEqual([]);
    const reopenedCharts = ((reopened.workbookData as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(reopenedCharts).toHaveLength(5);
    expect(reopenedCharts[0]).toMatchObject({
      chartType: 'line',
      smooth: true,
      palette: ['#2C53F1', '#10B981'],
      showLegend: true,
      legendPosition: 'top',
    });
    expect(reopenedCharts[1]).toMatchObject({
      chartType: 'lineStacked',
      smooth: true,
    });
    expect(Boolean(reopenedCharts[2].smooth)).toBe(false);
    expect(reopenedCharts[3]).toMatchObject({
      chartType: 'line',
      smooth: true,
    });
    expect(reopenedCharts[4]).toMatchObject({
      chartType: 'areaStacked',
    });
  });

  it('2. round-trips legend visibility (showLegend: false & deleted <c:legend>) and all 5 legend positions (top/bottom/left/right/topRight)', async () => {
    const positions: SheetChartLegendPosition[] = ['top', 'bottom', 'left', 'right', 'topRight'];
    const posToCode: Record<SheetChartLegendPosition, string> = {
      top: 't',
      bottom: 'b',
      left: 'l',
      right: 'r',
      topRight: 'tr',
    };

    const charts: ISheetFloatingChart[] = [
      {
        id: 'leg-hidden',
        sheetId: 's1',
        chartType: 'column',
        title: '无图例柱形图',
        categoryRange: "'分析表'!$A$2:$A$4",
        valueRange: "'分析表'!$B$2:$C$4",
        showLegend: false,
        left: 320,
        top: 20,
        width: 360,
        height: 220,
      },
      ...positions.map(
        (pos, idx): ISheetFloatingChart => ({
          id: `leg-${pos}`,
          sheetId: 's1',
          chartType: idx % 2 === 0 ? 'column' : 'pie',
          title: `图例-${pos}`,
          categoryRange: "'分析表'!$A$2:$A$4",
          valueRange: idx % 2 === 0 ? "'分析表'!$B$2:$C$4" : "'分析表'!$B$2:$B$4",
          showLegend: true,
          legendPosition: pos,
          legendOverlay: pos === 'topRight',
          left: 320,
          top: 260 + idx * 240,
          width: 360,
          height: 220,
        })
      ),
    ];

    const wb: IWorkbookData & Record<string, any> = {
      id: 'wb-legend',
      name: 'Legend Positions Suite',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      __templateMetadata: { charts },
      sheets: {
        s1: {
          id: 's1',
          name: '分析表',
          cellData: {
            0: {
              0: { v: '季度', t: CellValueType.STRING },
              1: { v: '计划', t: CellValueType.STRING },
              2: { v: '达成', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'Q1', t: CellValueType.STRING },
              1: { v: 100, t: CellValueType.NUMBER },
              2: { v: 115, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'Q2', t: CellValueType.STRING },
              1: { v: 130, t: CellValueType.NUMBER },
              2: { v: 142, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 'Q3', t: CellValueType.STRING },
              1: { v: 150, t: CellValueType.NUMBER },
              2: { v: 168, t: CellValueType.NUMBER },
            },
          },
        } as any,
      },
    };

    expect(inspectWorkbookExportCapabilities(wb).warnings).toEqual([]);

    // Verify SVG legend visibility and position attributes
    const data = resolveSheetChartData(wb.sheets.s1, charts[0], wb);
    expect(renderSheetChartSvg(charts[0], data)).not.toContain('data-legend=');
    for (let i = 0; i < positions.length; i++) {
      const pos = positions[i];
      const svg = renderSheetChartSvg(charts[i + 1], data);
      expect(svg).toContain(`data-legend="${pos}"`);
    }

    const exported = exportXlsxBytes(wb);
    const zipText = extractStoreZipEntries(exported);
    expect(zipText['xl/charts/chart1.xml']).not.toContain('<c:legend>');
    positions.forEach((pos, idx) => {
      const cXml = zipText[`xl/charts/chart${idx + 2}.xml`];
      expect(cXml).toContain(`<c:legendPos val="${posToCode[pos]}"/>`);
      if (pos === 'topRight') {
        expect(cXml).toContain('<c:overlay val="1"/>');
      }
    });

    const reopened = await parseXlsxBytesWithReport(exported, 'legend-roundtrip.xlsx');
    expect(reopened.warnings).toEqual([]);
    const restored = ((reopened.workbookData as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(restored).toHaveLength(6);
    expect(restored[0].showLegend).toBe(false);
    expect(restored[0].legendPosition).toBeUndefined();
    positions.forEach((pos, idx) => {
      expect(restored[idx + 1].showLegend).toBe(true);
      expect(restored[idx + 1].legendPosition).toBe(pos);
      if (pos === 'topRight') {
        expect(restored[idx + 1].legendOverlay).toBe(true);
      }
    });

    // Also verify native Excel <c:legend><c:delete val="1"/></c:legend> imports as showLegend: false
    const deletedLegendXlsx = buildNativeXlsxZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${REL_NS}"><sheets><sheet name="分析表" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet xmlns:r="${REL_NS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>项</t></is></c><c r="B1" t="inlineStr"><is><t>值</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>A</t></is></c><c r="B2"><v>10</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="../drawings/drawing1.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing1.xml',
        content: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${MAIN_NS}" xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}"><xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="3600000" cy="2200000"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content: '<Relationships><Relationship Id="rIdC1" Target="../charts/chart1.xml"/></Relationships>',
      },
      {
        name: 'xl/charts/chart1.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:cat><c:strRef><c:f>'分析表'!$A$2:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'分析表'!$B$2:$B$2</c:f></c:numRef></c:val></c:ser></c:barChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:delete/></c:legend></c:chart></c:chartSpace>`,
      },
    ]);
    const delLegendImported = await parseXlsxBytesWithReport(deletedLegendXlsx);
    expect(delLegendImported.warnings).toEqual([]);
    expect((delLegendImported.workbookData as any).__templateMetadata.charts[0].showLegend).toBe(
      false
    );
  });

  it('3. round-trips contiguous columns, row-oriented series, and non-contiguous / custom-header / literal-title / mixed-smooth series', async () => {
    // Build a native Excel .xlsx containing 3 charts on 2 sheets:
    // - chart1: Contiguous column-oriented ('销售数据'!$A$2:$A$7, '销售数据'!$B$2:$D$7 with $B$1:$D$1 headers)
    // - chart2: Row-oriented ('横向矩阵'!$B$1:$G$1 categories, '横向矩阵'!$B$2:$G$3 series with $A$2:$A$3 headers)
    // - chart3: Non-contiguous B3:B8 with merged $B$1 header nameRef + D3:D8 with literal <c:tx><c:v>目标值</c:v></c:tx>
    //           + mixed smooth (true vs false) + custom #10B981 color + showMarker:false (<c:symbol val="none"/>)
    const multiRefXlsx = buildNativeXlsxZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${REL_NS}"><sheets>
          <sheet name="销售数据" sheetId="1" r:id="rId1"/>
          <sheet name="横向矩阵" sheetId="2" r:id="rId2"/>
          <sheet name="非连续分析" sheetId="3" r:id="rId3"/>
        </sheets></workbook>`,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: `<Relationships>
          <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rId2" Target="worksheets/sheet2.xml"/>
          <Relationship Id="rId3" Target="worksheets/sheet3.xml"/>
        </Relationships>`,
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet xmlns:r="${REL_NS}"><sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>月份</t></is></c><c r="B1" t="inlineStr"><is><t>华东</t></is></c><c r="C1" t="inlineStr"><is><t>华南</t></is></c><c r="D1" t="inlineStr"><is><t>华北</t></is></c></row>
          <row r="2"><c r="A2" t="inlineStr"><is><t>1月</t></is></c><c r="B2"><v>110</v></c><c r="C2"><v>95</v></c><c r="D2"><v>80</v></c></row>
          <row r="3"><c r="A3" t="inlineStr"><is><t>2月</t></is></c><c r="B3"><v>125</v></c><c r="C3"><v>102</v></c><c r="D3"><v>88</v></c></row>
          <row r="4"><c r="A4" t="inlineStr"><is><t>3月</t></is></c><c r="B4"><v>140</v></c><c r="C4"><v>118</v></c><c r="D4"><v>96</v></c></row>
          <row r="5"><c r="A5" t="inlineStr"><is><t>4月</t></is></c><c r="B5"><v>155</v></c><c r="C5"><v>130</v></c><c r="D5"><v>105</v></c></row>
          <row r="6"><c r="A6" t="inlineStr"><is><t>5月</t></is></c><c r="B6"><v>170</v></c><c r="C6"><v>145</v></c><c r="D6"><v>112</v></c></row>
          <row r="7"><c r="A7" t="inlineStr"><is><t>6月</t></is></c><c r="B7"><v>190</v></c><c r="C7"><v>160</v></c><c r="D7"><v>128</v></c></row>
        </sheetData><drawing r:id="rIdDrw1"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: '<Relationships><Relationship Id="rIdDrw1" Target="../drawings/drawing1.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing1.xml',
        content: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${MAIN_NS}" xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}">
          <xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
        </xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content: '<Relationships><Relationship Id="rIdC1" Target="../charts/chart1.xml"/></Relationships>',
      },
      {
        name: 'xl/charts/chart1.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:title><c:tx><c:v>半年大区销售对比</c:v></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'销售数据'!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$7</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$B$2:$B$7</c:f></c:numRef></c:val></c:ser>
          <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>'销售数据'!$C$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$7</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$C$2:$C$7</c:f></c:numRef></c:val></c:ser>
          <c:ser><c:idx val="2"/><c:order val="2"/><c:tx><c:strRef><c:f>'销售数据'!$D$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'销售数据'!$A$2:$A$7</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'销售数据'!$D$2:$D$7</c:f></c:numRef></c:val></c:ser>
        </c:barChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/worksheets/sheet2.xml',
        content: `<worksheet xmlns:r="${REL_NS}"><sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>指标</t></is></c><c r="B1" t="inlineStr"><is><t>1月</t></is></c><c r="C1" t="inlineStr"><is><t>2月</t></is></c><c r="D1" t="inlineStr"><is><t>3月</t></is></c><c r="E1" t="inlineStr"><is><t>4月</t></is></c><c r="F1" t="inlineStr"><is><t>5月</t></is></c><c r="G1" t="inlineStr"><is><t>6月</t></is></c></row>
          <row r="2"><c r="A2" t="inlineStr"><is><t>营收</t></is></c><c r="B2"><v>210</v></c><c r="C2"><v>240</v></c><c r="D2"><v>280</v></c><c r="E2"><v>260</v></c><c r="F2"><v>310</v></c><c r="G2"><v>350</v></c></row>
          <row r="3"><c r="A3" t="inlineStr"><is><t>利润</t></is></c><c r="B3"><v>55</v></c><c r="C3"><v>68</v></c><c r="D3"><v>82</v></c><c r="E3"><v>74</v></c><c r="F3"><v>96</v></c><c r="G3"><v>115</v></c></row>
        </sheetData><drawing r:id="rIdDrw2"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet2.xml.rels',
        content: '<Relationships><Relationship Id="rIdDrw2" Target="../drawings/drawing2.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing2.xml',
        content: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${MAIN_NS}" xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}">
          <xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
        </xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing2.xml.rels',
        content: '<Relationships><Relationship Id="rIdC2" Target="../charts/chart2.xml"/></Relationships>',
      },
      {
        name: 'xl/charts/chart2.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:title><c:tx><c:v>横向行序列趋势</c:v></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'横向矩阵'!$A$2</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'横向矩阵'!$B$1:$G$1</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'横向矩阵'!$B$2:$G$2</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser>
          <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>'横向矩阵'!$A$3</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>'横向矩阵'!$B$1:$G$1</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'横向矩阵'!$B$3:$G$3</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser>
          <c:marker val="1"/><c:smooth val="1"/></c:lineChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>`,
      },
      {
        name: 'xl/worksheets/sheet3.xml',
        content: `<worksheet xmlns:r="${REL_NS}"><sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>周次</t></is></c><c r="B1" t="inlineStr"><is><t>实际完成量</t></is></c><c r="C1" t="inlineStr"><is><t>辅助备注列</t></is></c><c r="D1" t="inlineStr"><is><t>考核基准</t></is></c></row>
          <row r="2"><c r="A2" t="inlineStr"><is><t>单位</t></is></c><c r="B2" t="inlineStr"><is><t>万件</t></is></c><c r="C2" t="inlineStr"><is><t>说明</t></is></c><c r="D2" t="inlineStr"><is><t>万件</t></is></c></row>
          <row r="3"><c r="A3" t="inlineStr"><is><t>W1</t></is></c><c r="B3"><v>42</v></c><c r="C3"><v>0</v></c><c r="D3"><v>50</v></c></row>
          <row r="4"><c r="A4" t="inlineStr"><is><t>W2</t></is></c><c r="B4"><v>56</v></c><c r="C4"><v>0</v></c><c r="D4"><v>50</v></c></row>
          <row r="5"><c r="A5" t="inlineStr"><is><t>W3</t></is></c><c r="B5"><v>49</v></c><c r="C5"><v>0</v></c><c r="D5"><v>50</v></c></row>
          <row r="6"><c r="A6" t="inlineStr"><is><t>W4</t></is></c><c r="B6"><v>63</v></c><c r="C6"><v>0</v></c><c r="D6"><v>50</v></c></row>
          <row r="7"><c r="A7" t="inlineStr"><is><t>W5</t></is></c><c r="B7"><v>71</v></c><c r="C7"><v>0</v></c><c r="D7"><v>50</v></c></row>
          <row r="8"><c r="A8" t="inlineStr"><is><t>W6</t></is></c><c r="B8"><v>68</v></c><c r="C8"><v>0</v></c><c r="D8"><v>50</v></c></row>
          <row r="9"><c r="A9" t="inlineStr"><is><t>W7</t></is></c><c r="B9"><v>78</v></c><c r="C9"><v>0</v></c><c r="D9"><v>50</v></c></row>
          <row r="10"><c r="A10" t="inlineStr"><is><t>W8</t></is></c><c r="B10"><v>85</v></c><c r="C10"><v>0</v></c><c r="D10"><v>50</v></c></row>
        </sheetData><mergeCells count="1"><mergeCell ref="B1:B1"/></mergeCells><drawing r:id="rIdDrw3"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet3.xml.rels',
        content: '<Relationships><Relationship Id="rIdDrw3" Target="../drawings/drawing3.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing3.xml',
        content: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${MAIN_NS}" xmlns:c="${CHART_NS}" xmlns:r="${REL_NS}">
          <xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4800000" cy="2857500"/><xdr:graphicFrame><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart r:id="rIdC3"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
        </xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing3.xml.rels',
        content: '<Relationships><Relationship Id="rIdC3" Target="../charts/chart3.xml"/></Relationships>',
      },
      {
        name: 'xl/charts/chart3.xml',
        content: `<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${MAIN_NS}"><c:chart><c:title><c:tx><c:v>实际与目标双线</c:v></c:tx></c:title><c:plotArea><c:lineChart><c:grouping val="standard"/>
          <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'非连续分析'!$B$1</c:f></c:strRef></c:tx><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="2C53F1"/></a:solidFill></a:ln></c:spPr><c:cat><c:strRef><c:f>'非连续分析'!$A$3:$A$10</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'非连续分析'!$B$3:$B$10</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser>
          <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>目标值</c:v></c:tx><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="10B981"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:cat><c:strRef><c:f>'非连续分析'!$A$3:$A$10</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'非连续分析'!$D$3:$D$10</c:f></c:numRef></c:val><c:smooth val="0"/></c:ser>
          <c:marker val="1"/><c:smooth val="0"/></c:lineChart><c:catAx/><c:valAx/></c:plotArea><c:legend><c:legendPos val="tr"/><c:overlay val="1"/></c:legend></c:chart></c:chartSpace>`,
      },
    ]);

    const imported = await parseXlsxBytesWithReport(multiRefXlsx, 'multi-ref.xlsx');
    expect(imported.warnings).toEqual([]);
    expect(inspectWorkbookExportCapabilities(imported.workbookData).warnings).toEqual([]);

    const charts = ((imported.workbookData as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(charts).toHaveLength(3);

    // 3a. Contiguous column-oriented
    expect(charts[0]).toMatchObject({
      chartType: 'column',
      title: '半年大区销售对比',
      categoryRange: "'销售数据'!$A$2:$A$7",
      valueRange: "'销售数据'!$B$2:$D$7",
      showLegend: true,
      legendPosition: 'bottom',
    });
    expect(charts[0].series).toBeUndefined();

    // 3b. Row-oriented
    expect(charts[1]).toMatchObject({
      chartType: 'line',
      smooth: true,
      seriesOrientation: 'rows',
      categoryRange: "'横向矩阵'!$B$1:$G$1",
      valueRange: "'横向矩阵'!$B$2:$G$3",
    });
    const rowDataResolved = resolveSheetChartData(
      imported.workbookData.sheets?.['sheet-2'],
      charts[1],
      imported.workbookData
    );
    expect(rowDataResolved.categories).toEqual(['1月', '2月', '3月', '4月', '5月', '6月']);
    expect(rowDataResolved.series).toEqual([
      { name: '营收', values: [210, 240, 280, 260, 310, 350] },
      { name: '利润', values: [55, 68, 82, 74, 96, 115] },
    ]);

    // 3c. Non-contiguous + merged header $B$1 + literal title "目标值" + mixed smooth + #10B981 + showMarker:false
    expect(charts[2].chartType).toBe('line');
    expect(charts[2].smooth).toBeUndefined();
    expect(charts[2].legendPosition).toBe('topRight');
    expect(charts[2].legendOverlay).toBe(true);
    expect(charts[2].series).toEqual([
      {
        nameRef: "'非连续分析'!$B$1",
        valueRange: "'非连续分析'!$B$3:$B$10",
        color: '#2C53F1',
        smooth: true,
      },
      {
        name: '目标值',
        valueRange: "'非连续分析'!$D$3:$D$10",
        color: '#10B981',
        smooth: false,
        showMarker: false,
      },
    ]);

    const nonContigResolved = resolveSheetChartData(
      imported.workbookData.sheets?.['sheet-3'],
      charts[2],
      imported.workbookData
    );
    expect(nonContigResolved.categories).toEqual([
      'W1',
      'W2',
      'W3',
      'W4',
      'W5',
      'W6',
      'W7',
      'W8',
    ]);
    expect(nonContigResolved.series).toEqual([
      { name: '实际完成量', values: [42, 56, 49, 63, 71, 68, 78, 85] },
      { name: '目标值', values: [50, 50, 50, 50, 50, 50, 50, 50] },
    ]);
    const mixedSvg = renderSheetChartSvg(charts[2], nonContigResolved);
    // Series 0 is smooth (<path data-smooth="true">), Series 1 is straight (<polyline>) with no circles for series 1
    expect(mixedSvg).toMatch(/<path[^>]*data-smooth="true"[^>]*data-series-index="0"/);
    expect(mixedSvg).toMatch(/<polyline[^>]*data-series-index="1"[^>]*stroke="#10B981"/);
    expect(mixedSvg).not.toMatch(/<circle[^>]*fill="#10B981"/);
    expect(mixedSvg).toContain('data-legend="topRight"');

    // Export -> Reopen full round-trip verification
    const exportedBytes = exportXlsxBytes(imported.workbookData as IWorkbookData);
    const zipEntries = extractStoreZipEntries(exportedBytes);
    expect(zipEntries['xl/charts/chart2.xml']).toContain("'横向矩阵'!$B$2:$G$2");
    expect(zipEntries['xl/charts/chart2.xml']).toContain("'横向矩阵'!$B$3:$G$3");
    expect(zipEntries['xl/charts/chart3.xml']).toContain("<c:f>'非连续分析'!$B$1</c:f>");
    expect(zipEntries['xl/charts/chart3.xml']).toContain('<c:tx><c:v>目标值</c:v></c:tx>');
    expect(zipEntries['xl/charts/chart3.xml']).toContain('<c:marker><c:symbol val="none"/></c:marker>');
    expect(zipEntries['xl/charts/chart3.xml']).toContain('<a:srgbClr val="10B981"/>');

    const reopened = await parseXlsxBytesWithReport(exportedBytes, 'reopened-multi-ref.xlsx');
    expect(reopened.warnings).toEqual([]);
    const reopenedCharts = ((reopened.workbookData as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(reopenedCharts).toHaveLength(3);
    expect(reopenedCharts[0]).toMatchObject({
      chartType: 'column',
      categoryRange: "'销售数据'!$A$2:$A$7",
      valueRange: "'销售数据'!$B$2:$D$7",
      legendPosition: 'bottom',
    });
    expect(reopenedCharts[1]).toMatchObject({
      chartType: 'line',
      smooth: true,
      seriesOrientation: 'rows',
      categoryRange: "'横向矩阵'!$B$1:$G$1",
      valueRange: "'横向矩阵'!$B$2:$G$3",
    });
    expect(reopenedCharts[2].series).toEqual([
      {
        nameRef: "'非连续分析'!$B$1",
        valueRange: "'非连续分析'!$B$3:$B$10",
        color: '#2C53F1',
        smooth: true,
      },
      {
        name: '目标值',
        valueRange: "'非连续分析'!$D$3:$D$10",
        color: '#10B981',
        smooth: false,
        showMarker: false,
      },
    ]);

    // 3d. Empty categoryRange (1..N unreferenced categories) + cross-sheet series + hasSeriesHeader: false
    const crossAndNoCatWb: IWorkbookData & Record<string, any> = {
      ...(imported.workbookData as IWorkbookData),
      __templateMetadata: {
        charts: [
          {
            id: 'c-nocat-cross',
            sheetId: 'sheet-1',
            chartType: 'lineSmooth',
            title: '跨表无分类轴平滑折线',
            categoryRange: '',
            valueRange: "'销售数据'!$B$2:$B$7",
            hasSeriesHeader: false,
            series: [
              { valueRange: "'销售数据'!$B$2:$B$7" },
              { valueRange: "'横向矩阵'!$B$2:$G$2", name: '跨表行序列' },
            ],
            left: 520,
            top: 320,
            width: 400,
            height: 220,
          } satisfies ISheetFloatingChart,
        ],
      },
    };
    expect(inspectWorkbookExportCapabilities(crossAndNoCatWb).warnings).toEqual([]);
    const noCatResolved = resolveSheetChartData(
      crossAndNoCatWb.sheets['sheet-1'],
      crossAndNoCatWb.__templateMetadata.charts[0],
      crossAndNoCatWb
    );
    expect(noCatResolved.categories).toEqual(['1', '2', '3', '4', '5', '6']);
    expect(noCatResolved.series[0].name).toBe('系列1');
    expect(noCatResolved.series[1].name).toBe('跨表行序列');

    const crossBytes = exportXlsxBytes(crossAndNoCatWb);
    const crossZip = extractStoreZipEntries(crossBytes);
    expect(crossZip['xl/charts/chart1.xml']).not.toContain('<c:cat>');
    expect(crossZip['xl/charts/chart1.xml']).toContain("<c:f>'横向矩阵'!$B$2:$G$2</c:f>");
    const crossReopened = await parseXlsxBytesWithReport(crossBytes);
    expect(crossReopened.warnings).toEqual([]);
    const crossRestored = (crossReopened.workbookData as any).__templateMetadata
      .charts[0] as ISheetFloatingChart;
    expect(crossRestored.categoryRange).toBe('');
    expect(crossRestored.series).toHaveLength(2);
    expect(crossRestored.series?.[0].nameRef).toBeNull();
    expect(crossRestored.series?.[1].name).toBe('跨表行序列');
    expect(crossRestored.series?.[1].valueRange).toBe("'横向矩阵'!$B$2:$G$2");
  });

  it('4. expands categoryRange, valueRange, and series[].valueRange during dataset row expansion and exports editable native OOXML charts', async () => {
    const templateWb: IWorkbookData & Record<string, any> = {
      id: 'wb-ds-chart',
      name: 'Dataset Chart Expansion',
      appVersion: '1.6.210',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      __templateMetadata: {
        charts: [
          {
            id: 'ds-smooth-chart',
            sheetId: 's1',
            chartType: 'line',
            smooth: true,
            title: '动态扩展销售与目标趋势',
            categoryRange: "'销售数据'!$A$3:$A$3",
            valueRange: "'销售数据'!$B$3:$D$3",
            showLegend: true,
            legendPosition: 'top',
            series: [
              {
                nameRef: "'销售数据'!$B$1",
                valueRange: "'销售数据'!$B$3:$B$3",
                color: '#2C53F1',
                smooth: true,
              },
              {
                name: '目标值',
                valueRange: "'销售数据'!$D$3:$D$3",
                color: '#10B981',
                smooth: false,
              },
            ],
            left: 380,
            top: 24,
            width: 460,
            height: 260,
          } satisfies ISheetFloatingChart,
        ],
      },
      sheets: {
        s1: {
          id: 's1',
          name: '销售数据',
          mergeData: [{ startRow: 0, endRow: 1, startColumn: 1, endColumn: 1 }],
          cellData: {
            0: {
              0: { v: '月份', t: CellValueType.STRING },
              1: { v: '实际销售额', t: CellValueType.STRING },
              2: { v: '部门', t: CellValueType.STRING },
              3: { v: '目标额', t: CellValueType.STRING },
            },
            1: {
              0: { v: '周期', t: CellValueType.STRING },
              2: { v: '归属', t: CellValueType.STRING },
              3: { v: '基准', t: CellValueType.STRING },
            },
            2: {
              0: { v: '${#sales.month}', custom: { yudaoMeta: { expand: 'v' } } },
              1: { v: '${#sales.actual}', custom: { yudaoMeta: { expand: 'v' } } },
              2: { v: '${#sales.dept}', custom: { yudaoMeta: { expand: 'v' } } },
              3: { v: '${#sales.target}', custom: { yudaoMeta: { expand: 'v' } } },
            },
          },
        } as any,
      },
    };

    const dataset = {
      sales: [
        { month: '1月', actual: 120, dept: '一部', target: 100 },
        { month: '2月', actual: 165, dept: '一部', target: 130 },
        { month: '3月', actual: 150, dept: '一部', target: 140 },
        { month: '4月', actual: 210, dept: '一部', target: 180 },
        { month: '5月', actual: 260, dept: '一部', target: 200 },
      ],
    };

    const compiled = compileWorkbookWithDataset(templateWb, dataset);
    const expandedCharts = ((compiled as any).__templateMetadata?.charts ??
      []) as ISheetFloatingChart[];
    expect(expandedCharts).toHaveLength(1);
    expect(expandedCharts[0].categoryRange).toBe("'销售数据'!$A$3:$A$7");
    expect(expandedCharts[0].valueRange).toBe("'销售数据'!$B$3:$D$7");
    expect(expandedCharts[0].series).toEqual([
      {
        nameRef: "'销售数据'!$B$1",
        valueRange: "'销售数据'!$B$3:$B$7",
        color: '#2C53F1',
        smooth: true,
      },
      {
        name: '目标值',
        valueRange: "'销售数据'!$D$3:$D$7",
        color: '#10B981',
        smooth: false,
      },
    ]);

    const xlsxBytes = exportXlsxBytes(templateWb, dataset);
    const zipEntries = extractStoreZipEntries(xlsxBytes);
    const chartXml = zipEntries['xl/charts/chart1.xml'];
    expect(chartXml).toContain("<c:f>'销售数据'!$A$3:$A$7</c:f>");
    expect(chartXml).toContain("<c:f>'销售数据'!$B$3:$B$7</c:f>");
    expect(chartXml).toContain("<c:f>'销售数据'!$D$3:$D$7</c:f>");
    expect(chartXml).toContain('<c:ptCount val="5"/>');
    expect(chartXml).toContain('<c:pt idx="4"><c:v>260</c:v></c:pt>');

    const reopened = await parseXlsxBytesWithReport(xlsxBytes, 'expanded-chart.xlsx');
    expect(reopened.warnings).toEqual([]);
    const reopenedChart = (reopened.workbookData as any).__templateMetadata
      .charts[0] as ISheetFloatingChart;
    expect(reopenedChart.categoryRange).toBe("'销售数据'!$A$3:$A$7");
    expect(reopenedChart.series?.[0].nameRef).toBe("'销售数据'!$B$1");
    expect(reopenedChart.series?.[0].valueRange).toBe("'销售数据'!$B$3:$B$7");
    expect(reopenedChart.series?.[1].name).toBe('目标值');
    expect(reopenedChart.series?.[1].valueRange).toBe("'销售数据'!$D$3:$D$7");

    // Also verify Univer float-DOM chart items (drawingType === 8) are counted as chartCount, NOT drawingImageCount
    const floatDomChartSnap: Partial<IWorkbookData> = {
      id: 'wb-float-dom-chart',
      sheetOrder: ['s1'],
      resources: [
        {
          name: 'SHEET_DRAWING_PLUGIN',
          data: JSON.stringify({
            s1: {
              data: {
                fd_chart_1: {
                  drawingId: 'fd_chart_1',
                  drawingType: 8,
                  componentKey: 'univer.sheet.chart.float-dom',
                  data: { chartType: 'line', chartId: 'c1' },
                },
              },
            },
          }),
        },
      ],
      sheets: { s1: { id: 's1', name: 'Sheet1', cellData: {} } as any },
    };
    const fdCap = inspectWorkbookExportCapabilities(floatDomChartSnap);
    expect(fdCap.drawingImageCount).toBe(0);
    expect(fdCap.chartCount).toBe(1);
  });
});
