import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateRawSync } from 'node:zlib';
import {
  BorderStyleTypes,
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  buildMultiColumnSplitSheetData,
  buildPivotTableSheetData,
  evaluateSafeArithmetic,
  exportSheetPrintHtml,
  exportXlsxBytes,
  formatCnMoney,
  getCellYudaoMeta,
  ISheetIoService,
  ISheetTemplateService,
  inspectWorkbookExportCapabilities,
  parseXlsxBytesToWorkbookData,
  parseXlsxBytesWithReport,
  SetSheetCellMetaCommand,
  SheetIoTargetError,
  UniverSheetsExtPlugin,
  XlsxImportError,
} from '../index';

function makeTestZip(
  entries: Array<{ name: string; content: string | Uint8Array; deflate?: boolean }>
): Uint8Array {
  const enc = new TextEncoder();
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array) => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  };

  for (const e of entries) {
    const nameBytes = enc.encode(e.name);
    const raw = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    const compressed = e.deflate ? new Uint8Array(deflateRawSync(raw)) : raw;
    const method = e.deflate ? 8 : 0;
    const crc = crc32(raw);

    const lh = new Uint8Array(30 + nameBytes.length + compressed.length);
    const lhv = new DataView(lh.buffer);
    lhv.setUint32(0, 0x04034b50, true);
    lhv.setUint16(4, 20, true);
    lhv.setUint16(8, method, true);
    lhv.setUint32(14, crc, true);
    lhv.setUint32(18, compressed.length, true);
    lhv.setUint32(22, raw.length, true);
    lhv.setUint16(26, nameBytes.length, true);
    lh.set(nameBytes, 30);
    lh.set(compressed, 30 + nameBytes.length);
    localParts.push(lh);

    const ch = new Uint8Array(46 + nameBytes.length);
    const chv = new DataView(ch.buffer);
    chv.setUint32(0, 0x02014b50, true);
    chv.setUint16(4, 20, true);
    chv.setUint16(6, 20, true);
    chv.setUint16(10, method, true);
    chv.setUint32(16, crc, true);
    chv.setUint32(20, compressed.length, true);
    chv.setUint32(24, raw.length, true);
    chv.setUint16(28, nameBytes.length, true);
    chv.setUint32(42, offset, true);
    ch.set(nameBytes, 46);
    centralParts.push(ch);

    offset += lh.length;
  }

  const cdLen = centralParts.reduce((a, b) => a + b.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdLen, true);
  ev.setUint32(16, offset, true);

  const out = new Uint8Array(offset + cdLen + 22);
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

describe('@yudaocode/univer-sheets dynamic list expansion, flat cellMetaLayout, CSP-safe formulas & high-fidelity XLSX IO', () => {
  it('expands list rows vertically, rewrites row & SUM formulas, and supports atomic undo/redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-test',
      name: 'Inbound Order',
      appVersion: '0.2.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 30,
          columnCount: 10,
          mergeData: [{ startRow: 3, endRow: 3, startColumn: 0, endColumn: 2 }],
          cellData: {
            0: {
              0: { v: '单号：${order.no}' },
            },
            2: {
              0: { v: '${#items.name}' },
              1: { v: '${#items.qty}' },
              2: { v: '${#items.price}' },
              3: { f: '=B3*C3', v: 0, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: '合计' },
              3: { f: '=SUM(D3:D3)', v: 0, t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    expect(wb.getBoundCells().length).toBe(4);

    const ok = wb.fillDataset({
      order: { no: 'RK-001' },
      items: [
        { name: 'Server', qty: 2, price: 1000 },
        { name: 'Switch', qty: 3, price: 500 },
        { name: 'Cable', qty: 10, price: 20 },
      ],
    });
    expect(ok).toBe(true);

    let saved = wb.save();
    const cells = saved.sheets.s1.cellData!;
    expect(cells[0]?.[0]?.v).toBe('单号：RK-001');
    expect(cells[2]?.[0]?.v).toBe('Server');
    expect(cells[3]?.[0]?.v).toBe('Switch');
    expect(cells[4]?.[0]?.v).toBe('Cable');
    expect(cells[4]?.[3]?.f).toBe('=B5*C5');
    expect(cells[5]?.[0]?.v).toBe('合计');
    expect(cells[5]?.[3]?.f).toBe('=SUM(D3:D5)');
    expect(cells[5]?.[3]?.v).toBe(2 * 1000 + 3 * 500 + 10 * 20);
    expect(saved.sheets.s1.mergeData?.[0]?.startRow).toBe(5);

    await univerAPI.undo();
    saved = wb.save();
    expect(saved.sheets.s1.cellData?.[2]?.[0]?.v).toBe('${#items.name}');
    expect(saved.sheets.s1.cellData?.[3]?.[3]?.f).toBe('=SUM(D3:D3)');
    expect(saved.sheets.s1.mergeData?.[0]?.startRow).toBe(3);

    univer.dispose();
  });

  it('honors cellMetaLayout: "flat" (group: "1"|"0", zero yudaoMeta pollution, Chinese/hyphen #{数据集.字段-1}) and strict CSP arithmetic', async () => {
    // 1. CSP compliance check: evaluateSafeArithmetic handles complex expressions with zero Function/eval
    expect(evaluateSafeArithmetic('(100 + 25 * (4 - 1)) / 2')).toBe(87.5);
    expect(evaluateSafeArithmetic('-5 * (2 + 3)')).toBe(-25);
    expect(evaluateSafeArithmetic('100 / 0')).toBeNull();

    const srcDir = resolve(__dirname, '..');
    const collectTsFiles = (dir: string): string[] => {
      const acc: string[] = [];
      for (const entry of readdirSync(dir, { withFileTypes: true })) {
        if (entry.name === '__tests__') continue;
        const full = join(dir, entry.name);
        if (entry.isDirectory()) acc.push(...collectTsFiles(full));
        else if (entry.name.endsWith('.ts')) acc.push(full);
      }
      return acc;
    };
    for (const file of collectTsFiles(srcDir)) {
      const code = readFileSync(file, 'utf8');
      expect(code).not.toMatch(/\bnew\s+Function\s*\(/);
      expect(code).not.toMatch(/(?<![.\w])Function\s*\(/);
      expect(code).not.toMatch(/\beval\s*\(/);
    }

    // 2. Flat cellMetaLayout + hash placeholderSyntax + implicitExpand: 'v' verification
    expect(getCellYudaoMeta({ custom: { expand: 'v', group: '1', hideIf: 'row.qty == 0' } })).toMatchObject({
      expand: 'v',
      group: true,
      hideIf: 'row.qty == 0',
    });
    expect(getCellYudaoMeta({ custom: { group: '0' } })?.group).toBe(false);

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin, {
      cellMetaLayout: 'flat',
      placeholderSyntax: 'hash',
      implicitExpand: 'v',
      autoFocus: false,
    });

    const tplService = univer.__getInjector().get(ISheetTemplateService);
    expect(tplService.getCellMetaLayout()).toBe('flat');
    expect(tplService.getPlaceholderSyntax()).toBe('hash');
    expect(tplService.getImplicitExpand()).toBe('v');

    const univerAPI = FUniver.newAPI(univer);
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-flat',
      name: 'Flat Layout Sheet',
      appVersion: '0.2.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '扁平元数据报表',
          rowCount: 20,
          columnCount: 10,
          cellData: {
            0: {
              0: { v: '大区' },
              1: { v: '含税单价' },
            },
            1: {
              0: { v: '#{销售集.大区_名称}' },
              1: { v: '#{销售集.单价-含税}' },
            },
          },
        },
      },
    });

    const cmdSrv = univer.__getInjector().get(ICommandService);
    expect(
      cmdSrv.syncExecuteCommand(SetSheetCellMetaCommand.id, {
        unitId: 'wb-flat',
        subUnitId: 's1',
        row: 1,
        col: 0,
        meta: { expand: 'v', group: true },
      })
    ).toBe(true);

    const templateSnap = wb.save();
    const flatCustom = templateSnap.sheets.s1.cellData?.[1]?.[0]?.custom as Record<string, unknown>;
    expect(flatCustom).toEqual({ expand: 'v', group: '1' });
    expect('yudaoMeta' in flatCustom).toBe(false);

    // Fill dataset with hash-style #{销售集.字段-含税} (without # list prefix)
    expect(
      wb.fillDataset({
        销售集: [
          { 大区_名称: '华东区', '单价-含税': 1200 },
          { 大区_名称: '华东区', '单价-含税': 1500 },
          { 大区_名称: '华南区', '单价-含税': 980 },
        ],
      })
    ).toBe(true);

    const filled = wb.save().sheets.s1;
    expect(filled.cellData?.[1]?.[0]?.v).toBe('华东区');
    expect(filled.cellData?.[1]?.[1]?.v).toBe(1200);
    expect(filled.cellData?.[2]?.[1]?.v).toBe(1500);
    expect(filled.cellData?.[3]?.[0]?.v).toBe('华南区');
    expect(filled.cellData?.[3]?.[1]?.v).toBe(980);
    // Adjacent identical '华东区' rows 1..2 are merged automatically because group === '1'!
    expect(
      filled.mergeData?.some((m) => m.startColumn === 0 && m.startRow === 1 && m.endRow === 2)
    ).toBe(true);

    univer.dispose();
  });

  it('round-trips high-fidelity XLSX (styles, borders, RGB, custom numFmts, freeze panes, >100 cols, workbook.xml.rels) and throws XlsxImportError on invalid archives', async () => {
    const richWorkbook = {
      id: 'wb-hifi',
      name: 'High Fidelity Financial',
      appVersion: '0.2.0',
      locale: LocaleType.ZH_CN,
      styles: {
        'st-header': {
          ff: 'Microsoft YaHei',
          fs: 12,
          bl: 1,
          it: 1,
          cl: { rgb: '#ffffff' },
          bg: { rgb: '#1d4ed8' },
          ht: 2,
          vt: 2,
          bd: {
            t: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#0f172a' } },
            b: { s: BorderStyleTypes.DOUBLE, cl: { rgb: '#dc2626' } },
            l: { s: BorderStyleTypes.THIN, cl: { rgb: '#334155' } },
            r: { s: BorderStyleTypes.DASHED, cl: { rgb: '#334155' } },
          },
        },
        'st-money': {
          n: { pattern: '¥#,##0.00' },
          cl: { rgb: '#047857' },
        },
      },
      resources: [
        {
          name: 'SHEET_DRAWING_PLUGIN',
          data: JSON.stringify({
            s1: {
              data: {
                d1: { drawingId: 'd1', imageSourceType: 'BASE64' },
                d2: { drawingId: 'd2', drawingType: 'chart' },
              },
            },
          }),
        },
        {
          name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
          data: JSON.stringify({ s1: [{ cfId: 'cf1' }] }),
        },
        {
          name: 'SHEET_DATA_VALIDATION_PLUGIN',
          data: JSON.stringify({ s1: [{ uid: 'dv1' }, { uid: 'dv2' }] }),
        },
      ],
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '宽表与冻结测试',
          rowCount: 50,
          columnCount: 150,
          freeze: {
            xSplit: 1,
            ySplit: 2,
            startRow: 2,
            startColumn: 1,
          },
          mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }],
          cellData: {
            0: {
              0: { v: 'Q4 财务宽表', s: 'st-header' },
              1: { v: '', s: 'st-header' },
            },
            2: {
              0: { v: '华东大区' },
              1: { v: 1280.5, t: CellValueType.NUMBER, s: 'st-money' },
              // Column index 135 (DF) — beyond the old 100-column limit!
              135: { v: '第136列超宽数据', s: 'st-header' },
            },
            3: {
              0: { v: '总计' },
              1: { f: '=SUM(B3:B3)', v: 1280.5, t: CellValueType.NUMBER, s: 'st-money' },
            },
          },
        },
      },
    };

    const cap = inspectWorkbookExportCapabilities(richWorkbook as any);
    expect(cap.drawingImageCount).toBe(1);
    expect(cap.chartCount).toBe(1);
    expect(cap.conditionalFormatCount).toBe(1);
    expect(cap.dataValidationCount).toBe(2);
    expect(cap.formulaCount).toBe(1);
    expect(cap.warnings).toEqual(['图表 1 项在浏览器端导出将忽略']);

    const xlsxBytes = exportXlsxBytes(richWorkbook as any);
    expect(xlsxBytes[0]).toBe(0x50);
    expect(xlsxBytes[1]).toBe(0x4b);

    const report = await parseXlsxBytesWithReport(xlsxBytes, 'Roundtrip HiFi');
    const parsed = report.workbookData;
    const sheet1 = parsed.sheets?.['sheet-1'];
    expect(sheet1?.name).toBe('宽表与冻结测试');
    expect(sheet1?.freeze).toMatchObject({ xSplit: 1, ySplit: 2, startRow: 2, startColumn: 1 });
    // Column 135 preserved cleanly!
    expect(sheet1?.cellData?.[2]?.[135]?.v).toBe('第136列超宽数据');
    expect((sheet1?.columnCount ?? 0) >= 136).toBe(true);

    // Styles (font, fill, borders, custom numFmt) round-tripped!
    const hdrStyleId = sheet1?.cellData?.[0]?.[0]?.s as string;
    const hdrStyle = parsed.styles?.[hdrStyleId];
    expect(hdrStyle?.ff).toBe('Microsoft YaHei');
    expect(hdrStyle?.bl).toBe(1);
    expect(hdrStyle?.bg?.rgb?.toLowerCase()).toBe('#1d4ed8');
    expect(hdrStyle?.bd?.b?.s).toBe(BorderStyleTypes.DOUBLE);
    expect(hdrStyle?.bd?.b?.cl?.rgb?.toLowerCase()).toBe('#dc2626');

    const moneyStyleId = sheet1?.cellData?.[2]?.[1]?.s as string;
    const moneyStyle = parsed.styles?.[moneyStyleId];
    expect(moneyStyle?.n?.pattern).toBe('¥#,##0.00');

    // Non-standard worksheet target resolved via xl/_rels/workbook.xml.rels + DEFLATE + warnings
    const customRelXlsx = makeTestZip([
      {
        name: 'xl/workbook.xml',
        content:
          '<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="非标路径Sheet" sheetId="9" r:id="rIdCustom9"/></sheets></workbook>',
        deflate: true,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content:
          '<?xml version="1.0"?><Relationships><Relationship Id="rIdCustom9" Target="worksheets/custom_sheet_abc.xml"/></Relationships>',
        deflate: true,
      },
      {
        name: 'xl/worksheets/custom_sheet_abc.xml',
        content:
          '<?xml version="1.0"?><worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>CustomRelOK</t></is></c></row></sheetData><conditionalFormatting sqref="A1:A5"><cfRule type="cellIs"/></conditionalFormatting><dataValidations count="1"><dataValidation sqref="B1:B5"/></dataValidations></worksheet>',
        deflate: true,
      },
      {
        name: 'xl/charts/chart1.xml',
        content: '<c:chartSpace/>',
        deflate: true,
      },
    ]);
    const customRelReport = await parseXlsxBytesWithReport(customRelXlsx);
    const customSheet = Object.values(customRelReport.workbookData.sheets ?? {})[0];
    expect(customSheet?.name).toBe('非标路径Sheet');
    expect(customSheet?.cellData?.[0]?.[0]?.v).toBe('CustomRelOK');
    const xlsxWarnCodes = customRelReport.warnings.map((w) => w.code);
    expect(xlsxWarnCodes).toContain('UNSUPPORTED_CHART');
    expect(xlsxWarnCodes).not.toContain('UNSUPPORTED_CONDITIONAL_FORMAT');
    expect(xlsxWarnCodes).not.toContain('UNSUPPORTED_DATA_VALIDATION');
    const importedResNames = (customRelReport.workbookData.resources ?? []).map((r) => r.name);
    expect(importedResNames).toContain('SHEET_CONDITIONAL_FORMATTING_PLUGIN');
    expect(importedResNames).toContain('SHEET_DATA_VALIDATION_PLUGIN');

    // Explicit error checks — NEVER silently skip or return empty sheet!
    await expect(parseXlsxBytesToWorkbookData(new Uint8Array([9, 8, 7]))).rejects.toThrow(
      XlsxImportError
    );
    const missingWbZip = makeTestZip([{ name: '[Content_Types].xml', content: '<Types/>' }]);
    await expect(parseXlsxBytesToWorkbookData(missingWbZip)).rejects.toMatchObject({
      code: 'MISSING_WORKBOOK_XML',
    });

    const origDS = globalThis.DecompressionStream;
    (globalThis as any).DecompressionStream = undefined;
    try {
      await expect(parseXlsxBytesToWorkbookData(customRelXlsx)).rejects.toMatchObject({
        code: 'DECOMPRESSION_UNSUPPORTED',
      });
    } finally {
      globalThis.DecompressionStream = origDS;
    }

    // Backend FastExcel IO adapter override
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const wb = univerAPI.createEnterpriseWorkbook(richWorkbook as any);
    const backendExport = vi.fn(async () => new TextEncoder().encode('PK-FASTEXCEL-SERVER'));
    univer.__getInjector().get(ISheetIoService).setAdapter({
      name: 'yudao-fastexcel-backend',
      exportSheet: backendExport,
    });
    const serverBytes = await wb.exportXlsx();
    expect(backendExport).toHaveBeenCalledTimes(1);
    expect(new TextDecoder().decode(serverBytes)).toBe('PK-FASTEXCEL-SERVER');
    univer.dispose();
  });

  it('round-trips common native XLSX charts (column/line/pie) as template charts and warns only for lost ones', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const S = "'销售明细'!";
    const ref = (kind: 'num' | 'str', f: string) => `<c:${kind}Ref><c:f>${f}</c:f></c:${kind}Ref>`;
    const ser = (col: string, tx = true) =>
      `<c:ser>${tx ? `<c:tx>${ref('str', `${S}$${col}$2`)}</c:tx>` : ''}<c:cat>${ref('str', `${S}$A$3:$A$4`)}</c:cat><c:val>${ref('num', `${S}$${col}$3:$${col}$4`)}</c:val></c:ser>`;
    const chartPart = (plot: string, title = '') =>
      `<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${title ? `<c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : ''}<c:plotArea>${plot}<c:valAx/></c:plotArea></c:chart></c:chartSpace>`;
    const frame = (rId: string) =>
      `<graphicFrame><a:graphic><a:graphicData uri="${C}"><c:chart r:id="${rId}"/></a:graphicData></a:graphic></graphicFrame>`;
    const from = (col: number, row: number, colOff = 0) =>
      `<from><col>${col}</col><colOff>${colOff}</colOff><row>${row}</row><rowOff>0</rowOff></from>`;
    const source = makeTestZip([
      {
        name: 'xl/workbook.xml',
        content: `<workbook xmlns:r="${R}"><sheets><sheet name="销售明细" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      },
      {
        name: 'xl/worksheets/sheet1.xml',
        content: `<worksheet xmlns:r="${R}"><cols><col min="1" max="1" width="23.5" customWidth="1"/></cols><sheetData><row r="2"><c r="A2" t="inlineStr"><is><t>月份</t></is></c><c r="B2" t="inlineStr"><is><t>金额</t></is></c><c r="C2" t="inlineStr"><is><t>成本</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>11月</t></is></c><c r="B3"><v>1</v></c><c r="C3"><v>2</v></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>12月</t></is></c><c r="B4"><v>3</v></c><c r="C4"><v>4</v></c></row><row r="5"><c r="B5"><f>SUM(B3:B4)</f></c></row></sheetData><drawing r:id="rId1"/></worksheet>`,
      },
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="/xl/drawings/drawing1.xml"/></Relationships>',
      },
      {
        name: 'xl/drawings/drawing1.xml',
        content: `<wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="${C}" xmlns:r="${R}"><oneCellAnchor>${from(4, 2)}<ext cx="5400000" cy="2700000"/>${frame('rId1')}<clientData/></oneCellAnchor><twoCellAnchor>${from(1, 6, 95250)}<to><col>5</col><colOff>0</colOff><row>20</row><rowOff>0</rowOff></to>${frame('rId2')}<clientData/></twoCellAnchor><oneCellAnchor>${from(8, 2)}<ext cx="2857500" cy="1905000"/>${frame('rId3')}<clientData/></oneCellAnchor><oneCellAnchor>${from(8, 12)}<ext cx="2857500" cy="1905000"/>${frame('rId4')}<clientData/></oneCellAnchor><oneCellAnchor>${from(0, 7)}<ext cx="228600" cy="228600"/><pic><nvPicPr><cNvPr id="2" name="Image 2"/></nvPicPr><blipFill><a:blip r:embed="rIdImg"/></blipFill></pic><clientData/></oneCellAnchor></wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content:
          '<Relationships><Relationship Id="rId1" Target="/xl/charts/chart1.xml"/><Relationship Id="rId2" Target="../charts/chart2.xml"/><Relationship Id="rId3" Target="../charts/chart3.xml"/><Relationship Id="rId4" Target="../charts/chart4.xml"/><Relationship Id="rIdImg" Target="/xl/media/image1.png"/></Relationships>',
      },
      // Same shape as the acceptance `rich-source.xlsx`: default namespace, relative series name `B2`
      {
        name: 'xl/charts/chart1.xml',
        content: `<chartSpace xmlns="${C}"><chart><plotArea><barChart><barDir val="col"/><grouping val="clustered"/><ser><idx val="0"/><tx><strRef><f>${S}B2</f></strRef></tx><cat><numRef><f>${S}$A$3:$A$4</f></numRef></cat><val><numRef><f>${S}$B$3:$B$4</f></numRef></val></ser></barChart><catAx/><valAx/></plotArea></chart></chartSpace>`,
      },
      { name: 'xl/charts/chart2.xml', content: chartPart(`<c:lineChart><c:grouping val="standard"/>${ser('B')}${ser('C')}</c:lineChart><c:catAx/>`, '趋势') },
      { name: 'xl/charts/chart3.xml', content: chartPart(`<c:pieChart>${ser('B', false)}</c:pieChart>`) },
      {
        name: 'xl/charts/chart4.xml',
        content: chartPart(`<c:surfaceChart><c:ser><c:cat>${ref('str', `${S}$A$3:$A$4`)}</c:cat><c:val>${ref('num', `${S}$C$3:$C$4`)}</c:val></c:ser></c:surfaceChart>`),
      },
      // Excel 2013+ companion parts of the same chart must not inflate the count
      { name: 'xl/charts/style1.xml', content: '<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>' },
      { name: 'xl/charts/colors1.xml', content: '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>' },
      {
        name: 'xl/charts/_rels/chart1.xml.rels',
        content: '<Relationships><Relationship Id="rId1" Target="style1.xml"/><Relationship Id="rId2" Target="colors1.xml"/></Relationships>',
      },
      { name: 'xl/media/image1.png', content: new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3]) },
    ]);

    const countDrawings = (wb: Partial<IWorkbookData>) => {
      const res = (wb.resources ?? []).find((r) => r.name === 'SHEET_DRAWING_PLUGIN');
      const parsed = res?.data ? JSON.parse(res.data) : {};
      return Object.values(parsed as Record<string, any>).reduce(
        (sum, s) => sum + Object.keys(s?.data ?? {}).length,
        0
      );
    };
    const firstSheet = (wb: Partial<IWorkbookData>) => Object.values(wb.sheets ?? {})[0];
    const chartsOf = (wb: Partial<IWorkbookData>) =>
      ((wb as Record<string, any>).__templateMetadata?.charts ?? []) as Array<Record<string, any>>;
    const shape = (c: Record<string, any>) => ({
      chartType: c.chartType,
      title: c.title,
      categoryRange: c.categoryRange,
      valueRange: c.valueRange,
      anchorType: c.anchorType,
      box: [c.left, c.top, c.width, c.height].map((n: number) => Math.round(n * 9525)),
    });

    const imported = await parseXlsxBytesWithReport(source, 'rich-source.xlsx');
    // Only the scatter chart is really lost
    expect(imported.warnings.filter((w) => w.code === 'UNSUPPORTED_CHART')).toEqual([
      expect.objectContaining({ count: 1 }),
    ]);
    const charts = chartsOf(imported.workbookData);
    const sheetId = firstSheet(imported.workbookData)?.id;
    expect(charts.map(shape)).toEqual([
      {
        chartType: 'column',
        title: '',
        categoryRange: `${S}$A$3:$A$4`,
        valueRange: `${S}$B$3:$B$4`,
        anchorType: 'oneCell',
        // Column A = 23.5 chars (176px) + 3 default columns (88px); rows 1-2 default 24px
        box: [440 * 9525, 48 * 9525, 5400000, 2700000],
      },
      {
        chartType: 'line',
        title: '趋势',
        categoryRange: `${S}$A$3:$A$4`,
        valueRange: `${S}$B$3:$C$4`,
        anchorType: 'twoCell',
        box: [186 * 9525, 144 * 9525, (528 - 186) * 9525, (480 - 144) * 9525],
      },
      expect.objectContaining({ chartType: 'pie', valueRange: `${S}$B$3:$B$4`, anchorType: 'oneCell' }),
    ]);
    expect(charts.every((c) => c.sheetId === sheetId)).toBe(true);
    expect(countDrawings(imported.workbookData)).toBe(1);
    expect(inspectWorkbookExportCapabilities(imported.workbookData).chartCount).toBe(0);

    // Native chart parts are written back: re-import yields the same charts, image and formula
    const reimported = await parseXlsxBytesWithReport(exportXlsxBytes(imported.workbookData as IWorkbookData));
    expect(reimported.warnings.map((w) => w.code)).not.toContain('UNSUPPORTED_CHART');
    expect(chartsOf(reimported.workbookData).map(shape)).toEqual(charts.map(shape));
    expect(countDrawings(reimported.workbookData)).toBe(1);
    expect(firstSheet(reimported.workbookData)?.cellData?.[4]?.[1]?.f).toContain('SUM(B3:B4)');

    // Template chart types without a native mapping stay reported before browser export
    const withUnsupported = {
      ...imported.workbookData,
      __templateMetadata: { charts: [...charts, { ...charts[0], id: 'funnel-1', chartType: 'funnel' }] },
    };
    expect(inspectWorkbookExportCapabilities(withUnsupported).chartCount).toBe(1);
  });

  it('supports horizontal cross-tab expansion, group auto-merge, blank-row padding, CNMONEY, pivot table, and fill validation', async () => {
    expect(formatCnMoney(12345.67)).toBe('壹万贰仟叁佰肆拾伍元陆角柒分');
    expect(formatCnMoney(10000)).toBe('壹万元整');

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-pro',
      name: 'Pro Report',
      appVersion: '0.2.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '交叉与填报表',
          rowCount: 30,
          columnCount: 15,
          cellData: {
            0: {
              0: {
                v: '部门|月份',
                custom: { yudaoMeta: { diagonal: { type: 'single', text: '部门|月份' } } },
              },
              1: {
                v: '#{months.label}',
                custom: { expand: 'h', yudaoMeta: { expand: 'h' } },
              },
            },
            1: {
              0: {
                v: '#{#items.dept}',
                custom: {
                  group: true,
                  yudaoMeta: { expand: 'v', group: true, padBlankRowsToMultipleOf: 4 },
                },
              },
              1: { v: '#{#items.amount}' },
            },
            2: {
              0: { v: '大写合计' },
              1: { f: '=CNMONEY(350)', v: '', t: CellValueType.STRING },
            },
            3: {
              0: {
                v: '',
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'approver', widget: 'text', required: true },
                  },
                },
              },
            },
          },
        },
      },
    });

    wb.fillDataset({
      months: [{ label: '1月' }, { label: '2月' }, { label: '3月' }],
      items: [
        { dept: '研发部', amount: 100 },
        { dept: '研发部', amount: 250 },
      ],
    });

    const snap = wb.save();
    const s1 = snap.sheets.s1;
    expect(s1.cellData?.[0]?.[1]?.v).toBe('1月');
    expect(s1.cellData?.[0]?.[2]?.v).toBe('2月');
    expect(s1.cellData?.[0]?.[3]?.v).toBe('3月');
    expect(
      s1.mergeData?.some((m) => m.startColumn === 0 && m.startRow === 1 && m.endRow === 2)
    ).toBe(true);
    expect(s1.cellData?.[5]?.[1]?.v).toBe('叁佰伍拾元整');

    const html = exportSheetPrintHtml(snap, {
      printConfig: {
        paperOrientation: 'INVOICE_240_140',
        watermarkText: '内部机密',
      },
    });
    expect(html).toContain('<svg');
    expect(html).toContain('240mm 140mm');
    expect(html).toContain('内部机密');

    expect(wb.validateFillForm().valid).toBe(false);
    wb.bindCellDataset('张总监', 6, 0);
    expect(wb.validateFillForm().errors).toEqual([]);
    expect(wb.getFillFormValues().fields.approver).toBe('${张总监}');
    const pivot = buildPivotTableSheetData(
      {
        cellData: {
          0: { 0: { v: '大区' }, 1: { v: '季度' }, 2: { v: '营收' } },
          1: { 0: { v: '华东' }, 1: { v: 'Q1' }, 2: { v: 120 } },
          2: { 0: { v: '华东' }, 1: { v: 'Q2' }, 2: { v: 180 } },
          3: { 0: { v: '华南' }, 1: { v: 'Q1' }, 2: { v: 90 } },
        },
      },
      { rowDimCols: [0], colDimCols: [1], valueCol: 2, aggFunc: 'SUM', showSubtotals: true }
    );
    expect(pivot.cellData?.[2]?.[3]?.v).toBe(300);
    expect(pivot.cellData?.[4]?.[3]?.v).toBe(390);

    univer.dispose();
  });

  it('supports Chinese enterprise report & Pro parity: Multi-Row LoopBlock, Group Subtotal (without grand-total double-counting), Multi-Column Split, Pivot Chart, Remote Dict SPI, and Version History', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin, {
      io: {
        name: 'dict-spi-test',
        loadDictOptions: async (dictCode) =>
          dictCode === 'pay_type'
            ? [
                { label: '银行电汇', value: 'wire' },
                { label: '承兑汇票', value: 'draft' },
              ]
            : [],
      },
    });

    const univerAPI = FUniver.newAPI(univer);

    // 1. Remote Dict SPI check
    const dictOpts = await univer.__getInjector().get(ISheetIoService).loadDictOptions('pay_type');
    expect(dictOpts).toEqual([
      { label: '银行电汇', value: 'wire' },
      { label: '承兑汇票', value: 'draft' },
    ]);

    // 2. Group Subtotal without double-counting downstream grand total + Two Independent Subtables on one sheet
    const wbGroup = univerAPI.createEnterpriseWorkbook({
      id: 'wb-group-sub',
      name: 'Group Subtotal & Multi-Subtable',
      appVersion: '0.3.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '分组小计',
          rowCount: 40,
          columnCount: 10,
          cellData: {
            0: { 0: { v: '大区' }, 1: { v: '销售额' } },
            1: {
              0: {
                v: '#{#sales.region}',
                custom: {
                  yudaoMeta: {
                    expand: 'v',
                    group: true,
                  },
                },
              },
              1: {
                v: '#{#sales.amount}',
                custom: {
                  yudaoMeta: {
                    subtotal: 'SUM',
                  },
                },
              },
            },
            2: { 0: { v: '全场总计' }, 1: { f: '=SUM(B2:B2)', v: 0, t: CellValueType.NUMBER } },
            4: { 0: { v: '退货单号' }, 1: { v: '退货额' } },
            5: {
              0: { v: '#{#returns.code}', custom: { yudaoMeta: { expand: 'v' } } },
              1: { v: '#{#returns.fee}' },
            },
          },
        },
      },
    });

    const verBefore = wbGroup.saveVersion('填充前模板');
    expect(verBefore?.label).toBe('填充前模板');

    wbGroup.fillDataset({
      sales: [
        { region: '华东', amount: 100 },
        { region: '华东', amount: 150 },
        { region: '华南', amount: 80 },
      ],
      returns: [
        { code: 'RT-01', fee: 10 },
        { code: 'RT-02', fee: 20 },
      ],
    });

    const gSheet = wbGroup.save().sheets.s1;
    // Rows 1..2 = 华东 (100, 150), Row 3 = 华东 小计 (250), Row 4 = 华南 (80), Row 5 = 华南 小计 (80), Row 6 = 全场总计 (330, NOT 660!)
    expect(gSheet.cellData?.[3]?.[0]?.v).toBe('华东 小计');
    expect(gSheet.cellData?.[3]?.[1]?.v).toBe(250);
    expect(gSheet.cellData?.[5]?.[0]?.v).toBe('华南 小计');
    expect(gSheet.cellData?.[5]?.[1]?.v).toBe(80);
    expect(gSheet.cellData?.[6]?.[0]?.v).toBe('全场总计');
    expect(gSheet.cellData?.[6]?.[1]?.v).toBe(330);
    // Second subtable (`returns`) expanded cleanly below!
    expect(gSheet.cellData?.[9]?.[0]?.v).toBe('RT-01');
    expect(gSheet.cellData?.[10]?.[0]?.v).toBe('RT-02');

    // Version Time-Machine rollback restores original 1-row template!
    expect(wbGroup.getVersions().length).toBe(1);
    expect(wbGroup.restoreVersion(verBefore.id)).toBe(true);
    expect(wbGroup.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('#{#sales.region}');

    // 3. Multi-Row LoopBlock (2-row payslip block with merges + gapRows: 1)
    const wbPayslip = univerAPI.createEnterpriseWorkbook({
      id: 'wb-payslip',
      name: 'Payslip LoopBlock',
      appVersion: '0.3.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['p1'],
      sheets: {
        p1: {
          id: 'p1',
          name: '工资条',
          rowCount: 30,
          columnCount: 6,
          mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }],
          cellData: {
            0: {
              0: {
                v: '员工工资条 - #{#staff.dept}',
                custom: {
                  yudaoMeta: {
                    loopBlockSpanRows: 2,
                    loopBlockGapRows: 1,
                  },
                },
              },
              1: { v: '' },
              2: { v: '' },
            },
            1: {
              0: { v: '#{#staff.name}' },
              1: { v: '#{#staff.base}' },
              2: { f: '=B2*1.2', v: 0 },
            },
          },
        },
      },
    });

    wbPayslip.fillDataset({
      staff: [
        { dept: '平台组', name: '张三', base: 10000 },
        { dept: 'AI组', name: '李四', base: 20000 },
      ],
    });
    const ps = wbPayslip.save().sheets.p1;
    // Block 0 at rows 0..1, gap row at 2, Block 1 at rows 3..4!
    expect(ps.cellData?.[0]?.[0]?.v).toBe('员工工资条 - 平台组');
    expect(ps.cellData?.[1]?.[0]?.v).toBe('张三');
    expect(ps.cellData?.[1]?.[2]?.v).toBe(12000);
    expect(ps.cellData?.[3]?.[0]?.v).toBe('员工工资条 - AI组');
    expect(ps.cellData?.[4]?.[0]?.v).toBe('李四');
    expect(ps.cellData?.[4]?.[2]?.v).toBe(24000);
    expect(ps.mergeData?.some((m) => m.startRow === 3 && m.endRow === 3 && m.endColumn === 2)).toBe(true);

    // 4. Multi-Column Split Report + Print HTML Multi-Column
    const splitData = buildMultiColumnSplitSheetData(
      {
        cellData: {
          0: { 0: { v: '编码' }, 1: { v: '单价' } },
          1: { 0: { v: 'SKU-1' }, 1: { v: 10 } },
          2: { 0: { v: 'SKU-2' }, 1: { v: 20 } },
          3: { 0: { v: 'SKU-3' }, 1: { v: 30 } },
          4: { 0: { v: 'SKU-4' }, 1: { v: 40 } },
        },
      },
      { splitColumns: 2, rowsPerColumn: 2, headerRowCount: 1, gapColumns: 1 }
    );
    // 4 body rows split across 2 columns -> 1 header + 2 body rows; SKU-3 placed in right split column (col 3) row 1!
    expect(splitData.cellData?.[0]?.[3]?.v).toBe('编码');
    expect(splitData.cellData?.[1]?.[0]?.v).toBe('SKU-1');
    expect(splitData.cellData?.[1]?.[3]?.v).toBe('SKU-3');

    const multiColHtml = exportSheetPrintHtml(wbPayslip.save(), {
      printConfig: { multiColumnCount: 2, multiColumnRowsPerCol: 2 },
    });
    expect(multiColHtml).toContain('grid-template-columns:repeat(2');

    // 5. Pivot-Driven Linked Chart (`withPivotChart: true`)
    const wbPivot = univerAPI.createEnterpriseWorkbook({
      id: 'wb-piv-chart',
      name: 'Pivot Chart Demo',
      appVersion: '0.3.0',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['raw'],
      sheets: {
        raw: {
          id: 'raw',
          name: '明细',
          rowCount: 10,
          columnCount: 5,
          cellData: {
            0: { 0: { v: '品类' }, 1: { v: '渠道' }, 2: { v: '销量' } },
            1: { 0: { v: 'SaaS' }, 1: { v: '直销' }, 2: { v: 500 } },
            2: { 0: { v: '私有化' }, 1: { v: '渠道' }, 2: { v: 800 } },
          },
        },
      },
    });
    expect(
      wbPivot.generatePivotTable({
        rowDimCols: [0],
        colDimCols: [1],
        valueCol: 2,
        aggFunc: 'SUM',
        withPivotChart: true,
        pivotChartType: 'bar',
      })
    ).toBe(true);
    const pivSnap = wbPivot.save();
    expect(pivSnap.sheetOrder.length).toBe(2);
    const pivSheetId = pivSnap.sheetOrder[1];
    const charts = wbPivot.getCharts();
    expect(charts.some((c) => c.sheetId === pivSheetId && c.title.includes('联动透视图'))).toBe(true);

    // 6. Dual-target per-operation IO (`browser` vs `server`) without mutating adapter + Zero Silent Fallback
    expect(inspectWorkbookExportCapabilities(pivSnap).snapshotByteSize).toBeGreaterThan(100);
    await expect(wbPivot.exportXlsx(undefined, { target: 'server' })).rejects.toThrow(
      SheetIoTargetError
    );

    const serverImportSpy = vi.fn(async () => ({ id: 'srv-wb', sheets: {} }));
    const serverExportSpy = vi.fn(async () => new TextEncoder().encode('PK-POI-SERVER'));
    univer.__getInjector().get(ISheetIoService).setAdapter({
      name: 'custom-poi-backend',
      importSheet: serverImportSpy,
      exportSheet: serverExportSpy,
    });

    expect(wbPivot.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    const srvBytes = await wbPivot.exportXlsx(undefined, { target: 'server' });
    expect(new TextDecoder().decode(srvBytes)).toBe('PK-POI-SERVER');

    // Explicit `target: 'browser'` bypasses server adapter on the exact same instance!
    const browserBytes = await wbPivot.exportXlsx(undefined, { target: 'browser' });
    expect(browserBytes[0]).toBe(0x50);
    expect(browserBytes[1]).toBe(0x4b);
    expect(serverExportSpy).toHaveBeenCalledTimes(1);

    // Corrupt file on `target: 'browser'` throws XlsxImportError + suggestedFallback='server' WITHOUT calling serverImportSpy!
    const badXlsx = new File([new Uint8Array([1, 2, 3])], 'broken.xlsx');
    await expect(wbPivot.importFile(badXlsx, { target: 'browser' })).rejects.toMatchObject({
      name: 'XlsxImportError',
      suggestedFallback: 'server',
    });
    expect(serverImportSpy).not.toHaveBeenCalled();

    univer.dispose();
  });
});
