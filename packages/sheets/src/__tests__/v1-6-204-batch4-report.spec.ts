import {
  CellValueType,
  ICommandService,
  type IWorkbookData,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  expandWorkbookWithDataset,
  exportSheetToDocxBytes,
  extractStoreZipEntries,
  filterDatasetsWithQueryParams,
  generateMockDatasetForTemplate,
  type ISheetDrillLink,
  type ISheetQueryParamField,
  resolveSheetDrillLink,
  UniverSheetsExtPlugin,
} from '../index';

function createBatch4Env() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('v1.6.204 Batch 4: Query Parameter Bar, Analytical Formulas, Drill Links, .docx Exporter & Mock Data', () => {
  it('1. filters datasets via ISheetQueryParamField (fuzzy, exact, dateRange, in, gt/lte) and exposes $param / ${param.xxx} in expandWorkbookWithDataset & FEnterpriseWorkbook', () => {
    const rawDatasets = {
      orders: [
        { orderNo: 'SO-001', dept: '华东销售部', category: '软件', amount: 1500, orderDate: '2026-01-10' },
        { orderNo: 'SO-002', dept: '华东研发部', category: '硬件', amount: 4200, orderDate: '2026-02-15' },
        { orderNo: 'SO-003', dept: '华南研发部', category: '软件', amount: 3600, orderDate: '2026-02-20' },
        { orderNo: 'SO-004', dept: '华东客服部', category: '服务', amount: 800, orderDate: '2026-03-05' },
        { orderNo: 'SO-005', dept: '华东渠道部', category: '软件', amount: 6800, orderDate: '2026-04-12' },
      ],
    };

    const paramFields: ISheetQueryParamField[] = [
      { name: 'deptKw', label: '部门关键字', widget: 'text', targetField: 'dept', searchMode: 'fuzzy' },
      { name: 'categories', label: '品类', widget: 'multiSelect', targetField: 'category', searchMode: 'in' },
      { name: 'period', label: '下单周期', widget: 'dateRange', targetField: 'orderDate', searchMode: 'range' },
      { name: 'minAmount', label: '最低金额', widget: 'number', targetField: 'amount', searchMode: 'gte', defaultValue: 1000 },
      { name: 'operator', label: '制表人', widget: 'text', defaultValue: '系统管理员' },
    ];

    const filtered = filterDatasetsWithQueryParams(
      rawDatasets,
      {
        deptKw: '华东',
        categories: ['软件', '硬件'],
        period: ['2026-01-01', '2026-03-31'],
      },
      paramFields
    );

    const rows = filtered.orders as Array<Record<string, unknown>>;
    expect(rows.map((r) => r.orderNo)).toEqual(['SO-001', 'SO-002']);
    expect((filtered.$param as Record<string, unknown>).deptKw).toBe('华东');
    expect((filtered.param as Record<string, unknown>).operator).toBe('系统管理员');

    // Expand template referencing both `$param.deptKw` and `${param.operator}`
    const template: IWorkbookData = {
      id: 'wb-qparam',
      name: 'Query Param Report',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Orders',
          cellData: {
            0: {
              0: { v: '筛选部门：$param.deptKw', t: CellValueType.STRING },
              1: { v: '制表人：${param.operator}', t: CellValueType.STRING },
              2: { v: '${$param.minAmount}', t: CellValueType.STRING },
            },
            1: {
              0: { v: '${#orders.orderNo}', t: CellValueType.STRING },
              1: { v: '${#orders.dept}', t: CellValueType.STRING },
              2: { v: '${#orders.amount}', t: CellValueType.STRING },
            },
          },
        },
      },
    };

    const expanded = expandWorkbookWithDataset(template, rawDatasets, {
      queryParamFields: paramFields,
      queryValues: {
        deptKw: '华东',
        categories: ['软件', '硬件'],
        period: ['2026-01-01', '2026-03-31'],
      },
    });

    const outCells = expanded.sheets.s1.cellData!;
    expect(outCells[0]?.[0]?.v).toBe('筛选部门：华东');
    expect(outCells[0]?.[1]?.v).toBe('制表人：系统管理员');
    expect(outCells[0]?.[2]?.v).toBe(1000);
    expect(outCells[1]?.[0]?.v).toBe('SO-001');
    expect(outCells[2]?.[0]?.v).toBe('SO-002');
    expect(outCells[3]?.[0]).toBeUndefined();

    // Verify FEnterpriseWorkbook `setQueryParamFields`, `getQueryParamFields`, `applyQueryParamsAndFill` + Undo
    const { univer, univerAPI } = createBatch4Env();
    const wb = univerAPI.createEnterpriseWorkbook(template);
    expect(wb.setQueryParamFields(paramFields)).toBe(true);
    expect(wb.getQueryParamFields().length).toBe(5);

    expect(
      wb.applyQueryParamsAndFill(rawDatasets, {
        deptKw: '研发',
        categories: ['软件', '硬件'],
      })
    ).toBe(true);

    const liveSnap = wb.save();
    expect(liveSnap.sheets.s1.cellData?.[0]?.[0]?.v).toBe('筛选部门：研发');
    expect(liveSnap.sheets.s1.cellData?.[1]?.[0]?.v).toBe('SO-002');
    expect(liveSnap.sheets.s1.cellData?.[2]?.[0]?.v).toBe('SO-003');

    const cmdSvc = univer.__getInjector().get(ICommandService);
    cmdSvc.syncExecuteCommand(UndoCommand.id);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('${#orders.orderNo}');
    cmdSvc.syncExecuteCommand(RedoCommand.id);
    expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('SO-002');

    univer.dispose();
  });

  it('2. evaluates =MOM, =YOY, =RATIO, =RANK (dataset & active group), =CUMSUM, =NVL, =INTVAL, =STRVAL during expandWorkbookWithDataset', () => {
    const template: IWorkbookData = {
      id: 'wb-analytics-fn',
      name: 'Comparison Analytics',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'KPI',
          cellData: {
            0: {
              0: { v: '大区', t: CellValueType.STRING },
              1: { v: '本期', t: CellValueType.STRING },
              2: { v: '上期', t: CellValueType.STRING },
              3: { v: '去年同期', t: CellValueType.STRING },
              4: { v: '环比', t: CellValueType.STRING },
              5: { v: '同比', t: CellValueType.STRING },
              6: { v: '占比', t: CellValueType.STRING },
              7: { v: '组内排名', t: CellValueType.STRING },
              8: { v: '升序排名', t: CellValueType.STRING },
              9: { v: '累计额', t: CellValueType.STRING },
              10: { v: '备注兜底', t: CellValueType.STRING },
              11: { v: '取整', t: CellValueType.STRING },
              12: { v: '转串', t: CellValueType.STRING },
            },
            1: {
              0: { v: '${#sales.region}', custom: { yudaoMeta: { expand: 'v', group: true } } },
              1: { v: '${#sales.current}' },
              2: { v: '${#sales.previous}' },
              3: { v: '${#sales.priorYear}' },
              4: { f: '=MOM(B2, C2)' },
              5: { f: '=YOY(B2, D2)' },
              6: { f: '=RATIO(B2, sales.current)' },
              7: { f: '=RANK(B2, sales.current)' },
              8: { f: '=RANK(B2, sales.current, "asc")' },
              9: { f: '=CUMSUM(sales.current)' },
              10: { f: '=NVL(sales.memo, "无备注")' },
              11: { f: '=INTVAL(sales.rawScore)' },
              12: { f: '=STRVAL(B2)' },
            },
          },
        },
      },
    };

    const dataset = {
      sales: [
        { region: '华东', current: 200, previous: 160, priorYear: 100, memo: '重点大区', rawScore: '98.7' },
        { region: '华东', current: 300, previous: 0, priorYear: 200, memo: '', rawScore: 86.9 },
        { region: '华南', current: 500, previous: 400, priorYear: 0, memo: null, rawScore: -12.8 },
      ],
    };

    const expanded = expandWorkbookWithDataset(template, dataset);
    const cells = expanded.sheets.s1.cellData!;

    // Row 1 (华东 item 0: current=200, previous=160, priorYear=100, total=1000)
    expect(cells[1]?.[4]?.v).toBe(0.25); // MOM: (200-160)/160 = 0.25
    expect(cells[1]?.[5]?.v).toBe(1); // YOY: (200-100)/100 = 1.0
    expect(cells[1]?.[6]?.v).toBe(0.2); // RATIO: 200 / 1000 = 0.2
    expect(cells[1]?.[7]?.v).toBe(2); // RANK desc within 华东 [200, 300] -> 2
    expect(cells[1]?.[8]?.v).toBe(1); // RANK asc within 华东 [200, 300] -> 1
    expect(cells[1]?.[9]?.v).toBe(200); // CUMSUM: 200
    expect(cells[1]?.[10]?.v).toBe('重点大区'); // NVL non-empty
    expect(cells[1]?.[11]?.v).toBe(98); // INTVAL('98.7') -> 98
    expect(cells[1]?.[12]?.v).toBe('200'); // STRVAL(200) -> '200'
    expect(cells[1]?.[12]?.t).toBe(CellValueType.STRING);

    // Row 2 (华东 item 1: current=300, previous=0 -> MOM safe 0!)
    expect(cells[2]?.[4]?.v).toBe(0); // MOM safe zero division
    expect(cells[2]?.[5]?.v).toBe(0.5); // YOY: (300-200)/200 = 0.5
    expect(cells[2]?.[6]?.v).toBe(0.3); // RATIO: 300 / 1000 = 0.3
    expect(cells[2]?.[7]?.v).toBe(1); // RANK desc within 华东 [200, 300] -> 1
    expect(cells[2]?.[8]?.v).toBe(2); // RANK asc within 华东 [200, 300] -> 2
    expect(cells[2]?.[9]?.v).toBe(500); // CUMSUM: 200 + 300 = 500
    expect(cells[2]?.[10]?.v).toBe('无备注'); // NVL('', '无备注') -> '无备注'
    expect(cells[2]?.[11]?.v).toBe(86);

    // Row 3 (华南 item 2: current=500, previous=400, priorYear=0 -> YOY safe 0!)
    expect(cells[3]?.[4]?.v).toBe(0.25);
    expect(cells[3]?.[5]?.v).toBe(0); // YOY safe zero division
    expect(cells[3]?.[6]?.v).toBe(0.5); // RATIO: 500 / 1000 = 0.5
    expect(cells[3]?.[7]?.v).toBe(1); // RANK desc within 华南 [500] -> 1
    expect(cells[3]?.[9]?.v).toBe(1000); // CUMSUM: 200 + 300 + 500 = 1000
    expect(cells[3]?.[10]?.v).toBe('无备注'); // NVL(null, '无备注')
    expect(cells[3]?.[11]?.v).toBe(-12); // INTVAL(-12.8) -> -12
  });

  it('3. resolves parameterized ISheetDrillLink for external URLs and cross-sheet filter payloads', () => {
    const urlLink: ISheetDrillLink = {
      id: 'dl-order-detail',
      rangeOrCell: 'A2:A2',
      linkType: 'url',
      url: 'https://bi.example.com/orders',
      targetWindow: '_blank',
      params: [
        { name: 'orderNo', valueExpr: '${value}' },
        { name: 'dept', valueExpr: '${dept}' },
        { name: 'year', valueExpr: '$param.year' },
      ],
    };

    const resolvedUrl = resolveSheetDrillLink(
      urlLink,
      { dept: '华东销售部', $param: { year: 2026 } },
      'SO-2026-09'
    );
    expect(resolvedUrl.linkType).toBe('url');
    expect(resolvedUrl.url).toBe(
      `https://bi.example.com/orders?orderNo=SO-2026-09&dept=${encodeURIComponent('华东销售部')}&year=2026`
    );

    const sheetLink: ISheetDrillLink = {
      id: 'dl-sub-sheet',
      rangeOrCell: 'B2',
      linkType: 'sheet',
      targetSheetId: 'sheet-detail',
      targetWindow: 'dialog',
      params: [
        { name: 'region', valueExpr: 'region' },
        { name: 'selectedVal', valueExpr: '${value}' },
      ],
    };

    const resolvedSheet = resolveSheetDrillLink(sheetLink, { region: '华南' }, 500);
    expect(resolvedSheet.linkType).toBe('sheet');
    expect(resolvedSheet.targetWindow).toBe('dialog');
    expect(resolvedSheet.sheetFilterPayload).toEqual({
      targetSheetId: 'sheet-detail',
      filters: {
        region: '华南',
        selectedVal: '500',
      },
    });
  });

  it('4. exports worksheet grid to valid OpenXML .docx PKZIP bytes preserving merges (<w:gridSpan>, <w:vMerge>), styles, borders, and <w:tblGrid>', async () => {
    const { univer, univerAPI } = createBatch4Env();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-docx-export',
      name: '季度经营简报',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {
        headerBanner: {
          bg: { rgb: '#2C53F1' },
          cl: { rgb: '#FFFFFF' },
          bl: 1,
          fs: 14,
          ht: 2,
          bd: {
            t: { s: 1, cl: { rgb: '#1B1C1F' } },
            b: { s: 8, cl: { rgb: '#1B1C1F' } },
            l: { s: 1, cl: { rgb: '#1B1C1F' } },
            r: { s: 1, cl: { rgb: '#1B1C1F' } },
          },
        },
        metricStyle: {
          bg: { rgb: '#F3F5FF' },
          cl: { rgb: '#1B1C1F' },
          it: 1,
          ht: 3,
        },
      },
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Q1经营汇总',
          columnData: {
            0: { w: 120 },
            1: { w: 140 },
            2: { w: 160 },
          },
          mergeData: [
            // Horizontal merge across A1:C1 -> <w:gridSpan w:val="3"/>
            { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 },
            // Vertical merge across A2:A3 -> <w:vMerge w:val="restart"/> + <w:vMerge w:val="continue"/>
            { startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 },
          ],
          cellData: {
            0: {
              0: { v: '2026年第一季度经营汇总表', s: 'headerBanner', t: CellValueType.STRING },
            },
            1: {
              0: { v: '华东大区', t: CellValueType.STRING },
              1: { v: '云软件订阅', t: CellValueType.STRING },
              2: { v: 128000, s: 'metricStyle', t: CellValueType.NUMBER },
            },
            2: {
              0: { v: '', t: CellValueType.STRING },
              1: { v: '企业实施服务', t: CellValueType.STRING },
              2: { v: 64000, s: 'metricStyle', t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    const directBytes = exportSheetToDocxBytes(wb.save(), 's1');
    // Verify PKZIP signature `PK\x03\x04`
    expect(directBytes[0]).toBe(0x50);
    expect(directBytes[1]).toBe(0x4b);
    expect(directBytes[2]).toBe(0x03);
    expect(directBytes[3]).toBe(0x04);

    const entries = extractStoreZipEntries(directBytes);
    expect(entries['[Content_Types].xml']).toContain(
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
    );
    expect(entries['_rels/.rels']).toContain('word/document.xml');

    const docXml = entries['word/document.xml'];
    expect(docXml).toContain('<w:tbl>');
    expect(docXml).toContain('<w:tblGrid>');
    expect(docXml).toContain('<w:gridCol ');
    expect(docXml).toContain('<w:gridSpan w:val="3"/>');
    expect(docXml).toContain('<w:vMerge w:val="restart"/>');
    expect(docXml).toContain('<w:vMerge w:val="continue"/>');
    expect(docXml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="2C53F1"/>');
    expect(docXml).toContain('<w:tcBorders>');
    expect(docXml).toContain('<w:b/>');
    expect(docXml).toContain('<w:i/>');
    expect(docXml).toContain('<w:color w:val="FFFFFF"/>');
    expect(docXml).toContain('<w:sz w:val="28"/>');
    expect(docXml).toContain('<w:jc w:val="center"/>');
    expect(docXml).toContain('<w:jc w:val="right"/>');
    expect(docXml).toContain('2026年第一季度经营汇总表');
    expect(docXml).toContain('128000');

    // Also verify SheetIoService & Facade `exportSheetDocx`
    expect(wb.getWorkbook()).toBeDefined();
    const viaFacadeBytes = await wb.exportSheetDocx();
    expect(viaFacadeBytes.byteLength).toBe(directBytes.byteLength);

    univer.dispose();
  });

  it('5. synthesizes realistic typed mock datasets via generateMockDatasetForTemplate for ${ds.field} and #{ds.field}', () => {
    const template: IWorkbookData = {
      id: 'wb-mock-gen',
      name: 'Mock Template',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Template',
          cellData: {
            0: {
              0: { v: '报表标题：${reportName}', t: CellValueType.STRING },
            },
            1: {
              0: { v: '${sales.dept}', t: CellValueType.STRING },
              1: { v: '#{sales.category}', t: CellValueType.STRING },
              2: { v: '${sales.productName}', t: CellValueType.STRING },
              3: { v: '#{sales.totalAmount}', t: CellValueType.STRING },
              4: { v: '${sales.unitPrice}', t: CellValueType.STRING },
              5: { v: '#{sales.growthRate}', t: CellValueType.STRING },
              6: { v: '${sales.orderDate}', t: CellValueType.STRING },
            },
          },
        },
      },
    };

    const mock = generateMockDatasetForTemplate(template, 4);
    expect(typeof mock.reportName).toBe('string');

    const salesRows = mock.sales as Array<Record<string, unknown>>;
    expect(Array.isArray(salesRows)).toBe(true);
    expect(salesRows.length).toBe(4);

    for (const row of salesRows) {
      expect(typeof row.dept).toBe('string');
      expect((row.dept as string).length).toBeGreaterThan(0);
      expect(typeof row.category).toBe('string');
      expect(typeof row.productName).toBe('string');
      expect(typeof row.totalAmount).toBe('number');
      expect(row.totalAmount as number).toBeGreaterThan(0);
      expect(typeof row.unitPrice).toBe('number');
      expect(typeof row.growthRate).toBe('number');
      expect(row.growthRate as number).toBeGreaterThan(0);
      expect(row.growthRate as number).toBeLessThan(1);
      expect(typeof row.orderDate).toBe('string');
      expect(row.orderDate as string).toMatch(/^\d{4}-\d{2}-\d{2}$/);
    }

    // Verify generated mock expands cleanly in `expandWorkbookWithDataset`
    const compiled = expandWorkbookWithDataset(template, mock);
    expect(compiled.sheets.s1.cellData?.[1]?.[0]?.v).toBe(salesRows[0].dept);
    expect(compiled.sheets.s1.cellData?.[4]?.[3]?.v).toBe(salesRows[3].totalAmount);
  });
});
