import { CellValueType, type IWorkbookData, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { IFunctionService, StringValueObject, UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  compileWorkbookWithDataset,
  compileWorksheetWithDataset,
  evaluateBasicSheetFormulas,
  exportSheetPrintHtml,
  exportSheetReportPackage,
  exportWorkbookToPdfBytes,
  ISheetIoService,
  type ISheetFloatingChart,
  ISheetTemplateService,
  importSheetReportPackage,
  paginateWorkbookSnapshot,
  renderSheetChartSvg,
  resolveSheetChartData,
  type SheetChartType,
  UniverSheetsExtPlugin,
  validateSheetFillForm,
  validateSheetFillFormAsync,
  validateValueWithPreset,
} from '../index';

function countPdfPages(pdfBytes: Uint8Array): number {
  const raw = new TextDecoder('latin1').decode(pdfBytes);
  return (raw.match(/\/Type\s+\/Page\b/g) ?? []).length;
}

function countHtmlPages(html: string): number {
  return (html.match(/<section class="yudao-print-page\b/g) ?? []).length;
}

function createBaseWorkbook(
  id: string,
  cellData: NonNullable<IWorkbookData['sheets'][string]['cellData']>,
  extraSheetProps: Partial<IWorkbookData['sheets'][string]> = {}
): IWorkbookData {
  return {
    id,
    name: id,
    appVersion: '1.6.203',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet1'],
    sheets: {
      sheet1: {
        id: 'sheet1',
        name: '报表工作表',
        rowCount: 100,
        columnCount: 20,
        cellData,
        ...extraSheetProps,
      },
    },
  };
}

describe('v1.6.203 enterprise sheet report enhancements', () => {
  it('1a. expands zoned side-by-side sub-tables independently within disjoint column bands without corrupting adjacent zones', () => {
    const wb = createBaseWorkbook('wb-zones', {
      4: {
        0: { v: '销售单号' },
        1: { v: '销售数量' },
        2: { v: '销售金额' },
        4: { v: '退货单号' },
        5: { v: '退货数量' },
        6: { v: '退货扣减' },
      },
      5: {
        0: { v: '${#sales.code}', custom: { yudaoMeta: { zoneId: 'leftSales', independentZone: true } } },
        1: { v: '${#sales.qty}', custom: { yudaoMeta: { zoneId: 'leftSales', independentZone: true } } },
        2: { f: '=B6*10', custom: { yudaoMeta: { zoneId: 'leftSales', independentZone: true } } },
        4: { v: '${#returns.code}', custom: { yudaoMeta: { zoneId: 'rightReturns', zoneMode: 'independent' } } },
        5: { v: '${#returns.qty}', custom: { yudaoMeta: { zoneId: 'rightReturns', zoneMode: 'independent' } } },
        6: { f: '=F6*5', custom: { yudaoMeta: { zoneId: 'rightReturns', zoneMode: 'independent' } } },
      },
      6: {
        0: { v: '销售合计' },
        2: { f: '=SUM(C6:C6)' },
        4: { v: '退货合计' },
        6: { f: '=SUM(G6:G6)' },
      },
    });

    const sales = Array.from({ length: 8 }, (_, idx) => ({
      code: `SO-${idx + 1}`,
      qty: idx + 1,
    }));
    const returns = [
      { code: 'RT-1', qty: 2 },
      { code: 'RT-2', qty: 4 },
      { code: 'RT-3', qty: 6 },
    ];

    const compiled = compileWorkbookWithDataset(wb, { sales, returns });
    const sheet = compiled.sheets.sheet1;

    // Left zone (cols 0..2) expanded 8 rows: rows 5..12
    expect(sheet.cellData?.[5]?.[0]?.v).toBe('SO-1');
    expect(sheet.cellData?.[5]?.[2]?.v).toBe(10);
    expect(sheet.cellData?.[12]?.[0]?.v).toBe('SO-8');
    expect(sheet.cellData?.[12]?.[2]?.f).toBe('=B13*10');
    expect(sheet.cellData?.[12]?.[2]?.v).toBe(80);

    // Right zone (cols 4..6) expanded only 3 rows: rows 5..7; rows 8..12 remain untouched in cols 4..6
    expect(sheet.cellData?.[5]?.[4]?.v).toBe('RT-1');
    expect(sheet.cellData?.[7]?.[4]?.v).toBe('RT-3');
    expect(sheet.cellData?.[7]?.[6]?.f).toBe('=F8*5');
    expect(sheet.cellData?.[7]?.[6]?.v).toBe(30);
    expect(sheet.cellData?.[8]?.[4]?.v).toBeUndefined();
    expect(sheet.cellData?.[12]?.[6]?.v).toBeUndefined();

    // Shared footer row pushed below max(8, 3) to row 13, with zone-accurate rewritten formula ranges
    expect(sheet.cellData?.[13]?.[0]?.v).toBe('销售合计');
    expect(sheet.cellData?.[13]?.[2]?.f).toBe('=SUM(C6:C13)');
    expect(sheet.cellData?.[13]?.[2]?.v).toBe(360);
    expect(sheet.cellData?.[13]?.[4]?.v).toBe('退货合计');
    expect(sheet.cellData?.[13]?.[6]?.f).toBe('=SUM(G6:G8)');
    expect(sheet.cellData?.[13]?.[6]?.v).toBe(60);
  });

  it('1b. expands Master-Sub nested LoopBlocks (both subListField and relational detailListKey) and horizontal tiled cards', () => {
    const masterSubSheet = compileWorksheetWithDataset(
      {
        id: 'voucher',
        name: '出入库单套打',
        rowCount: 60,
        columnCount: 10,
        mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2, rangeType: 0 }],
        cellData: {
          0: { 0: { v: '订单号：${#orders.orderNo}（客户：${#orders.customer}）' } },
          1: { 0: { v: '商品名称' }, 1: { v: '数量' }, 2: { v: '金额' } },
          2: { 0: { v: '${#items.sku}' }, 1: { v: '${#items.qty}' }, 2: { v: '${#items.amount}' } },
          3: { 0: { v: '本单小计' }, 2: { f: '=SUM(C3:C3)' } },
        },
      },
      {
        orders: [
          {
            orderNo: 'ORD-101',
            customer: '华东集团',
            items: [
              { sku: '服务器', qty: 2, amount: 12000 },
              { sku: '交换机', qty: 3, amount: 4500 },
              { sku: '光模块', qty: 5, amount: 1500 },
            ],
          },
          {
            orderNo: 'ORD-102',
            customer: '华南科技',
            items: [
              { sku: '防火墙', qty: 1, amount: 8000 },
              { sku: '路由器', qty: 2, amount: 3000 },
            ],
          },
        ],
      },
      undefined,
      {
        loopBlocks: [
          {
            id: 'lb-nested',
            listKey: 'orders',
            startRow: 0,
            endRow: 3,
            gapRows: 1,
            subListField: 'items',
          },
        ],
      }
    );

    // Order 1 occupies rows 0..5 (header 0, colHeader 1, 3 items on 2..4, subtotal on 5), gap on row 6
    expect(masterSubSheet.cellData?.[0]?.[0]?.v).toBe('订单号：ORD-101（客户：华东集团）');
    expect(masterSubSheet.cellData?.[2]?.[0]?.v).toBe('服务器');
    expect(masterSubSheet.cellData?.[4]?.[0]?.v).toBe('光模块');
    expect(masterSubSheet.cellData?.[5]?.[2]?.f).toBe('=SUM(C3:C5)');
    expect(masterSubSheet.cellData?.[5]?.[2]?.v).toBe(18000);

    // Order 2 starts at row 7, 2 items on rows 9..10, subtotal on row 11
    expect(masterSubSheet.cellData?.[7]?.[0]?.v).toBe('订单号：ORD-102（客户：华南科技）');
    expect(masterSubSheet.cellData?.[9]?.[0]?.v).toBe('防火墙');
    expect(masterSubSheet.cellData?.[10]?.[0]?.v).toBe('路由器');
    expect(masterSubSheet.cellData?.[11]?.[2]?.f).toBe('=SUM(C10:C11)');
    expect(masterSubSheet.cellData?.[11]?.[2]?.v).toBe(11000);
    expect(masterSubSheet.mergeData?.some((m) => m.startRow === 7 && m.endColumn === 2)).toBe(true);

    // Relational Master-Sub join via detailListKey + masterKeyField + detailForeignKeyField
    const relationalSheet = compileWorksheetWithDataset(
      {
        id: 'rel-voucher',
        name: '关联主子单据',
        rowCount: 40,
        columnCount: 6,
        cellData: {
          0: { 0: { v: '批次：${#batches.batchId}' } },
          1: { 0: { v: '${#lines.partName}' }, 1: { v: '${#lines.cost}' } },
          2: { 0: { v: '批次合计' }, 1: { f: '=SUM(B2:B2)' } },
        },
      },
      {
        batches: [{ id: 'B1', batchId: 'BATCH-A' }, { id: 'B2', batchId: 'BATCH-B' }],
        lines: [
          { parentId: 'B1', partName: '电芯', cost: 300 },
          { parentId: 'B1', partName: '外壳', cost: 120 },
          { parentId: 'B2', partName: '主板', cost: 550 },
        ],
      },
      undefined,
      {
        loopBlocks: [
          {
            id: 'lb-rel',
            listKey: 'batches',
            startRow: 0,
            endRow: 2,
            gapRows: 0,
            detailListKey: 'lines',
            masterKeyField: 'id',
            detailForeignKeyField: 'parentId',
          },
        ],
      }
    );
    expect(relationalSheet.cellData?.[0]?.[0]?.v).toBe('批次：BATCH-A');
    expect(relationalSheet.cellData?.[3]?.[1]?.v).toBe(420);
    expect(relationalSheet.cellData?.[4]?.[0]?.v).toBe('批次：BATCH-B');
    expect(relationalSheet.cellData?.[6]?.[1]?.v).toBe(550);

    // Horizontal Tiled Card LoopBlock (`tileColumns: 3`, `tileGapCols: 1`)
    const tiledSheet = compileWorksheetWithDataset(
      {
        id: 'asset-cards',
        name: '资产标签卡',
        rowCount: 30,
        columnCount: 12,
        mergeData: [{ startRow: 1, endRow: 1, startColumn: 0, endColumn: 1, rangeType: 0 }],
        cellData: {
          0: { 0: { v: '固定资产标签批量打印' } },
          1: { 0: { v: '资产：${#assets.name}' } },
          2: { 0: { v: '${#assets.price}' }, 1: { f: '=A3*2' } },
        },
      },
      {
        assets: Array.from({ length: 7 }, (_, i) => ({
          name: `ASSET-${i + 1}`,
          price: (i + 1) * 100,
        })),
      },
      undefined,
      {
        loopBlocks: [
          {
            id: 'lb-tiles',
            listKey: 'assets',
            startRow: 1,
            endRow: 2,
            startCol: 0,
            endCol: 1,
            gapRows: 1,
            tileColumns: 3,
            tileGapCols: 1,
          },
        ],
      }
    );

    // Band 0 (rows 1..2): cards 0, 1, 2 at cols 0..1, 3..4, 6..7
    expect(tiledSheet.cellData?.[1]?.[0]?.v).toBe('资产：ASSET-1');
    expect(tiledSheet.cellData?.[2]?.[1]?.v).toBe(200);
    expect(tiledSheet.cellData?.[1]?.[3]?.v).toBe('资产：ASSET-2');
    expect(tiledSheet.cellData?.[2]?.[4]?.f).toBe('=D3*2');
    expect(tiledSheet.cellData?.[2]?.[4]?.v).toBe(400);
    expect(tiledSheet.cellData?.[1]?.[6]?.v).toBe('资产：ASSET-3');
    expect(tiledSheet.cellData?.[2]?.[7]?.f).toBe('=G3*2');
    expect(tiledSheet.cellData?.[2]?.[7]?.v).toBe(600);

    // Band 1 (after 1 gap row -> rows 4..5): cards 3, 4, 5
    expect(tiledSheet.cellData?.[4]?.[0]?.v).toBe('资产：ASSET-4');
    expect(tiledSheet.cellData?.[5]?.[1]?.f).toBe('=A6*2');
    expect(tiledSheet.cellData?.[5]?.[1]?.v).toBe(800);

    // Band 2 (rows 7..8): 7th card wraps to col 0..1
    expect(tiledSheet.cellData?.[7]?.[0]?.v).toBe('资产：ASSET-7');
    expect(tiledSheet.cellData?.[8]?.[1]?.v).toBe(1400);
    expect(
      tiledSheet.mergeData?.some((m) => m.startRow === 4 && m.startColumn === 3 && m.endColumn === 4)
    ).toBe(true);
  });

  it('2. supports =SEQ, =CASE, =DBSUM/=DBAVG/=DBMAX/=DBMIN/=DBCOUNT across paginated slices, calcExclude, alertRules, and native Univer custom functions', () => {
    const records = Array.from({ length: 200 }, (_, idx) => ({
      dept: idx < 100 ? '研发部' : '市场部',
      emp: `EMP-${idx + 1}`,
      score: idx + 1,
    }));

    const wb = createBaseWorkbook('wb-expr', {
      0: { 0: { v: '序号' }, 1: { v: '部门' }, 2: { v: '员工' }, 3: { v: '绩效分' }, 4: { v: '等级' } },
      1: {
        0: { f: '=SEQ(B2)' },
        1: {
          v: '${#records.dept}',
          custom: { yudaoMeta: { expand: 'v', group: true } },
        },
        2: { v: '${#records.emp}' },
        3: {
          v: '${#records.score}',
          custom: {
            yudaoMeta: {
              alertRules: [
                {
                  operator: '>=',
                  threshold: 195,
                  bgColor: '#fee2e2',
                  fontColor: '#b91c1c',
                  bold: true,
                  scope: 'row',
                },
                {
                  operator: '<=',
                  threshold: 3,
                  bgColor: '#fef3c7',
                  fontColor: '#92400e',
                  scope: 'cell',
                },
              ],
            },
          },
        },
        4: { f: '=CASE(D2>=150,"优秀",D2>=80,"良好","待提升")' },
      },
      2: {
        0: { v: '全量总计' },
        1: { f: '=DBCOUNT("records")' },
        2: { f: '=DBAVG("records","score")' },
        3: { f: '=DBSUM("records","score")' },
        4: { f: '=DBMAX("records","score") - DBMIN("records","score")' },
      },
    });

    const compiled = compileWorkbookWithDataset(wb, { records });
    const sh = compiled.sheets.sheet1;

    // Verify per-group SEQ reset: rows 1..100 ('研发部') -> 1..100; row 101 ('市场部') resets to 1
    expect(sh.cellData?.[1]?.[0]?.v).toBe(1);
    expect(sh.cellData?.[100]?.[0]?.v).toBe(100);
    expect(sh.cellData?.[101]?.[0]?.v).toBe(1);
    expect(sh.cellData?.[200]?.[0]?.v).toBe(100);

    // Verify CASE evaluation across branches
    expect(sh.cellData?.[1]?.[4]?.v).toBe('待提升');
    expect(sh.cellData?.[90]?.[4]?.v).toBe('良好');
    expect(sh.cellData?.[180]?.[4]?.v).toBe('优秀');

    // Verify whole-row and cell alertRules styling
    const lowCellStyle = sh.cellData?.[1]?.[3]?.s as any;
    expect(lowCellStyle?.bg?.rgb).toBe('#fef3c7');
    expect((sh.cellData?.[1]?.[2]?.s as any)?.bg?.rgb).toBeUndefined();

    const highRowCol0Style = sh.cellData?.[198]?.[0]?.s as any;
    const highRowCol3Style = sh.cellData?.[198]?.[3]?.s as any;
    expect(highRowCol0Style?.bg?.rgb).toBe('#fee2e2');
    expect(highRowCol3Style?.cl?.rgb).toBe('#b91c1c');
    expect(highRowCol3Style?.bl).toBe(1);

    // Verify DBSUM / DBAVG / DBCOUNT / DBMAX / DBMIN on summary row 201 AND after 20-row pagination
    expect(sh.cellData?.[201]?.[1]?.v).toBe(200);
    expect(sh.cellData?.[201]?.[2]?.v).toBe(100.5);
    expect(sh.cellData?.[201]?.[3]?.v).toBe(20100);
    expect(sh.cellData?.[201]?.[4]?.v).toBe(199);

    const firstPage = paginateWorkbookSnapshot(compiled, { page: 1, pageSize: 20, headerRows: 1 });
    const lastPage = paginateWorkbookSnapshot(compiled, {
      page: firstPage.totalPages,
      pageSize: 20,
      headerRows: 1,
    });
    const lastPageSheet = lastPage.snapshot.sheets.sheet1;
    evaluateBasicSheetFormulas(lastPageSheet.cellData!);
    const lastRowIdx = Math.max(...Object.keys(lastPageSheet.cellData ?? {}).map(Number));
    expect(lastPageSheet.cellData?.[lastRowIdx]?.[3]?.v).toBe(20100);
    expect(lastPageSheet.cellData?.[lastRowIdx]?.[2]?.v).toBe(100.5);

    // Verify Calculation Exclusion Flags (`calcExclude: 'negatives' | 'zeros' | 'all'`)
    const calcCellData: NonNullable<IWorkbookData['sheets'][string]['cellData']> = {
      0: { 0: { v: 100 } },
      1: { 0: { v: -50, custom: { yudaoMeta: { calcExclude: 'negatives' } } } },
      2: { 0: { v: 0, custom: { yudaoMeta: { calcExclude: 'zeros' } } } },
      3: { 0: { v: 999, custom: { yudaoMeta: { calcExclude: 'all' } } } },
      4: { 0: { v: 200 } },
      5: { 0: { f: '=SUM(A1:A5)' }, 1: { f: '=AVERAGE(A1:A5)' } },
    };
    evaluateBasicSheetFormulas(calcCellData);
    expect(calcCellData[5]?.[0]?.v).toBe(300);
    expect(calcCellData[5]?.[1]?.v).toBe(150);

    // Verify native Univer formula engine registration (SEQ, CASE, DBSUM, DBAVG, DBMAX, DBMIN, DBCOUNT)
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const liveWb = univerAPI.createEnterpriseWorkbook(createBaseWorkbook('wb-live-fn', {}));

    const injector = univer.__getInjector();
    const templateService = injector.get(ISheetTemplateService);
    templateService.setActiveDataset(liveWb.getId(), {
      sales: [{ amount: 120 }, { amount: 280 }, { amount: 500 }],
    });

    const fnService = injector.get(IFunctionService);
    for (const fnName of ['CNMONEY', 'SEQ', 'CASE', 'DBSUM', 'DBAVG', 'DBMAX', 'DBMIN', 'DBCOUNT']) {
      expect(fnService.hasExecutor(fnName)).toBe(true);
    }
    const dbsumExec = fnService.getExecutor('DBSUM')!;
    const sumVal = dbsumExec.calculate(
      StringValueObject.create('sales'),
      StringValueObject.create('amount')
    );
    expect((sumVal as { getValue: () => unknown }).getValue()).toBe(900);
    univer.dispose();
  });

  it('3. implements all 4 print/PDF scaleModes, pinFooterToBottom, pageBreakAfterGroup, and pageNumberStartPage', () => {
    const cellData: Record<number, Record<number, any>> = {};
    for (let r = 0; r < 55; r++) {
      cellData[r] = {};
      for (let c = 0; c < 12; c++) {
        cellData[r][c] = {
          v: r === 54 ? `签字栏-${c + 1}` : `R${r + 1}C${c + 1}`,
        };
      }
    }
    const columnData: Record<number, { w: number }> = {};
    for (let c = 0; c < 12; c++) columnData[c] = { w: 95 };

    const wideTallWb = createBaseWorkbook('wb-print-modes', cellData, {
      rowCount: 55,
      columnCount: 12,
      columnData,
    });

    // 3a. Compare all 4 scaleModes in both HTML print and vector PDF
    const pdfAll = exportWorkbookToPdfBytes(wideTallWb, {
      printConfig: { paperOrientation: 'A4_LANDSCAPE', scaleMode: 'all' },
    });
    const pdfFitWidth = exportWorkbookToPdfBytes(wideTallWb, {
      printConfig: { paperOrientation: 'A4_LANDSCAPE', scaleMode: 'fitWidth' },
    });
    const pdfFitSingle = exportWorkbookToPdfBytes(wideTallWb, {
      printConfig: { paperOrientation: 'A4_LANDSCAPE', scaleMode: 'fitSinglePage' },
    });
    const pdfCurrentPage = exportWorkbookToPdfBytes(wideTallWb, {
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'currentPage',
        currentPageIndex: 2,
        showPageNumbers: true,
        pageNumberStartPage: 2,
      },
    });

    const pagesAll = countPdfPages(pdfAll);
    const pagesFitWidth = countPdfPages(pdfFitWidth);
    expect(pagesAll).toBeGreaterThan(pagesFitWidth);
    expect(pagesFitWidth).toBeGreaterThan(1);
    expect(countPdfPages(pdfFitSingle)).toBe(1);
    expect(countPdfPages(pdfCurrentPage)).toBe(1);

    const htmlFitSingle = exportSheetPrintHtml(wideTallWb, {
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'fitSinglePage',
        repeatFooterRows: 1,
        pinFooterToBottom: true,
      },
    });
    expect(countHtmlPages(htmlFitSingle)).toBe(1);
    expect(htmlFitSingle).toContain('yudao-pinned-footer');
    expect(htmlFitSingle).toContain('签字栏-1');

    const htmlCurrentPage = exportSheetPrintHtml(wideTallWb, {
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'currentPage',
        currentPageIndex: 2,
        repeatFooterRows: 1,
        pinFooterToBottom: true,
        showPageNumbers: true,
        pageNumberAlign: 'center',
        pageNumberStartPage: 2,
      },
    });
    expect(countHtmlPages(htmlCurrentPage)).toBe(1);
    expect(htmlCurrentPage).toContain('text-align:center');

    // 3b. Verify pageNumberStartPage: 2 (cover page 1 omits page number; page 2 starts at Page 1 / (Total - 1))
    const pdfNumbered = exportWorkbookToPdfBytes(wideTallWb, {
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'fitWidth',
        repeatFooterRows: 1,
        pinFooterToBottom: true,
        showPageNumbers: true,
        pageNumberAlign: 'center',
        pageNumberStartPage: 2,
      },
    });
    const pdfNumberedText = new TextDecoder('latin1').decode(pdfNumbered);
    const pdfFitWidthTotal = countPdfPages(pdfNumbered);
    expect(pdfNumberedText).toContain(`(Page 1 / ${pdfFitWidthTotal - 1})`);
    expect(pdfNumberedText).not.toContain(`(Page ${pdfFitWidthTotal} /`);

    const htmlNumbered = exportSheetPrintHtml(wideTallWb, {
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'fitWidth',
        showPageNumbers: true,
        pageNumberStartPage: 2,
      },
    });
    const htmlFitWidthTotal = countHtmlPages(htmlNumbered);
    expect(htmlNumbered).toContain(`第 1 / ${htmlFitWidthTotal - 1} 页`);
    expect(htmlNumbered).not.toContain(`第 ${htmlFitWidthTotal} /`);

    // 3c. Verify pageBreakAfterGroup: true splits each vertical group onto its own printed/PDF page
    const groupWb = compileWorkbookWithDataset(
      createBaseWorkbook('wb-group-break', {
        0: { 0: { v: '事业部' }, 1: { v: '项目' }, 2: { v: '预算' } },
        1: {
          0: {
            v: '${#projects.bu}',
            custom: { yudaoMeta: { expand: 'v', group: true } },
          },
          1: { v: '${#projects.name}' },
          2: { v: '${#projects.budget}' },
        },
      }),
      {
        projects: [
          { bu: '云原生事业部', name: '容器平台', budget: 500 },
          { bu: '云原生事业部', name: '服务网格', budget: 300 },
          { bu: '数据智能事业部', name: '湖仓一体', budget: 700 },
          { bu: '安全事业部', name: '零信任网关', budget: 400 },
        ],
      }
    );

    const groupBreakHtml = exportSheetPrintHtml(groupWb, {
      printConfig: { pageBreakAfterGroup: true, repeatHeaderRow: 1 },
    });
    expect(countHtmlPages(groupBreakHtml)).toBe(3);

    const groupBreakPdf = exportWorkbookToPdfBytes(groupWb, {
      printConfig: { pageBreakAfterGroup: true, repeatHeaderRow: 1 },
    });
    expect(countPdfPages(groupBreakPdf)).toBe(3);
  });

  it('4. validates expanded fill widgets, 6 Chinese validator presets, async onCheckUnique, and onBeforeSubmit lifecycle hook', async () => {
    expect(validateValueWithPreset('idCard', '11010519491231002X').valid).toBe(true);
    expect(validateValueWithPreset('idCard', '110105194912310021').valid).toBe(false);
    expect(validateValueWithPreset('mobile', '13800138000').valid).toBe(true);
    expect(validateValueWithPreset('mobile', '12800138000').valid).toBe(false);
    expect(validateValueWithPreset('creditCode', '91350100M000100Y43').valid).toBe(true);
    expect(validateValueWithPreset('creditCode', 'INVALID-CREDIT-123').valid).toBe(false);
    expect(validateValueWithPreset('plateNumber', '粤B12345').valid).toBe(true);
    expect(validateValueWithPreset('plateNumber', '沪AD12345').valid).toBe(true);
    expect(validateValueWithPreset('plateNumber', 'ABC1234').valid).toBe(false);
    expect(validateValueWithPreset('email', 'architect@enterprise.cn').valid).toBe(true);
    expect(validateValueWithPreset('email', 'bad-email@').valid).toBe(false);
    expect(validateValueWithPreset('postalCode', '518000').valid).toBe(true);
    expect(validateValueWithPreset('postalCode', '0012345').valid).toBe(false);

    // Validate new widget types in validateSheetFillForm
    const fillWb = createBaseWorkbook('wb-fill-widgets', {
      0: {
        0: {
          v: 'EMP-001',
          custom: {
            yudaoMeta: { fillConfig: { editable: true, fieldKey: 'empCode', widget: 'text', unique: true } },
          },
        },
        1: {
          v: '2026-12-01 14:30',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'checkIn', widget: 'datetime' } } },
        },
        2: {
          v: '09:15:00',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'shiftTime', widget: 'time' } } },
        },
        3: {
          v: 'A,B',
          custom: {
            yudaoMeta: {
              fillConfig: {
                editable: true,
                fieldKey: 'roles',
                widget: 'checkboxGroup',
                options: ['A', 'B', 'C'],
              },
            },
          },
        },
        4: {
          v: '#2563eb',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'tagColor', widget: 'color' } } },
        },
        5: {
          v: '备注说明',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'memo', widget: 'textarea' } } },
        },
        6: {
          v: '研发中心/平台组',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'dept', widget: 'deptPicker' } } },
        },
        7: {
          v: 'zhangsan',
          custom: { yudaoMeta: { fillConfig: { editable: true, fieldKey: 'owner', widget: 'userPicker' } } },
        },
        8: {
          v: 'https://files.example.com/spec.pdf',
          custom: {
            yudaoMeta: { fillConfig: { editable: true, fieldKey: 'attachment', widget: 'fileUpload' } },
          },
        },
        9: {
          v: '华东区',
          custom: {
            yudaoMeta: {
              fillConfig: {
                editable: true,
                fieldKey: 'region',
                widget: 'treeSelect',
                options: ['华东区', '华南区'],
              },
            },
          },
        },
        10: {
          v: '11010519491231002X',
          custom: {
            yudaoMeta: {
              fillConfig: {
                editable: true,
                fieldKey: 'idNo',
                widget: 'text',
                validatorPreset: 'idCard',
              },
            },
          },
        },
      },
    });
    expect(validateSheetFillForm(fillWb).valid).toBe(true);
    expect(validateSheetFillForm(fillWb).errors).toEqual([]);

    // Invalid widget values trigger accurate validation failures
    const badFillWb = JSON.parse(JSON.stringify(fillWb)) as IWorkbookData;
    badFillWb.sheets.sheet1.cellData![0][3].v = 'A,INVALID_OPT';
    badFillWb.sheets.sheet1.cellData![0][4].v = 'not-a-color';
    badFillWb.sheets.sheet1.cellData![0][10].v = '110105194912310029';
    const syncRes = validateSheetFillForm(badFillWb);
    expect(syncRes.valid).toBe(false);
    expect(syncRes.errors.map((e) => e.fieldKey)).toEqual(['roles', 'tagColor', 'idNo']);

    // Test async uniqueness check (`onCheckUnique`) & `onBeforeSubmit` lifecycle hook via Univer Facade
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const wb = univerAPI.createEnterpriseWorkbook(fillWb);

    const onCheckUnique = vi.fn(async ({ value }: { value: unknown }) => ({
      unique: value !== 'EMP-001',
      message: `工号 ${String(value)} 已存在于主数据表`,
    }));
    let allowSubmit = false;
    const onBeforeSubmit = vi.fn(async () =>
      allowSubmit ? { allow: true } : { allow: false, message: '当前账期已封账，禁止提交' }
    );
    const onSubmitFill = vi.fn(async () => {});

    const ioService = univer.__getInjector().get(ISheetIoService);
    ioService.setAdapter({
      name: 'fill-lifecycle-adapter',
      onCheckUnique,
      onBeforeSubmit,
      onSubmitFill,
    });

    // Duplicate EMP-001 caught asynchronously by `onCheckUnique`
    const asyncDupRes = await wb.validateFillFormAsync();
    expect(onCheckUnique).toHaveBeenCalledTimes(1);
    expect(asyncDupRes.valid).toBe(false);
    expect(asyncDupRes.errors[0].message).toContain('已存在于主数据表');

    // Update cell A1 in workbook to unique value EMP-009
    const uniqueWbSnap = wb.save();
    uniqueWbSnap.sheets.sheet1.cellData![0][0].v = 'EMP-009';
    const wbUnique = univerAPI.createEnterpriseWorkbook({ ...uniqueWbSnap, id: 'wb-fill-unique' });
    const cleanAsyncRes = await validateSheetFillFormAsync(wbUnique.save(), ioService);
    expect(cleanAsyncRes.valid).toBe(true);

    // First submit blocked by `onBeforeSubmit` hook
    const blockedRes = await wbUnique.submitFillForm();
    expect(blockedRes.submitted).toBe(false);
    expect(blockedRes.blockedByHook).toBe(true);
    expect(blockedRes.message).toBe('当前账期已封账，禁止提交');
    expect(onSubmitFill).not.toHaveBeenCalled();

    // Flip `allowSubmit = true` -> `onBeforeSubmit` passes and `onSubmitFill` receives payload
    allowSubmit = true;
    const okRes = await wbUnique.submitFillForm();
    expect(okRes.submitted).toBe(true);
    expect(onBeforeSubmit).toHaveBeenCalledTimes(2);
    expect(onSubmitFill).toHaveBeenCalledTimes(1);

    univer.dispose();
  });

  it('5. renders all 12 enterprise SVG chart types with click-linkage metadata and round-trips .yudao-sheet.json report packages', () => {
    const chartSheet = createBaseWorkbook('wb-charts', {
      0: { 0: { v: '季度' }, 1: { v: '营收' }, 2: { v: '利润率' } },
      1: { 0: { v: 'Q1' }, 1: { v: 320 }, 2: { v: 18 } },
      2: { 0: { v: 'Q2' }, 1: { v: 480 }, 2: { v: 24 } },
      3: { 0: { v: 'Q3' }, 1: { v: 610 }, 2: { v: 29 } },
      4: { 0: { v: 'Q4' }, 1: { v: 750 }, 2: { v: 33 } },
    }).sheets.sheet1;

    const all12Types: SheetChartType[] = [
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
    ];

    for (const chartType of all12Types) {
      const chartCfg: ISheetFloatingChart = {
        id: `chart-${chartType}`,
        sheetId: 'sheet1',
        chartType,
        title: `经营分析-${chartType}`,
        categoryRange: 'A2:A5',
        valueRange: 'B2:C5',
        left: 20,
        top: 20,
        width: 360,
        height: 220,
        drillDown: { mode: 'url', target: '/bi/detail?q={value}', paramName: 'quarter' },
      };
      const resolvedData = resolveSheetChartData(chartSheet, chartCfg);
      const svg = renderSheetChartSvg(chartCfg, resolvedData);
      expect(svg.startsWith('<svg')).toBe(true);
      expect(svg).toContain(`data-chart-type="${chartType}"`);
      expect(svg).toContain('data-series-index="0"');
      expect(svg.endsWith('</svg>')).toBe(true);
    }

    // Also verify in-page `activeFilterCategory` linkage narrows resolved chart data
    const linkedResolved = resolveSheetChartData(chartSheet, {
      id: 'c-linked',
      title: '联动过滤',
      chartType: 'bar',
      categoryRange: 'A2:A5',
      valueRange: 'B2:B5',
      left: 0,
      top: 0,
      width: 300,
      height: 180,
      activeFilterCategory: 'Q3',
    });
    expect(linkedResolved.categories).toEqual(['Q3']);
    expect(linkedResolved.series[0].values).toEqual([610]);

    // Round-trip portable `.yudao-sheet.json` package via both pure utility and Facade API
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const sourceWb = univerAPI.createEnterpriseWorkbook(
      createBaseWorkbook('wb-pkg-src', {
        0: { 0: { v: '年度经营大屏' } },
        1: { 0: { v: '${#kpis.title}' }, 1: { v: '${#kpis.val}' } },
      })
    );
    sourceWb.setTemplateMetadata({
      sampleData: { kpis: [{ title: 'ARR', val: 8800 }] },
      printConfig: {
        paperOrientation: 'A4_LANDSCAPE',
        scaleMode: 'fitWidth',
        repeatHeaderRow: 1,
        repeatFooterRows: 1,
        pinFooterToBottom: true,
        pageBreakAfterGroup: true,
        showGridlines: true,
        headerTitle: '年度经营大屏',
        showPageFooter: true,
        showPageNumbers: true,
        pageNumberAlign: 'right',
        pageNumberStartPage: 2,
      },
    });
    sourceWb.addOrUpdateLoopBlock({
      id: 'lb-kpi',
      listKey: 'kpis',
      startRow: 1,
      endRow: 1,
      gapRows: 0,
      tileColumns: 2,
    });
    sourceWb.addOrUpdateChart({
      id: 'c-rose',
      sheetId: 'sheet1',
      chartType: 'rose',
      title: '南丁格尔玫瑰图',
      categoryRange: 'A2:A2',
      valueRange: 'B2:B2',
      left: 20,
      top: 100,
      width: 360,
      height: 220,
      drillDown: { mode: 'report', target: 'KPI_DETAIL', paramName: 'kpi' },
    });
    sourceWb.setSheetProtection({
      enabled: true,
      editableRanges: ['B2:B10'],
      message: '受保护区域',
    });

    const bundleJson = sourceWb.exportReportPackage();
    const parsedPkg = importSheetReportPackage(bundleJson);
    expect(parsedPkg.format).toBe('yudao-sheet-package');
    expect(parsedPkg.charts[0].chartType).toBe('rose');
    expect(parsedPkg.printConfig?.scaleMode).toBe('fitWidth');
    expect(parsedPkg.printConfig?.pinFooterToBottom).toBe(true);
    expect(exportSheetReportPackage(parsedPkg.workbook, parsedPkg.metadata)).toContain(
      'yudao-sheet-package'
    );

    // Import into a brand-new enterprise workbook instance and verify complete restoration
    const targetWb = univerAPI.createEnterpriseWorkbook(createBaseWorkbook('wb-pkg-dst', {}));
    const importedPkg = targetWb.importReportPackage(bundleJson);
    expect(importedPkg.loopBlocks[0].tileColumns).toBe(2);
    expect(targetWb.getCharts()).toHaveLength(1);
    expect(targetWb.getCharts()[0].chartType).toBe('rose');
    expect(targetWb.getTemplateMetadata().printConfig?.scaleMode).toBe('fitWidth');
    expect(targetWb.getTemplateMetadata().printConfig?.pinFooterToBottom).toBe(true);
    expect(targetWb.getTemplateMetadata().printConfig?.pageNumberStartPage).toBe(2);
    expect(targetWb.getSheetProtection()?.editableRanges).toEqual(['B2:B10']);
    expect(targetWb.save().sheets.sheet1.cellData?.[0]?.[0]?.v).toBe('年度经营大屏');

    univer.dispose();
  });
});
