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
import '../facade';
import {
  evaluatePageScopedExpressionsOnPages,
  expandWorkbookWithDataset,
  exportSheetToPdfBytes,
  type ISheetConditionPropertyRule,
  type ISheetCustomGroupBucket,
  paginateSnapshot,
  regroupDatasetByBuckets,
  UniverSheetsExtPlugin,
} from '../index';

function createBatch5Env() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('v1.6.204 Batch 5: Page-Scoped Functions, Rich Expression Functions & Dynamic ConditionProperty Engine', () => {
  it('1. evaluates =PAGESUM, =PAGEAVG, =PAGECOUNT, =PAGEMAX, =PAGEMIN, =PAGENUM, =PAGETOTAL, =PAGEROWS per physical page in paginateSnapshot & exportSheetToPdfBytes', () => {
    const template: IWorkbookData = {
      id: 'wb-page-scoped',
      name: 'Physical Page Aggregations',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Ledger',
          rowData: {
            0: { h: 40 },
            1: { h: 120 },
            2: { h: 120 },
            3: { h: 40 },
          },
          cellData: {
            // Header row (repeated across pages)
            0: {
              0: { v: '单号', t: CellValueType.STRING },
              1: { v: '金额', t: CellValueType.STRING },
              2: { f: '=PAGENUM()' },
              3: { f: '=PAGETOTAL()' },
              4: { f: '=PAGEROWS()' },
            },
            // Expandable detail row
            1: {
              0: { v: '${#items.code}', t: CellValueType.STRING },
              1: { v: '${#items.amount}', t: CellValueType.STRING },
            },
            // Repeated page footer row containing page-scoped aggregations
            2: {
              0: { f: '=PAGECOUNT(A)' },
              1: { f: '=PAGESUM(B)' },
              2: { f: '=PAGEAVG(items.amount)' },
              3: { f: '=PAGEMAX(B)' },
              4: { f: '=PAGEMIN(B)' },
            },
          },
        },
      },
    };

    const dataset = {
      items: [
        { code: 'TX-01', amount: 100 },
        { code: 'TX-02', amount: 200 },
        { code: 'TX-03', amount: 300 },
        { code: 'TX-04', amount: 1000 },
        { code: 'TX-05', amount: 2000 },
      ],
    };

    const compiled = expandWorkbookWithDataset(template, dataset);

    // 1a. Paginate with `pageSize: 3`, `headerRows: 1` -> Page 1 has 3 rows [100, 200, 300], Page 2 has 2 rows [1000, 2000]
    const page1Res = paginateSnapshot(compiled, { page: 1, pageSize: 3, headerRows: 1 });
    const page2Res = paginateSnapshot(compiled, { page: 2, pageSize: 3, headerRows: 1 });

    expect(page1Res.totalPages).toBe(2);
    expect(page1Res.totalDataRows).toBe(5);

    const p1Cells = page1Res.snapshot.sheets.s1.cellData!;
    // Header on Page 1: PAGENUM=1, PAGETOTAL=2, PAGEROWS=3
    expect(p1Cells[0]?.[2]?.v).toBe(1);
    expect(p1Cells[0]?.[3]?.v).toBe(2);
    expect(p1Cells[0]?.[4]?.v).toBe(3);
    // Footer on Page 1 (row index 4 = 1 header + 3 body): PAGECOUNT=3, PAGESUM=600, PAGEAVG=200, PAGEMAX=300, PAGEMIN=100
    expect(p1Cells[4]?.[0]?.v).toBe(3);
    expect(p1Cells[4]?.[1]?.v).toBe(600);
    expect(p1Cells[4]?.[2]?.v).toBe(200);
    expect(p1Cells[4]?.[3]?.v).toBe(300);
    expect(p1Cells[4]?.[4]?.v).toBe(100);

    const p2Cells = page2Res.snapshot.sheets.s1.cellData!;
    // Header on Page 2: PAGENUM=2, PAGETOTAL=2, PAGEROWS=2
    expect(p2Cells[0]?.[2]?.v).toBe(2);
    expect(p2Cells[0]?.[3]?.v).toBe(2);
    expect(p2Cells[0]?.[4]?.v).toBe(2);
    // Footer on Page 2 (row index 3 = 1 header + 2 body): PAGECOUNT=2, PAGESUM=3000, PAGEAVG=1500, PAGEMAX=2000, PAGEMIN=1000
    expect(p2Cells[3]?.[0]?.v).toBe(2);
    expect(p2Cells[3]?.[1]?.v).toBe(3000);
    expect(p2Cells[3]?.[2]?.v).toBe(1500);
    expect(p2Cells[3]?.[3]?.v).toBe(2000);
    expect(p2Cells[3]?.[4]?.v).toBe(1000);

    // 1b. Direct `evaluatePageScopedExpressionsOnPages` verification
    const rawPages = evaluatePageScopedExpressionsOnPages([page1Res.snapshot, page2Res.snapshot], {
      headerRows: 1,
      footerRows: 1,
    });
    expect(rawPages[0].sheets.s1.cellData?.[4]?.[1]?.v).toBe(600);
    expect(rawPages[1].sheets.s1.cellData?.[3]?.[1]?.v).toBe(3000);

    // 1c. Multi-page `exportSheetToPdfBytes` vector PDF verification
    // Use compact `INVOICE_240_93` paper (height 263.62pt) with 60px (45pt) body rows so 5 rows split 3 + 2 across 2 physical pages!
    for (let r = 1; r <= 5; r++) {
      compiled.sheets.s1.rowData![r] = { h: 60 };
    }
    compiled.sheets.s1.rowData![6] = { h: 28 };

    const pdfBytes = exportSheetToPdfBytes(compiled, {
      paperOrientation: 'INVOICE_240_93',
      repeatHeaderRow: 1,
      printConfig: {
        repeatFooterRows: 1,
      },
    });
    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText.startsWith('%PDF-1.4')).toBe(true);

    // Extract individual content streams for Page 1 and Page 2
    const pageMatches = pdfText.match(/\/Type \/Page\b/g) ?? [];
    expect(pageMatches.length).toBe(2);

    // Page 1 has TX-01..TX-03 (PAGESUM = 600, PAGEAVG = 200), Page 2 has TX-04..TX-05 (PAGESUM = 3000, PAGEAVG = 1500)!
    expect(pdfText).toContain('(TX-01) Tj');
    expect(pdfText).toContain('(TX-05) Tj');
    expect(pdfText).toContain('(600) Tj');
    expect(pdfText).toContain('(3000) Tj');
    expect(pdfText).toContain('(1500) Tj');
  });

  it('2. evaluates =JSON, =FORMATDATE, =FORMATNUMBER, =CHN, =ORDER, =GET, =PARAM, =PARAMEMPTY, =MEDIAN, =MODE, =STDEVP, =VARA, and =WEEK', () => {
    const template: IWorkbookData = {
      id: 'wb-rich-exprs',
      name: 'Rich Expression Suite',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Expressions',
          cellData: {
            0: {
              0: { v: '{"customer":{"address":{"city":"深圳"}},"items":[{"sku":"SKU-900"},{"sku":"SKU-901"}]}', t: CellValueType.STRING },
              1: { f: '=JSON(A1, "customer.address.city")' },
              2: { f: '=JSON(A1, "items.0.sku")' },
              3: { f: '=JSON(metaObj, "warehouse.code")' },
            },
            1: {
              0: { f: '=FORMATDATE("2026-03-08 14:05:09", "yyyy-MM-dd")' },
              1: { f: '=FORMATDATE("2026-03-08 14:05:09", "yyyy/MM/dd")' },
              2: { f: '=FORMATDATE("2026-03-08 14:05:09", "yyyy年MM月dd日")' },
              3: { f: '=FORMATDATE("2026-03-08 14:05:09", "yyyy-MM-dd HH:mm:ss")' },
              4: { f: '=FORMATDATE("2026-03-08 14:05:09", "HH:mm")' },
            },
            2: {
              0: { f: '=FORMATNUMBER(12345.6, "#,##0.00")' },
              1: { f: '=FORMATNUMBER(12345.6, "#,##0")' },
              2: { f: '=FORMATNUMBER(0.1234, "0.00%")' },
              3: { f: '=FORMATNUMBER(0.1234, "0.0%")' },
              4: { f: '=FORMATNUMBER(9876.5, "¥#,##0.00")' },
            },
            3: {
              0: { f: '=CHN(123)' },
              1: { f: '=CHN(1005)' },
              2: { f: '=CHN(10)' },
              3: { f: '=CHN(0)' },
              4: { f: '=CHN(10010)' },
            },
            4: {
              0: { f: '=ORDER(scores, "desc")' },
              1: { f: '=GET(ORDER(scores, "desc"), 0)' },
              2: { f: '=GET(scores, 2)' },
              3: { f: '=PARAM("tenantName")' },
              4: { f: '=PARAMEMPTY("tenantName")' },
              5: { f: '=PARAMEMPTY("missingKey")' },
            },
            5: {
              0: { v: 10, t: CellValueType.NUMBER },
              1: { v: 20, t: CellValueType.NUMBER },
              2: { v: 20, t: CellValueType.NUMBER },
              3: { v: 40, t: CellValueType.NUMBER },
              4: { v: true, t: CellValueType.BOOLEAN },
              5: { v: 'text', t: CellValueType.STRING },
            },
            6: {
              0: { f: '=MEDIAN(A6:D6)' },
              1: { f: '=MODE(A6:D6)' },
              2: { f: '=STDEVP(10, 20, 30, 40)' },
              3: { f: '=VARA(A6:F6)' },
              4: { f: '=WEEK("2026-01-01")' },
              5: { f: '=WEEK("2026-01-08")' },
            },
          },
        },
      },
    };

    const dataset = {
      metaObj: { warehouse: { code: 'WH-EAST-01' } },
      scores: [75, 96, 84, 88],
      param: { tenantName: '远航集团' },
    };

    const compiled = expandWorkbookWithDataset(template, dataset);
    const c = compiled.sheets.s1.cellData!;

    // JSON
    expect(c[0]?.[1]?.v).toBe('深圳');
    expect(c[0]?.[2]?.v).toBe('SKU-900');
    expect(c[0]?.[3]?.v).toBe('WH-EAST-01');

    // FORMATDATE
    expect(c[1]?.[0]?.v).toBe('2026-03-08');
    expect(c[1]?.[1]?.v).toBe('2026/03/08');
    expect(c[1]?.[2]?.v).toBe('2026年03月08日');
    expect(c[1]?.[3]?.v).toBe('2026-03-08 14:05:09');
    expect(c[1]?.[4]?.v).toBe('14:05');

    // FORMATNUMBER
    expect(c[2]?.[0]?.v).toBe('12,345.60');
    expect(c[2]?.[1]?.v).toBe('12,346');
    expect(c[2]?.[2]?.v).toBe('12.34%');
    expect(c[2]?.[3]?.v).toBe('12.3%');
    expect(c[2]?.[4]?.v).toBe('¥9,876.50');

    // CHN
    expect(c[3]?.[0]?.v).toBe('一百二十三');
    expect(c[3]?.[1]?.v).toBe('一千零五');
    expect(c[3]?.[2]?.v).toBe('十');
    expect(c[3]?.[3]?.v).toBe('零');
    expect(c[3]?.[4]?.v).toBe('一万零一十');

    // ORDER, GET, PARAM, PARAMEMPTY
    expect(c[4]?.[0]?.v).toBe('96,88,84,75');
    expect(c[4]?.[1]?.v).toBe(96);
    expect(c[4]?.[2]?.v).toBe(84);
    expect(c[4]?.[3]?.v).toBe('远航集团');
    expect(c[4]?.[4]?.v).toBe(false);
    expect(c[4]?.[5]?.v).toBe(true);

    // MEDIAN, MODE, STDEVP, VARA, WEEK
    expect(c[6]?.[0]?.v).toBe(20); // MEDIAN([10, 20, 20, 40]) -> 20
    expect(c[6]?.[1]?.v).toBe(20); // MODE([10, 20, 20, 40]) -> 20
    expect(c[6]?.[2]?.v).toBeCloseTo(Math.sqrt(125), 5); // STDEVP([10,20,30,40]): mean=25, var=125
    // VARA([10, 20, 20, 40, true->1, 'text'->0]): 6 items, sum=91, mean=15.166667, sumSq=1120.833333, sampleVar=224.166667
    expect(c[6]?.[3]?.v).toBeCloseTo(224.166667, 4);
    expect(c[6]?.[4]?.v).toBe(1); // 2026-01-01 -> Week 1
    expect(c[6]?.[5]?.v).toBe(2); // 2026-01-08 -> Week 2
  });

  it('3. applies ISheetConditionPropertyRule (in, notIn, like, newValue, rowHeight: 0, cellStyle, linkUrl, paging break) & regroupDatasetByBuckets', () => {
    const rawRecords = [
      { id: 'R1', company: '上海星辰科技', status: 'APPROVED', amount: 500 },
      { id: 'R2', company: '深圳华信实业', status: 'DRAFT', amount: 3500 },
      { id: 'R3', company: '北京远航科技', status: 'CANCELLED', amount: 15000 },
      { id: 'R4', company: '杭州云枢数科', status: 'PENDING', amount: 800 },
    ];

    const buckets: ISheetCustomGroupBucket[] = [
      { label: '小额', max: 1000 },
      { label: '中额', min: 1000, max: 10000 },
      { label: '大额', min: 10000 },
    ];

    const bucketed = regroupDatasetByBuckets(rawRecords, 'amount', buckets, {
      targetField: 'tier',
    });
    expect(bucketed.map((r) => `${r.id}:${r.tier}`)).toEqual([
      'R1:小额',
      'R4:小额',
      'R2:中额',
      'R3:大额',
    ]);

    const conditionRules: ISheetConditionPropertyRule[] = [
      // 1. Remap `APPROVED` -> literal `'已审核'` + bold green badge style
      {
        id: 'cond-approved',
        scopeRange: 'C2:C2',
        conditions: [{ left: 'current', op: 'in', right: ['APPROVED', 'DONE'] }],
        newValue: '已审核',
        cellStyle: {
          fg: '#2C53F1',
          bg: '#F3F5FF',
          bold: true,
          align: 'center',
        },
      },
      // 2. Remap `DRAFT` / `PENDING` via concatenation expression `'[' + ${value} + ']'` using `notIn`
      {
        id: 'cond-Concat',
        scopeRange: 'C2:C2',
        conditions: [{ left: 'current', op: 'notIn', right: ['APPROVED', '已审核', 'CANCELLED'] }],
        newValue: "'[' + ${value} + ']'",
      },
      // 3. `like` matching `'科技'` -> attach parameterized hyperlink + italic font + numfmt on amount
      {
        id: 'cond-tech-link',
        scopeRange: 'B2:B2',
        conditions: [{ left: 'current', op: 'like', right: '%科技%' }],
        cellStyle: { italic: true, fontSize: 11 },
        linkUrl: 'https://crm.example.com/company',
        linkParameters: [
          { name: 'id', valueExpr: '${id}' },
          { name: 'name', valueExpr: '${value}' },
        ],
      },
      // 4. Hide cancelled rows via `rowHeight: 0`
      {
        id: 'cond-hide-cancelled',
        scopeRange: 'C2:C2',
        conditions: [{ left: 'current', op: 'eq', right: 'CANCELLED' }],
        rowHeight: 0,
      },
      // 5. Force a physical page split (`paging: { position: 'after' }`) right after `id === 'R4'`!
      {
        id: 'cond-page-break',
        scopeRange: 'A2:A2',
        conditions: [{ left: 'current', op: 'eq', right: 'R4' }],
        paging: { position: 'after' },
      },
    ];

    const template: IWorkbookData = {
      id: 'wb-cond-prop',
      name: 'Condition Property Suite',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Audit',
          cellData: {
            0: {
              0: { v: '编号', t: CellValueType.STRING },
              1: { v: '企业名称', t: CellValueType.STRING },
              2: { v: '状态', t: CellValueType.STRING },
              3: { v: '金额档位', t: CellValueType.STRING },
              4: { v: '金额', t: CellValueType.STRING },
            },
            1: {
              0: { v: '${#orders.id}', t: CellValueType.STRING },
              1: { v: '${#orders.company}', t: CellValueType.STRING },
              2: { v: '${#orders.status}', t: CellValueType.STRING },
              3: {
                v: '${#orders.tier}',
                custom: {
                  yudaoMeta: {
                    expand: 'v',
                    group: true,
                    customGroupBuckets: buckets,
                    customGroupSourceField: 'amount',
                  },
                },
              },
              4: { v: '${#orders.amount}', t: CellValueType.STRING },
            },
            2: {
              0: { v: '本页合计', t: CellValueType.STRING },
              4: { f: '=PAGESUM(E)' },
            },
          },
        },
      },
    };

    const expanded = expandWorkbookWithDataset(
      template,
      { orders: rawRecords },
      { conditionProperties: conditionRules }
    );
    const sheet = expanded.sheets.s1;
    const cells = sheet.cellData!;

    // Row 1 (R1: APPROVED, 500 -> 小额, 上海星辰科技)
    expect(cells[1]?.[2]?.v).toBe('已审核');
    expect((cells[1]?.[2]?.custom as any)?._yudaoRawValue).toBe('APPROVED');
    expect((cells[1]?.[2]?.s as any)?.cl?.rgb).toBe('#2C53F1');
    expect((cells[1]?.[2]?.s as any)?.bg?.rgb).toBe('#F3F5FF');
    expect((cells[1]?.[2]?.s as any)?.bl).toBe(1);
    expect((cells[1]?.[2]?.s as any)?.ht).toBe(2);
    expect((cells[1]?.[1]?.custom as any)?.yudaoHyperlink).toBe(
      `https://crm.example.com/company?id=R1&name=${encodeURIComponent('上海星辰科技')}`
    );

    // Row 2 (R4: PENDING, 800 -> 小额, forced page break AFTER row 2!)
    expect(cells[2]?.[0]?.v).toBe('R4');
    expect(cells[2]?.[2]?.v).toBe('[PENDING]');
    expect((sheet.rowData?.[2] as any)?.yudaoPageBreakAfter).toBe(true);

    // Row 3 (R2: DRAFT, 3500 -> 中额)
    expect(cells[3]?.[0]?.v).toBe('R2');
    expect(cells[3]?.[2]?.v).toBe('[DRAFT]');

    // Row 4 (R3: CANCELLED -> hidden row `hd === 1`!)
    expect(sheet.rowData?.[4]?.hd).toBe(1);

    // Verify `paging: { position: 'after' }` forces a 2-page split even when `pageSize: 50`!
    const paged1 = paginateSnapshot(expanded, { page: 1, pageSize: 50, headerRows: 1 });
    const paged2 = paginateSnapshot(expanded, { page: 2, pageSize: 50, headerRows: 1 });
    expect(paged1.totalPages).toBe(2);
    // Page 1 has R1 (500) + R4 (800) -> PAGESUM(E) = 1300
    expect(paged1.snapshot.sheets.s1.cellData?.[3]?.[4]?.v).toBe(1300);
    // Page 2 has R2 (3500) (R3 is hidden!) -> PAGESUM(E) = 3500
    expect(paged2.snapshot.sheets.s1.cellData?.[2]?.[4]?.v).toBe(3500);

    // Also verify PDF export honors forced page break into 2 physical PDF pages!
    const pdfBytes = exportSheetToPdfBytes(expanded, {
      paperOrientation: 'A4_PORTRAIT',
      repeatHeaderRow: 1,
    });
    const pdfRaw = new TextDecoder('latin1').decode(pdfBytes);
    expect((pdfRaw.match(/\/Type \/Page\b/g) ?? []).length).toBe(2);
    expect(pdfRaw).toContain('(1300) Tj');
    expect(pdfRaw).toContain('(3500) Tj');

    // Verify FEnterpriseWorkbook `setConditionProperties` & `applyConditionProperties`
    const { univer, univerAPI } = createBatch5Env();
    const wb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-facade-cond',
      name: 'Facade Cond',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          cellData: {
            0: { 0: { v: 'WARN', t: CellValueType.STRING } },
          },
        },
      },
    });
    expect(
      wb.setConditionProperties([
        {
          id: 'c-warn',
          scopeRange: 'A1',
          conditions: [{ op: 'eq', right: 'WARN' }],
          newValue: '预警提示',
          colWidth: 0,
        },
      ])
    ).toBe(true);
    expect(wb.getConditionProperties().length).toBe(1);
    expect(wb.applyConditionProperties()).toBe(true);
    expect(wb.save().sheets.s1.cellData?.[0]?.[0]?.v).toBe('预警提示');
    expect(wb.save().sheets.s1.columnData?.[0]?.hd).toBe(1);

    univer.dispose();
  });
});
