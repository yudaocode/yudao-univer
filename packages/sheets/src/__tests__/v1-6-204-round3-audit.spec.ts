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
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  applyQrCenterLogoQuietZone,
  bindWorkbookToHtml,
  compileWorkbookWithDataset,
  computeQrCenterLogoQuietBox,
  encodeQrCodeMatrix,
  evaluateWorksheetConditionalVisuals,
  expandChartsWithColRecords,
  exportSheetPrintHtml,
  exportSheetToDocxBytes,
  exportWorkbookToPdfBytes,
  exportWorkbookToXmlReportTemplate,
  exportXlsxBytes,
  extractStoreZipBinaryEntries,
  extractStoreZipEntries,
  FillSheetDatasetCommand,
  filterDatasetItemsByCellConditions,
  formatPrintHeaderFooterSlots,
  getCellYudaoMeta,
  importXmlReportTemplateToWorkbook,
  ISheetIoService,
  parseHtmlBindingSpec,
  parseHtmlCellBindingSpec,
  parseXlsxBytesWithReport,
  renderBarcodeOrQrToPngBytes,
  renderQrCodeSvg,
  UniverSheetsExtPlugin,
} from '../index';

// 1x1 red PNG in base64 for deterministic offline image/logo tests
const SAMPLE_LOGO_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const SAMPLE_LOGO_DATA_URI = `data:image/png;base64,${SAMPLE_LOGO_PNG_BASE64}`;

function createHeadlessUniver(config?: ConstructorParameters<typeof UniverSheetsExtPlugin>[0]) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin, config);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function countPdfPages(pdfBytes: Uint8Array): number {
  const text = new TextDecoder('latin1').decode(pdfBytes);
  const matches = text.match(/\/Type\s*\/Page\b/g);
  return matches ? matches.length : 0;
}

describe('@yudaocode/univer-sheets v1.6.204 Round 3 Deep Audit end-to-end suite', () => {
  it('1) executes true 2D dept x quarter matrix cross-tab intersection, grouped aggregate row collapse, and horizontal/vertical formula & range rewriting', () => {
    void expandChartsWithColRecords;
    const template: IWorkbookData = {
      id: 'wb-2d-matrix',
      name: '2D Matrix CrossTab',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Matrix',
          rowCount: 20,
          columnCount: 15,
          mergeData: [
            // Banner spanning B5:C5 before horizontal expansion (should widen by +2 cols -> B6:E6 after +1 row & +2 cols)
            { startRow: 4, endRow: 4, startColumn: 1, endColumn: 2 },
          ],
          cellData: {
            0: {
              0: { v: 'Dept \\ Quarter', t: CellValueType.STRING },
              1: {
                v: '#{sales.quarter}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'h', group: true } },
              },
              2: { v: 'Row Total', t: CellValueType.STRING },
              3: { v: 'Literal Guard', t: CellValueType.STRING },
              4: { v: 'Trend', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: '#{sales.dept}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', group: true } },
              },
              1: {
                v: '#{sales.sum(amount)}',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    leftParentCell: 'A2',
                    topParentCell: 'B1',
                  },
                },
              },
              2: {
                f: '=SUM(B2)',
                v: 0,
                t: CellValueType.NUMBER,
                custom: { yudaoMeta: { leftParentCell: 'A2' } },
              },
              3: {
                f: '=IF(SUM(B2)>0,"Keep B2 literal","0")',
                v: '',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { leftParentCell: 'A2' } },
              },
              4: {
                v: '',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    leftParentCell: 'A2',
                    sparkline: { type: 'line', dataRange: 'B2:B2', color: '#2C53F1' },
                  },
                },
              },
            },
            2: {
              0: { v: 'Quarter Total', t: CellValueType.STRING },
              1: {
                f: '=SUM(B2)',
                v: 0,
                t: CellValueType.NUMBER,
                custom: { yudaoMeta: { topParentCell: 'B1' } },
              },
              2: {
                f: '=SUM(C2)',
                v: 0,
                t: CellValueType.NUMBER,
              },
            },
            4: {
              1: { v: '汇总说明：=SUM(B3)元', t: CellValueType.STRING },
            },
          },
        },
      },
    };

    const datasets = {
      sales: [
        { dept: 'R&D', quarter: 'Q1', amount: 100 },
        { dept: 'R&D', quarter: 'Q1', amount: 150 },
        { dept: 'Sales', quarter: 'Q2', amount: 200 },
        { dept: 'Sales', quarter: 'Q2', amount: 300 },
        { dept: 'R&D', quarter: 'Q3', amount: 400 },
        { dept: 'Sales', quarter: 'Q1', amount: 120 },
      ],
    };

    const chartsOut: any[] = [];
    const compiled = compileWorkbookWithDataset(template, datasets, {
      chartsOut,
      metadata: {
        charts: [
          {
            id: 'ch_matrix',
            sheetId: 's1',
            title: 'Quarterly Revenue',
            chartType: 'column',
            categoryRange: 'B1:B1',
            valueRange: 'B2:B2',
            left: 20,
            top: 220,
            width: 360,
            height: 220,
          },
        ],
      },
    });

    const sh = compiled.sheets.s1;
    // 1. Distinct horizontal group headers deduplicated in order: Q1, Q2, Q3 -> B1, C1, D1
    expect(sh.cellData?.[0]?.[1]?.v).toBe('Q1');
    expect(sh.cellData?.[0]?.[2]?.v).toBe('Q2');
    expect(sh.cellData?.[0]?.[3]?.v).toBe('Q3');
    expect(sh.cellData?.[0]?.[4]?.v).toBe('Row Total');

    // 2. Vertical grouped aggregate row collapse: 6 detail records collapsed into 2 dept summary rows (R&D, Sales)
    expect(sh.cellData?.[1]?.[0]?.v).toBe('R&D');
    expect(sh.cellData?.[2]?.[0]?.v).toBe('Sales');
    expect(sh.cellData?.[3]?.[0]?.v).toBe('Quarter Total');

    // 3. 2D intersection values: (dept x quarter)
    expect(sh.cellData?.[1]?.[1]?.v).toBe(250); // R&D x Q1 (100 + 150)
    expect(sh.cellData?.[1]?.[2]?.v).toBe(0); // R&D x Q2
    expect(sh.cellData?.[1]?.[3]?.v).toBe(400); // R&D x Q3
    expect(sh.cellData?.[2]?.[1]?.v).toBe(120); // Sales x Q1
    expect(sh.cellData?.[2]?.[2]?.v).toBe(500); // Sales x Q2 (200 + 300)
    expect(sh.cellData?.[2]?.[3]?.v).toBe(0); // Sales x Q3

    // 4. Horizontal single-cell aggregate expansion + vertical row shifting (`=SUM(B2)` -> `=SUM(B2:D2)` / `=SUM(B3:D3)`)
    expect(sh.cellData?.[1]?.[4]?.f).toBe('=SUM(B2:D2)');
    expect(sh.cellData?.[1]?.[4]?.v).toBe(650);
    expect(sh.cellData?.[2]?.[4]?.f).toBe('=SUM(B3:D3)');
    expect(sh.cellData?.[2]?.[4]?.v).toBe(620);

    // 5. Vertical single-cell aggregate expansion on column totals + grand total
    expect(sh.cellData?.[3]?.[1]?.f).toBe('=SUM(B2:B3)');
    expect(sh.cellData?.[3]?.[1]?.v).toBe(370);
    expect(sh.cellData?.[3]?.[2]?.f).toBe('=SUM(C2:C3)');
    expect(sh.cellData?.[3]?.[2]?.v).toBe(500);
    expect(sh.cellData?.[3]?.[3]?.f).toBe('=SUM(D2:D3)');
    expect(sh.cellData?.[3]?.[3]?.v).toBe(400);
    expect(sh.cellData?.[3]?.[4]?.f).toBe('=SUM(E2:E3)');
    expect(sh.cellData?.[3]?.[4]?.v).toBe(1270);

    // 6. Quoted string literal guard (`maskQuotedFormulaLiterals`) preserves `"Keep B2 literal"` untouched
    expect(sh.cellData?.[1]?.[5]?.f).toBe('=IF(SUM(B2:D2)>0,"Keep B2 literal","0")');
    expect(sh.cellData?.[1]?.[5]?.v).toBe('Keep B2 literal');

    // 7. Sparkline `dataRange`, `mergeData`, mixed inline `=...`, and floating chart ranges widened horizontally
    expect(getCellYudaoMeta(sh.cellData?.[1]?.[6])?.sparkline?.dataRange).toBe('B2:D2');
    expect(getCellYudaoMeta(sh.cellData?.[2]?.[6])?.sparkline?.dataRange).toBe('B3:D3');
    expect(sh.mergeData).toEqual(
      expect.arrayContaining([{ startRow: 5, endRow: 5, startColumn: 1, endColumn: 4 }])
    );
    expect(sh.cellData?.[5]?.[1]?.v).toBe('汇总说明：1270元');

    expect(chartsOut[0]?.categoryRange).toBe('B1:D1');
    expect(chartsOut[0]?.valueRange).toBe('B2:D3');
    expect((compiled as any).__templateMetadata?.charts?.[0]?.categoryRange).toBe('B1:D1');
  });

  it('2) evaluates per-cell dataset filter conditions (same-row PAID vs REFUND slicing, $param substitution, list expansion) and round-trips XML <condition>', () => {
    const rawOrders = [
      { dept: 'North', status: 'PAID', amount: 300, tag: 'VIP-A' },
      { dept: 'North', status: 'REFUND', amount: 50, tag: 'STD' },
      { dept: 'South', status: 'PAID', amount: 500, tag: 'VIP-B' },
      { dept: 'South', status: 'REFUND', amount: 80, tag: 'VIP-C' },
    ];

    const directFiltered = filterDatasetItemsByCellConditions(
      rawOrders,
      [
        { property: 'status', operator: '==', value: '$param.targetStatus' },
        { property: 'tag', operator: 'contains', value: 'VIP', join: 'and' },
      ],
      { targetStatus: 'PAID' }
    );
    expect(directFiltered).toHaveLength(2);

    const wb: IWorkbookData = {
      id: 'wb-cell-filter',
      name: 'Cell Filter Report',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Orders',
          rowCount: 15,
          columnCount: 8,
          cellData: {
            0: {
              0: { v: 'Region', t: CellValueType.STRING },
              1: { v: 'Paid Amount', t: CellValueType.STRING },
              2: { v: 'Refund Amount', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: '#{orders.dept}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', group: true } },
              },
              1: {
                v: '#{orders.sum(amount)}',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    leftParentCell: 'A2',
                    cellFilterConditions: [
                      { id: 'c_paid', property: 'status', operator: '==', value: 'PAID' },
                    ],
                  },
                },
              },
              2: {
                v: '#{orders.sum(amount)}',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    leftParentCell: 'A2',
                    cellFilterConditions: [
                      {
                        id: 'c_refund',
                        property: 'status',
                        operator: '==',
                        value: '$param.refundStatus',
                      },
                    ],
                  },
                },
              },
            },
          },
        },
      },
    };

    const compiled = compileWorkbookWithDataset(wb, {
      orders: rawOrders,
      params: { refundStatus: 'REFUND' },
    });
    const cells = compiled.sheets.s1.cellData!;
    expect(cells[1]?.[0]?.v).toBe('North');
    expect(cells[1]?.[1]?.v).toBe(300);
    expect(cells[1]?.[2]?.v).toBe(50);
    expect(cells[2]?.[0]?.v).toBe('South');
    expect(cells[2]?.[1]?.v).toBe(500);
    expect(cells[2]?.[2]?.v).toBe(80);

    // Bidirectional XML <dataset-value><condition .../></dataset-value> round-trip
    const xml = exportWorkbookToXmlReportTemplate(wb);
    expect(xml).toContain('<condition ');
    expect(xml).toContain('property="status"');
    expect(xml).toContain('value="$param.refundStatus"');

    const reimported = importXmlReportTemplateToWorkbook(xml);
    const reSheet = reimported.workbookData.sheets?.sheet1 ?? Object.values(reimported.workbookData.sheets ?? {})[0];
    const condPaid = getCellYudaoMeta(reSheet?.cellData?.[1]?.[1])?.cellFilterConditions;
    const condRefund = getCellYudaoMeta(reSheet?.cellData?.[1]?.[2])?.cellFilterConditions;
    expect(condPaid).toEqual([
      expect.objectContaining({ property: 'status', operator: '==', value: 'PAID' }),
    ]);
    expect(condRefund).toEqual([
      expect.objectContaining({
        property: 'status',
        operator: '==',
        value: '$param.refundStatus',
      }),
    ]);
  });

  it('3) supports newspaper multi-column print (multiColumnCount + columnMarginPt), fixedRowsPerPage (fixrows), and per-group padBlankRowsToMultipleOf across PDF, HTML, and XML', () => {
    // Part A: Per-group `padBlankRowsToMultipleOf: 4` + `pageBreakAfterGroup: true`
    const groupPadTpl: IWorkbookData = {
      id: 'wb-group-pad',
      name: 'Group Blank Padding',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Invoices',
          rowCount: 30,
          columnCount: 5,
          cellData: {
            0: {
              0: { v: 'Group', t: CellValueType.STRING },
              1: { v: 'Item', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: '#{lines.groupName}',
                t: CellValueType.STRING,
                s: {
                  bd: {
                    t: { s: 1, cl: { rgb: '#31363F' } },
                    b: { s: 1, cl: { rgb: '#31363F' } },
                    l: { s: 1, cl: { rgb: '#31363F' } },
                    r: { s: 1, cl: { rgb: '#31363F' } },
                  },
                },
                custom: {
                  yudaoMeta: {
                    expand: 'v',
                    group: true,
                    padBlankRowsToMultipleOf: 4,
                  },
                },
              },
              1: {
                v: '#{lines.itemName}',
                t: CellValueType.STRING,
                s: {
                  bd: {
                    t: { s: 1, cl: { rgb: '#31363F' } },
                    b: { s: 1, cl: { rgb: '#31363F' } },
                    l: { s: 1, cl: { rgb: '#31363F' } },
                    r: { s: 1, cl: { rgb: '#31363F' } },
                  },
                },
                custom: { yudaoMeta: { leftParentCell: 'A2' } },
              },
            },
          },
        },
      },
    };

    const groupPadCompiled = compileWorkbookWithDataset(
      groupPadTpl,
      {
        lines: [
          // Group A: 2 items -> padded to 4 rows (rows 1..4)
          { groupName: 'Dept-A', itemName: 'A-1' },
          { groupName: 'Dept-A', itemName: 'A-2' },
          // Group B: 5 items -> padded to 8 rows (rows 5..12)
          { groupName: 'Dept-B', itemName: 'B-1' },
          { groupName: 'Dept-B', itemName: 'B-2' },
          { groupName: 'Dept-B', itemName: 'B-3' },
          { groupName: 'Dept-B', itemName: 'B-4' },
          { groupName: 'Dept-B', itemName: 'B-5' },
        ],
      },
      {
        printConfig: { pageBreakAfterGroup: true, repeatHeaderRow: 1 },
      }
    );

    const padSheet = groupPadCompiled.sheets.s1;
    // 1 header row + 4 rows (Dept-A) + 8 rows (Dept-B) = 13 rows total (indices 0..12)
    expect(padSheet.cellData?.[1]?.[1]?.v).toBe('A-1');
    expect(padSheet.cellData?.[2]?.[1]?.v).toBe('A-2');
    expect(padSheet.cellData?.[3]?.[1]?.v).toBe('');
    expect(padSheet.cellData?.[4]?.[1]?.v).toBe('');
    expect((padSheet.rowData?.[4] as Record<string, unknown> | undefined)?.yudaoGroupEnd).toBe(true);
    expect(padSheet.cellData?.[5]?.[1]?.v).toBe('B-1');
    expect(padSheet.cellData?.[12]?.[1]?.v).toBe('');

    const groupHtml = exportSheetPrintHtml(groupPadCompiled, {
      printConfig: { pageBreakAfterGroup: true, repeatHeaderRow: 1 },
    });
    expect((groupHtml.match(/class="yudao-print-page"/g) ?? []).length).toBe(2);

    // Part B: Newspaper 2-column print (`multiColumnCount: 2`, `columnMarginPt: 18`, `fixedRowsPerPage: 3`)
    const catalogRows: Record<number, Record<number, any>> = {
      0: {
        0: { v: 'Code', t: CellValueType.STRING },
        1: { v: 'Price', t: CellValueType.STRING },
      },
    };
    for (let i = 1; i <= 10; i++) {
      catalogRows[i] = {
        0: { v: `SKU-${String(i).padStart(2, '0')}`, t: CellValueType.STRING },
        1: { v: i * 10, t: CellValueType.NUMBER },
      };
    }
    const catalogWb: IWorkbookData = {
      id: 'wb-newspaper',
      name: 'Catalog Print',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Catalog',
          rowCount: 15,
          columnCount: 4,
          cellData: catalogRows,
        },
      },
    };

    const newspaperCfg = {
      paperOrientation: 'A4_PORTRAIT' as const,
      repeatHeaderRow: 1,
      multiColumnCount: 2 as const,
      columnMarginPt: 18,
      fixedRowsPerPage: 3,
      showGridlines: true,
      headerTitle: 'Catalog',
      showPageFooter: true,
    };

    // 2 newspaper columns * 3 rows/col = 6 data rows per physical page -> 10 data rows = 2 physical pages
    const newsHtml = exportSheetPrintHtml(catalogWb, { printConfig: newspaperCfg });
    expect((newsHtml.match(/class="yudao-print-page"/g) ?? []).length).toBe(2);
    expect(newsHtml).toContain('yudao-newspaper-grid');
    expect(newsHtml).toContain('SKU-01');
    expect(newsHtml).toContain('SKU-10');

    const newsPdf = exportWorkbookToPdfBytes(catalogWb, { printConfig: newspaperCfg });
    expect(countPdfPages(newsPdf)).toBe(2);

    // Part C: XML round-trip for `column-margin`, `paging-mode="fixrows"`, and `fixrows`
    const xmlStr = exportWorkbookToXmlReportTemplate(catalogWb, {
      printConfig: newspaperCfg,
    });
    expect(xmlStr).toContain('paging-mode="fixrows"');
    expect(xmlStr).toContain('fixrows="3"');
    expect(xmlStr).toContain('column-enabled="true"');
    expect(xmlStr).toContain('column-count="2"');
    expect(xmlStr).toContain('column-margin="18"');

    const xmlImported = importXmlReportTemplateToWorkbook(xmlStr);
    expect(xmlImported.metadata.printConfig?.fixedRowsPerPage).toBe(3);
    expect(xmlImported.metadata.printConfig?.multiColumnCount).toBe(2);
    expect(xmlImported.metadata.printConfig?.columnMarginPt).toBe(18);
  });

  it('4) renders conditional formatting visuals (dataBar, 3-stop colorScale, iconSet with reverse & showValue) across evaluator, HTML, PDF, and .xlsx', async () => {
    const cfWb: IWorkbookData = {
      id: 'wb-cf-visuals',
      name: 'CF Visuals',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      resources: [
        {
          name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
          data: JSON.stringify({
            s1: [
              {
                cfId: 'cf_icon_5q',
                ranges: [{ startRow: 1, endRow: 3, startColumn: 2, endColumn: 2 }],
                rule: {
                  type: 'iconSet',
                  iconType: '5Quarters',
                  reverse: true,
                  isShowValue: false,
                },
              },
            ],
          }),
        },
        {
          name: 'YUDAO_SHEET_TEMPLATE_META',
          data: JSON.stringify({
            conditionalRules: {
              s1: [
                {
                  id: 'cf_bar',
                  range: 'A2:A4',
                  priority: 1,
                  ruleType: 'dataBar',
                  dataBar: { color: '#2C53F1', showValue: true },
                },
                {
                  id: 'cf_scale3',
                  range: 'B2:B4',
                  priority: 2,
                  ruleType: 'colorScale',
                  colorScale: {
                    minColor: '#EF4444',
                    midColor: '#FBBF24',
                    maxColor: '#10B981',
                  },
                },
              ],
            },
          }),
        },
      ],
      sheets: {
        s1: {
          id: 's1',
          name: 'Metrics',
          rowCount: 8,
          columnCount: 5,
          cellData: {
            0: {
              0: { v: 'Bar', t: CellValueType.STRING },
              1: { v: 'Scale', t: CellValueType.STRING },
              2: { v: 'IconOnly', t: CellValueType.STRING },
            },
            1: {
              0: { v: 25, t: CellValueType.NUMBER },
              1: { v: 0, t: CellValueType.NUMBER },
              2: { v: 10, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 50, t: CellValueType.NUMBER },
              1: { v: 50, t: CellValueType.NUMBER },
              2: { v: 50, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: 100, t: CellValueType.NUMBER },
              1: { v: 100, t: CellValueType.NUMBER },
              2: { v: 999, t: CellValueType.NUMBER },
            },
          },
        },
      },
    };

    const visuals = evaluateWorksheetConditionalVisuals(cfWb, 's1');
    expect(visuals.get('1_0')?.dataBar?.ratio).toBeCloseTo(0, 3);
    expect(visuals.get('2_0')?.dataBar?.ratio).toBeCloseTo(1 / 3, 2);
    expect(visuals.get('3_0')?.dataBar?.ratio).toBeCloseTo(1, 3);

    expect(visuals.get('1_1')?.colorScaleBg?.toLowerCase()).toBe('#ef4444');
    expect(visuals.get('2_1')?.colorScaleBg?.toLowerCase()).toBe('#fbbf24');
    expect(visuals.get('3_1')?.colorScaleBg?.toLowerCase()).toBe('#10b981');

    // `reverse: true` + `isShowValue: false` on 5Quarters: min value gets full circle (`quarter4`), max gets empty (`quarter0`), value hidden!
    expect(visuals.get('1_2')?.icon?.shape).toBe('quarter4');
    expect(visuals.get('3_2')?.icon?.shape).toBe('quarter0');
    expect(visuals.get('3_2')?.hideValue).toBe(true);

    const html = exportSheetPrintHtml(cfWb);
    expect(html).toContain('yudao-cf-databar');
    expect(html).toContain('yudao-cf-icon');
    expect(html).toContain('#fbbf24');
    expect(html).not.toContain('>999<');

    const pdf = exportWorkbookToPdfBytes(cfWb);
    const pdfLatin = new TextDecoder('latin1').decode(pdf);
    expect(pdfLatin.startsWith('%PDF-1.4')).toBe(true);
    expect(pdfLatin).toContain('re f');

    // XLSX `<cfRule type="iconSet">` export & re-import round-trip
    const xlsxBytes = exportXlsxBytes(cfWb);
    const zipTextEntries = extractStoreZipEntries(xlsxBytes);
    expect(zipTextEntries['xl/worksheets/sheet1.xml']).toContain('<iconSet');
    expect(zipTextEntries['xl/worksheets/sheet1.xml']).toContain('5Quarters');
    expect(zipTextEntries['xl/worksheets/sheet1.xml']).toContain('showValue="0"');

    const reimported = await parseXlsxBytesWithReport(xlsxBytes);
    const reVisuals = evaluateWorksheetConditionalVisuals(
      reimported.workbookData as IWorkbookData,
      reimported.workbookData.sheetOrder?.[0] ?? 'sheet1'
    );
    expect(reVisuals.get('3_2')?.icon?.iconSet).toBe('5Quarters');
    expect(reVisuals.get('3_2')?.hideValue).toBe(true);
  });

  it('5) renders rich cell types (progress, rate, tag) and QR center logo (qrLogoDataUrl with ECC-H auto-upgrade) across SVG, PNG, HTML, PDF, XLSX, and DOCX', () => {
    // Verify QR center logo quiet-zone safety & ECC-H auto-upgrade
    const qrMatrix = encodeQrCodeMatrix('https://iocoder.cn/verify/9001', 'H');
    const quietBox = computeQrCenterLogoQuietBox(qrMatrix.size, 0.22);
    expect(quietBox.start).toBeGreaterThanOrEqual(8);
    expect(quietBox.start + quietBox.span).toBeLessThanOrEqual(qrMatrix.size - 8);

    const cleared = applyQrCenterLogoQuietZone(qrMatrix.modules, qrMatrix.size, 0.22);
    for (let r = quietBox.start; r < quietBox.start + quietBox.span; r++) {
      for (let c = quietBox.start; c < quietBox.start + quietBox.span; c++) {
        expect(cleared.modules[r * qrMatrix.size + c]).toBe(0);
      }
    }

    const qrSvg = renderQrCodeSvg('https://iocoder.cn/verify/9001', {
      errorLevel: 'L', // should auto-upgrade to 'H' when logoDataUrl is supplied
      logoDataUrl: SAMPLE_LOGO_DATA_URI,
      logoSizeRatio: 0.22,
    });
    expect(qrSvg).toContain('data-qr-ec="H"');
    expect(qrSvg).toContain('data-qr-logo="true"');

    const qrPng = renderBarcodeOrQrToPngBytes({
      text: 'https://iocoder.cn/verify/9001',
      renderType: 'qrcode',
      qrErrorLevel: 'L',
      qrLogoDataUrl: SAMPLE_LOGO_DATA_URI,
      qrLogoSizeRatio: 0.22,
    });
    expect(qrPng.bytes[0]).toBe(0x89);
    expect(qrPng.bytes[1]).toBe(0x50);

    const richWb: IWorkbookData = {
      id: 'wb-rich-cells',
      name: 'Rich Cells Report',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'RichSheet',
          rowCount: 6,
          columnCount: 5,
          rowData: {
            1: { h: 48 },
          },
          cellData: {
            0: {
              0: { v: 'Progress', t: CellValueType.STRING },
              1: { v: 'Rating', t: CellValueType.STRING },
              2: { v: 'Status', t: CellValueType.STRING },
              3: { v: 'LogoQR', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: 78,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    renderType: 'progress',
                    progressColor: '#2C53F1',
                    progressTrackColor: '#EEEFF1',
                    progressShowText: true,
                  },
                },
              },
              1: {
                v: 4,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    renderType: 'rate',
                    rateMax: 5,
                    rateColor: '#F59E0B',
                  },
                },
              },
              2: {
                v: '已核验',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    renderType: 'tag',
                    tagColor: '#16A34A',
                  },
                },
              },
              3: {
                v: 'https://iocoder.cn/verify/9001',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: {
                    renderType: 'qrcode',
                    qrLogoDataUrl: SAMPLE_LOGO_DATA_URI,
                    qrLogoSizeRatio: 0.22,
                  },
                },
              },
            },
          },
        },
      },
    };

    const html = exportSheetPrintHtml(richWb);
    expect(html).toContain('data-rich-render="progress"');
    expect(html).toContain('78%');
    expect(html).toContain('data-rich-render="rate"');
    expect(html).toContain('<polygon');
    expect(html).toContain('data-rich-render="tag"');
    expect(html).toContain('已核验');
    expect(html).toContain('data-qr-logo="true"');

    const pdfBytes = exportWorkbookToPdfBytes(richWb);
    const pdfStr = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfStr).toContain('/Subtype /Image');
    expect(pdfStr).toContain('Do');

    const xlsxBytes = exportXlsxBytes(richWb);
    const xlsxBin = extractStoreZipBinaryEntries(xlsxBytes);
    const mediaKeys = Object.keys(xlsxBin).filter((k) => k.startsWith('xl/media/'));
    expect(mediaKeys.length).toBeGreaterThanOrEqual(4);

    const docxBytes = exportSheetToDocxBytes(richWb);
    const docxText = extractStoreZipEntries(docxBytes);
    const docxBin = extractStoreZipBinaryEntries(docxBytes);
    expect(docxText['word/document.xml']).toContain('<w:drawing>');
    expect(Object.keys(docxBin).filter((k) => k.startsWith('word/media/')).length).toBeGreaterThanOrEqual(3);
  });

  it('6) emits interactive sticky freeze panes in Print HTML and expands 3-slot header/footer macros (&P, &N, &D, &T, &F, &A, &&, #[PAGE], #[PAGES]) across PDF, HTML, XLSX, and XML', async () => {
    const slots = formatPrintHeaderFooterSlots(
      {
        left: 'Dept R&&D · &D &T',
        center: '&F - &A',
        right: 'Page &P/&N (#[PAGE]/#[PAGES])',
      },
      {
        pageNumber: 2,
        totalPages: 5,
        date: '2026-12-01T09:30:15',
        workbookName: 'QuarterlyLedger',
        sheetName: 'SummaryTab',
      }
    );
    expect(slots.left).toBe('Dept R&D · 2026-12-01 09:30:15');
    expect(slots.center).toBe('QuarterlyLedger - SummaryTab');
    expect(slots.right).toBe('Page 2/5 (2/5)');

    const inlineParsed = formatPrintHeaderFooterSlots('&LLeftSlot&CCenterSlot&RRight &P/&N', {
      pageNumber: 1,
      totalPages: 3,
    });
    expect(inlineParsed).toEqual({
      left: 'LeftSlot',
      center: 'CenterSlot',
      right: 'Right 1/3',
      hasContent: true,
      hasAny: true,
    });

    const freezeWb: IWorkbookData = {
      id: 'wb-freeze-hf',
      name: 'QuarterlyLedger',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'SummaryTab',
          rowCount: 10,
          columnCount: 5,
          freeze: {
            xSplit: 1,
            ySplit: 2,
            startRow: 2,
            startColumn: 1,
          },
          rowData: {
            0: { h: 28 },
            1: { h: 24 },
          },
          columnData: {
            0: { w: 110 },
          },
          cellData: {
            0: { 0: { v: 'Corner0', t: CellValueType.STRING }, 1: { v: 'H1', t: CellValueType.STRING } },
            1: { 0: { v: 'Corner1', t: CellValueType.STRING }, 1: { v: 'H2', t: CellValueType.STRING } },
            2: { 0: { v: 'RowKey', t: CellValueType.STRING }, 1: { v: 1234, t: CellValueType.NUMBER } },
          },
        },
      },
    };

    const printConfig = {
      paperOrientation: 'A4_LANDSCAPE' as const,
      repeatHeaderRow: 2,
      showGridlines: true,
      headerTitle: '',
      headerLeft: 'R&&D · &D',
      headerCenter: '&F / &A',
      headerRight: 'P.&P/&N',
      footerLeft: 'Auditor: System',
      footerCenter: 'Confidential',
      footerRight: '#[PAGE] of #[PAGES]',
      showPageFooter: true,
    };

    const html = exportSheetPrintHtml(freezeWb, { printConfig });
    expect(html).toContain('yudao-sticky-corner');
    expect(html).toContain('yudao-sticky-row');
    expect(html).toContain('yudao-sticky-col');
    expect(html).toContain('top:28px');
    expect(html).toContain('left:0px');
    expect(html).toContain('position: static !important');
    expect(html).toContain('QuarterlyLedger / SummaryTab');
    expect(html).toContain('1 of 1');

    const pdf = exportWorkbookToPdfBytes(freezeWb, { printConfig });
    const pdfText = new TextDecoder('latin1').decode(pdf);
    expect(pdfText).toContain('QuarterlyLedger / SummaryTab');
    expect(pdfText).toContain('1 of 1');

    const xlsx = exportXlsxBytes(freezeWb, undefined, { printConfig });
    const xlsxImported = await parseXlsxBytesWithReport(xlsx);
    const reMeta = (xlsxImported.workbookData as any).__templateMetadata;
    expect(reMeta?.printConfig?.headerCenter).toBe('&F / &A');
    expect(reMeta?.printConfig?.footerRight).toBe('&P of &N');

    const xml = exportWorkbookToXmlReportTemplate(freezeWb, { printConfig });
    expect(xml).toContain('<header ');
    expect(xml).toContain('<footer ');
    const xmlImported = importXmlReportTemplateToWorkbook(xml);
    expect(xmlImported.metadata.printConfig?.headerLeft).toBe('R&&D · &D');
    expect(xmlImported.metadata.printConfig?.footerRight).toBe('#[PAGE] of #[PAGES]');
  });

  it('7) wires cancellable lifecycle event bus & FWorkbook/FUniver print and slicer facade methods with clean disposal', async () => {
    const { univer, univerAPI } = createHeadlessUniver();
    const fWb = univerAPI.createEnterpriseWorkbook(
      {
        id: 'wb-lifecycle',
        name: 'Lifecycle Workbook',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'Main',
            rowCount: 15,
            columnCount: 6,
            cellData: {
              0: { 0: { v: 'Name', t: CellValueType.STRING } },
              1: { 0: { v: '#{items.name}', t: CellValueType.STRING } },
            },
          },
        },
      },
      {
        slicers: [
          {
            id: 'sl_region',
            sheetId: 's1',
            title: 'Region',
            sourceRange: 'A1:B5',
            columnIndex: 0,
            left: 10,
            top: 10,
            width: 160,
            height: 120,
          },
        ],
        timelines: [
          {
            id: 'tl_date',
            sheetId: 's1',
            title: 'Order Date',
            sourceRange: 'A1:B5',
            dateColumnIndex: 1,
            granularity: 'month',
            left: 180,
            top: 10,
            width: 220,
            height: 90,
          },
        ],
      }
    );

    expect(fWb.getSlicerById('sl_region')?.title).toBe('Region');
    expect(fWb.getTimelineById('tl_date')?.granularity).toBe('month');

    // 1. Cancellable `onBeforeSheetCompile`
    const afterCompileSpy = vi.fn();
    const subCancelCompile = fWb.onBeforeSheetCompile((evt) => {
      evt.cancel = true;
    });
    const subAfterCompile = univerAPI.onAfterSheetCompile(afterCompileSpy);

    const cmdSvc = univer.__getInjector().get(ICommandService);
    const canceledExec = cmdSvc.syncExecuteCommand(FillSheetDatasetCommand.id, {
      unitId: fWb.getId(),
      data: { items: [{ name: 'Alpha' }, { name: 'Beta' }] },
    });
    expect(canceledExec).toBe(false);
    expect(fWb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('#{items.name}');
    expect(afterCompileSpy).not.toHaveBeenCalled();

    // Dispose cancel hook -> compilation succeeds and fires `onAfterSheetCompile`
    subCancelCompile.dispose();
    const okExec = cmdSvc.syncExecuteCommand(FillSheetDatasetCommand.id, {
      unitId: fWb.getId(),
      data: { items: [{ name: 'Alpha' }, { name: 'Beta' }] },
    });
    expect(okExec).toBe(true);
    expect(fWb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe('Alpha');
    expect(fWb.save().sheets.s1.cellData?.[2]?.[0]?.v).toBe('Beta');
    expect(afterCompileSpy).toHaveBeenCalledTimes(1);

    // 2. Drill-down & Fill-submitted event hooks
    const drillSpy = vi.fn();
    const fillSubSpy = vi.fn();
    const subDrill = fWb.onSheetDrillDown(drillSpy);
    const subFill = fWb.onSheetFillSubmitted(fillSubSpy);

    const ioSvc = univer.__getInjector().get(ISheetIoService);
    ioSvc.triggerDrillDown({
      unitId: fWb.getId(),
      sheetId: 's1',
      row: 1,
      col: 0,
      cellRef: 'A2',
      cellValue: 'Alpha',
      config: { mode: 'report', target: 'detail_report' },
      rowValues: { name: 'Alpha' },
    });
    await ioSvc.submitFillData(
      { unitId: fWb.getId(), fields: { A2: 'Alpha' }, rows: [{ name: 'Alpha' }] },
      { unitId: fWb.getId() }
    );
    expect(drillSpy).toHaveBeenCalledTimes(1);
    expect(fillSubSpy).toHaveBeenCalledTimes(1);

    subDrill.dispose();
    subFill.dispose();

    // 3. Print dialog lifecycle (`onBeforeSheetPrintOpen`, `onSheetPrintCanceled`, `onSheetPrintConfirmed`, `updatePrintConfig`, `updatePrintRenderConfig`, `print`)
    const cancelPrintSub = fWb.onBeforeSheetPrintOpen((evt) => {
      evt.cancel = true;
    });
    expect(fWb.openPrintDialog()).toBe(false);
    cancelPrintSub.dispose();

    const printCanceledSpy = vi.fn();
    const printConfirmedSpy = vi.fn();
    const subPrintCancel = fWb.onSheetPrintCanceled(printCanceledSpy);
    const subPrintConfirm = fWb.onSheetPrintConfirmed(printConfirmedSpy);

    expect(fWb.openPrintDialog({ fixedRowsPerPage: 10 })).toBe(true);
    fWb.closePrintDialog();
    expect(printCanceledSpy).toHaveBeenCalledTimes(1);

    fWb.updatePrintConfig({ multiColumnCount: 2, columnMarginPt: 14 });
    const renderCfg = fWb.updatePrintRenderConfig({
      watermarkText: 'INTERNAL',
      headerRight: '&P/&N',
    });
    expect(renderCfg.watermarkText).toBe('INTERNAL');
    expect(fWb.getTemplateMetadata().printConfig?.headerRight).toBe('&P/&N');

    const printedHtml = await fWb.print();
    expect(printedHtml).toContain('Alpha');
    expect(printConfirmedSpy).toHaveBeenCalledTimes(1);

    subAfterCompile.dispose();
    subPrintCancel.dispose();
    subPrintConfirm.dispose();
    univer.dispose();
  });

  it('8) parses sheet-qualified ranges cleanly and binds 2D [data-univer-range-text] / [data-univer-range-subscribe] with full handle lifecycle in bindWorkbookToHtml', async () => {
    const known = new Set(['s1', 'Summary']);
    expect(parseHtmlCellBindingSpec('Sheet1!A1:C5')).toMatchObject({
      sheetQualifier: 'Sheet1',
      startRow: 0,
      startColumn: 0,
      endRow: 4,
      endColumn: 2,
      isRange: true,
    });
    expect(parseHtmlBindingSpec('wb1:Summary:B2:D4', known, true)).toMatchObject({
      unitQualifier: 'wb1',
      sheetQualifier: 'Summary',
      startRow: 1,
      startColumn: 1,
      endRow: 3,
      endColumn: 3,
      isRange: true,
    });

    const { univer, univerAPI } = createHeadlessUniver();
    const fWb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-html-bind',
      name: 'HTML Bind Workbook',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Summary',
          rowCount: 20,
          columnCount: 8,
          cellData: {
            0: {
              0: { v: 'Item', t: CellValueType.STRING },
              1: { v: 'Qty', t: CellValueType.STRING },
              2: { v: 'Total', t: CellValueType.STRING },
            },
            1: {
              0: { v: 'Server', t: CellValueType.STRING },
              1: { v: 3, t: CellValueType.NUMBER },
              2: { f: '=B2*100', v: 0, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: 'SumRow', t: CellValueType.STRING },
              1: { f: '=SUM(B2:B2)', v: 0, t: CellValueType.NUMBER },
              2: { f: '=SUM(C2:C2)', v: 0, t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    const makeMockEl = (tagName: string, id: string, attrs: Record<string, string>) => {
      const listeners = new Map<string, Set<(...args: any[]) => void>>();
      return {
        tagName,
        id,
        innerHTML: '',
        textContent: '',
        value: '',
        children: [] as any[],
        getAttribute: (name: string) => attrs[name] ?? null,
        addEventListener: (evt: string, fn: (...args: any[]) => void) => {
          if (!listeners.has(evt)) listeners.set(evt, new Set());
          listeners.get(evt)!.add(fn);
        },
        removeEventListener: (evt: string, fn: (...args: any[]) => void) => {
          listeners.get(evt)?.delete(fn);
        },
        dispatchEvent: (evt: any) => {
          const name = typeof evt === 'string' ? evt : evt?.type;
          for (const fn of listeners.get(name) ?? []) fn(evt);
          return true;
        },
        emitInput: (nextVal: string) => {
          for (const fn of listeners.get('input') ?? []) fn({ target: { value: nextVal } });
        },
      };
    };

    const tableEl = makeMockEl('TABLE', 'rangeTable', {
      'data-univer-range-text': 'Summary!A1:C2',
    });
    const preEl = makeMockEl('PRE', 'rangeTsv', {
      'data-univer-range-text': 'Summary!A1:C2',
    });
    const rangeSubPayloads: any[] = [];
    const subDivEl: any = makeMockEl('DIV', 'rangeSub', {
      'data-univer-range-subscribe': 'Summary!A1:C3',
    });
    subDivEl.onUniverRangeChange = (payload: any) => rangeSubPayloads.push(payload);

    const qtyInputEl = makeMockEl('INPUT', 'qtyInput', {
      'data-univer-cell-model': 'Summary!B2',
    });
    const container = {
      tagName: 'DIV',
      children: [tableEl, preEl, subDivEl, qtyInputEl],
      getAttribute: () => null,
    };

    const handle = bindWorkbookToHtml(fWb, container as unknown as HTMLElement);

    // 1. Initial 2D `<table>` (`<tbody><tr><td>`) & `<pre>` TSV hydration + `[data-univer-range-subscribe]`
    expect(tableEl.innerHTML).toBe(
      '<tbody><tr><td>Item</td><td>Qty</td><td>Total</td></tr><tr><td>Server</td><td>3</td><td>300</td></tr></tbody>'
    );
    expect(preEl.textContent).toBe('Item\tQty\tTotal\nServer\t3\t300');
    expect(rangeSubPayloads.at(-1)).toMatchObject({
      rows: 3,
      cols: 3,
      displayValues: [
        ['Item', 'Qty', 'Total'],
        ['Server', '3', '300'],
        ['SumRow', '3', '300'],
      ],
    });

    // 2. `getCellState`, `getRangeState`, `setCellValue`, `subscribeCellById`, `subscribeRangeById`
    const cellEvents: string[] = [];
    const rangeEvents: number[] = [];
    const cellSub = handle.subscribeCellById('Summary!C2', (st) => cellEvents.push(st.displayValue));
    const rngSub = handle.subscribeRangeById('rangeSub', (st) => rangeEvents.push(st.rows));
    expect(cellEvents).toEqual(['300']);
    expect(rangeEvents).toEqual([3]);

    handle.setCellValue('Summary!B2', 5);
    expect(handle.getCellState('Summary!C2').value).toBe(500);
    expect(cellEvents.at(-1)).toBe('500');
    expect(tableEl.innerHTML).toContain('<td>500</td>');

    // 3. `prepareToLeave` / `isPaused` / `flush` / `resume`
    await handle.prepareToLeave();
    expect(handle.isPaused()).toBe(true);
    qtyInputEl.value = '7';
    qtyInputEl.emitInput('7');
    // Paused -> workbook not yet mutated until flush/resume
    expect(handle.getCellState('Summary!B2').value).toBe(5);

    handle.resume();
    await handle.flush();
    expect(handle.isPaused()).toBe(false);
    expect(handle.getCellState('Summary!B2').value).toBe(7);
    expect(handle.getCellState('Summary!C2').value).toBe(700);

    // 4. `insertRowsWithValues` shifts formulas & updates range state
    handle.insertRowsWithValues('Summary', 2, [['Switch', 4, '=B3*100']]);
    const expandedRange = handle.getRangeState('Summary!A1:C4');
    expect(expandedRange.displayValues).toEqual([
      ['Item', 'Qty', 'Total'],
      ['Server', '7', '700'],
      ['Switch', '4', '400'],
      ['SumRow', '11', '1100'],
    ]);

    cellSub.dispose();
    rngSub.dispose();
    handle.dispose();
    univer.dispose();
  });
});
