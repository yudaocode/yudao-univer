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
import {
  ClearSelectionContentCommand,
  SetRangeValuesCommand,
  UniverSheetsPlugin,
} from '@univerjs/sheets';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  compileWorkbookChunkedAsync,
  compileWorkbookWithDataset,
  expandTreeDatasetRows,
  exportWorkbookToPdfBytes,
  exportXlsxBytes,
  extractSheetFillChangeset,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  importExcelIntoFillWorkbook,
  inspectWorkbookExportCapabilities,
  ISheetIoService,
  ISheetTemplateService,
  paginateWorkbookSnapshot,
  parseXlsxBytesWithReport,
  renderIndustrialBarcodeDataUri,
  renderIndustrialBarcodeSvg,
  ToggleSheetTreeNodeCommand,
  UniverSheetsExtPlugin,
} from '../index';

// Valid 1x1 red PNG in base64
const SAMPLE_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const SAMPLE_PNG_DATA_URI = `data:image/png;base64,${SAMPLE_PNG_BASE64}`;

function createHeadlessUniver(config?: ConstructorParameters<typeof UniverSheetsExtPlugin>[0]) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin, config);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('@yudaocode/univer-sheets v1.6.202 enterprise enhancements', () => {
  it('1) round-trips browser .xlsx <dataValidations>, <conditionalFormatting> (<dxfs>), and floating images (xl/drawings + xl/media) with zero false warnings', async () => {
    const sourceWorkbook: IWorkbookData = {
      id: 'wb-xlsx-full',
      name: 'Full Fidelity XLSX',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      resources: [
        {
          name: 'SHEET_DATA_VALIDATION_PLUGIN',
          data: JSON.stringify({
            s1: [
              {
                uid: 'dv_list',
                type: 'list',
                formula1: '待审,已通过,已驳回',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 0, endColumn: 0 }],
                errorStyle: 'stop',
                showErrorMessage: true,
                errorTitle: '状态非法',
                error: '只能从下拉列表选择审批状态',
                showInputMessage: true,
                promptTitle: '审批状态',
                prompt: '请选择状态',
              },
              {
                uid: 'dv_whole',
                type: 'whole',
                operator: 'between',
                formula1: '1',
                formula2: '999',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 1, endColumn: 1 }],
              },
              {
                uid: 'dv_custom',
                type: 'custom',
                formula1: '=C2>0',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 2, endColumn: 2 }],
              },
            ],
          }),
        },
        {
          name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
          data: JSON.stringify({
            s1: [
              {
                cfId: 'cf_cellIs',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 2, endColumn: 2 }],
                stopIfTrue: true,
                rule: {
                  type: 'cellIs',
                  operator: 'greaterThan',
                  formula1: '1000',
                  style: {
                    bl: 1,
                    it: 1,
                    cl: { rgb: '#dc2626' },
                    bg: { rgb: '#fee2e2' },
                  },
                },
              },
              {
                cfId: 'cf_text',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 0, endColumn: 0 }],
                rule: {
                  type: 'containsText',
                  text: '已驳回',
                  style: { cl: { rgb: '#b91c1c' }, bg: { rgb: '#fef2f2' } },
                },
              },
              {
                cfId: 'cf_expr',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 3, endColumn: 3 }],
                rule: {
                  type: 'expression',
                  formula: '=B2>500',
                  style: { bg: { rgb: '#dbeafe' } },
                },
              },
              {
                cfId: 'cf_scale',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 4, endColumn: 4 }],
                rule: {
                  type: 'colorScale',
                  config: [
                    { index: 0, value: { type: 'min' }, color: '#f87171' },
                    { index: 1, value: { type: 'max' }, color: '#34d399' },
                  ],
                },
              },
              {
                cfId: 'cf_bar',
                ranges: [{ startRow: 1, endRow: 10, startColumn: 5, endColumn: 5 }],
                rule: {
                  type: 'dataBar',
                  config: {
                    min: { type: 'min' },
                    max: { type: 'max' },
                    positiveColor: '#3b82f6',
                    isShowValue: true,
                  },
                },
              },
            ],
          }),
        },
        {
          name: 'SHEET_DRAWING_PLUGIN',
          data: JSON.stringify({
            s1: {
              data: {
                logo_1: {
                  drawingId: 'logo_1',
                  drawingType: 0,
                  imageSourceType: 'BASE64',
                  source: SAMPLE_PNG_DATA_URI,
                  sheetTransform: {
                    from: { column: 1, columnOffset: 4, row: 2, rowOffset: 6 },
                    to: { column: 3, columnOffset: 10, row: 6, rowOffset: 12 },
                  },
                  transform: { width: 180, height: 90 },
                },
              },
              order: ['logo_1'],
            },
          }),
        },
      ],
      sheets: {
        s1: {
          id: 's1',
          name: '全保真工作表',
          rowCount: 30,
          columnCount: 12,
          cellData: {
            0: { 0: { v: '状态' }, 1: { v: '数量' }, 2: { v: '金额' } },
            1: { 0: { v: '已通过' }, 1: { v: 12 }, 2: { v: 1580 } },
          },
        },
      },
    };

    // Capabilities check: accurate counts and ZERO browser degradation warnings (since chartCount === 0)
    const cap = inspectWorkbookExportCapabilities(sourceWorkbook);
    expect(cap.drawingImageCount).toBe(1);
    expect(cap.conditionalFormatCount).toBe(5);
    expect(cap.dataValidationCount).toBe(3);
    expect(cap.chartCount).toBe(0);
    expect(cap.warnings).toEqual([]);

    const xlsxBytes = exportXlsxBytes(sourceWorkbook);
    const rawZipAscii = new TextDecoder('latin1').decode(xlsxBytes);
    expect(rawZipAscii).toContain('xl/drawings/drawing1.xml');
    expect(rawZipAscii).toContain('xl/media/image1.png');
    expect(rawZipAscii).toContain('<dataValidations count="3">');
    expect(rawZipAscii).toContain('<conditionalFormatting ');
    expect(rawZipAscii).toContain('<dxfs count="3">');

    // Parse back and verify 0 warnings + full resource fidelity
    const imported = await parseXlsxBytesWithReport(xlsxBytes, 'Roundtrip');
    expect(imported.warnings).toEqual([]);

    const resources = imported.workbookData.resources ?? [];
    const dvRes = JSON.parse(
      resources.find((r) => r.name === 'SHEET_DATA_VALIDATION_PLUGIN')!.data
    );
    const cfRes = JSON.parse(
      resources.find((r) => r.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN')!.data
    );
    const drRes = JSON.parse(resources.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data);

    const dvRules = dvRes['sheet-1'];
    expect(dvRules).toHaveLength(3);
    expect(dvRules[0]).toMatchObject({
      type: 'list',
      formula1: '待审,已通过,已驳回',
      errorStyle: 'stop',
      errorTitle: '状态非法',
      error: '只能从下拉列表选择审批状态',
      promptTitle: '审批状态',
      prompt: '请选择状态',
    });
    expect(dvRules[1]).toMatchObject({
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '999',
    });
    expect(dvRules[2]).toMatchObject({
      type: 'custom',
      formula1: '=C2>0',
    });

    const cfRules = cfRes['sheet-1'];
    expect(cfRules).toHaveLength(5);
    expect(cfRules[0].rule).toMatchObject({
      type: 'cellIs',
      operator: 'greaterThan',
      value: 1000,
      style: {
        bl: 1,
        it: 1,
        cl: { rgb: '#dc2626' },
        bg: { rgb: '#fee2e2' },
      },
    });
    expect(cfRules[1].rule).toMatchObject({ type: 'containsText', text: '已驳回' });
    expect(cfRules[2].rule).toMatchObject({ type: 'expression', formula: '=B2>500' });
    expect(cfRules[3].rule.type).toBe('colorScale');
    expect(cfRules[4].rule).toMatchObject({
      type: 'dataBar',
      config: { positiveColor: '#3b82f6' },
    });

    const restoredImg = drRes['sheet-1'].data.logo_1;
    expect(restoredImg.source).toBe(SAMPLE_PNG_DATA_URI);
    expect(restoredImg.sheetTransform.from).toMatchObject({
      column: 1,
      columnOffset: 4,
      row: 2,
      rowOffset: 6,
    });
    expect(restoredImg.sheetTransform.to).toMatchObject({
      column: 3,
      columnOffset: 10,
      row: 6,
      rowOffset: 12,
    });
  });

  it('2) supports multi-level leftParentCell/topParentCell nested expansion & collapsible tree report + ToggleSheetTreeNodeCommand', () => {
    // 2a. Depth-first tree ordering
    const treeOrdered = expandTreeDatasetRows(
      [
        { id: 'c1', pid: 'p1', name: '子部门A1' },
        { id: 'root', pid: '', name: '集团总部' },
        { id: 'p1', pid: 'root', name: '研发中心' },
        { id: 'p2', pid: 'root', name: '营销中心' },
      ],
      { enabled: true, idField: 'id', parentIdField: 'pid' }
    );
    expect(treeOrdered.map((r) => [r.id, r.level, r.hasChildren, r.parentRowOffset])).toEqual([
      ['root', 0, true, null],
      ['p1', 1, true, 0],
      ['c1', 2, false, 1],
      ['p2', 1, false, 0],
    ]);

    // 2b. Multi-level `leftParentCell` (`Region -> Province -> Store -> Detail`) + `topParentCell` cross-tab
    const nestedSnap: IWorkbookData = {
      id: 'wb-nested',
      name: 'Multi-Level Nested',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '多级父子格',
          rowCount: 30,
          columnCount: 15,
          cellData: {
            0: {
              0: { v: '大区' },
              1: { v: '省份' },
              2: { v: '门店' },
              3: {
                v: '${#periods.quarter}',
                custom: { yudaoMeta: { expand: 'h', group: true } },
              },
            },
            1: {
              0: { v: '' },
              1: { v: '' },
              2: { v: '' },
              3: {
                v: '${#periods.month}',
                custom: { yudaoMeta: { expand: 'h', topParentCell: 'D1' } },
              },
            },
            2: {
              0: {
                v: '${#sales.region}',
                custom: { yudaoMeta: { expand: 'v', group: true } },
              },
              1: {
                v: '${#sales.province}',
                custom: { yudaoMeta: { expand: 'v', group: true, leftParentCell: 'A3' } },
              },
              2: {
                v: '${#sales.store}',
                custom: { yudaoMeta: { expand: 'v', leftParentCell: 'B3' } },
              },
              3: { v: '${#sales.amount}' },
            },
          },
        },
      },
    };

    const compiledNested = compileWorkbookWithDataset(nestedSnap, {
      periods: [
        { quarter: 'Q1', month: '1月' },
        { quarter: 'Q2', month: '4月' },
        { quarter: 'Q1', month: '2月' },
      ],
      // Intentionally interleaved unsorted records AND identical store/province name check across regions
      sales: [
        { region: '华东', province: '浙江', store: '杭州一店', amount: 100 },
        { region: '华南', province: '广东', store: '旗舰店', amount: 300 },
        { region: '华东', province: '江苏', store: '旗舰店', amount: 200 },
        { region: '华东', province: '浙江', store: '宁波二店', amount: 150 },
      ],
    });

    const ns = compiledNested.sheets.s1;
    // `topParentCell` grouped Q1 columns together (`D1:E1` merged) before Q2 (`F1`)
    expect(ns.cellData?.[0]?.[3]?.v).toBe('Q1');
    expect(ns.cellData?.[1]?.[3]?.v).toBe('1月');
    expect(ns.cellData?.[1]?.[4]?.v).toBe('2月');
    expect(ns.cellData?.[0]?.[5]?.v).toBe('Q2');
    expect(
      ns.mergeData?.some(
        (m) => m.startRow === 0 && m.endRow === 0 && m.startColumn === 3 && m.endColumn === 4
      )
    ).toBe(true);

    // `leftParentCell` hierarchically grouped all 3 华东 rows (rows 2..4: 浙江 x2, 江苏 x1), then 华南 (row 5)
    expect(ns.cellData?.[2]?.[0]?.v).toBe('华东');
    expect(ns.cellData?.[2]?.[1]?.v).toBe('浙江');
    expect(ns.cellData?.[2]?.[2]?.v).toBe('杭州一店');
    expect(ns.cellData?.[3]?.[2]?.v).toBe('宁波二店');
    expect(ns.cellData?.[4]?.[1]?.v).toBe('江苏');
    expect(ns.cellData?.[4]?.[2]?.v).toBe('旗舰店');
    expect(ns.cellData?.[5]?.[0]?.v).toBe('华南');
    expect(ns.cellData?.[5]?.[2]?.v).toBe('旗舰店');
    // Region 华东 merged rows 2..4, Province 浙江 merged rows 2..3
    expect(
      ns.mergeData?.some((m) => m.startColumn === 0 && m.startRow === 2 && m.endRow === 4)
    ).toBe(true);
    expect(
      ns.mergeData?.some((m) => m.startColumn === 1 && m.startRow === 2 && m.endRow === 3)
    ).toBe(true);

    // 2c. Collapsible Tree Report + `ToggleSheetTreeNodeCommand` (`sheets.command.toggle-tree-node`)
    expect(ToggleSheetTreeNodeCommand.id).toBe('sheets.command.toggle-tree-node');
    const { univer, univerAPI } = createHeadlessUniver();
    const wbTree = univerAPI.createEnterpriseWorkbook({
      id: 'wb-tree',
      name: 'Org Tree',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['t1'],
      sheets: {
        t1: {
          id: 't1',
          name: '组织架构树',
          rowCount: 20,
          columnCount: 6,
          cellData: {
            0: { 0: { v: '部门名称' }, 1: { v: '预算' } },
            1: {
              0: {
                v: '${#orgs.name}',
                custom: {
                  yudaoMeta: {
                    expand: 'v',
                    treeConfig: {
                      enabled: true,
                      idField: 'id',
                      parentIdField: 'parentId',
                      indentSpaces: 2,
                      defaultCollapsed: false,
                    },
                  },
                },
              },
              1: { v: '${#orgs.budget}' },
            },
          },
        },
      },
    });

    wbTree.fillDataset({
      orgs: [
        { id: '1', parentId: '', name: '集团总公司', budget: 1000 },
        { id: '2', parentId: '1', name: '技术研发部', budget: 600 },
        { id: '3', parentId: '2', name: 'AI平台组', budget: 350 },
        { id: '4', parentId: '1', name: '财务管理部', budget: 200 },
      ],
    });

    let treeSheet = wbTree.save().sheets.t1;
    expect(treeSheet.cellData?.[1]?.[0]?.v).toBe('集团总公司');
    expect(treeSheet.cellData?.[2]?.[0]?.v).toBe('  技术研发部');
    expect(treeSheet.cellData?.[3]?.[0]?.v).toBe('    AI平台组');
    expect((treeSheet.cellData?.[1]?.[0]?.custom as any)?.yudaoTreeLevel).toBe(0);
    expect((treeSheet.cellData?.[1]?.[0]?.custom as any)?.yudaoTreeHasChildren).toBe(true);
    expect((treeSheet.cellData?.[3]?.[0]?.custom as any)?.yudaoTreeLevel).toBe(2);

    // Collapse node at row 2 ('技术研发部' level 1) -> hides row 3 ('AI平台组' level 2), keeps row 4 ('财务管理部' level 1) visible!
    expect(wbTree.toggleTreeNode(2, 't1')).toBe(true);
    treeSheet = wbTree.save().sheets.t1;
    expect(treeSheet.rowData?.[3]?.hd).toBe(1);
    expect(treeSheet.rowData?.[4]?.hd ?? 0).toBe(0);

    // Collapse root at row 1 ('集团总公司' level 0) -> hides rows 2, 3, 4
    expect(wbTree.toggleTreeNode(1, 't1')).toBe(true);
    treeSheet = wbTree.save().sheets.t1;
    expect(treeSheet.rowData?.[2]?.hd).toBe(1);
    expect(treeSheet.rowData?.[3]?.hd).toBe(1);
    expect(treeSheet.rowData?.[4]?.hd).toBe(1);

    // Expand root at row 1 -> shows rows 2 & 4, while row 3 stays hidden because row 2 is still collapsed!
    expect(wbTree.toggleTreeNode(1, 't1')).toBe(true);
    treeSheet = wbTree.save().sheets.t1;
    expect(treeSheet.rowData?.[2]?.hd).toBe(0);
    expect(treeSheet.rowData?.[3]?.hd).toBe(1);
    expect(treeSheet.rowData?.[4]?.hd).toBe(0);

    univer.dispose();
  });

  it('3) supports dynamic row-based fill (insertFillRow, deleteFillRow, undo/redo, getFillChangeset, and importExcelIntoFillWorkbook)', async () => {
    const { univer, univerAPI } = createHeadlessUniver();
    const wbFill = univerAPI.createEnterpriseWorkbook({
      id: 'wb-fill-dyn',
      name: 'Dynamic Fill',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['f1'],
      sheets: {
        f1: {
          id: 'f1',
          name: '采购填报单',
          rowCount: 30,
          columnCount: 8,
          cellData: {
            0: {
              0: { v: '申请人' },
              1: {
                v: '王工',
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'applicant', widget: 'text', required: true },
                  },
                },
              },
            },
            1: { 0: { v: '物料编码' }, 1: { v: '采购数量' }, 2: { v: '单价' }, 3: { v: '小计' } },
            2: {
              0: {
                v: 'SKU-100',
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'sku', widget: 'text', required: true },
                  },
                },
              },
              1: {
                v: 2,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'qty', widget: 'number', min: 1 },
                  },
                },
              },
              2: {
                v: 50,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'price', widget: 'money', min: 0 },
                  },
                },
              },
              3: { f: '=B3*C3', v: 100, t: CellValueType.NUMBER },
            },
            3: {
              0: {
                v: 'SKU-200',
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'sku', widget: 'text', required: true },
                  },
                },
              },
              1: {
                v: 5,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'qty', widget: 'number', min: 1 },
                  },
                },
              },
              2: {
                v: 30,
                t: CellValueType.NUMBER,
                custom: {
                  yudaoMeta: {
                    fillConfig: { editable: true, fieldKey: 'price', widget: 'money', min: 0 },
                  },
                },
              },
              3: { f: '=B4*C4', v: 150, t: CellValueType.NUMBER },
            },
            4: {
              0: { v: '总计' },
              3: { f: '=SUM(D3:D4)', v: 250, t: CellValueType.NUMBER },
            },
          },
        },
      },
    });

    const cmdService = univer.__getInjector().get(ICommandService);

    // Modify row 2 (`qty` from 2 -> 4)
    cmdService.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId: 'wb-fill-dyn',
      subUnitId: 'f1',
      range: { startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 },
      value: { v: 4, t: CellValueType.NUMBER },
    });

    // Insert new fill row after row 3 -> becomes row 4; summary shifts to row 5 (`=SUM(D3:D5)`)
    expect(wbFill.insertFillRow(3)).toBe(true);
    let snap = wbFill.save();
    expect(snap.sheets.f1.cellData?.[4]?.[3]?.f).toBe('=B5*C5');
    expect(snap.sheets.f1.cellData?.[5]?.[3]?.f).toBe('=SUM(D3:D5)');

    // Populate newly inserted row 4
    cmdService.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId: 'wb-fill-dyn',
      subUnitId: 'f1',
      range: { startRow: 4, endRow: 4, startColumn: 0, endColumn: 2 },
      value: [[{ v: 'SKU-300' }, { v: 3, t: CellValueType.NUMBER }, { v: 100, t: CellValueType.NUMBER }]],
    });

    // Delete original row 3 ('SKU-200')
    expect(wbFill.deleteFillRow(3)).toBe(true);

    const changeset = wbFill.getFillChangeset();
    expect(changeset.fields.applicant).toBe('王工');
    expect(changeset.updated).toEqual([{ sku: 'SKU-100', qty: 4, price: 50 }]);
    expect(changeset.inserted).toEqual([{ sku: 'SKU-300', qty: 3, price: 100 }]);
    expect(changeset.deleted).toEqual([{ sku: 'SKU-200', qty: 5, price: 30 }]);
    expect(changeset.rows).toHaveLength(2);

    // Undo deleteFillRow -> restores 'SKU-200' and removes it from `deleted`!
    await univerAPI.undo();
    const afterUndoCs = wbFill.getFillChangeset();
    expect(afterUndoCs.deleted).toEqual([]);
    expect(afterUndoCs.rows).toHaveLength(3);

    // Import uploaded Excel into fill sheet matching Chinese column headers (`物料编码`, `采购数量`, `单价`)
    const uploadWbBytes = exportXlsxBytes({
      id: 'wb-up',
      name: 'Upload',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['u1'],
      sheets: {
        u1: {
          id: 'u1',
          name: 'Sheet1',
          cellData: {
            0: { 0: { v: '物料编码' }, 1: { v: '采购数量' }, 2: { v: '单价' } },
            1: { 0: { v: 'SKU-800' }, 1: { v: 10 }, 2: { v: 25 } },
            2: { 0: { v: 'SKU-900' }, 1: { v: 6 }, 2: { v: 40 } },
          },
        },
      },
    });

    const directImport = await importExcelIntoFillWorkbook(wbFill.save(), uploadWbBytes);
    expect(directImport.importedRowCount).toBe(2);
    expect(directImport.validation.valid).toBe(true);
    const postImportCs = extractSheetFillChangeset(directImport.snapshot);
    expect(postImportCs.rows).toHaveLength(5);
    expect(postImportCs.inserted).toContainEqual({ sku: 'SKU-800', qty: 10, price: 25 });
    expect(postImportCs.inserted).toContainEqual({ sku: 'SKU-900', qty: 6, price: 40 });

    const facadeImport = await wbFill.importExcelToFill(uploadWbBytes);
    expect(facadeImport.importedRowCount).toBe(2);
    expect(wbFill.getFillChangeset().rows).toHaveLength(5);

    univer.dispose();
  });

  it('4) enforces Sheet & Range Edit Protection (blocking edits outside editableRanges) and paginates 2,500+ rows smoothly', async () => {
    const { univer, univerAPI } = createHeadlessUniver();
    const wbProt = univerAPI.createEnterpriseWorkbook({
      id: 'wb-prot',
      name: 'Protected Sheet',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['p1'],
      sheets: {
        p1: {
          id: 'p1',
          name: '受保护填报表',
          rowCount: 20,
          columnCount: 10,
          cellData: {
            0: { 0: { v: '锁定标题不可改' } },
            1: { 1: { v: '允许编辑初始值' } },
          },
        },
      },
    });

    wbProt.setSheetProtection({
      enabled: true,
      lockedSheet: true,
      editableRanges: ['B2:C4'],
      message: '锁定区域禁止修改',
    });

    expect(wbProt.isCellEditable(0, 0)).toBe(false); // A1 locked
    expect(wbProt.isCellEditable(1, 1)).toBe(true); // B2 editable
    expect(wbProt.isCellEditable(3, 2)).toBe(true); // C4 editable
    expect(wbProt.isCellEditable(4, 2)).toBe(false); // C5 locked

    const cmdService = univer.__getInjector().get(ICommandService);
    const tplService = univer.__getInjector().get(ISheetTemplateService);
    const warnSpy = vi.fn();
    const sub = tplService.protectionWarning$.subscribe((ev) => {
      if (ev) warnSpy(ev.message);
    });

    // Attempt synchronous & async edits on locked A1 -> blocked (returns false, value unchanged)
    expect(
      cmdService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId: 'wb-prot',
        subUnitId: 'p1',
        range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
        value: { v: '篡改标题' },
      })
    ).toBe(false);
    expect(
      await cmdService.executeCommand(ClearSelectionContentCommand.id, {
        unitId: 'wb-prot',
        subUnitId: 'p1',
        ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
      })
    ).toBe(false);
    expect(wbProt.save().sheets.p1.cellData?.[0]?.[0]?.v).toBe('锁定标题不可改');
    expect(warnSpy).toHaveBeenCalledWith('锁定区域禁止修改');

    // Edit inside editableRange B2 -> succeeds!
    expect(
      cmdService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId: 'wb-prot',
        subUnitId: 'p1',
        range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
        value: { v: '合法填报更新' },
      })
    ).toBe(true);
    expect(wbProt.save().sheets.p1.cellData?.[1]?.[1]?.v).toBe('合法填报更新');

    sub.unsubscribe();
    univer.dispose();

    // Big-data pagination & async chunked compilation over 2,500 rows
    const bigTemplate: IWorkbookData = {
      id: 'wb-big',
      name: 'Big Data 2500',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['b1'],
      sheets: {
        b1: {
          id: 'b1',
          name: '海量台账',
          rowCount: 20,
          columnCount: 5,
          cellData: {
            0: { 0: { v: '序号' }, 1: { v: '单号' }, 2: { v: '金额' } },
            1: {
              0: { v: '${#records._index}', custom: { yudaoMeta: { expand: 'v' } } },
              1: { v: '${#records.code}' },
              2: { v: '${#records.amount}' },
            },
          },
        },
      },
    };

    const records = Array.from({ length: 2500 }, (_, i) => ({
      code: `ORD-${i + 1}`,
      amount: (i + 1) * 10,
    }));
    const progressEvents: number[] = [];
    const compiledBig = await compileWorkbookChunkedAsync(bigTemplate, { records }, {
      chunkSize: 1000,
      onProgress: (p) => progressEvents.push(p.percent),
    });
    expect(progressEvents[progressEvents.length - 1]).toBe(100);

    const page3 = paginateWorkbookSnapshot(compiledBig, {
      page: 3,
      pageSize: 100,
      headerRows: 1,
    });
    expect(page3.totalDataRows).toBe(2500);
    expect(page3.totalPages).toBe(25);
    expect(page3.currentPage).toBe(3);
    // Header row 0 preserved, row 1 of page 3 is record #201 (`ORD-201`)!
    expect(page3.snapshot.sheets.b1.cellData?.[0]?.[1]?.v).toBe('单号');
    expect(page3.snapshot.sheets.b1.cellData?.[1]?.[1]?.v).toBe('ORD-201');
    expect(page3.snapshot.sheets.b1.cellData?.[100]?.[1]?.v).toBe('ORD-300');
    expect(page3.snapshot.sheets.b1.cellData?.[101]).toBeUndefined();
  });

  it('5) renders GS1_128 / DATAMATRIX / PDF417 SVGs, exports multi-page pure-TS vector PDF 1.4, and generates AI formulas & report templates', async () => {
    // 5a. 2D high-density industrial barcodes
    for (const fmt of ['GS1_128', 'DATAMATRIX', 'PDF417'] as const) {
      const svg = renderIndustrialBarcodeSvg('(01)06901234567892(10)LOT2026', fmt);
      expect(svg).toContain('<svg ');
      expect(svg).toContain(`data-barcode-format="${fmt}"`);
      const uri = renderIndustrialBarcodeDataUri('SN-2026-9981', fmt);
      expect(uri.startsWith('data:image/svg+xml;utf8,')).toBe(true);
    }

    // 5b. Pure-TS Browser Workbook -> Vector PDF 1.4 (`exportWorkbookToPdfBytes` + `SheetIoService`)
    const pdfCells: Record<number, Record<number, any>> = {
      0: {
        0: {
          v: '品类|月份',
          s: { bg: { rgb: '#1d4ed8' }, cl: { rgb: '#ffffff' }, bl: 1 },
          custom: { yudaoMeta: { diagonal: { type: 'single', text: '品类|月份' } } },
        },
        1: { v: '销售额 (USD)', s: { bg: { rgb: '#1d4ed8' }, cl: { rgb: '#ffffff' }, bl: 1 } },
      },
    };
    for (let r = 1; r <= 45; r++) {
      pdfCells[r] = {
        0: { v: `华东事业部-${r}` },
        1: { v: r * 125.5, t: CellValueType.NUMBER },
      };
    }

    const pdfSnap: IWorkbookData = {
      id: 'wb-pdf',
      name: '年度结算报表',
      appVersion: '1.6.202',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '财务汇总',
          mergeData: [],
          cellData: pdfCells,
        },
      },
    };

    const pdfBytes = exportWorkbookToPdfBytes(pdfSnap, {
      paperOrientation: 'INVOICE_240_140',
      repeatHeaderRow: 1,
      watermarkText: '内部机密严禁外传',
      headerTitle: '2026 财务结算单',
    });

    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText.startsWith('%PDF-1.4\n')).toBe(true);
    expect(pdfText.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(pdfText).toContain('/BaseFont /Helvetica');
    expect(pdfText).toContain('/BaseFont /STSong-Light');
    expect(pdfText).toContain('/Encoding /UniGB-UTF16-H');
    expect(pdfText).toContain('<FEFF'); // CJK UTF-16BE selectable text
    // 45 rows on 240x140mm invoice paper paginates into multiple pages
    const pageCountMatch = pdfText.match(/\/Type \/Pages \/Count (\d+)/);
    expect(Number(pageCountMatch?.[1] ?? 0)).toBeGreaterThanOrEqual(2);

    // Also verify `SheetIoService` & Facade `exportPdf`
    const { univer, univerAPI } = createHeadlessUniver();
    const wbPdf = univerAPI.createEnterpriseWorkbook(pdfSnap);
    expect(wbPdf.getIoCapabilities().browser.exportPdf).toBe(true);
    const viaFacadeBytes = await wbPdf.exportPdf(undefined, { paperOrientation: 'A4_PORTRAIT' }, { target: 'browser' });
    expect(new TextDecoder('latin1').decode(viaFacadeBytes.subarray(0, 8))).toBe('%PDF-1.4');

    const serverPdfSpy = vi.fn(async () => new TextEncoder().encode('%PDF-1.4-SERVER'));
    univer.__getInjector().get(ISheetIoService).setAdapter({
      name: 'pdf-server',
      exportSheet: serverPdfSpy,
    });
    const srvPdfBytes = await wbPdf.exportPdf(undefined, undefined, { target: 'server' });
    expect(new TextDecoder().decode(srvPdfBytes)).toBe('%PDF-1.4-SERVER');

    // 5c. AI Copilot offline rule/NLP fallback + custom SPI adapter
    expect(generateSheetFormulaByPrompt('对C2:C30金额求和')).toBe('=SUM(C2:C30)');
    expect(generateSheetFormulaByPrompt('计算B2:B12平均值并四舍五入两位小数')).toBe(
      '=ROUND(AVERAGE(B2:B12), 2)'
    );
    expect(generateSheetFormulaByPrompt('求F2:F10合计并转人民币大写')).toBe(
      '=CNMONEY(SUM(F2:F10))'
    );

    const aiWb = generateSheetReportByPrompt('按部门分组统计金额求和并加人民币大写');
    const compiledAi = compileWorkbookWithDataset(aiWb, {
      items: [
        { dept: '研发部', name: '云主机', amount: 1200 },
        { dept: '研发部', name: 'GPU卡', amount: 2800 },
        { dept: '市场部', name: '展会费', amount: 1000 },
      ],
    });
    const aiSheet = compiledAi.sheets['sheet-1'];
    // Verify group merge, subtotal, grand total (=5000), and CNMONEY ('伍仟元整')!
    expect(aiSheet.cellData?.[4]?.[0]?.v).toBe('研发部 小计');
    expect(aiSheet.cellData?.[4]?.[2]?.v).toBe(4000);
    expect(aiSheet.cellData?.[7]?.[2]?.v).toBe(5000);
    expect(aiSheet.cellData?.[8]?.[1]?.v).toBe('伍仟元整');

    // Custom AI Copilot SPI adapter override
    univerAPI.setSheetAiCopilotAdapter({
      name: 'mock-llm-copilot',
      generateFormula: async (p) => `=SUM(Z1:Z99)+${p.length}`,
    });
    expect(await wbPdf.generateAiFormula('test')).toBe('=SUM(Z1:Z99)+4');

    univer.dispose();
  });
});
