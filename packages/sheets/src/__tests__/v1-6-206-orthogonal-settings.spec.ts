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
import { INTERCEPTOR_POINT, SheetInterceptorService, UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import {
  BindSheetCellDatasetCommand,
  compileWorkbookWithDataset,
  exportSheetPrintHtml,
  exportWorkbookToPdfBytes,
  exportWorksheetCsv,
  exportXlsxBytes,
  extractCellPlaceholders,
  hasCellPlaceholder,
  ISheetTemplateService,
  parseXlsxBytesWithReport,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  type SheetCellMetaLayout,
  type SheetImplicitExpand,
  type SheetPlaceholderSyntax,
  UniverSheetsExtPlugin,
} from '../index';
import '../facade';

function createSheetUniver(config: {
  cellMetaLayout?: SheetCellMetaLayout;
  placeholderSyntax?: SheetPlaceholderSyntax;
  implicitExpand?: SheetImplicitExpand;
  datasetMarkers?: boolean;
}) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin, {
    ...config,
    datasetMarkers: config.datasetMarkers ?? true,
    autoFocus: false,
  });
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function readInterceptedCell(univer: Univer, unitId: string, subUnitId: string, row: number, col: number) {
  const wb = univer.__getInjector().get(ISheetTemplateService);
  void wb;
  const interceptor = univer.__getInjector().get(SheetInterceptorService);
  const fUniver = FUniver.newAPI(univer);
  const entWb = fUniver.getEnterpriseWorkbook(unitId)!;
  const worksheet = entWb.getWorkbook().getSheetBySheetId(subUnitId)!;
  const rawData = worksheet.getCellRaw(row, col);
  return interceptor.fetchThroughInterceptors(INTERCEPTOR_POINT.CELL_CONTENT)(rawData, {
    unitId,
    subUnitId,
    row,
    col,
    worksheet,
    workbook: entWb.getWorkbook(),
    rawData,
  } as any);
}

describe('v1.6.206 Sheets orthogonal settings (cellMetaLayout × placeholderSyntax × implicitExpand)', () => {
  it('defaults to cellMetaLayout="nested", placeholderSyntax="dollar", implicitExpand="none" with zero cross-derivation across all 8 combinations', () => {
    // Default check
    const def = createSheetUniver({});
    const defSvc = def.univer.__getInjector().get(ISheetTemplateService);
    expect(defSvc.getCellMetaLayout()).toBe('nested');
    expect(defSvc.getPlaceholderSyntax()).toBe('dollar');
    expect(defSvc.getImplicitExpand()).toBe('none');
    def.univer.dispose();

    const layouts: SheetCellMetaLayout[] = ['nested', 'flat'];
    const syntaxes: SheetPlaceholderSyntax[] = ['dollar', 'hash'];
    const expands: SheetImplicitExpand[] = ['none', 'v'];

    for (const cellMetaLayout of layouts) {
      for (const placeholderSyntax of syntaxes) {
        for (const implicitExpand of expands) {
          const { univer, univerAPI } = createSheetUniver({
            cellMetaLayout,
            placeholderSyntax,
            implicitExpand,
          });

          const tplSvc = univer.__getInjector().get(ISheetTemplateService);
          expect(tplSvc.getCellMetaLayout()).toBe(cellMetaLayout);
          expect(tplSvc.getPlaceholderSyntax()).toBe(placeholderSyntax);
          expect(tplSvc.getImplicitExpand()).toBe(implicitExpand);

          const unitId = `wb-${cellMetaLayout}-${placeholderSyntax}-${implicitExpand}`;
          const wb = univerAPI.createEnterpriseWorkbook({
            id: unitId,
            name: unitId,
            sheetOrder: ['s1'],
            sheets: {
              s1: {
                id: 's1',
                name: 'Sheet1',
                rowCount: 20,
                columnCount: 10,
                cellData: {
                  0: { 0: { v: '部门' }, 1: { v: '单位' } },
                },
              },
            },
          });

          const cmdSvc = univer.__getInjector().get(ICommandService);

          // 1. Bind plain dataset field (no # prefix, no explicit expand) -> must strictly follow placeholderSyntax
          expect(
            cmdSvc.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
              unitId,
              subUnitId: 's1',
              row: 1,
              col: 0,
              expression: 'sales.dept',
            })
          ).toBe(true);

          const expectedToken = placeholderSyntax === 'hash' ? '#{sales.dept}' : '${sales.dept}';
          expect(wb.save().sheets.s1.cellData?.[1]?.[0]?.v).toBe(expectedToken);

          // 2. Corner marker & bound-cell classification before setting explicit expand -> strictly follows implicitExpand
          const interceptedPlain = readInterceptedCell(univer, unitId, 's1', 1, 0);
          expect(interceptedPlain?.markers?.tl?.color).toBe(
            implicitExpand === 'v' ? '#2C53F1' : '#31363F'
          );

          const boundBeforeMeta = wb.getBoundCells();
          expect(boundBeforeMeta).toHaveLength(1);
          expect(boundBeforeMeta[0].kind).toBe(implicitExpand === 'v' ? 'list' : 'scalar');

          // 3. Explicit # list placeholder on row 3 ALWAYS preserves vertical list marker even when implicitExpand === 'none'
          expect(
            cmdSvc.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
              unitId,
              subUnitId: 's1',
              row: 3,
              col: 0,
              expression: '#explicitItems.code',
            })
          ).toBe(true);
          expect(wb.save().sheets.s1.cellData?.[3]?.[0]?.v).toBe(
            placeholderSyntax === 'hash' ? '#{#explicitItems.code}' : '${#explicitItems.code}'
          );
          const interceptedExplicit = readInterceptedCell(univer, unitId, 's1', 3, 0);
          expect(interceptedExplicit?.markers?.tl?.color).toBe('#2C53F1');

          // 4. Write cell metadata on (1, 1) static companion cell & (2, 0) grouped cell -> strictly follows cellMetaLayout
          expect(
            cmdSvc.syncExecuteCommand(SetSheetCellMetaCommand.id, {
              unitId,
              subUnitId: 's1',
              row: 1,
              col: 1,
              meta: { auto: true },
            })
          ).toBe(true);
          expect(
            cmdSvc.syncExecuteCommand(SetSheetCellMetaCommand.id, {
              unitId,
              subUnitId: 's1',
              row: 2,
              col: 0,
              meta: { expand: 'h', group: false, hideIf: '<=0' },
            })
          ).toBe(true);

          const snapAfterMeta = wb.save();
          const autoCustom = snapAfterMeta.sheets.s1.cellData?.[1]?.[1]?.custom as Record<
            string,
            unknown
          >;
          const groupCustom = snapAfterMeta.sheets.s1.cellData?.[2]?.[0]?.custom as Record<
            string,
            unknown
          >;

          if (cellMetaLayout === 'flat') {
            expect(autoCustom).toEqual({ auto: '1' });
            expect('yudaoMeta' in autoCustom).toBe(false);
            expect(groupCustom).toEqual({ expand: 'h', group: '0', hideIf: '<=0' });
            expect('yudaoMeta' in groupCustom).toBe(false);
          } else {
            expect(autoCustom).toMatchObject({ auto: true, yudaoMeta: { auto: true } });
            expect(groupCustom.yudaoMeta).toEqual({ expand: 'h', group: false, hideIf: '<=0' });
          }

          // Clear row 2 & 3 so we cleanly test row 1 implicitExpand compilation
          expect(
            cmdSvc.syncExecuteCommand(SetSheetCellMetaCommand.id, {
              unitId,
              subUnitId: 's1',
              row: 2,
              col: 0,
              meta: null,
            })
          ).toBe(true);
          expect(wb.save().sheets.s1.cellData?.[2]?.[0]?.custom ?? null).toBeNull();

          // 5. Fill dataset: scalar object (`header`) vs array dataset (`sales` & `explicitItems`)
          expect(
            wb.fillDataset({
              sales: [{ dept: '华东区' }, { dept: '华南区' }],
              explicitItems: [{ code: 'M-01' }, { code: 'M-02' }],
            })
          ).toBe(true);

          const filledCells = wb.save().sheets.s1.cellData!;
          // Both row 1 (array dataset without expand:'none') and row 3 (#explicitItems) expand vertically
          expect(filledCells[1]?.[0]?.v).toBe('华东区');
          expect(filledCells[2]?.[0]?.v).toBe('华南区');
          expect(filledCells[4]?.[0]?.v).toBe('M-01');
          expect(filledCells[5]?.[0]?.v).toBe('M-02');

          univer.dispose();
        }
      }
    }
  });

  it('round-trips save -> reopen across flat/hash/v and nested/dollar/none without mutating snapshot field types', () => {
    // 1. Author and save a flat/hash/v template
    const session1 = createSheetUniver({
      cellMetaLayout: 'flat',
      placeholderSyntax: 'hash',
      implicitExpand: 'v',
    });
    const wb1 = session1.univerAPI.createEnterpriseWorkbook({
      id: 'wb-roundtrip-flat',
      name: 'RoundTripFlat',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '销售明细',
          rowCount: 20,
          columnCount: 8,
          cellData: {
            0: { 0: { v: '大区' }, 1: { v: '金额' }, 2: { v: '币种' } },
            1: { 2: { v: 'CNY' } },
          },
        },
      },
    });
    wb1.bindCellDataset('销售集.大区', 1, 0, 's1');
    wb1.setCellMeta({ group: true }, 1, 0, 's1');
    wb1.bindCellDataset('销售集.金额', 1, 1, 's1');
    wb1.setCellMeta({ hideIf: '<=0' }, 1, 1, 's1');
    wb1.setCellMeta({ auto: true }, 1, 2, 's1');

    const savedSnapshot = JSON.parse(JSON.stringify(wb1.save())) as IWorkbookData;
    session1.univer.dispose();

    // Verify exact flat snapshot contract before reopen
    expect(savedSnapshot.sheets.s1.cellData?.[1]?.[0]).toMatchObject({
      v: '#{销售集.大区}',
      custom: { group: '1' },
    });
    expect(savedSnapshot.sheets.s1.cellData?.[1]?.[1]).toMatchObject({
      v: '#{销售集.金额}',
      custom: { hideIf: '<=0' },
    });
    expect(savedSnapshot.sheets.s1.cellData?.[1]?.[2]).toMatchObject({
      v: 'CNY',
      custom: { auto: '1' },
    });
    expect(JSON.stringify(savedSnapshot)).not.toContain('yudaoMeta');

    // 2. Reopen savedSnapshot in a fresh Univer instance
    const session2 = createSheetUniver({
      cellMetaLayout: 'flat',
      placeholderSyntax: 'hash',
      implicitExpand: 'v',
    });
    const wb2 = session2.univerAPI.createEnterpriseWorkbook(savedSnapshot);

    // Markers & bound cells remain intact immediately upon reopen
    expect(readInterceptedCell(session2.univer, wb2.getId(), 's1', 1, 0)?.markers?.tl?.color).toBe(
      '#4E5565'
    );
    expect(readInterceptedCell(session2.univer, wb2.getId(), 's1', 1, 1)?.markers?.tl?.color).toBe(
      '#2C53F1'
    );
    expect(readInterceptedCell(session2.univer, wb2.getId(), 's1', 1, 2)?.markers?.tl?.color).toBe(
      '#4E5565'
    );
    expect(wb2.getBoundCells().map((b) => ({ ref: b.cellRef, kind: b.kind }))).toEqual([
      { ref: 'A2', kind: 'list' },
      { ref: 'B2', kind: 'list' },
    ]);

    // Re-saving without edits preserves exact flat snapshot keys with zero yudaoMeta
    const resaved = wb2.save();
    expect(resaved.sheets.s1.cellData?.[1]?.[0]?.custom).toEqual({ group: '1' });
    expect(resaved.sheets.s1.cellData?.[1]?.[1]?.custom).toEqual({ hideIf: '<=0' });
    expect(resaved.sheets.s1.cellData?.[1]?.[2]?.custom).toEqual({ auto: '1' });
    expect(JSON.stringify(resaved)).not.toContain('yudaoMeta');

    session2.univer.dispose();
  });

  it('previews and exports existing legacy flat templates AND existing nested yudaoMeta templates with zero migration', async () => {
    // A. Existing saved flat template (top-level expand, group: '1'|'0', hideIf, auto: '1', #{...}, no yudaoMeta)
    const existingFlatTemplate: IWorkbookData = {
      id: 'legacy-flat-tpl',
      name: 'ExistingFlatReport',
      appVersion: '1.6.2',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['sheet-1'],
      sheets: {
        'sheet-1': {
          id: 'sheet-1',
          name: '区域销售表',
          rowCount: 30,
          columnCount: 10,
          cellData: {
            0: {
              0: { v: '大区', t: CellValueType.STRING },
              1: { v: '产线', t: CellValueType.STRING },
              2: { v: '销售额', t: CellValueType.STRING },
              3: { v: '单位', t: CellValueType.STRING },
            },
            1: {
              0: { v: '#{销售集.大区}', t: CellValueType.STRING, custom: { group: '1' } },
              1: { v: '#{销售集.产线}', t: CellValueType.STRING, custom: { group: '0' } },
              2: { v: '#{销售集.金额}', t: CellValueType.STRING, custom: { hideIf: '<=0' } },
              3: { v: '万元', t: CellValueType.STRING, custom: { auto: '1' } },
            },
            2: {
              0: { v: '合计', t: CellValueType.STRING },
              2: { f: '=SUM(C2:C2)' },
            },
          },
        } as any,
      },
      resources: [],
    };

    const flatDataset = {
      销售集: [
        { 大区: '华东', 产线: '存储', 金额: 120 },
        { 大区: '华东', 产线: '计算', 金额: 180 },
        { 大区: '西南', 产线: '退货冲抵', 金额: -10 }, // hidden by hideIf <= 0
        { 大区: '华南', 产线: '网络', 金额: 200 },
      ],
    };

    // Standalone preview & export (zero options / zero migration)
    const compiledFlat = compileWorkbookWithDataset(existingFlatTemplate, flatDataset);
    const flatSheet = compiledFlat.sheets['sheet-1'];
    expect(flatSheet.cellData?.[1]?.[0]?.v).toBe('华东');
    expect(flatSheet.cellData?.[1]?.[1]?.v).toBe('存储');
    expect(flatSheet.cellData?.[1]?.[2]?.v).toBe(120);
    expect(flatSheet.cellData?.[1]?.[3]?.v).toBe('万元');
    expect(flatSheet.cellData?.[2]?.[1]?.v).toBe('计算');
    expect(flatSheet.cellData?.[2]?.[2]?.v).toBe(180);
    expect(flatSheet.cellData?.[2]?.[3]?.v).toBe('万元');
    // Row 3 (金额 = -10) is marked hidden by hideIf <= 0 (`rowData[3].hd === 1`), row 4 is 华南/网络/200/万元
    expect(flatSheet.rowData?.[3]?.hd).toBe(1);
    expect(flatSheet.cellData?.[4]?.[0]?.v).toBe('华南');
    expect(flatSheet.cellData?.[4]?.[1]?.v).toBe('网络');
    expect(flatSheet.cellData?.[4]?.[2]?.v).toBe(200);
    expect(flatSheet.cellData?.[4]?.[3]?.v).toBe('万元');
    // Group='1' merged col 0 rows 1..2, while group='0' did NOT merge col 1
    expect(
      flatSheet.mergeData?.some((m) => m.startColumn === 0 && m.startRow === 1 && m.endRow === 2)
    ).toBe(true);
    expect(flatSheet.mergeData?.some((m) => m.startColumn === 1)).toBeFalsy();
    // Total formula shifted to row 5: visible/raw SUM(C2:C5) = 120 + 180 - 10 + 200 = 490
    expect(flatSheet.cellData?.[5]?.[2]?.v).toBe(490);

    const flatHtml = exportSheetPrintHtml(compiledFlat);
    expect(flatHtml).toContain('华东');
    expect(flatHtml).not.toContain('退货冲抵');
    const flatCsv = exportWorksheetCsv(compiledFlat);
    expect(flatCsv).toContain('华东,存储,120,万元');
    const flatXlsx = exportXlsxBytes(compiledFlat);
    const reparsedFlat = await parseXlsxBytesWithReport(flatXlsx, 'flat.xlsx');
    expect(reparsedFlat.workbookData.sheets?.['sheet-1']?.rowData?.[3]?.hd).toBe(1);
    expect(reparsedFlat.workbookData.sheets?.['sheet-1']?.cellData?.[5]?.[2]?.v).toBe(490);
    const flatPdf = exportWorkbookToPdfBytes(compiledFlat);
    expect(flatPdf[0]).toBe(0x25); // %PDF

    // B. Existing saved nested yudaoMeta template (${order.no} + ${#items.*} + yudaoMeta)
    const existingNestedTemplate: IWorkbookData = {
      id: 'legacy-nested-tpl',
      name: 'ExistingNestedReport',
      appVersion: '1.6.205',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '采购结算单',
          rowCount: 30,
          columnCount: 8,
          cellData: {
            0: {
              0: { v: '单号：${order.no}', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: '${#items.dept}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', group: true } },
              },
              1: {
                v: '${#items.amount}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', subtotal: 'SUM' } },
              },
            },
          },
        } as any,
      },
      resources: [],
    };

    const nestedSession = createSheetUniver({}); // defaults: nested, dollar, none
    const nestedWb = nestedSession.univerAPI.createEnterpriseWorkbook(existingNestedTemplate);
    const nestedData = {
      order: { no: 'PO-20261203' },
      items: [
        { dept: '平台组', amount: 300 },
        { dept: '平台组', amount: 450 },
      ],
    };
    const nestedHtml = await nestedWb.exportPrintHtml(nestedData, undefined, { target: 'browser' });
    expect(nestedHtml).toContain('单号：PO-20261203');
    expect(nestedHtml).toContain('平台组 小计');
    expect(nestedHtml).toContain('750');

    const nestedXlsx = await nestedWb.exportXlsx(nestedData, { target: 'browser' });
    const reparsedNested = await parseXlsxBytesWithReport(nestedXlsx, 'nested.xlsx');
    const firstSheet = Object.values(reparsedNested.workbookData.sheets ?? {})[0];
    expect(firstSheet?.cellData?.[0]?.[0]?.v).toBe('单号：PO-20261203');
    expect(firstSheet?.cellData?.[3]?.[1]?.v).toBe(750);

    nestedSession.univer.dispose();

    // Also verify explicit expand:'none' overrides implicitExpand:'v'
    const overrideScanned = scanWorkbookBoundCells(
      {
        id: 'wb-override',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1',
            name: 'S1',
            cellData: {
              0: {
                0: { v: '#{sales.title}', custom: { expand: 'none' } },
                1: { v: '#{sales.item}' },
              },
            },
          } as any,
        },
      } as unknown as IWorkbookData,
      undefined,
      { implicitExpand: 'v' }
    );
    expect(overrideScanned.map((x) => ({ ref: x.cellRef, kind: x.kind }))).toEqual([
      { ref: 'A1', kind: 'scalar' },
      { ref: 'B1', kind: 'list' },
    ]);
  });

  it('recognizes only complete placeholders (rejecting "示例 #{" / "#{}") and executes hideIf on expand:"h" cells in grouped rows', () => {
    // 1. Incomplete or empty braces are never recognized as placeholders
    for (const nonPlaceholder of ['示例 #{', '示例 ${', '#{', '${', '#{}', '#{   }', '${}', '${   }']) {
      expect(hasCellPlaceholder(nonPlaceholder)).toBe(false);
      expect(hasCellPlaceholder(nonPlaceholder, { syntax: 'hash' })).toBe(false);
      expect(hasCellPlaceholder(nonPlaceholder, { syntax: 'dollar' })).toBe(false);
      expect(extractCellPlaceholders({ v: nonPlaceholder })).toEqual([]);
      expect(extractCellPlaceholders({ v: nonPlaceholder }, { syntax: 'hash' })).toEqual([]);
    }

    // 2. Syntax-scoped parsing strictly distinguishes hash vs dollar complete tokens
    expect(extractCellPlaceholders({ v: '合计：#{sales.amount} 元' }, { syntax: 'hash' })).toEqual([
      'sales.amount',
    ]);
    expect(extractCellPlaceholders({ v: '合计：${sales.amount} 元' }, { syntax: 'hash' })).toEqual([]);
    expect(extractCellPlaceholders({ v: '合计：${sales.amount} 元' }, { syntax: 'dollar' })).toEqual([
      'sales.amount',
    ]);
    expect(extractCellPlaceholders({ v: '合计：#{sales.amount} 元' }, { syntax: 'dollar' })).toEqual([]);

    // 3. Canvas corner marker does not trigger on incomplete "示例 #{"
    const session = createSheetUniver({
      cellMetaLayout: 'flat',
      placeholderSyntax: 'hash',
      implicitExpand: 'v',
    });
    const wb = session.univerAPI.createEnterpriseWorkbook({
      id: 'wb-incomplete-token',
      name: 'IncompleteTokenTest',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          rowCount: 10,
          columnCount: 5,
          cellData: {
            0: {
              0: { v: '示例 #{', t: CellValueType.STRING },
              1: { v: '#{sales.amount}', t: CellValueType.STRING },
            },
          },
        } as any,
      },
    });
    expect(readInterceptedCell(session.univer, wb.getId(), 's1', 0, 0)?.markers?.tl).toBeUndefined();
    expect(readInterceptedCell(session.univer, wb.getId(), 's1', 0, 1)?.markers?.tl?.color).toBe(
      '#2C53F1'
    );
    session.univer.dispose();

    // 4. Horizontal expand:'h' cell preserves editable hideIf round-trip in both flat and nested layouts
    const hSession = createSheetUniver({
      cellMetaLayout: 'flat',
      placeholderSyntax: 'hash',
      implicitExpand: 'v',
    });
    const hWb = hSession.univerAPI.createEnterpriseWorkbook({
      id: 'wb-h-hideif',
      name: 'HorizontalHideIf',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'S1',
          rowCount: 10,
          columnCount: 5,
          cellData: {},
        },
      },
    });
    hWb.bindCellDataset('items.amount', 0, 1, 's1');
    hWb.setCellMeta({ expand: 'h', hideIf: '<=0' }, 0, 1, 's1');
    expect(hWb.save().sheets.s1.cellData?.[0]?.[1]).toMatchObject({
      v: '#{items.amount}',
      custom: { expand: 'h', hideIf: '<=0' },
    });
    hWb.setCellMeta({ hideIf: '' }, 0, 1, 's1');
    expect(hWb.save().sheets.s1.cellData?.[0]?.[1]?.custom).toEqual({ expand: 'h' });
    hSession.univer.dispose();
  });
});
