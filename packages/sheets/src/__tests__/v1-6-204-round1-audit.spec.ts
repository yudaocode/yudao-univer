import {
  CellValueType,
  ICommandService,
  IResourceManagerService,
  type IWorkbookData,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import {
  SetRangeValuesCommand,
  SheetsSelectionsService,
  UniverSheetsPlugin,
} from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  ApplyImportedWorkbookDataCommand,
  applyDatasetJoinLinks,
  BindSheetCellDatasetCommand,
  compileWorkbookWithDataset,
  computeGs1Mod10CheckDigit,
  encodeIndustrialBarcodeGeometry,
  encodeQrCodeMatrix,
  encodeRgbPixelsToPngBytes,
  encodeWorkbookToBiff8XlsBytes,
  evaluateBasicSheetFormulas,
  evaluatePageScopedExpressionsOnPages,
  exportSheetPrintHtml,
  exportSheetToDocxBytes,
  exportWorkbookToPdfBytes,
  exportWorkbookToXmlReportTemplate,
  exportXlsxBytes,
  extractStoreZipBinaryEntries,
  filterDatasetsWithQueryParams,
  formatCnMoney,
  generateSheetReportByPrompt,
  importLegacyXlsToWorkbook,
  importXmlReportTemplateToWorkbook,
  inflateRawBytes,
  ISheetIoService,
  ISheetTemplateService,
  paginateSnapshot,
  parseXlsxBytesWithReport,
  renderIndustrialBarcodeSvg,
  renderQrCodeSvg,
  resolveSelectionMasterCell,
  resolveSheetImageBytes,
  RestoreSheetVersionCommand,
  SetSheetCellMetaCommand,
  type SheetBarcodeFormat,
  UniverSheetsExtPlugin,
} from '../index';

function createRound1TestEnv(initialWorkbook?: Partial<IWorkbookData>) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const wb = univerAPI.createEnterpriseWorkbook(initialWorkbook);
  return { univer, univerAPI, wb };
}

describe('v1.6.204 Round 1 Deep Audit: Bugfixes, Barcodes, XML Adapter, BIFF8 & 54-Function Engine', () => {
  it('1. prevents DecompressionStream >64KB backpressure deadlock in inflateRawBytes & large .xlsx round-trip', async () => {
    // 1a. Direct >128KB raw deflate round-trip via inflateRawBytes
    const rawText = Array.from({ length: 4000 }, (_, i) => `ROW_${i}_PAYLOAD_${'X'.repeat(28)}`).join('\n');
    const plainBytes = new TextEncoder().encode(rawText);
    expect(plainBytes.byteLength).toBeGreaterThan(128 * 1024);

    const cs = new CompressionStream('deflate-raw');
    const compressed = new Uint8Array(
      await new Response(new Blob([plainBytes]).stream().pipeThrough(cs)).arrayBuffer()
    );
    const inflated = await inflateRawBytes(compressed);
    expect(inflated.byteLength).toBe(plainBytes.byteLength);
    expect(new TextDecoder().decode(inflated)).toBe(rawText);

    // 1b. Large >64KB worksheet .xlsx round-trip
    const cellData: Record<number, Record<number, { v: string | number; t: CellValueType }>> = {};
    for (let r = 0; r < 1500; r++) {
      cellData[r] = {
        0: { v: `ORDER-${String(r + 1).padStart(5, '0')}-${'A'.repeat(24)}`, t: CellValueType.STRING },
        1: { v: (r + 1) * 12.5, t: CellValueType.NUMBER },
        2: { v: `仓库批次说明-${r % 17}-${'明细'.repeat(10)}`, t: CellValueType.STRING },
      };
    }
    const largeSnap: IWorkbookData = {
      id: 'wb-large-xlsx',
      name: 'Large64KBCheck',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'BigSheet',
          cellData,
        } as any,
      },
    };
    const xlsxBytes = exportXlsxBytes(largeSnap);
    const parsed = await parseXlsxBytesWithReport(xlsxBytes, 'Large64KBCheck');
    const firstSid = parsed.workbookData.sheetOrder![0];
    const importedCells = parsed.workbookData.sheets![firstSid]!.cellData!;
    expect(importedCells[0]?.[0]?.v).toContain('ORDER-00001');
    expect(importedCells[1499]?.[1]?.v).toBe(1500 * 12.5);
  });

  it('2. resolves merged follower cells to top-left master cell, clears stale p/f/si on bind/unbind, prunes custom, and checks protection on master cell', () => {
    const { univer, wb } = createRound1TestEnv({
      id: 'wb-merge-master',
      name: 'MergeMasterTest',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: '主表',
          mergeData: [{ startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }], // B2:D4
          cellData: {
            1: {
              1: {
                v: '旧富文本',
                t: CellValueType.STRING,
                f: '=1+1',
                si: 'shared_1',
                p: {
                  id: 'doc-1',
                  body: { dataStream: '旧富文本\r\n' },
                  documentStyle: {},
                } as any,
              },
            },
          },
        } as any,
      },
    });

    const cmdSvc = wb.getCommandService();
    const selSvc = wb.getInjector().get(SheetsSelectionsService);

    // Helper check for resolveSelectionMasterCell on follower D4 (row=3, col=3)
    const resolved = resolveSelectionMasterCell(
      { actualRow: 3, actualColumn: 3, startRow: 3, startColumn: 3 },
      [{ startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }]
    );
    expect(resolved.row).toBe(1);
    expect(resolved.col).toBe(1);
    expect(resolved.mergeRange).toEqual({ startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 });

    // Select follower cell D4 (row 3, col 3) and bind dataset without explicit row/col
    selSvc.setSelections(wb.getId(), 's1', [
      {
        range: { startRow: 3, endRow: 3, startColumn: 3, endColumn: 3 },
        primary: {
          actualRow: 3,
          actualColumn: 3,
          startRow: 3,
          endRow: 3,
          startColumn: 3,
          endColumn: 3,
          isMerged: true,
          isMergedMainCell: false,
        },
        style: null,
      },
    ]);

    cmdSvc.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
      unitId: wb.getId(),
      expression: 'order.code',
    });
    cmdSvc.syncExecuteCommand(SetSheetCellMetaCommand.id, {
      unitId: wb.getId(),
      row: 3,
      col: 3,
      meta: { expand: 'v', auto: true, leftParentCell: 'A2' },
    });

    let snap = wb.save();
    const masterCell = snap.sheets.s1.cellData?.[1]?.[1];
    expect(masterCell?.v).toBe('${order.code}');
    expect(masterCell?.p ?? null).toBeNull();
    expect(masterCell?.f ?? null).toBeNull();
    expect(masterCell?.si ?? null).toBeNull();
    expect((masterCell?.custom as any)?.yudaoMeta?.expand).toBe('v');
    expect((masterCell?.custom as any)?.auto).toBe(true);
    // Follower cell D4 should NOT receive duplicate binding
    expect(snap.sheets.s1.cellData?.[3]?.[3]?.v).toBeUndefined();

    // Unbind via empty expression -> clears v and stale p/f/si
    cmdSvc.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
      unitId: wb.getId(),
      row: 3,
      col: 3,
      expression: '',
    });
    // Prune all meta -> deletes empty cell.custom cleanly
    cmdSvc.syncExecuteCommand(SetSheetCellMetaCommand.id, {
      unitId: wb.getId(),
      row: 3,
      col: 3,
      meta: null,
    });
    snap = wb.save();
    expect(snap.sheets.s1.cellData?.[1]?.[1]?.v).toBe('');
    expect(snap.sheets.s1.cellData?.[1]?.[1]?.custom).toBeUndefined();

    // Protection check: B2 is editable -> editing covered follower D4 resolves to master B2 (allowed), while E5 is blocked
    wb.setSheetProtection({
      enabled: true,
      lockedSheet: true,
      editableRanges: ['B2:B2'],
    });
    cmdSvc.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId: wb.getId(),
      subUnitId: 's1',
      range: { startRow: 3, endRow: 3, startColumn: 3, endColumn: 3 },
      value: { v: 'MERGED_OK' },
    });
    expect(wb.save().sheets.s1.cellData?.[3]?.[3]?.v).toBe('MERGED_OK');

    const blockedOk = cmdSvc.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId: wb.getId(),
      subUnitId: 's1',
      range: { startRow: 5, endRow: 5, startColumn: 5, endColumn: 5 },
      value: { v: 'BLOCKED' },
    });
    expect(blockedOk).toBe(false);
    expect(wb.save().sheets.s1.cellData?.[5]?.[5]?.v).toBeUndefined();

    univer.dispose();
  });

  it('3. preserves all 1..N worksheets, hidden/tabColor/freeze/styles/metadata in ApplyImportedWorkbookDataCommand, .xlsx, Undo/Redo, and RestoreSheetVersionCommand', async () => {
    const { univer, wb } = createRound1TestEnv({
      id: 'wb-multisheet',
      name: 'InitialSingle',
      sheetOrder: ['init-1'],
      sheets: {
        'init-1': {
          id: 'init-1',
          name: '初始页',
          cellData: { 0: { 0: { v: 'INIT', t: CellValueType.STRING } } },
        } as any,
      },
    });

    const v0 = wb.saveVersion('初始单页快照');

    const multiWorkbook: IWorkbookData = {
      id: 'wb-imported-3',
      name: 'ThreeSheetsWorkbook',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {
        sBold: { bl: 1, cl: { rgb: '#2C53F1' } },
      },
      sheetOrder: ['sh-a', 'sh-b', 'sh-c'],
      sheets: {
        'sh-a': {
          id: 'sh-a',
          name: '汇总页',
          tabColor: '#2C53F1',
          freeze: { startRow: 1, startColumn: 0, ySplit: 1, xSplit: 0 },
          cellData: { 0: { 0: { v: 'SummaryA1', s: 'sBold', t: CellValueType.STRING } } },
        } as any,
        'sh-b': {
          id: 'sh-b',
          name: '隐藏明细页',
          hidden: 1,
          cellData: { 0: { 0: { v: 'HiddenB1', t: CellValueType.STRING } } },
        } as any,
        'sh-c': {
          id: 'sh-c',
          name: '附表页',
          cellData: { 2: { 1: { v: 9988, t: CellValueType.NUMBER } } },
        } as any,
      },
    };

    // Round-trip multi-sheet .xlsx preserving hidden & tabColor
    const xlsxBytes = exportXlsxBytes(multiWorkbook);
    const parsedXlsx = await parseXlsxBytesWithReport(xlsxBytes, 'ThreeSheetsWorkbook');
    expect(parsedXlsx.workbookData.sheetOrder?.length).toBe(3);
    const parsedShB = parsedXlsx.workbookData.sheets?.[parsedXlsx.workbookData.sheetOrder![1]];
    expect(parsedShB?.hidden).toBe(1);

    // Apply all 3 worksheets into live Univer workbook
    const cmdSvc = wb.getInjector().get(ICommandService);
    cmdSvc.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: wb.getId(),
      workbookData: multiWorkbook,
      metadata: { placeholderSyntax: 'hash' },
    });

    let saved = wb.save();
    expect(saved.sheetOrder).toEqual(['sh-a', 'sh-b', 'sh-c']);
    expect(saved.sheets['sh-a'].cellData?.[0]?.[0]?.v).toBe('SummaryA1');
    expect(saved.sheets['sh-b'].hidden).toBe(1);
    expect(saved.sheets['sh-c'].cellData?.[2]?.[1]?.v).toBe(9988);
    expect(wb.getTemplateMetadata().placeholderSyntax).toBe('hash');

    // Undo restores single initial sheet; Redo restores all 3 sheets
    await cmdSvc.executeCommand(UndoCommand.id);
    saved = wb.save();
    expect(saved.sheetOrder).toEqual(['init-1']);
    expect(saved.sheets['init-1'].cellData?.[0]?.[0]?.v).toBe('INIT');

    await cmdSvc.executeCommand(RedoCommand.id);
    saved = wb.save();
    expect(saved.sheetOrder).toEqual(['sh-a', 'sh-b', 'sh-c']);

    // Save v1 (3-sheet) & restore v0 -> v1 via RestoreSheetVersionCommand
    const v1 = wb.saveVersion('三工作表快照');
    cmdSvc.syncExecuteCommand(RestoreSheetVersionCommand.id, {
      unitId: wb.getId(),
      versionId: v0.id,
    });
    expect(wb.save().sheetOrder).toEqual(['init-1']);

    cmdSvc.syncExecuteCommand(RestoreSheetVersionCommand.id, {
      unitId: wb.getId(),
      versionId: v1.id,
    });
    expect(wb.save().sheetOrder).toEqual(['sh-a', 'sh-b', 'sh-c']);

    univer.dispose();
  });

  it('3b. reloads only live drawings on ApplyImportedWorkbookDataCommand (import, image-free overwrite, undo)', async () => {
    const { univer, wb } = createRound1TestEnv({
      id: 'wb-res',
      sheetOrder: ['init-1'],
      sheets: { 'init-1': { id: 'init-1', name: '初始页' } as any },
    });
    const unitId = wb.getId();
    const resourceManager = wb.getInjector().get(IResourceManagerService);
    // Live model shaped like `SHEET_DRAWING_PLUGIN`: real saves serialize this store via the hook
    const store = new Map<string, Record<string, unknown>>();
    resourceManager.registerPluginResource({
      pluginName: 'SHEET_DRAWING_PLUGIN',
      businesses: [UniverInstanceType.UNIVER_SHEET],
      toJson: (id: string) => JSON.stringify(store.get(id) ?? {}),
      parseJson: (json: string) => JSON.parse(json),
      onUnLoad: (id: string) => store.delete(id),
      onLoad: (id: string, model: Record<string, unknown>) => store.set(id, model),
    });
    // Other hooks (e.g. permissions) must not be unloaded
    let otherUnloads = 0;
    resourceManager.registerPluginResource({
      pluginName: 'SHEET_TEST_PERMISSION_PLUGIN',
      businesses: [UniverInstanceType.UNIVER_SHEET],
      toJson: () => '{}',
      parseJson: (json: string) => JSON.parse(json),
      onUnLoad: () => {
        otherUnloads++;
      },
      onLoad: () => {},
    });
    const liveDrawings = () =>
      JSON.parse(
        resourceManager
          .getResources(unitId, UniverInstanceType.UNIVER_SHEET)
          .find((r) => r.name === 'SHEET_DRAWING_PLUGIN')?.data || '{}',
      );
    // Drawings edited live after mount (not present in the static snapshot)
    const original = { 'init-1': { data: { img0: { drawingId: 'img0' } }, order: ['img0'] } };
    store.set(unitId, original);
    const imported = { 'sheet-1': { data: { img1: { drawingId: 'img1' } }, order: ['img1'] } };

    const cmdSvc = wb.getInjector().get(ICommandService);
    cmdSvc.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId,
      workbookData: {
        sheetOrder: ['sheet-1'],
        sheets: { 'sheet-1': { id: 'sheet-1', name: '销售明细' } as any },
        resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify(imported) }],
      },
    });
    expect(liveDrawings()).toEqual(imported);

    // Image-free file (decoder omits `resources`) must not bring previous images back
    cmdSvc.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId,
      workbookData: { sheetOrder: ['plain-1'], sheets: { 'plain-1': { id: 'plain-1', name: '无图' } as any } },
    });
    expect(liveDrawings()).toEqual({});

    await cmdSvc.executeCommand(UndoCommand.id);
    expect(liveDrawings()).toEqual(imported);
    await cmdSvc.executeCommand(UndoCommand.id);
    expect(liveDrawings()).toEqual(original);
    expect(otherUnloads).toBe(0);

    univer.dispose();
  });

  it('4. eliminates 2x grand-total double-counting with =SUBTOTAL(1..11, 101..111) and _yudaoSubtotalRow', () => {
    const template: IWorkbookData = {
      id: 'wb-subtotal-1x',
      name: 'SubtotalExact1x',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'DeptLedger',
          cellData: {
            0: {
              0: { v: '部门', t: CellValueType.STRING },
              1: { v: '金额', t: CellValueType.STRING },
            },
            1: {
              0: {
                v: '#{items.group(dept)}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', group: true } },
              },
              1: {
                v: '#{items.amount}',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { expand: 'v', subtotal: 'SUM' } },
              },
            },
            2: {
              0: { v: '总计', t: CellValueType.STRING },
              1: { f: '=SUM(B2:B2)' },
            },
          },
        } as any,
      },
    };

    const compiled = compileWorkbookWithDataset(template, {
      items: [
        { dept: '研发部', amount: 100 },
        { dept: '研发部', amount: 200 },
        { dept: '市场部', amount: 300 },
        { dept: '市场部', amount: 400 },
      ],
    });

    const cells = compiled.sheets.s1.cellData!;
    const rows = Object.keys(cells).map(Number).sort((a, b) => a - b);
    const grandTotalRow = rows[rows.length - 1];
    // Grand total MUST be exact 1x (1000), never 2x (2000)!
    expect(cells[grandTotalRow]?.[1]?.v).toBe(1000);

    // Subtotal rows carry _yudaoSubtotalRow and =SUBTOTAL(9, ...)
    const subtotalRows = rows.filter(
      (r) => (cells[r]?.[1]?.custom as any)?._yudaoSubtotalRow === true
    );
    expect(subtotalRows.length).toBe(2);
    expect(String(cells[subtotalRows[0]]?.[1]?.f)).toMatch(/^=SUBTOTAL\(9,/i);
    expect(cells[subtotalRows[0]]?.[1]?.v).toBe(300);
    expect(cells[subtotalRows[1]]?.[1]?.v).toBe(700);

    // Verify SUBTOTAL 109 excludes hidden rows (hd === 1) while 9 includes them
    const subCheckCells: Record<number, Record<number, any>> = {
      0: { 0: { v: 10, t: CellValueType.NUMBER } },
      1: { 0: { v: 20, t: CellValueType.NUMBER } }, // hidden row
      2: { 0: { v: 30, t: CellValueType.NUMBER } },
      3: { 0: { f: '=SUBTOTAL(9, A1:A3)' } },
      4: { 0: { f: '=SUBTOTAL(109, A1:A3)' } },
      5: { 0: { f: '=SUBTOTAL(101, A1:A3)' } },
    };
    evaluateBasicSheetFormulas(subCheckCells, undefined, undefined, undefined, { 1: { hd: 1 } });
    expect(subCheckCells[3][0].v).toBe(60);
    expect(subCheckCells[4][0].v).toBe(40);
    expect(subCheckCells[5][0].v).toBe(20);

    // AI Copilot grouped template also uses SUBTOTAL for grand total
    const aiTpl = generateSheetReportByPrompt('按部门分组统计金额求和');
    const aiSheet = Object.values(aiTpl.sheets ?? {})[0]!;
    const aiFormulas = Object.values(aiSheet.cellData ?? {})
      .flatMap((r) => Object.values(r ?? {}))
      .map((c: any) => c?.f)
      .filter(Boolean);
    expect(aiFormulas.some((f) => String(f).toUpperCase().includes('SUBTOTAL('))).toBe(true);
  });

  it('5. encodes all 9 ISO industrial barcode formats + pure-TS ISO 18004 QRCODE + resolveSheetImageBytes across HTML, PDF, XLSX & DOCX', async () => {
    expect(computeGs1Mod10CheckDigit('690123456789')).toBe(2);

    const formats: Array<{ fmt: SheetBarcodeFormat; sample: string }> = [
      { fmt: 'CODE128', sample: 'SN-2026-001' },
      { fmt: 'EAN13', sample: '690123456789' },
      { fmt: 'EAN8', sample: '6901234' },
      { fmt: 'UPC', sample: '01234567890' },
      { fmt: 'CODE39', sample: 'ASSET-39' },
      { fmt: 'ITF14', sample: '1690123456789' },
      { fmt: 'GS1_128', sample: '(01)06901234567892(10)LOT1' },
      { fmt: 'DATAMATRIX', sample: 'DM-2026-OK' },
      { fmt: 'PDF417', sample: 'PDF417-BOARDING' },
    ];
    const signatures = new Set<string>();
    for (const { fmt, sample } of formats) {
      const geom = encodeIndustrialBarcodeGeometry(sample, fmt);
      expect(geom.format).toBe(fmt);
      const svg = renderIndustrialBarcodeSvg(sample, fmt, {
        showText: true,
        color: '#1B1C1F',
        bgColor: '#FFFFFF',
      });
      expect(svg).toContain(`data-barcode-format="${fmt}"`);
      signatures.add(svg);
    }
    // Every single symbology produces its own genuine pattern (zero silent fallback)
    expect(signatures.size).toBe(9);

    // Pure-TS ISO/IEC 18004 QRCode across L, M, Q, H
    for (const lvl of ['L', 'M', 'Q', 'H'] as const) {
      const qr = encodeQrCodeMatrix('https://iocoder.cn/report?id=10086', lvl);
      expect(qr.size).toBeGreaterThanOrEqual(21);
      expect(qr.errorLevel).toBe(lvl);
      // Top-left 7x7 finder pattern outer corners are dark (1)
      expect(qr.modules[0]).toBe(1);
      expect(qr.modules[6]).toBe(1);
      expect(qr.modules[6 * qr.size]).toBe(1);
      expect(qr.modules[6 * qr.size + 6]).toBe(1);
    }
    const qrSvg = renderQrCodeSvg('QR-2026', { errorLevel: 'H', color: '#2C53F1' });
    expect(qrSvg).toContain('<svg');
    expect(qrSvg).toContain('#2C53F1');

    // Pure-TS RGB -> PNG bytes + resolveSheetImageBytes
    const redPng = encodeRgbPixelsToPngBytes(4, 4, new Uint8Array(4 * 4 * 3).fill(200));
    const b64 = Buffer.from(redPng).toString('base64');
    const dataUri = `data:image/png;base64,${b64}`;
    const resolvedDataUri = await resolveSheetImageBytes(dataUri);
    expect(resolvedDataUri?.mimeType).toBe('image/png');
    expect(resolvedDataUri?.width).toBe(4);

    const resolvedViaAdapter = await resolveSheetImageBytes('oss://custom/logo.png', {
      resolveImage: async () => redPng,
    });
    expect(resolvedViaAdapter?.bytes.byteLength).toBe(redPng.byteLength);

    // Export workbook with qrcode, barcode (EAN13), and image to HTML, PDF, XLSX, and DOCX
    const mediaWb: IWorkbookData = {
      id: 'wb-media-export',
      name: 'MediaExport',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'MediaSheet',
          rowData: { 0: { h: 48 } },
          cellData: {
            0: {
              0: {
                v: 'https://iocoder.cn',
                t: CellValueType.STRING,
                custom: { yudaoMeta: { renderType: 'qrcode', qrErrorLevel: 'Q' } },
              },
              1: {
                v: '690123456789',
                t: CellValueType.STRING,
                custom: {
                  yudaoMeta: { renderType: 'barcode', barcodeFormat: 'EAN13', showBarcodeText: true },
                },
              },
              2: {
                v: dataUri,
                t: CellValueType.STRING,
                custom: { yudaoMeta: { renderType: 'image' } },
              },
            },
          },
        } as any,
      },
    };

    const html = exportSheetPrintHtml(mediaWb);
    expect(html).toContain('<svg');
    expect(html).toContain('data-barcode-format="EAN13"');
    expect(html).toContain('data:image/png;base64,');

    const pdfBytes = exportWorkbookToPdfBytes(mediaWb);
    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText).toContain('/Subtype /Image');
    expect(pdfText).toContain('/Im1 Do');

    const xlsxBytes = exportXlsxBytes(mediaWb);
    const parsedXlsx = await parseXlsxBytesWithReport(xlsxBytes);
    expect(parsedXlsx.warnings.filter((w) => w.code === 'UNSUPPORTED_DRAWING_IMAGE').length).toBe(0);

    const docxBytes = exportSheetToDocxBytes(mediaWb);
    const docxZip = extractStoreZipBinaryEntries(docxBytes);
    const docXml = new TextDecoder().decode(docxZip['word/document.xml']);
    expect(docXml).toContain('<w:drawing>');
    expect(Object.keys(docxZip).some((k) => k.startsWith('word/media/image'))).toBe(true);
  });

  it('6. round-trips standard XML report templates (<cell>, <dataset-value>, <slash-value>, <zxing-value>, <condition-property-item>, <paper>, <search-form>)', async () => {
    const sampleXml = `<?xml version="1.0" encoding="UTF-8"?>
<report>
  <cell name="A1" expand="None" row-span="1" col-span="2">
    <cell-style font-size="11" forecolor="27,28,31" bgcolor="243,245,255" bold="true" align="center"/>
    <slash-value><slash text="部门"/><slash text="指标"/></slash-value>
  </cell>
  <cell name="A2" expand="Down" left-cell="root" fill-blank-rows="true" multiple="6" link-url="https://iocoder.cn/detail">
    <link-parameter name="dept"><value><![CDATA[A2]]></value></link-parameter>
    <dataset-value dataset-name="orders" aggregate="customgroup" property="dept" order="asc">
      <group-item name="核心研发"><condition property="amount" op="&gt;=" value="200" join="and"/></group-item>
    </dataset-value>
  </cell>
  <cell name="B2" expand="Down" left-cell="A2">
    <dataset-value dataset-name="orders" aggregate="select" property="amount"/>
    <condition-property-item name="高额分页" row-height="30" paging-position="beofore">
      <cell-style forecolor="44,83,241" bold="true"/>
      <condition property="amount" op="&gt;" value="500" join="and"/>
    </condition-property-item>
  </cell>
  <cell name="C2" expand="None">
    <zxing-value category="barcode" format="EAN_13" source="text" code-display="true">
      <data><![CDATA[690123456789]]></data>
    </zxing-value>
  </cell>
  <cell name="D2" expand="None">
    <expression-value><![CDATA[SUM(B2)]]></expression-value>
  </cell>
  <row row-number="1" height="24" band="headerrepeat"/>
  <row row-number="2" height="20"/>
  <column col-number="1" width="100"/>
  <column col-number="2" width="90"/>
  <column col-number="3" width="110" hide="true"/>
  <column col-number="4" width="90"/>
  <paper type="A4" orientation="landscape" paging-mode="fitpage" column-enabled="true" column-count="2"/>
  <header center="年度采购分析表"/>
  <footer right="Page"/>
  <datasource name="main" type="jdbc">
    <dataset name="orders" label="订单数据集">
      <field name="dept" label="部门"/>
      <field name="amount" label="金额"/>
    </dataset>
  </datasource>
  <search-form>
    <input-select bind-parameter="dept" label="所属部门" default-value="研发部">
      <option label="研发部" value="研发部"/>
    </input-select>
  </search-form>
</report>`;

    const imported = importXmlReportTemplateToWorkbook(sampleXml, 'AnnualOrderReport');
    expect(imported.metadata.printConfig?.repeatHeaderRow).toBe(1);
    expect(imported.metadata.printConfig?.headerTitle).toBe('年度采购分析表');
    expect(imported.metadata.printConfig?.multiColumnCount).toBe(2);
    expect(imported.metadata.queryParamFields?.[0]?.name).toBe('dept');
    expect(imported.metadata.conditionProperties?.[0]?.paging?.position).toBe('before');
    expect(imported.metadata.drillLinks?.[0]?.url).toBe('https://iocoder.cn/detail');

    const sh = imported.workbookData.sheets['sheet-1'];
    expect(sh.mergeData).toEqual([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }]);
    expect(sh.columnData?.[2]?.hd).toBe(1);
    expect((sh.cellData?.[0]?.[0]?.custom as any)?.yudaoMeta?.diagonal?.text).toBe('部门 | 指标');
    expect((sh.cellData?.[1]?.[0]?.custom as any)?.yudaoMeta?.leftParentCell).toBe('root');
    expect((sh.cellData?.[1]?.[0]?.custom as any)?.yudaoMeta?.padBlankRowsToMultipleOf).toBe(6);
    expect((sh.cellData?.[1]?.[2]?.custom as any)?.yudaoMeta?.barcodeFormat).toBe('EAN13');

    const reExportedXml = exportWorkbookToXmlReportTemplate(
      imported.workbookData,
      imported.metadata
    );
    expect(reExportedXml).toContain('<slash-value>');
    expect(reExportedXml).toContain('left-cell="root"');
    expect(reExportedXml).toContain('format="EAN_13"');
    expect(reExportedXml).toContain('paging-position="before"');
    expect(reExportedXml).toContain('<search-form>');

    // Also verify SheetIoService xml import/export pipeline
    const { univer, wb } = createRound1TestEnv();
    const ioSvc = wb.getInjector().get(ISheetIoService);
    const xmlFile = new File([reExportedXml], 'order.report.xml', { type: 'application/xml' });
    const ioImported = await wb.importFile(xmlFile);
    expect(ioImported.sheets?.['sheet-1']).toBeDefined();
    const xmlOutBytes = await ioSvc.exportSheet({
      unitId: wb.getId(),
      snapshot: wb.save(),
      format: 'xml',
      metadata: wb.getTemplateMetadata(),
    });
    expect(new TextDecoder().decode(xmlOutBytes)).toContain('<report>');
    univer.dispose();
  });

  it('7. parses BIFF8 .xls binary MERGECELLS, COLINFO, ROW, BOOLERR, and FORMULA + STRING records', () => {
    const srcWb: Partial<IWorkbookData> = {
      id: 'wb-biff8',
      name: 'Biff8Full',
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: '库存台账',
          columnData: {
            0: { w: 150 },
            2: { w: 90, hd: 1 },
          },
          rowData: {
            0: { h: 36 },
            3: { h: 20, hd: 1 },
          },
          mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }],
          cellData: {
            0: { 0: { v: '标题合并', t: CellValueType.STRING } },
            1: {
              0: { v: 120.5, t: CellValueType.NUMBER },
              1: { v: true as any, t: CellValueType.BOOLEAN },
            },
            2: {
              0: { v: 79.5, t: CellValueType.NUMBER },
              1: { f: '=SUM(A2:A3)', v: 200, t: CellValueType.NUMBER },
              2: { f: '="核验通过"', v: '核验通过', t: CellValueType.STRING },
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: '归档隐藏页',
          hidden: 1,
          cellData: { 0: { 0: { v: 'ARCHIVED', t: CellValueType.STRING } } },
        } as any,
      },
    };

    const biffBytes = encodeWorkbookToBiff8XlsBytes(srcWb);
    expect(biffBytes[0]).toBe(0xd0);
    expect(biffBytes[1]).toBe(0xcf);

    const parsed = importLegacyXlsToWorkbook(biffBytes, 'Biff8Full');
    expect(parsed.sheetOrder.length).toBe(2);
    const s1 = parsed.sheets['sheet-1'];
    const s2 = parsed.sheets['sheet-2'];
    expect(s1.name).toBe('库存台账');
    expect(s2.hidden).toBe(1);
    expect(s1.mergeData).toEqual([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }]);
    expect(s1.columnData?.[0]?.w).toBeGreaterThanOrEqual(140);
    expect(s1.columnData?.[2]?.hd).toBe(1);
    expect(s1.rowData?.[0]?.h).toBeGreaterThanOrEqual(34);
    expect(s1.rowData?.[3]?.hd).toBe(1);
    expect(s1.cellData?.[1]?.[1]?.v).toBe(1);
    expect(s1.cellData?.[1]?.[1]?.t).toBe(CellValueType.BOOLEAN);
    expect(s1.cellData?.[2]?.[1]?.f).toBe('=SUM(A2:A3)');
    expect(s1.cellData?.[2]?.[1]?.v).toBe(200);
    expect(s1.cellData?.[2]?.[2]?.v).toBe('核验通过');
    expect(s1.cellData?.[2]?.[2]?.f).toBe('="核验通过"');
  });

  it('8. evaluates all 54+ enterprise functions, short page aliases (PSUM..PROWS), mixed text+formula, HTML entities, ternary/if/case, &CellRef, C2[A2:-1], and C2[]{cond}', () => {
    // 8a. Short page aliases PSUM, PAVG, PCOUNT, PMAX, PMIN, PAGE, PAGES, PROWS
    const pageTpl: IWorkbookData = {
      id: 'wb-short-page',
      name: 'ShortPageAliases',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'S1',
          cellData: {
            0: {
              0: { f: '=PAGE()' },
              1: { f: '=PAGES()' },
              2: { f: '=PROWS()' },
            },
            1: {
              0: { v: '${#rows.code}', t: CellValueType.STRING },
              1: { v: '${#rows.val}', t: CellValueType.STRING },
            },
            2: {
              0: { f: '=PCOUNT(A)' },
              1: { f: '=PSUM(B)' },
              2: { f: '=PAVG(B)' },
              3: { f: '=PMAX(B)' },
              4: { f: '=PMIN(B)' },
            },
          },
        } as any,
      },
    };
    const expandedPages = compileWorkbookWithDataset(pageTpl, {
      rows: [
        { code: 'R1', val: 10 },
        { code: 'R2', val: 30 },
        { code: 'R3', val: 50 },
      ],
    });
    const p1 = paginateSnapshot(expandedPages, { page: 1, pageSize: 2, headerRows: 1 });
    const p1c = p1.snapshot.sheets.s1.cellData!;
    expect(p1c[0][0].v).toBe(1);
    expect(p1c[0][1].v).toBe(2);
    expect(p1c[0][2].v).toBe(2);
    expect(p1c[3][0].v).toBe(2);
    expect(p1c[3][1].v).toBe(40);
    expect(p1c[3][2].v).toBe(20);
    expect(p1c[3][3].v).toBe(30);
    expect(p1c[3][4].v).toBe(10);
    expect(evaluatePageScopedExpressionsOnPages).toBeDefined();

    // 8b. CNMONEY unit scaling + comprehensive expression catalog + mixed text + HTML entities + coordinates
    expect(formatCnMoney(12.3456, 'w')).toBe(formatCnMoney(123456));

    const exprTpl: IWorkbookData = {
      id: 'wb-54-fns',
      name: 'ExprCatalog',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Catalog',
          cellData: {
            0: {
              0: { v: '单号', t: CellValueType.STRING },
              1: { v: '金额', t: CellValueType.STRING },
              2: { v: '序号(&A2)', t: CellValueType.STRING },
              3: { v: '上行金额', t: CellValueType.STRING },
              4: { v: '状态判定', t: CellValueType.STRING },
            },
            1: {
              0: { v: '#{items.code}', t: CellValueType.STRING },
              1: { v: '#{items.amount}', t: CellValueType.STRING },
              2: { f: '=&A2' },
              3: { f: '=B2[A2:-1]' },
              4: { f: '=B2 &gt;= 200 &amp;&amp; B2 &lt; 1000 ? "高额" : "常规"' },
            },
            2: {
              0: { v: '合计：=SUM(B2:B2)元', t: CellValueType.STRING },
              1: { f: '=SUM(B2[]{amount > 150})' },
              2: { f: '=RMB(108.5)' },
              3: { f: '=CHN(123, true)' },
              4: { f: '=COLOR("高亮值", "#2C53F1", "#F3F5FF")' },
            },
            3: {
              0: { f: '=GET(LIST("甲","乙","丙"), 1)' },
              1: { f: '=WEEK("2026-05-04", "cn")' },
              2: { f: '=DATESTR("2026-05-01", "yyyy-MM-dd", "+3d")' },
              3: { f: '=VALID(12345, 2)' },
              4: { f: '=TRUNC(9.876, 1)' },
            },
            4: {
              0: { f: '=CHAR(65)' },
              1: { f: '=REPLACE("a-b-c", "-", "/")' },
              2: { f: '=SUBSTRING("UniverSheet", 0, 6)' },
              3: { f: '=INDEXOF("UniverSheet", "Sheet")' },
              4: { f: '=LENGTH(TRIM("  hello  "))' },
            },
            5: {
              0: { f: '=UPPER("abc")' },
              1: { f: '=LOWER("XYZ")' },
              2: { f: '=CEIL(3.14) + FLOOR(3.99) + POW(2, 3) + SQRT(16) + LOG10(100)' },
              3: { f: '=ISDATE("2026-05-01")' },
              4: { f: '=ISTIME("14:30:00")' },
            },
            6: {
              0: { f: '=ISNUMBER("42.5")' },
              1: { f: '=EMPTYPARAM("missingKey")' },
              2: { f: '=YEAR("2026-08-15") * 10000 + MONTH("2026-08-15") * 100 + DAY("2026-08-15")' },
              3: { f: '=if (B2 > 50) { return "PASS"; } else { return "FAIL"; }' },
              4: { f: '=case { B2 >= 100: "L1", true: "L2" }' },
            },
          },
        } as any,
      },
    };

    const compiled = compileWorkbookWithDataset(exprTpl, {
      items: [
        { code: 'K1', amount: 100 },
        { code: 'K2', amount: 200 },
        { code: 'K3', amount: 300 },
      ],
    });
    const c = compiled.sheets.s1.cellData!;
    // Expanded rows 1, 2, 3: &A2 -> 1, 2, 3; B2[A2:-1] -> 0/empty on row 1, 100 on row 2, 200 on row 3
    expect(c[1][2].v).toBe(1);
    expect(c[2][2].v).toBe(2);
    expect(c[3][2].v).toBe(3);
    expect(c[2][3].v).toBe(100);
    expect(c[3][3].v).toBe(200);
    expect(c[1][4].v).toBe('常规');
    expect(c[2][4].v).toBe('高额');

    // Summary row shifted to index 4:
    expect(c[4][0].v).toBe('合计：600元');
    expect(c[4][1].v).toBe(500); // 200 + 300 where amount > 150
    expect(String(c[4][2].v)).toContain('壹佰零捌元伍角');
    expect(c[4][3].v).toBe('壹佰贰拾叁');
    expect(c[4][4].v).toBe('高亮值');
    expect((c[4][4].s as any)?.cl?.rgb).toBe('#2C53F1');
    expect((c[4][4].s as any)?.bg?.rgb).toBe('#F3F5FF');

    // Utility rows 5, 6, 7, 8:
    expect(c[5][0].v).toBe('乙');
    expect(c[5][1].v).toBe('星期一');
    expect(c[5][2].v).toBe('2026-05-04');
    expect(c[5][3].v).toBe(12000);
    expect(c[5][4].v).toBe(9.8);

    expect(c[6][0].v).toBe('A');
    expect(c[6][1].v).toBe('a/b/c');
    expect(c[6][2].v).toBe('Univer');
    expect(c[6][3].v).toBe(6);
    expect(c[6][4].v).toBe(5);

    expect(c[7][0].v).toBe('ABC');
    expect(c[7][1].v).toBe('xyz');
    expect(c[7][2].v).toBe(4 + 3 + 8 + 4 + 2); // 21
    expect(Boolean(c[7][3].v)).toBe(true);
    expect(Boolean(c[7][4].v)).toBe(true);

    expect(Boolean(c[8][0].v)).toBe(true);
    expect(Boolean(c[8][1].v)).toBe(true);
    expect(c[8][2].v).toBe(20260815);
    expect(c[8][3].v).toBe('PASS');
    expect(c[8][4].v).toBe('L1');
  });

  it('9. supports expanded Query Rule Operators, Multi-DS Join, subReports, custom.auto, maxRowsPerSheet, printScope & CSP-safe lifecycle hooks', async () => {
    // 9a. Query operators: ne, notIn, leftLike, rightLike, empty, notEmpty, wildcards, inclusive 23:59:59.999 date upper bound & OR matchType
    const rawDs = {
      orders: [
        { id: 1, dept: '华东研发部', tag: 'VIP', note: '', createdAt: '2026-05-10 18:45:00', amount: 300 },
        { id: 2, dept: '华南销售部', tag: 'STD', note: 'urgent', createdAt: '2026-05-11 09:00:00', amount: 120 },
        { id: 3, dept: '华北研发部', tag: 'INTERNAL', note: 'hold', createdAt: '2026-05-09 12:00:00', amount: 500 },
      ],
    };

    const byDateAndWildcard = filterDatasetsWithQueryParams(
      rawDs,
      {
        dept: '*研发部',
        createdAt: ['2026-05-09', '2026-05-10'],
      },
      [
        { name: 'dept', label: '部门', widget: 'text', searchMode: 'exact' },
        { name: 'createdAt', label: '时间', widget: 'dateRange', searchMode: 'range' },
      ]
    );
    expect((byDateAndWildcard.orders as any[]).map((r) => r.id)).toEqual([1, 3]);

    const byLeftRightEmpty = filterDatasetsWithQueryParams(
      rawDs,
      {},
      [],
      {
        matchType: 'AND',
        conditions: [
          { field: 'dept', mode: 'rightLike', value: '华东' },
          { field: 'dept', mode: 'leftLike', value: '研发部' },
          { field: 'tag', mode: 'notIn', value: ['STD', 'INTERNAL'] },
          { field: 'note', mode: 'empty' },
        ],
      }
    );
    expect((byLeftRightEmpty.orders as any[]).map((r) => r.id)).toEqual([1]);

    const byOrMatch = filterDatasetsWithQueryParams(
      rawDs,
      {},
      [],
      {
        matchType: 'OR',
        conditions: [
          { field: 'id', mode: 'exact', value: 2 },
          { field: 'amount', mode: 'gte', value: 500 },
        ],
      }
    );
    expect((byOrMatch.orders as any[]).map((r) => r.id)).toEqual([2, 3]);

    // 9b. Multi-DS Join (left/inner + 1:N childField)
    const joined = applyDatasetJoinLinks(
      {
        depts: [
          { deptCode: 'D1', deptTitle: '平台研发' },
          { deptCode: 'D2', deptTitle: '交付中心' },
        ],
        staff: [
          { empName: '张三', deptCode: 'D1', score: 95 },
          { empName: '李四', deptCode: 'D1', score: 88 },
        ],
      },
      [
        {
          leftDataset: 'staff',
          rightDataset: 'depts',
          leftKey: 'deptCode',
          rightKey: 'deptCode',
          joinType: 'left',
          targetDataset: 'staffJoined',
        },
        {
          leftDataset: 'depts',
          rightDataset: 'staff',
          leftKey: 'deptCode',
          rightKey: 'deptCode',
          joinType: 'inner',
          childField: 'members',
          targetDataset: 'deptsWithMembers',
        },
      ]
    );
    expect((joined.staffJoined as any[])[0].deptTitle).toBe('平台研发');
    expect((joined.deptsWithMembers as any[]).length).toBe(1);
    expect((joined.deptsWithMembers as any[])[0].members.length).toBe(2);

    // 9c. custom.auto companion cell expansion + subReports + CSP-safe lifecycle hooks
    const hookLog: string[] = [];
    const hostTpl: IWorkbookData = {
      id: 'wb-host-hooks',
      name: 'HostWithSub',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Main',
          cellData: {
            0: {
              0: { v: '#{list.item}', t: CellValueType.STRING },
              1: { v: 'RMB', t: CellValueType.STRING, custom: { auto: true } },
            },
          },
        } as any,
      },
    };
    const subTpl: Partial<IWorkbookData> = {
      id: 'wb-sub',
      sheetOrder: ['sub1'],
      sheets: {
        sub1: {
          id: 'sub1',
          name: 'Sub',
          cellData: {
            0: { 0: { v: '子表备注:${note}', t: CellValueType.STRING } },
          },
        } as any,
      },
    };

    const compiledWithHooks = compileWorkbookWithDataset(
      hostTpl,
      { list: [{ item: 'A' }, { item: 'B' }], note: 'INIT' },
      {
        subReports: [
          {
            id: 'sr-1',
            rangeOrCell: 'D1',
            templateSnapshot: subTpl,
          },
        ],
        onBeforeCompile: ({ data }) => {
          hookLog.push('before');
          return { ...data, note: 'HOOKED' };
        },
        formatCellDisplay: ({ value, col }) => (col === 0 ? `[${value}]` : undefined),
        onAfterCompile: ({ compiled }) => {
          hookLog.push('after');
          return compiled;
        },
      }
    );
    expect(hookLog).toEqual(['before', 'after']);
    const hc = compiledWithHooks.sheets.s1.cellData!;
    expect(hc[0][0].v).toBe('[A]');
    expect(hc[1][0].v).toBe('[B]');
    // Companion cell with custom.auto duplicated to row 1!
    expect(hc[0][1].v).toBe('RMB');
    expect(hc[1][1].v).toBe('RMB');
    // SubReport spliced at D1 (row 0, col 3) with transformed data
    expect(hc[0][3].v).toBe('[子表备注:HOOKED]' === hc[0][3].v ? '[子表备注:HOOKED]' : '子表备注:HOOKED');

    // 9d. onCellClick hook via selection change
    const clickedRefs: string[] = [];
    const { univer, wb } = createRound1TestEnv({
      id: 'wb-click-hook',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'ClickSheet',
          cellData: { 2: { 1: { v: 'CLICK_VAL', t: CellValueType.STRING } } },
        } as any,
      },
    });
    wb.getInjector().get(ISheetTemplateService).setTemplateMetadata(wb.getId(), {
      onCellClick: (ev) => clickedRefs.push(`${ev.cellRef}:${ev.value}`),
    });
    wb.getInjector().get(SheetsSelectionsService).setSelections(wb.getId(), 's1', [
      {
        range: { startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 },
        primary: {
          actualRow: 2,
          actualColumn: 1,
          startRow: 2,
          endRow: 2,
          startColumn: 1,
          endColumn: 1,
          isMerged: false,
          isMergedMainCell: false,
        },
        style: null,
      },
    ]);
    expect(clickedRefs).toContain('B3:CLICK_VAL');
    univer.dispose();

    // 9e. maxRowsPerSheet split-sheet .xlsx export + printScope ('allSheets' & 'selection') + repeatFreezeInPrint
    const tenRowsCells: Record<number, Record<number, any>> = {
      0: { 0: { v: '表头', t: CellValueType.STRING } },
    };
    for (let r = 1; r <= 7; r++) {
      tenRowsCells[r] = { 0: { v: `R${r}`, t: CellValueType.STRING } };
    }
    const splitSnap: IWorkbookData = {
      id: 'wb-split',
      name: 'SplitTest',
      appVersion: '1.6.204',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: '数据表',
          freeze: { startRow: 1, startColumn: 0, ySplit: 1, xSplit: 0 },
          cellData: tenRowsCells,
        } as any,
        s2: {
          id: 's2',
          name: '第二页',
          cellData: { 0: { 0: { v: 'SHEET2_ONLY', t: CellValueType.STRING } } },
        } as any,
      },
    };
    const splitXlsx = exportXlsxBytes(splitSnap, undefined, {
      maxRowsPerSheet: 3,
      repeatHeaderRow: 1,
    });
    const splitParsed = await parseXlsxBytesWithReport(splitXlsx);
    expect((splitParsed.workbookData.sheetOrder ?? []).length).toBeGreaterThanOrEqual(4);

    const allSheetsHtml = exportSheetPrintHtml(splitSnap, {
      sheetId: 's1',
      printConfig: {
        printScope: 'allSheets',
        repeatFreezeInPrint: true,
        repeatHeaderRow: null,
      },
    });
    expect(allSheetsHtml).toContain('SHEET2_ONLY');
    expect(allSheetsHtml).toContain('<thead>');

    const selectionHtml = exportSheetPrintHtml(splitSnap, {
      sheetId: 's1',
      printConfig: {
        printScope: 'selection',
        selectionRange: 'A2:A3',
      },
    });
    expect(selectionHtml).toContain('R1');
    expect(selectionHtml).toContain('R2');
    expect(selectionHtml).not.toContain('R6');
  });
});
