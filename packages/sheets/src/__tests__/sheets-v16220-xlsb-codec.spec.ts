import { deflateRawSync } from 'node:zlib';
import { CellValueType, type IWorkbookData, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  BRT_BUNDLE_SH,
  BRT_CELL_BOOL,
  BRT_CELL_ISST,
  BRT_CELL_REAL,
  BRT_CELL_RK,
  BRT_CELL_ST,
  BRT_COL_INFO,
  BRT_FMLA_BOOL,
  BRT_FMLA_NUM,
  BRT_FMLA_STRING,
  BRT_MERGE_CELL,
  BRT_ROW_HDR,
  BRT_SST_ITEM,
  encodeWorkbookToBiff8XlsBytes,
  exportOdsBytes,
  exportSheetFromUnit,
  exportXlsbBytes,
  exportXlsxBytes,
  extractStoreZipBinaryEntries,
  importXlsbBytes,
  inferSheetFileFormat,
  ISheetIoService,
  isXlsbBytes,
  readBiff12Record,
  SHEET_IO_FORMAT_LIST,
  UniverSheetsExtPlugin,
  writeBiff12Record,
  XLSB_MIME_TYPE,
} from '../index';

function createHeadlessSheetsEnv(initialData?: Partial<IWorkbookData>) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const enterpriseWb = initialData
    ? univerAPI.createEnterpriseWorkbook(initialData)
    : undefined;
  return { univer, univerAPI, enterpriseWb };
}

function collectRecordIds(stream: Uint8Array): number[] {
  const ids: number[] = [];
  let offset = 0;
  while (offset < stream.byteLength) {
    const rec = readBiff12Record(stream, offset);
    if (!rec) break;
    ids.push(rec.id);
    offset = rec.nextOffset;
  }
  return ids;
}

function repackWithDeflate(storeZipBytes: Uint8Array): Uint8Array {
  const entries = extractStoreZipBinaryEntries(storeZipBytes);
  const encoder = new TextEncoder();
  const crcTable = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[i] = c >>> 0;
  }
  const crc32 = (b: Uint8Array) => {
    let crc = 0xffffffff;
    for (let i = 0; i < b.length; i++) crc = crcTable[(crc ^ b[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  };

  let localTotal = 0;
  let cdTotal = 0;
  const items = Object.entries(entries).map(([name, rawBytes]) => {
    const nb = encoder.encode(name);
    const compressed = new Uint8Array(deflateRawSync(rawBytes));
    const off = localTotal;
    localTotal += 30 + nb.length + compressed.length;
    cdTotal += 46 + nb.length;
    return { nb, rawLen: rawBytes.length, comp: compressed, crc: crc32(rawBytes), off };
  });

  const out = new Uint8Array(localTotal + cdTotal + 22);
  const dv = new DataView(out.buffer);
  let p = 0;
  for (const it of items) {
    dv.setUint32(p, 0x04034b50, true);
    dv.setUint16(p + 4, 20, true);
    dv.setUint16(p + 8, 8, true); // DEFLATE
    dv.setUint32(p + 14, it.crc, true);
    dv.setUint32(p + 18, it.comp.length, true);
    dv.setUint32(p + 22, it.rawLen, true);
    dv.setUint16(p + 26, it.nb.length, true);
    p += 30;
    out.set(it.nb, p);
    p += it.nb.length;
    out.set(it.comp, p);
    p += it.comp.length;
  }
  const cdStart = p;
  for (const it of items) {
    dv.setUint32(p, 0x02014b50, true);
    dv.setUint16(p + 4, 20, true);
    dv.setUint16(p + 6, 20, true);
    dv.setUint16(p + 10, 8, true); // DEFLATE
    dv.setUint32(p + 16, it.crc, true);
    dv.setUint32(p + 20, it.comp.length, true);
    dv.setUint32(p + 24, it.rawLen, true);
    dv.setUint16(p + 28, it.nb.length, true);
    dv.setUint32(p + 42, it.off, true);
    p += 46;
    out.set(it.nb, p);
    p += it.nb.length;
  }
  dv.setUint32(p, 0x06054b50, true);
  dv.setUint16(p + 8, items.length, true);
  dv.setUint16(p + 10, items.length, true);
  dv.setUint32(p + 12, cdTotal, true);
  dv.setUint32(p + 16, cdStart, true);
  return out;
}

describe('Wave 4A: Pure-TS BIFF12 `.xlsb` Binary Workbook Bidirectional Codec (v1.6.220)', () => {
  it('encodes and decodes variable-length base-128 BIFF12 records (`readBiff12Record` & `writeBiff12Record`)', () => {
    expect(XLSB_MIME_TYPE).toBe('application/vnd.ms-excel.sheet.binary.macroEnabled.12');
    expect(readBiff12Record(new Uint8Array(0), 0)).toBeNull();

    // 1-byte record ID (`0x0013`) + 1-byte length (`5`)
    const smallPayload = new Uint8Array([1, 2, 3, 4, 5]);
    const recSmall = writeBiff12Record(BRT_SST_ITEM, smallPayload);
    expect(recSmall[0]).toBe(0x13);
    expect(recSmall[1]).toBe(5);

    // 2-byte record ID (`0x009C` = 156 -> `[0x9C, 0x01]`) + 3-byte varint length (`20000`)
    const largePayload = new Uint8Array(20000);
    for (let i = 0; i < largePayload.length; i++) largePayload[i] = i & 0xff;
    const recLarge = writeBiff12Record(BRT_BUNDLE_SH, largePayload);
    expect(recLarge[0]).toBe(0x9c);
    expect(recLarge[1]).toBe(0x01);

    const combined = new Uint8Array(recSmall.length + recLarge.length);
    combined.set(recSmall, 0);
    combined.set(recLarge, recSmall.length);

    const parsed1 = readBiff12Record(combined, 0);
    expect(parsed1).not.toBeNull();
    expect(parsed1!.id).toBe(BRT_SST_ITEM);
    expect(parsed1!.length).toBe(5);
    expect(Array.from(parsed1!.data)).toEqual([1, 2, 3, 4, 5]);

    const parsed2 = readBiff12Record(combined, parsed1!.nextOffset);
    expect(parsed2).not.toBeNull();
    expect(parsed2!.id).toBe(BRT_BUNDLE_SH);
    expect(parsed2!.length).toBe(20000);
    expect(parsed2!.data[19999]).toBe(19999 & 0xff);
    expect(readBiff12Record(combined, parsed2!.nextOffset)).toBeNull();

    // Truncated payload throws cleanly
    expect(() => readBiff12Record(recLarge.subarray(0, 50), 0)).toThrow(/Truncated BIFF12 record/);
  });

  it('accurately detects `.xlsb` archives via `isXlsbBytes` while rejecting `.xlsx`, `.ods`, `.xls`, and arbitrary bytes', () => {
    const sampleWb: Partial<IWorkbookData> = {
      id: 'wb-detect',
      name: 'Detect Test',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          cellData: { 0: { 0: { v: 'Hello XLSB', t: CellValueType.STRING } } },
        } as any,
      },
    };

    const xlsbBytes = exportXlsbBytes(sampleWb);
    const xlsxBytes = exportXlsxBytes(sampleWb as IWorkbookData);
    const odsBytes = exportOdsBytes(sampleWb);
    const xlsBytes = encodeWorkbookToBiff8XlsBytes(sampleWb);

    expect(isXlsbBytes(xlsbBytes)).toBe(true);
    expect(isXlsbBytes(repackWithDeflate(xlsbBytes))).toBe(true);
    expect(isXlsbBytes(xlsxBytes)).toBe(false);
    expect(isXlsbBytes(odsBytes)).toBe(false);
    expect(isXlsbBytes(xlsBytes)).toBe(false);
    expect(isXlsbBytes(new TextEncoder().encode('A,B,C\n1,2,3'))).toBe(false);
    expect(isXlsbBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04]))).toBe(false);
  });

  it('round-trips multi-sheet `.xlsb` workbooks with CJK strings, RK & IEEE-754 floats, booleans, formulas, column widths, row heights, and merged cells', () => {
    const sourceWb: IWorkbookData = {
      id: 'wb-xlsb-multi',
      name: '集团经营二进制台账',
      appVersion: '1.6.220',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2', 's3'],
      sheets: {
        s1: {
          id: 's1',
          name: '季度汇总',
          columnData: {
            0: { w: 150 },
            1: { w: 120 },
            2: { w: 105 },
            3: { w: 90, hd: 1 },
          },
          rowData: {
            0: { h: 36 },
            3: { h: 28 },
            5: { h: 20, hd: 1 },
          },
          mergeData: [
            { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 },
            { startRow: 1, endRow: 2, startColumn: 3, endColumn: 3 },
          ],
          cellData: {
            0: {
              0: { v: '2026 亚太区营收与利润总览（含税）', t: CellValueType.STRING },
            },
            1: {
              0: { v: '华东事业部', t: CellValueType.STRING },
              1: { v: 1280.5, t: CellValueType.NUMBER }, // RK scaled-100 decimal
              2: { v: 1, t: CellValueType.BOOLEAN },
              3: { v: '合并备注\n第二行明细', t: CellValueType.STRING },
            },
            2: {
              0: { v: '华南事业部', t: CellValueType.STRING },
              1: { v: -320.75, t: CellValueType.NUMBER }, // Negative RK decimal
              2: { v: 0, t: CellValueType.BOOLEAN },
            },
            3: {
              0: { v: '圆周率精度校验', t: CellValueType.STRING },
              1: { v: Math.PI, t: CellValueType.NUMBER }, // Full 64-bit IEEE-754 BrtCellReal
              2: { v: -9876543210.123457, t: CellValueType.NUMBER }, // Large negative 64-bit float
              3: { v: 0, t: CellValueType.NUMBER }, // Zero RK integer
            },
            4: {
              0: { v: '小计与评级', t: CellValueType.STRING },
              1: { f: '=SUM(B2:B3)', v: 959.75, t: CellValueType.NUMBER },
              2: { f: '=IF(B5>500,"超额达成","待提升")', v: '超额达成', t: CellValueType.STRING },
              3: { f: '=B2>0', v: 1, t: CellValueType.BOOLEAN },
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: '跨表税率测算',
          cellData: {
            0: {
              0: { v: '华东事业部', t: CellValueType.STRING }, // Shared string deduplication across sheets
              1: { f: '=季度汇总!B5*1.13', v: 1084.5175, t: CellValueType.NUMBER },
              2: { f: '=ROUND(AVERAGE(季度汇总!B2:B3),2)', v: 479.88, t: CellValueType.NUMBER },
            },
          },
        } as any,
        s3: {
          id: 's3',
          name: '隐藏底稿',
          hidden: 1,
          cellData: {
            0: {
              0: { v: -42, t: CellValueType.NUMBER },
            },
          },
        } as any,
      },
    };

    const xlsbBytes = exportXlsbBytes(sourceWb);
    expect(isXlsbBytes(xlsbBytes)).toBe(true);

    // Inspect raw ZIP OPC parts and BIFF12 record types
    const parts = extractStoreZipBinaryEntries(xlsbBytes);
    expect(parts['[Content_Types].xml']).toBeDefined();
    expect(parts['_rels/.rels']).toBeDefined();
    expect(parts['xl/workbook.bin']).toBeDefined();
    expect(parts['xl/_rels/workbook.bin.rels']).toBeDefined();
    expect(parts['xl/sharedStrings.bin']).toBeDefined();
    expect(parts['xl/worksheets/sheet1.bin']).toBeDefined();
    expect(parts['xl/worksheets/sheet2.bin']).toBeDefined();
    expect(parts['xl/worksheets/sheet3.bin']).toBeDefined();

    const wbRecIds = collectRecordIds(parts['xl/workbook.bin']);
    expect(wbRecIds.filter((id) => id === BRT_BUNDLE_SH)).toHaveLength(3);

    const sstRecIds = collectRecordIds(parts['xl/sharedStrings.bin']);
    // '华东事业部' appears on both s1 and s2 -> deduplicated in SST!
    expect(sstRecIds.filter((id) => id === BRT_SST_ITEM)).toHaveLength(6);

    const ws1RecIds = collectRecordIds(parts['xl/worksheets/sheet1.bin']);
    expect(ws1RecIds).toContain(BRT_COL_INFO);
    expect(ws1RecIds).toContain(BRT_ROW_HDR);
    expect(ws1RecIds).toContain(BRT_CELL_RK);
    expect(ws1RecIds).toContain(BRT_CELL_REAL);
    expect(ws1RecIds).toContain(BRT_CELL_BOOL);
    expect(ws1RecIds).toContain(BRT_CELL_ISST);
    expect(ws1RecIds).toContain(BRT_FMLA_NUM);
    expect(ws1RecIds).toContain(BRT_FMLA_STRING);
    expect(ws1RecIds).toContain(BRT_FMLA_BOOL);
    expect(ws1RecIds).toContain(BRT_MERGE_CELL);

    // Round-trip both Store ZIP and DEFLATE-compressed ZIP (as emitted by desktop Excel)
    for (const candidateBytes of [xlsbBytes, repackWithDeflate(xlsbBytes)]) {
      const restored = importXlsbBytes(candidateBytes, 'Restored XLSB');
      expect(restored.name).toBe('Restored XLSB');
      expect(restored.sheetOrder).toHaveLength(3);

      const sh1 = restored.sheets['sheet-1'];
      const sh2 = restored.sheets['sheet-2'];
      const sh3 = restored.sheets['sheet-3'];

      expect(sh1.name).toBe('季度汇总');
      expect(sh2.name).toBe('跨表税率测算');
      expect(sh3.name).toBe('隐藏底稿');
      expect(sh3.hidden).toBe(1);

      // Column widths & hidden column
      expect(sh1.columnData?.[0]?.w).toBe(150);
      expect(sh1.columnData?.[1]?.w).toBe(120);
      expect(sh1.columnData?.[2]?.w).toBe(105);
      expect(sh1.columnData?.[3]).toEqual({ w: 90, hd: 1 });

      // Row heights & hidden row
      expect(sh1.rowData?.[0]?.h).toBe(36);
      expect(sh1.rowData?.[3]?.h).toBe(28);
      expect(sh1.rowData?.[5]).toEqual({ h: 20, hd: 1 });

      // Merged cells
      expect(sh1.mergeData).toEqual([
        { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 },
        { startRow: 1, endRow: 2, startColumn: 3, endColumn: 3 },
      ]);

      // Cell values & types
      const c1 = sh1.cellData!;
      expect(c1[0][0]).toEqual({
        v: '2026 亚太区营收与利润总览（含税）',
        t: CellValueType.STRING,
      });
      expect(c1[1][0].v).toBe('华东事业部');
      expect(c1[1][1]).toEqual({ v: 1280.5, t: CellValueType.NUMBER });
      expect(c1[1][2]).toEqual({ v: 1, t: CellValueType.BOOLEAN });
      expect(c1[1][3].v).toBe('合并备注\n第二行明细');
      expect(c1[2][1]).toEqual({ v: -320.75, t: CellValueType.NUMBER });
      expect(c1[2][2]).toEqual({ v: 0, t: CellValueType.BOOLEAN });
      expect(c1[3][1]).toEqual({ v: Math.PI, t: CellValueType.NUMBER });
      expect(c1[3][2]).toEqual({ v: -9876543210.123457, t: CellValueType.NUMBER });
      expect(c1[3][3]).toEqual({ v: 0, t: CellValueType.NUMBER });

      // Formulas
      expect(c1[4][1]).toEqual({
        f: '=SUM(B2:B3)',
        v: 959.75,
        t: CellValueType.NUMBER,
      });
      expect(c1[4][2]).toEqual({
        f: '=IF(B5>500,"超额达成","待提升")',
        v: '超额达成',
        t: CellValueType.STRING,
      });
      expect(c1[4][3]).toEqual({
        f: '=B2>0',
        v: 1,
        t: CellValueType.BOOLEAN,
      });

      const c2 = sh2.cellData!;
      expect(c2[0][0].v).toBe('华东事业部');
      expect(c2[0][1]).toEqual({
        f: '=季度汇总!B5*1.13',
        v: 1084.5175,
        t: CellValueType.NUMBER,
      });
      expect(c2[0][2]).toEqual({
        f: '=ROUND(AVERAGE(季度汇总!B2:B3),2)',
        v: 479.88,
        t: CellValueType.NUMBER,
      });

      expect(sh3.cellData?.[0]?.[0]).toEqual({ v: -42, t: CellValueType.NUMBER });
    }
  });

  it('supports inline UTF-16LE strings (`BrtCellSt` `0x0006`) alongside shared strings (`BrtCellIsst` `0x0007`)', () => {
    const inlineWb: Partial<IWorkbookData> = {
      id: 'wb-inline-st',
      name: 'Inline String XLSB',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'InlineSheet',
          cellData: {
            0: {
              0: { v: '内联宽字符 UTF-16LE 🚀', t: CellValueType.STRING },
              1: { v: '', t: CellValueType.STRING },
            },
          },
        } as any,
      },
    };

    const inlineBytes = exportXlsbBytes(inlineWb, { inlineStrings: true });
    const parts = extractStoreZipBinaryEntries(inlineBytes);
    const wsIds = collectRecordIds(parts['xl/worksheets/sheet1.bin']);
    expect(wsIds).toContain(BRT_CELL_ST);
    expect(wsIds).not.toContain(BRT_CELL_ISST);

    const restored = importXlsbBytes(inlineBytes);
    expect(restored.sheets['sheet-1'].cellData?.[0]?.[0]?.v).toBe('内联宽字符 UTF-16LE 🚀');
    expect(restored.sheets['sheet-1'].cellData?.[0]?.[1]?.v).toBe('');
  });

  it('integrates `.xlsb` into `SheetIoService`, `inferSheetFileFormat`, `SHEET_IO_FORMAT_LIST`, `exportSheetFromUnit`, and `FEnterpriseWorkbook.exportToXlsb/importFromXlsb`', async () => {
    expect(SHEET_IO_FORMAT_LIST).toContain('xlsb');
    expect(inferSheetFileFormat('financial-model.xlsb')).toBe('xlsb');
    expect(inferSheetFileFormat('ARCHIVE.XLSB')).toBe('xlsb');

    const { univer, univerAPI, enterpriseWb } = createHeadlessSheetsEnv({
      id: 'wb-io-xlsb',
      name: 'IO Service XLSB',
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: '预算表',
          columnData: { 0: { w: 160 } },
          rowData: { 0: { h: 30 } },
          mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }],
          cellData: {
            0: { 0: { v: '年度预算汇总', t: CellValueType.STRING } },
            1: {
              0: { v: '研发投入', t: CellValueType.STRING },
              1: { v: 2560.5, t: CellValueType.NUMBER },
            },
            2: {
              0: { v: '市场投入', t: CellValueType.STRING },
              1: { v: 1439.5, t: CellValueType.NUMBER },
            },
            3: {
              0: { v: '总计', t: CellValueType.STRING },
              1: { f: '=SUM(B2:B3)', v: 4000, t: CellValueType.NUMBER },
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: '审批状态',
          cellData: {
            0: {
              0: { v: '已审批', t: CellValueType.STRING },
              1: { v: 1, t: CellValueType.BOOLEAN },
            },
          },
        } as any,
      },
    });

    const ioService = univer.__getInjector().get(ISheetIoService);
    const caps = ioService.getIoCapabilities();
    expect(caps.browser.importXlsb).toBe(true);
    expect(caps.browser.exportXlsb).toBe(true);
    expect(caps.formats.import.xlsb.browser).toBe(true);
    expect(caps.formats.export.xlsb.browser).toBe(true);

    // 1. Export via standalone `exportSheetFromUnit`
    const unitExportedBytes = await exportSheetFromUnit(enterpriseWb!, { format: 'xlsb' });
    expect(isXlsbBytes(unitExportedBytes)).toBe(true);

    // 2. Import via `SheetIoService.importSheet` with `.xlsb` File
    const xlsbFile = new File([unitExportedBytes as BlobPart], 'annual-budget.xlsb', {
      type: XLSB_MIME_TYPE,
    });
    const importedSnap = await ioService.importSheet(xlsbFile);
    expect(importedSnap.name).toBe('annual-budget');
    expect(importedSnap.sheetOrder).toHaveLength(2);
    expect(importedSnap.sheets?.['sheet-1']?.name).toBe('预算表');
    expect(importedSnap.sheets?.['sheet-1']?.cellData?.[3]?.[1]).toMatchObject({
      f: '=SUM(B2:B3)',
      v: 4000,
    });
    expect(importedSnap.sheets?.['sheet-2']?.cellData?.[0]?.[1]).toMatchObject({
      v: 1,
      t: CellValueType.BOOLEAN,
    });

    // 3. Auto-detect raw `Uint8Array` in `ioService.importWorkbook` without explicit format
    const autoDetectedSnap = await ioService.importWorkbook(unitExportedBytes);
    expect(autoDetectedSnap.sheets?.['sheet-1']?.name).toBe('预算表');

    // 4. Facade `FEnterpriseWorkbook.exportToXlsb()` & `importFromXlsb(bytes)` round-trip onto a fresh workbook
    const facadeBytes = enterpriseWb!.exportToXlsb();
    expect(isXlsbBytes(facadeBytes)).toBe(true);

    const targetWb = univerAPI.createEnterpriseWorkbook({
      id: 'wb-target-xlsb',
      name: 'Blank Target',
      sheetOrder: ['blank'],
      sheets: {
        blank: { id: 'blank', name: 'Blank', cellData: {} } as any,
      },
    });
    const applied = targetWb.importFromXlsb(facadeBytes, 'Restored via Facade');
    expect(applied.sheetOrder).toHaveLength(2);

    const savedAfterImport = targetWb.save();
    const restoredFirstSheetId = savedAfterImport.sheetOrder[0];
    const restoredSecondSheetId = savedAfterImport.sheetOrder[1];
    expect(savedAfterImport.sheets[restoredFirstSheetId].name).toBe('预算表');
    expect(savedAfterImport.sheets[restoredFirstSheetId].columnData?.[0]?.w).toBe(160);
    expect(savedAfterImport.sheets[restoredFirstSheetId].rowData?.[0]?.h).toBe(30);
    expect(savedAfterImport.sheets[restoredFirstSheetId].mergeData).toEqual([
      { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 },
    ]);
    expect(savedAfterImport.sheets[restoredFirstSheetId].cellData?.[3]?.[1]?.f).toBe('=SUM(B2:B3)');
    expect(savedAfterImport.sheets[restoredSecondSheetId].name).toBe('审批状态');
    expect(savedAfterImport.sheets[restoredSecondSheetId].cellData?.[0]?.[0]?.v).toBe('已审批');

    univer.dispose();
  });
});
