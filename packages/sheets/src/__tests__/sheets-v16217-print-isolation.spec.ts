import { CellValueType, type IWorkbookData, LocaleType } from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import {
  decodeXlsxWithReport,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  inspectWorkbookExportCapabilities,
  type ISheetPrintConfig,
  normalizeWorkbookPrintConfig,
  PRINT_CONFIG_CONFLICT_WARNING_CODE,
  resolveWorksheetPrintConfig,
} from '../index';

function extractStoreZipEntries(zipBytes: Uint8Array): Record<string, string> {
  const out: Record<string, string> = {};
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder('utf-8');
  let offset = 0;
  while (offset + 30 <= zipBytes.length) {
    const sig = view.getUint32(offset, true);
    if (sig !== 0x04034b50) break;
    const compMethod = view.getUint16(offset + 8, true);
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const nameBytes = zipBytes.subarray(offset + 30, offset + 30 + nameLen);
    const name = decoder.decode(nameBytes);
    const dataStart = offset + 30 + nameLen + extraLen;
    const dataBytes = zipBytes.subarray(dataStart, dataStart + compSize);
    if (compMethod === 0) {
      out[name] = decoder.decode(dataBytes);
    }
    offset = dataStart + compSize;
  }
  return out;
}

describe('v1.6.217 XLSX Per-Worksheet Print Config Isolation, Defaults, Blank vs Unset & Conflict Diagnostics', () => {
  it('1. exact multi-sheet Chrome reproducer: Sheet1 print titles, print area, and footer NEVER bleed into Sheet2 across decodeXlsx -> exportXlsxBytesWithReport', async () => {
    // Step 1-3: Construct source XLSX where Sheet1 has landscape + $1:$2 + A1:H50 + footer "Sheet1 only",
    // and Sheet2 has ONLY portrait (no print titles, no print area, no footer).
    const sourceWb: IWorkbookData = {
      id: 'wb-repro-16217',
      name: 'TwoSheetPrintRepro',
      appVersion: '1.6.217',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          cellData: {
            0: { 0: { v: 'Title Row 1', t: CellValueType.STRING } },
            1: { 0: { v: 'Title Row 2', t: CellValueType.STRING } },
            2: { 0: { v: 'Body 1', t: CellValueType.STRING } },
          },
          custom: {
            printConfig: {
              orientation: 'landscape',
              paperOrientation: 'landscape',
              repeatHeaderRow: 2,
              printArea: 'A1:H50',
              footerCenter: 'Sheet1 only',
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: 'Sheet2',
          cellData: {
            0: { 0: { v: 'Sheet2 Plain Row', t: CellValueType.STRING } },
          },
          custom: {
            printConfig: {
              orientation: 'portrait',
              paperOrientation: 'portrait',
            },
          },
        } as any,
      },
    };

    const inputXlsxBytes = exportXlsxBytes(sourceWb);
    const inputXml = extractStoreZipEntries(inputXlsxBytes);
    // Sanity-check input XLSX matches exact reproduction preconditions
    expect(inputXml['xl/worksheets/sheet1.xml']).toContain('orientation="landscape"');
    expect(inputXml['xl/worksheets/sheet1.xml']).toContain('<oddFooter>&amp;CSheet1 only</oddFooter>');
    expect(inputXml['xl/worksheets/sheet2.xml']).toContain('orientation="portrait"');
    expect(inputXml['xl/worksheets/sheet2.xml']).not.toContain('<headerFooter>');
    expect(inputXml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'Sheet1'!$A$1:$H$50</definedName>`
    );
    expect(inputXml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Titles" localSheetId="0">'Sheet1'!$1:$2</definedName>`
    );
    expect(inputXml['xl/workbook.xml']).not.toContain('localSheetId="1"');

    // Step 4: decodeXlsx -> encodeXlsxWithReport
    const decoded = await decodeXlsxWithReport(inputXlsxBytes, 'repro.xlsx');
    expect(decoded.warnings).toEqual([]);

    // Verify decoded YUDAO_SHEETS_PRINT_CONFIG does NOT clone Sheet1 fields onto root on multi-sheet workbooks
    const printRes = decoded.workbookData.resources?.find(
      (r) => r.name === 'YUDAO_SHEETS_PRINT_CONFIG'
    );
    expect(printRes).toBeDefined();
    const parsedPrintRes = JSON.parse(printRes!.data);
    expect(parsedPrintRes.printArea).toBeUndefined();
    expect(parsedPrintRes.repeatHeaderRow).toBeUndefined();
    expect(parsedPrintRes.footerCenter).toBeUndefined();
    expect(parsedPrintRes.bySheetId).toBeDefined();

    const exportedReport = await exportXlsxBytesWithReport(decoded.workbookData as IWorkbookData);
    expect(exportedReport.warnings).toEqual([]);

    // Step 5: Inspect exported Sheet1 & Sheet2 XML and workbook definedNames
    const outXml = extractStoreZipEntries(exportedReport.bytes);
    expect(outXml['xl/worksheets/sheet1.xml']).toContain('orientation="landscape"');
    expect(outXml['xl/worksheets/sheet1.xml']).toContain('<oddFooter>&amp;CSheet1 only</oddFooter>');
    expect(outXml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'Sheet1'!$A$1:$H$50</definedName>`
    );
    expect(outXml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Titles" localSheetId="0">'Sheet1'!$1:$2</definedName>`
    );

    // Sheet2 MUST remain portrait with ZERO Print_Area, ZERO Print_Titles, ZERO footer!
    expect(outXml['xl/worksheets/sheet2.xml']).toContain('orientation="portrait"');
    expect(outXml['xl/worksheets/sheet2.xml']).not.toContain('Sheet1 only');
    expect(outXml['xl/worksheets/sheet2.xml']).not.toContain('<headerFooter>');
    expect(outXml['xl/worksheets/sheet2.xml']).not.toContain('<oddFooter>');
    expect(outXml['xl/workbook.xml']).not.toContain('localSheetId="1"');
    expect(outXml['xl/workbook.xml']).not.toContain(`'Sheet2'!`);

    // Second round-trip decode confirms Sheet2 stays completely clean
    const reDecoded = await decodeXlsxWithReport(exportedReport.bytes);
    const s2Sid = reDecoded.workbookData.sheetOrder![1];
    const s2Cfg = resolveWorksheetPrintConfig(reDecoded.workbookData, s2Sid);
    expect(s2Cfg.orientation).toBe('portrait');
    expect(s2Cfg.printArea).toBeUndefined();
    expect(s2Cfg.repeatHeaderRow).toBeUndefined();
    expect(s2Cfg.footerCenter).toBeUndefined();
  });

  it('2. single-sheet round-trip preserves settings and adding a second sheet later does NOT inherit Sheet1 print settings', async () => {
    const singleWb: IWorkbookData = {
      id: 'wb-single-16217',
      name: 'SingleSheet',
      appVersion: '1.6.217',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['only'],
      sheets: {
        only: {
          id: 'only',
          name: 'Main',
          cellData: { 0: { 0: { v: 'Only', t: CellValueType.STRING } } },
          custom: {
            printConfig: {
              paperSize: 'A4',
              orientation: 'landscape',
              repeatHeaderRow: 1,
              printArea: 'A1:D20',
              footerRight: 'Page &P',
            },
          },
        } as any,
      },
    };

    const firstOut = await exportXlsxBytesWithReport(singleWb);
    expect(firstOut.warnings).toEqual([]);

    const decoded = await decodeXlsxWithReport(firstOut.bytes);
    const onlySid = decoded.workbookData.sheetOrder![0];
    expect(resolveWorksheetPrintConfig(decoded.workbookData, onlySid)).toMatchObject({
      paperSize: 'A4',
      orientation: 'landscape',
      repeatHeaderRow: 1,
      printArea: 'A1:D20',
      footerRight: 'Page &P',
    });

    // Now user inserts a second blank worksheet in memory without printConfig
    decoded.workbookData.sheetOrder!.push('added-s2');
    decoded.workbookData.sheets!['added-s2'] = {
      id: 'added-s2',
      name: 'AddedSheet2',
      cellData: { 0: { 0: { v: 'Fresh', t: CellValueType.STRING } } },
    } as any;

    const secondOut = await exportXlsxBytesWithReport(decoded.workbookData as IWorkbookData);
    expect(secondOut.warnings).toEqual([]);
    const xml = extractStoreZipEntries(secondOut.bytes);
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('<headerFooter>');
    expect(xml['xl/workbook.xml']).not.toContain(`'AddedSheet2'!`);
    expect(xml['xl/workbook.xml']).not.toContain('localSheetId="1"');
  });

  it('3. multi-source conflicts obey deterministic precedence (sheets[sid].custom > __templateMetadata > YUDAO_SHEETS_PRINT_CONFIG) and emit PRINT_CONFIG_CONFLICT', async () => {
    const conflictWb: IWorkbookData & Record<string, any> = {
      id: 'wb-conflict-16217',
      name: 'ConflictWb',
      appVersion: '1.6.217',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Summary',
          cellData: { 0: { 0: { v: 'S1', t: CellValueType.STRING } } },
          custom: {
            printConfig: {
              printArea: 'A1:C10',
              orientation: 'landscape',
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: 'Details',
          cellData: { 0: { 0: { v: 'S2', t: CellValueType.STRING } } },
        } as any,
      },
      __templateMetadata: {
        printConfig: {
          workbookDefaults: {
            paperSize: 'A4',
          },
          bySheetId: {
            s1: {
              printArea: 'A1:F20',
              footerCenter: 'From TemplateMeta',
            },
          },
        },
      },
      resources: [
        {
          name: 'YUDAO_SHEETS_PRINT_CONFIG',
          data: JSON.stringify({
            workbookDefaults: {
              paperSize: 'Legal',
            },
            bySheetId: {
              s1: {
                printArea: 'A1:H50',
                orientation: 'portrait',
                footerCenter: 'From Resource',
                repeatHeaderRow: 3,
              },
            },
          }),
        },
      ],
    };

    // Pre-export capability check also surfaces PRINT_CONFIG_CONFLICT
    const cap = inspectWorkbookExportCapabilities(conflictWb);
    expect(
      cap.structuredWarnings.filter((w) => w.code === PRINT_CONFIG_CONFLICT_WARNING_CODE).length
    ).toBeGreaterThanOrEqual(2);

    const report = await exportXlsxBytesWithReport(conflictWb);
    const conflictWarnings = report.warnings.filter(
      (w) => w.code === PRINT_CONFIG_CONFLICT_WARNING_CODE
    );
    expect(conflictWarnings.some((w) => w.ref === 'Summary')).toBe(true);
    expect(conflictWarnings.some((w) => w.ref === 'workbookDefaults')).toBe(true);

    // Verify highest-priority values won on Summary (s1) and workbookDefaults
    const xml = extractStoreZipEntries(report.bytes);
    // workbookDefaults: __templateMetadata ('A4' -> code 9) > resource ('Legal' -> code 5)
    expect(xml['xl/worksheets/sheet1.xml']).toContain('paperSize="9"');
    // s1 orientation: sheets[s1].custom ('landscape') > resource ('portrait')
    expect(xml['xl/worksheets/sheet1.xml']).toContain('orientation="landscape"');
    // s1 footerCenter: __templateMetadata ('From TemplateMeta') > resource ('From Resource')
    expect(xml['xl/worksheets/sheet1.xml']).toContain(
      '<oddFooter>&amp;CFrom TemplateMeta</oddFooter>'
    );
    // s1 printArea: sheets[s1].custom ('A1:C10') > __templateMetadata ('A1:F20') > resource ('A1:H50')
    expect(xml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'Summary'!$A$1:$C$10</definedName>`
    );
    // Non-conflicting field from resource (`repeatHeaderRow: 3`) still merges cleanly
    expect(xml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Titles" localSheetId="0">'Summary'!$1:$3</definedName>`
    );
    // Sheet2 inherits explicit workbookDefaults.paperSize = 'A4' (code 9), nothing from s1!
    expect(xml['xl/worksheets/sheet2.xml']).toContain('paperSize="9"');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('From TemplateMeta');
    expect(xml['xl/workbook.xml']).not.toContain(`'Details'!`);
  });

  it('4. normalizes historical workbook-only printConfig AND heals saved 1.6.216 root-mirrored multi-sheet snapshots', async () => {
    // 4a. True legacy workbook-only format (no bySheetId, no workbookDefaults, no sheets[*].custom.printConfig)
    const legacyWb: IWorkbookData = {
      id: 'wb-legacy-only',
      name: 'LegacyWb',
      appVersion: '1.6.205',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: { id: 's1', name: 'One', cellData: { 0: { 0: { v: 1 } } } } as any,
        s2: { id: 's2', name: 'Two', cellData: { 0: { 0: { v: 2 } } } } as any,
      },
      resources: [
        {
          name: 'YUDAO_SHEETS_PRINT_CONFIG',
          data: JSON.stringify({
            paperSize: 'A3',
            paperOrientation: 'landscape',
            repeatHeaderRow: 1,
          }),
        },
      ],
    };

    const normLegacy = normalizeWorkbookPrintConfig(legacyWb);
    expect(normLegacy.migratedFromLegacyWorkbookConfig).toBe(true);
    expect(normLegacy.warnings).toEqual([]);
    expect(normLegacy.bySheetId.s1?.paperSize).toBe('A3');
    expect(normLegacy.bySheetId.s2?.paperSize).toBe('A3');

    // 4b. Saved 1.6.216 2-sheet snapshot where only Sheet1 had custom.printConfig and YUDAO_SHEETS_PRINT_CONFIG mirrored Sheet1 at root without bySheetId
    const v216SavedWb: IWorkbookData = {
      id: 'wb-v216-heal',
      name: 'HealWb',
      appVersion: '1.6.216',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Sheet1',
          cellData: { 0: { 0: { v: 'A' } } },
          custom: {
            printConfig: {
              orientation: 'landscape',
              printArea: 'A1:H50',
              footerCenter: 'S1 Footer',
            },
          },
        } as any,
        s2: {
          id: 's2',
          name: 'Sheet2',
          cellData: { 0: { 0: { v: 'B' } } },
        } as any,
      },
      resources: [
        {
          name: 'YUDAO_SHEETS_PRINT_CONFIG',
          data: JSON.stringify({
            orientation: 'landscape',
            printArea: 'A1:H50',
            footerCenter: 'S1 Footer',
          }),
        },
      ],
    };

    const healedReport = await exportXlsxBytesWithReport(v216SavedWb);
    expect(healedReport.warnings).toEqual([]);
    const healedXml = extractStoreZipEntries(healedReport.bytes);
    expect(healedXml['xl/worksheets/sheet1.xml']).toContain('S1 Footer');
    expect(healedXml['xl/worksheets/sheet2.xml']).not.toContain('S1 Footer');
    expect(healedXml['xl/workbook.xml']).not.toContain(`'Sheet2'!`);
    expect(healedXml['xl/workbook.xml']).not.toContain('localSheetId="1"');
  });

  it('5. distinguishes unset (undefined -> inherits workbookDefaults) vs explicitly blank (null / "" / 0 / [] -> clears inherited defaults)', async () => {
    const defaultsAndBlankWb: IWorkbookData = {
      id: 'wb-explicit-blank',
      name: 'DefaultsVsBlank',
      appVersion: '1.6.217',
      locale: LocaleType.ZH_CN,
      styles: {},
      sheetOrder: ['inheritSheet', 'clearedSheet'],
      sheets: {
        inheritSheet: {
          id: 'inheritSheet',
          name: 'InheritAll',
          cellData: { 0: { 0: { v: 'Inherit', t: CellValueType.STRING } } },
          // All print fields unset -> should inherit workbookDefaults
        } as any,
        clearedSheet: {
          id: 'clearedSheet',
          name: 'ExplicitBlank',
          cellData: { 0: { 0: { v: 'Blank', t: CellValueType.STRING } } },
          custom: {
            printConfig: {
              orientation: 'portrait',
              printArea: '',
              repeatHeaderRow: null,
              repeatHeaderCol: 0,
              headerCenter: '',
              footerCenter: null,
              rowBreaks: [],
              colBreaks: null,
              margins: null,
            } satisfies Partial<ISheetPrintConfig>,
          },
        } as any,
      },
      resources: [
        {
          name: 'YUDAO_SHEETS_PRINT_CONFIG',
          data: JSON.stringify({
            workbookDefaults: {
              paperSize: 'A4',
              paperOrientation: 'A4_LANDSCAPE',
              printArea: 'A1:F30',
              repeatHeaderRow: 2,
              repeatHeaderCol: 1,
              headerTitle: 'Default Header',
              footerCenter: 'Default Footer',
              rowBreaks: [12],
              colBreaks: [4],
              margins: { left: 25.4, right: 25.4, top: 25.4, bottom: 25.4, header: 12.7, footer: 12.7, unit: 'mm' },
            } satisfies Partial<ISheetPrintConfig>,
          }),
        },
      ],
    };

    const report = await exportXlsxBytesWithReport(defaultsAndBlankWb);
    expect(report.warnings).toEqual([]);
    const xml = extractStoreZipEntries(report.bytes);

    // Sheet 1 (InheritAll) inherits every default
    expect(xml['xl/worksheets/sheet1.xml']).toContain('<pageSetup paperSize="9" orientation="landscape"/>');
    expect(xml['xl/worksheets/sheet1.xml']).toContain('<pageMargins left="1" right="1" top="1" bottom="1"');
    expect(xml['xl/worksheets/sheet1.xml']).toContain('Default Header');
    expect(xml['xl/worksheets/sheet1.xml']).toContain('Default Footer');
    expect(xml['xl/worksheets/sheet1.xml']).toContain('<rowBreaks count="1"');
    expect(xml['xl/worksheets/sheet1.xml']).toContain('<colBreaks count="1"');
    expect(xml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'InheritAll'!$A$1:$F$30</definedName>`
    );
    expect(xml['xl/workbook.xml']).toContain(
      `<definedName name="_xlnm.Print_Titles" localSheetId="0">'InheritAll'!$A:$A,'InheritAll'!$1:$2</definedName>`
    );

    // Sheet 2 (ExplicitBlank) inherits paperSize="9" (unset), overrides orientation="portrait",
    // and suppresses all explicitly cleared items!
    expect(xml['xl/worksheets/sheet2.xml']).toContain('<pageSetup paperSize="9" orientation="portrait"/>');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('<pageMargins ');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('<headerFooter>');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('Default Header');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('Default Footer');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('<rowBreaks ');
    expect(xml['xl/worksheets/sheet2.xml']).not.toContain('<colBreaks ');
    expect(xml['xl/workbook.xml']).not.toContain('localSheetId="1"');
    expect(xml['xl/workbook.xml']).not.toContain(`'ExplicitBlank'!`);
  });
});
