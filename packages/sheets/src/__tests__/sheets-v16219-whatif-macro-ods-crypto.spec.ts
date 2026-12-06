import {
  BorderStyleTypes,
  CellValueType,
  ICommandService,
  IUndoRedoService,
  type IWorkbookData,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import {
  InsertSheetCommand,
  SetRangeValuesCommand,
  SetWorksheetActiveOperation,
  UniverSheetsPlugin,
} from '@univerjs/sheets';
import { describe, expect, it } from 'vitest';
import {
  ApplySheetScenarioCommand,
  buildScenarioSummaryWorksheet,
  compileMacroToFacadeScript,
  decryptXlsxBytes,
  DeleteSheetMacroCommand,
  DeleteSheetScenarioCommand,
  encodeWorkbookToBiff8XlsBytes,
  encryptXlsxBytes,
  evaluateOneVariableDataTable,
  evaluateTwoVariableDataTable,
  exportOdsBytes,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  extractStoreZipEntries,
  GenerateScenarioSummaryCommand,
  getWorkbookMacros,
  getWorkbookScenarios,
  GroupSheetOutlineCommand,
  importOdsBytes,
  importXlsxToSnapshot,
  isEncryptedXlsxBytes,
  ISheetIoService,
  ISheetMacroService,
  type ISheetRecordedMacro,
  ODS_MIME_TYPE,
  parseXlsxBytesWithReport,
  ReplaySheetMacroCommand,
  RunSheetDataTableCommand,
  SaveSheetScenarioCommand,
  SCENARIO_SUMMARY_SHEET_NAME,
  StartSheetMacroRecordCommand,
  StopSheetMacroRecordCommand,
  TrimSheetRangeWhitespaceCommand,
  UniverSheetsExtPlugin,
  XlsxExportError,
  YUDAO_SHEETS_MACROS,
  YUDAO_SHEETS_SCENARIOS,
} from '../index';

function createFinancialModelWorkbook(): IWorkbookData {
  return {
    id: 'wb-whatif-v16219',
    name: 'Financial Sensitivity Model',
    appVersion: '1.6.219',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet1'],
    sheets: {
      sheet1: {
        id: 'sheet1',
        name: '利润测算表',
        rowCount: 40,
        columnCount: 16,
        cellData: {
          0: {
            0: { v: '参数项', t: CellValueType.STRING },
            1: { v: '当前值', t: CellValueType.STRING },
          },
          1: {
            0: { v: '单价 (Price)', t: CellValueType.STRING },
            1: { v: 100, t: CellValueType.NUMBER }, // B2
          },
          2: {
            0: { v: '销量 (Units)', t: CellValueType.STRING },
            1: { v: 50, t: CellValueType.NUMBER }, // B3
          },
          3: {
            0: { v: '固定成本 (Fixed Cost)', t: CellValueType.STRING },
            1: { v: 1200, t: CellValueType.NUMBER }, // B4
          },
          4: {
            0: { v: '总营收 (Revenue)', t: CellValueType.STRING },
            1: { f: '=B2*B3', v: 5000, t: CellValueType.NUMBER }, // B5
          },
          5: {
            0: { v: '净利润 (Net Profit)', t: CellValueType.STRING },
            1: { f: '=B5-B4', v: 3800, t: CellValueType.NUMBER }, // B6
          },
          6: {
            0: { v: '利润率等级', t: CellValueType.STRING },
            1: { f: '=IF(B6>=5000,"高收益","稳健")', v: '稳健', t: CellValueType.STRING }, // B7
          },
        },
      } as any,
    },
  };
}

function createHeadlessUniver(initialWorkbook?: Partial<IWorkbookData>) {
  const univer = new Univer();
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsExtPlugin);

  const wb = univer.createUnit<Partial<IWorkbookData>, Workbook>(
    UniverInstanceType.UNIVER_SHEET,
    initialWorkbook ?? createFinancialModelWorkbook()
  );
  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  const undoRedoService = injector.get(IUndoRedoService);
  return { univer, wb, injector, commandService, undoRedoService };
}

describe('v1.6.219 Suite: What-If Data Tables, Scenario Manager, Action Macro Recorder, ODS Codec & XLSX Encryption', () => {
  describe('1. What-If Data Tables (1-Var & 2-Var) & Scenario Manager (`YUDAO_SHEETS_SCENARIOS`)', () => {
    it('evaluates 1-variable sensitivity matrix across chained & conditional formulas and writes output range without mutating input cell', () => {
      const wb = createFinancialModelWorkbook();
      const res = evaluateOneVariableDataTable(wb, {
        sheetId: 'sheet1',
        inputCellA1: 'B2',
        inputValues: [80, 100, 140],
        formulaCellsA1: ['B5', 'B6', 'B7'],
        outputTopLeftA1: 'D2',
      });

      expect(res.baselineValues).toEqual([5000, 3800, '稳健']);
      expect(res.matrix).toEqual([
        [4000, 2800, '稳健'], // Price=80: Rev=4000, Profit=2800
        [5000, 3800, '稳健'], // Price=100: Rev=5000, Profit=3800
        [7000, 5800, '高收益'], // Price=140: Rev=7000, Profit=5800
      ]);
      expect(res.outputRangeA1).toBe('D2:G5');

      // Input cell B2 remains untouched at baseline 100
      const cells = wb.sheets.sheet1.cellData!;
      expect(cells[1][1].v).toBe(100);

      // Output table written at D2:G5 (row 1..4, col 3..6)
      expect(cells[1][3].v).toBe('B2');
      expect(cells[1][4].v).toBe('B5');
      expect(cells[1][5].v).toBe('B6');
      expect(cells[4][3].v).toBe(140);
      expect(cells[4][4].v).toBe(7000);
      expect(cells[4][5].v).toBe(5800);
      expect(cells[4][6].v).toBe('高收益');
    });

    it('evaluates 2-variable cross-sensitivity matrix (colValues × rowValues) and writes 2D grid at outputTopLeftA1', () => {
      const wb = createFinancialModelWorkbook();
      const res = evaluateTwoVariableDataTable(wb, {
        sheetId: 'sheet1',
        rowInputCellA1: 'B2', // Price across columns: 80, 100, 120
        colInputCellA1: 'B3', // Units down rows: 40, 60
        rowValues: [80, 100, 120],
        colValues: [40, 60],
        targetFormulaA1: 'B6', // Net Profit = Price * Units - 1200
        outputTopLeftA1: 'E8',
      });

      expect(res.baselineValue).toBe(3800);
      expect(res.matrix).toEqual([
        [2000, 2800, 3600], // Units=40: 80*40-1200=2000, 100*40-1200=2800, 120*40-1200=3600
        [3600, 4800, 6000], // Units=60: 80*60-1200=3600, 100*60-1200=4800, 120*60-1200=6000
      ]);
      expect(res.outputRangeA1).toBe('E8:H10');

      // Baseline inputs B2=100, B3=50 remain untouched
      const cells = wb.sheets.sheet1.cellData!;
      expect(cells[1][1].v).toBe(100);
      expect(cells[2][1].v).toBe(50);

      // Corner cell E8 (row 7, col 4) holds baseline target value 3800; headers & body match matrix
      expect(cells[7][4].v).toBe(3800);
      expect(cells[7][5].v).toBe(80);
      expect(cells[7][7].v).toBe(120);
      expect(cells[8][4].v).toBe(40);
      expect(cells[9][4].v).toBe(60);
      expect(cells[9][7].v).toBe(6000);
    });

    it('supports Scenario Manager CRUD, YUDAO_SHEETS_SCENARIOS persistence, reversible apply/delete, and "方案摘要" comparison worksheet generation', async () => {
      const { univer, wb, commandService } = createHeadlessUniver();
      const unitId = wb.getUnitId();

      // 1. Save two named scenarios via SaveSheetScenarioCommand
      expect(
        commandService.syncExecuteCommand(SaveSheetScenarioCommand.id, {
          unitId,
          scenario: {
            id: 'sc-conservative',
            name: '保守方案',
            comment: '淡季价格下调',
            sheetId: 'sheet1',
            changingCells: [
              { cellA1: 'B2', value: 85 },
              { cellA1: 'B3', value: 40 },
            ],
            resultCells: ['B5', 'B6'],
          },
        })
      ).toBe(true);

      expect(
        commandService.syncExecuteCommand(SaveSheetScenarioCommand.id, {
          unitId,
          scenario: {
            id: 'sc-aggressive',
            name: '激进扩张方案',
            comment: '旺季提价扩量',
            sheetId: 'sheet1',
            changingCells: [
              { cellA1: 'B2', value: 130 },
              { cellA1: 'B3', value: 70 },
            ],
            resultCells: ['B5', 'B6'],
          },
        })
      ).toBe(true);

      // Verify YUDAO_SHEETS_SCENARIOS workbook resource persistence
      const savedSnap = wb.save();
      const scenarioRes = savedSnap.resources?.find((r) => r.name === YUDAO_SHEETS_SCENARIOS);
      expect(scenarioRes).toBeDefined();
      const persistedScenarios = getWorkbookScenarios(savedSnap);
      expect(persistedScenarios).toHaveLength(2);
      expect(persistedScenarios.map((s) => s.name)).toEqual(['保守方案', '激进扩张方案']);

      // 2. Generate dedicated "方案摘要" comparison sheet BEFORE mutating baseline
      expect(
        commandService.syncExecuteCommand(GenerateScenarioSummaryCommand.id, {
          unitId,
          resultCellsA1: ['B5', 'B6'],
          activateSummarySheet: false,
        })
      ).toBe(true);

      const summarySheet = wb.getSheetBySheetName(SCENARIO_SUMMARY_SHEET_NAME);
      expect(summarySheet).toBeTruthy();
      const sumCells = summarySheet!.getConfig().cellData!;

      // Row 1 headers: [指标分类, 单元格引用, 当前基线 (Baseline), 保守方案, 激进扩张方案]
      expect(sumCells[1][2].v).toBe('当前基线 (Baseline)');
      expect(sumCells[1][3].v).toBe('保守方案');
      expect(sumCells[1][4].v).toBe('激进扩张方案');

      // Changing cells rows (row 2 = B2, row 3 = B3)
      expect(sumCells[2][1].v).toBe('B2');
      expect(sumCells[2][2].v).toBe(100);
      expect(sumCells[2][3].v).toBe(85);
      expect(sumCells[2][4].v).toBe(130);

      // Result cells rows (row 4 = B5 Revenue, row 5 = B6 Net Profit)
      // Baseline: 5000 / 3800; Conservative: 85*40=3400 / 2200; Aggressive: 130*70=9100 / 7900
      expect(sumCells[4][2].v).toBe(5000);
      expect(sumCells[4][3].v).toBe(3400);
      expect(sumCells[4][4].v).toBe(9100);
      expect(sumCells[5][2].v).toBe(3800);
      expect(sumCells[5][3].v).toBe(2200);
      expect(sumCells[5][4].v).toBe(7900);

      // 3. Apply "激进扩张方案" and verify Undo restores baseline!
      expect(
        commandService.syncExecuteCommand(ApplySheetScenarioCommand.id, {
          unitId,
          scenarioId: 'sc-aggressive',
        })
      ).toBe(true);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(1, 1)?.v).toBe(130);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(5, 1)?.v).toBe(7900);

      await commandService.executeCommand(UndoCommand.id);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(1, 1)?.v).toBe(100);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(5, 1)?.v).toBe(3800);

      // 4. RunSheetDataTableCommand + Undo + Redo
      expect(
        commandService.syncExecuteCommand(RunSheetDataTableCommand.id, {
          unitId,
          mode: '1var',
          sheetId: 'sheet1',
          inputCellA1: 'B2',
          inputValues: [90, 110],
          formulaCellsA1: ['B6'],
          outputTopLeftA1: 'F2',
        })
      ).toBe(true);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(2, 6)?.v).toBe(3300); // 90*50-1200
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(3, 6)?.v).toBe(4300); // 110*50-1200

      await commandService.executeCommand(UndoCommand.id);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(2, 6)?.v ?? null).toBeNull();
      await commandService.executeCommand(RedoCommand.id);
      expect(wb.getSheetBySheetId('sheet1')!.getCellRaw(3, 6)?.v).toBe(4300);

      // 5. DeleteSheetScenarioCommand + pure buildScenarioSummaryWorksheet snapshot helper
      expect(
        commandService.syncExecuteCommand(DeleteSheetScenarioCommand.id, {
          unitId,
          scenarioId: 'sc-conservative',
        })
      ).toBe(true);
      expect(getWorkbookScenarios(wb)).toHaveLength(1);

      const snapClone = wb.save();
      const builtWs = buildScenarioSummaryWorksheet(snapClone, ['B6']);
      expect(builtWs.name).toBe(SCENARIO_SUMMARY_SHEET_NAME);

      univer.dispose();
    });
  });

  describe('2. Action Macro Recorder (`YUDAO_SHEETS_MACROS`), Facade Script Compiler & Replay on Fresh Sheet', () => {
    it('records data/style/formula/outline commands while ignoring read-only selection ops, compiles Facade script, and replays onto a fresh sheet', () => {
      const { univer, wb, injector, commandService } = createHeadlessUniver({
        id: 'wb-macro-v16219',
        name: 'Macro Automation Workbook',
        appVersion: '1.6.219',
        locale: LocaleType.ZH_CN,
        styles: {},
        sheetOrder: ['sheet1'],
        sheets: {
          sheet1: {
            id: 'sheet1',
            name: '原始月报',
            rowCount: 30,
            columnCount: 12,
            cellData: {},
          } as any,
        },
      });
      const unitId = wb.getUnitId();
      const macroService = injector.get(ISheetMacroService);

      // Start recording
      expect(
        commandService.syncExecuteCommand(StartSheetMacroRecordCommand.id, {
          unitId,
          name: '月度报表清洗',
          description: '自动填充表头、清洗空格、汇总求和与分级分组',
        })
      ).toBe(true);
      expect(macroService.isRecording(unitId)).toBe(true);

      // Read-only selection operation MUST be ignored
      try {
        commandService.syncExecuteCommand(SetWorksheetActiveOperation.id, {
          unitId,
          subUnitId: 'sheet1',
        });
      } catch {
        // Optional operation
      }
      expect(macroService.getRecordingState().stepCount).toBe(0);

      // Step 1: Write dirty text header in A1 & styled bold/bg header
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: 'sheet1',
        range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
        value: {
          v: '  华东月度营收  ',
          t: CellValueType.STRING,
          s: { bl: 1, bg: { rgb: '#EEF2FF' }, cl: { rgb: '#1E3A8A' } },
        },
      });

      // Step 2: Write numeric values in B2:B3
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: 'sheet1',
        range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
        value: { v: 1250, t: CellValueType.NUMBER },
      });
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: 'sheet1',
        range: { startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 },
        value: { v: 1750, t: CellValueType.NUMBER },
      });

      // Step 3: Write SUM formula in B4
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: 'sheet1',
        range: { startRow: 3, endRow: 3, startColumn: 1, endColumn: 1 },
        value: { f: '=SUM(B2:B3)', v: 3000, t: CellValueType.NUMBER },
      });

      // Step 4: Trim whitespace on A1:B4
      commandService.syncExecuteCommand(TrimSheetRangeWhitespaceCommand.id, {
        unitId,
        sheetId: 'sheet1',
        rangeA1: 'A1:B4',
      });

      // Step 5: Add row outline group
      commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
        unitId,
        sheetId: 'sheet1',
        dimension: 'row',
        startIndex: 1,
        endIndex: 2,
      });

      expect(macroService.getRecordingState().stepCount).toBe(6);

      // Stop recording & verify YUDAO_SHEETS_MACROS persistence + generated Facade script
      let savedMacroId = '';
      expect(
        commandService.syncExecuteCommand(StopSheetMacroRecordCommand.id, {
          unitId,
          onSaved: (m: ISheetRecordedMacro) => {
            savedMacroId = m.id;
          },
        })
      ).toBe(true);
      expect(macroService.isRecording(unitId)).toBe(false);

      const persistedMacros = getWorkbookMacros(wb.save());
      expect(persistedMacros).toHaveLength(1);
      const macro = persistedMacros[0];
      expect(macro.id).toBe(savedMacroId);
      expect(macro.name).toBe('月度报表清洗');
      expect(macro.steps).toHaveLength(6);
      expect(wb.save().resources?.some((r) => r.name === YUDAO_SHEETS_MACROS)).toBe(true);

      const script = compileMacroToFacadeScript(macro);
      expect(macro.generatedScript).toBe(script);
      expect(script).toContain('// Macro: 月度报表清洗');
      expect(script).toContain('sheet.getRange("A1").setValue("  华东月度营收  ")');
      expect(script).toContain("sheet.getRange(\"A1\").setFontWeight('bold')");
      expect(script).toContain('sheet.getRange("A1").setBackgroundColor("#EEF2FF")');
      expect(script).toContain('sheet.getRange("B4").setFormula("=SUM(B2:B3)")');
      expect(script).toContain('workbook.trimRangeWhitespace("A1:B4")');
      expect(script).toContain('workbook.groupOutline("row", 1, 2)');

      // Create a brand-new blank sheet `sheet2` and replay the recorded macro onto `sheet2`!
      commandService.syncExecuteCommand(InsertSheetCommand.id, {
        unitId,
        index: 1,
        sheet: {
          id: 'sheet2',
          name: '二月新表',
          rowCount: 30,
          columnCount: 12,
          cellData: {},
        },
      });

      expect(
        commandService.syncExecuteCommand(ReplaySheetMacroCommand.id, {
          unitId,
          macroId: macro.id,
          sheetId: 'sheet2',
        })
      ).toBe(true);

      const freshSheet = wb.getSheetBySheetId('sheet2')!;
      // Trimmed A1 value + bold style + numbers + formula replayed cleanly onto sheet2!
      expect(freshSheet.getCellRaw(0, 0)?.v).toBe('华东月度营收');
      expect(freshSheet.getCellRaw(1, 1)?.v).toBe(1250);
      expect(freshSheet.getCellRaw(2, 1)?.v).toBe(1750);
      expect(freshSheet.getCellRaw(3, 1)?.f).toBe('=SUM(B2:B3)');

      // Delete macro command
      expect(
        commandService.syncExecuteCommand(DeleteSheetMacroCommand.id, {
          unitId,
          macroId: macro.id,
        })
      ).toBe(true);
      expect(macroService.getMacros(unitId)).toHaveLength(0);

      univer.dispose();
    });
  });

  describe('3. Pure-TS OpenDocument `.ods` Bidirectional Reader & Writer + SheetIoService Wiring', () => {
    it('exports ODF 1.2 compliant .ods (uncompressed mimetype first entry, multi-sheet, formulas, merges, styles, dimensions) and round-trips losslessly', async () => {
      const sourceWb: IWorkbookData = {
        id: 'wb-ods-roundtrip',
        name: 'ODS Enterprise Ledger',
        appVersion: '1.6.219',
        locale: LocaleType.ZH_CN,
        styles: {
          stHeader: {
            bl: 1,
            it: 1,
            fs: 12,
            ff: 'PingFang SC',
            cl: { rgb: '#1E3A8A' },
            bg: { rgb: '#DBEAFE' },
            ht: 2,
            vt: 2,
            bd: {
              t: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
              b: { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#1D4ED8' } },
              l: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
              r: { s: BorderStyleTypes.THIN, cl: { rgb: '#64748B' } },
            },
          },
        },
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: {
            id: 's1',
            name: '季度汇总',
            columnData: {
              0: { w: 140 },
              1: { w: 100 },
              2: { w: 100 },
              3: { w: 80, hd: 1 },
            },
            rowData: {
              0: { h: 32 },
              4: { h: 24, hd: 1 },
            },
            mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }],
            cellData: {
              0: {
                0: { v: '2026 季度销售总览', t: CellValueType.STRING, s: 'stHeader' },
              },
              1: {
                0: { v: '华东大区', t: CellValueType.STRING },
                1: { v: 1280.5, t: CellValueType.NUMBER },
                2: { v: 1, t: CellValueType.BOOLEAN },
              },
              2: {
                0: { v: '华南大区', t: CellValueType.STRING },
                1: { v: 920.25, t: CellValueType.NUMBER },
                2: { v: 0, t: CellValueType.BOOLEAN },
              },
              3: {
                0: { v: '合计', t: CellValueType.STRING },
                1: { f: '=SUM(B2:B3)', v: 2200.75, t: CellValueType.NUMBER },
              },
            },
          } as any,
          s2: {
            id: 's2',
            name: '备注页',
            cellData: {
              0: {
                0: { v: '跨表核对\n第二行说明', t: CellValueType.STRING },
                1: { f: '=季度汇总!B4*1.13', v: 2486.85, t: CellValueType.NUMBER },
              },
            },
          } as any,
        },
      };

      const odsBytes = exportOdsBytes(sourceWb);

      // Verify ODF 1.2 Part 3 §3.3: `mimetype` MUST be the very first entry at byte offset 30, uncompressed
      const asciiHead = new TextDecoder().decode(odsBytes.subarray(30, 38 + ODS_MIME_TYPE.length));
      expect(asciiHead).toBe(`mimetype${ODS_MIME_TYPE}`);

      const entries = extractStoreZipEntries(odsBytes);
      expect(entries['mimetype']).toBe(ODS_MIME_TYPE);
      expect(entries['META-INF/manifest.xml']).toContain(ODS_MIME_TYPE);
      expect(entries['styles.xml']).toContain('<office:document-styles');
      expect(entries['content.xml']).toContain('table:formula="of:=SUM(B2:B3)"');
      expect(entries['content.xml']).toContain('table:number-columns-spanned="3"');
      expect(entries['content.xml']).toContain('<table:covered-table-cell');
      expect(entries['content.xml']).toContain('fo:font-weight="bold"');
      expect(entries['content.xml']).toContain('fo:background-color="#DBEAFE"');

      // Re-import via importOdsBytes
      const imported = importOdsBytes(odsBytes, 'ODS Restored');
      expect(imported.sheetOrder).toHaveLength(2);
      const sh1 = imported.sheets[imported.sheetOrder[0]];
      const sh2 = imported.sheets[imported.sheetOrder[1]];

      expect(sh1.name).toBe('季度汇总');
      expect(sh2.name).toBe('备注页');
      expect(sh1.mergeData).toEqual([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }]);
      expect(sh1.columnData?.[0]?.w).toBe(140);
      expect(sh1.columnData?.[3]?.hd).toBe(1);
      expect(sh1.rowData?.[0]?.h).toBe(32);
      expect(sh1.rowData?.[4]?.hd).toBe(1);

      const sh1Cells = sh1.cellData!;
      const sh2Cells = sh2.cellData!;
      expect(sh1Cells[0][0].v).toBe('2026 季度销售总览');
      const restoredStyleId = sh1Cells[0][0].s as string;
      const restoredStyle = imported.styles[restoredStyleId];
      expect(restoredStyle).toMatchObject({
        bl: 1,
        it: 1,
        fs: 12,
        cl: { rgb: '#1E3A8A' },
        bg: { rgb: '#DBEAFE' },
        ht: 2,
        vt: 2,
      });

      expect(sh1Cells[1][1]).toMatchObject({ v: 1280.5, t: CellValueType.NUMBER });
      expect(sh1Cells[1][2]).toMatchObject({ v: 1, t: CellValueType.BOOLEAN });
      expect(sh1Cells[2][2]).toMatchObject({ v: 0, t: CellValueType.BOOLEAN });
      expect(sh1Cells[3][1]).toMatchObject({
        f: '=SUM(B2:B3)',
        v: 2200.75,
        t: CellValueType.NUMBER,
      });
      expect(sh2Cells[0][0].v).toBe('跨表核对\n第二行说明');
      expect(sh2Cells[0][1].f).toBe('=季度汇总!B4*1.13');

      // Also verify SheetIoService `exportWorkbook` & `importWorkbook` with `'ods'` format + LibreOffice `number-columns-repeated` & `[.B2:.B5]` OpenFormula syntax
      const { univer, injector } = createHeadlessUniver(sourceWb);
      const ioService = injector.get(ISheetIoService);
      expect(ioService.getIoCapabilities().formats.export.ods.browser).toBe(true);
      expect(ioService.getIoCapabilities().formats.import.ods.browser).toBe(true);

      const ioOdsBytes = await ioService.exportWorkbook({
        snapshot: sourceWb,
        format: 'ods',
      });
      const ioRestored = await ioService.importWorkbook(ioOdsBytes, {
        format: 'ods',
        fileName: 'ledger.ods',
      });
      expect(ioRestored.sheets?.['sheet-1']?.cellData?.[3]?.[1]?.f).toBe('=SUM(B2:B3)');

      univer.dispose();
    });

    it('parses LibreOffice-style table:number-columns-repeated, table:number-rows-repeated, and bracketed OpenFormula references', () => {
      // Craft an ODS archive whose content.xml uses repeated columns/rows & bracketed OpenFormula `of:=SUM([.A1:.C1];[$Sheet2.A1])`
      const baseOds = exportOdsBytes(createFinancialModelWorkbook());
      const entries = extractStoreZipEntries(baseOds);
      const customContentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.2">
  <office:body>
    <office:spreadsheet>
      <table:table table:name="RepeatedGrid">
        <table:table-row table:number-rows-repeated="2">
          <table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="25"><text:p>25</text:p></table:table-cell>
          <table:table-cell table:formula="of:=SUM([.A1:.C1];10)" office:value-type="float" office:value="85"><text:p>85</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="1020"/>
        </table:table-row>
        <table:table-row table:number-rows-repeated="1048574">
          <table:table-cell table:number-columns-repeated="1024"/>
        </table:table-row>
      </table:table>
    </office:spreadsheet>
  </office:body>
</office:document-content>`;

      // Re-pack via exportOdsBytes structure check by replacing content.xml in a valid store zip
      const encoder = new TextEncoder();
      const buildCustomZip = (filesMap: Record<string, string>): Uint8Array => {
        // Use exportXlsxBytes-compatible store zip layout with mimetype first
        const items = [
          { name: 'mimetype', bytes: encoder.encode(filesMap['mimetype']) },
          { name: 'META-INF/manifest.xml', bytes: encoder.encode(filesMap['META-INF/manifest.xml']) },
          { name: 'styles.xml', bytes: encoder.encode(filesMap['styles.xml']) },
          { name: 'content.xml', bytes: encoder.encode(customContentXml) },
        ];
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
        let localLen = 0;
        let cdLen = 0;
        const meta = items.map((it) => {
          const nb = encoder.encode(it.name);
          const off = localLen;
          localLen += 30 + nb.length + it.bytes.length;
          cdLen += 46 + nb.length;
          return { nb, db: it.bytes, crc: crc32(it.bytes), off };
        });
        const out = new Uint8Array(localLen + cdLen + 22);
        const dv = new DataView(out.buffer);
        let p = 0;
        for (const m of meta) {
          dv.setUint32(p, 0x04034b50, true);
          dv.setUint16(p + 4, 20, true);
          dv.setUint32(p + 14, m.crc, true);
          dv.setUint32(p + 18, m.db.length, true);
          dv.setUint32(p + 22, m.db.length, true);
          dv.setUint16(p + 26, m.nb.length, true);
          p += 30;
          out.set(m.nb, p);
          p += m.nb.length;
          out.set(m.db, p);
          p += m.db.length;
        }
        const cdStart = p;
        for (const m of meta) {
          dv.setUint32(p, 0x02014b50, true);
          dv.setUint16(p + 4, 20, true);
          dv.setUint16(p + 6, 20, true);
          dv.setUint32(p + 16, m.crc, true);
          dv.setUint32(p + 20, m.db.length, true);
          dv.setUint32(p + 24, m.db.length, true);
          dv.setUint16(p + 28, m.nb.length, true);
          dv.setUint32(p + 42, m.off, true);
          p += 46;
          out.set(m.nb, p);
          p += m.nb.length;
        }
        dv.setUint32(p, 0x06054b50, true);
        dv.setUint16(p + 8, meta.length, true);
        dv.setUint16(p + 10, meta.length, true);
        dv.setUint32(p + 12, cdLen, true);
        dv.setUint32(p + 16, cdStart, true);
        return out;
      };

      const customOds = buildCustomZip(entries);
      const snap = importOdsBytes(customOds);
      const sh = snap.sheets['sheet-1'];
      expect(sh.name).toBe('RepeatedGrid');
      // 2 repeated rows × 3 repeated columns of 25 + 4th column formula
      const shCells = sh.cellData!;
      expect(shCells[0][0].v).toBe(25);
      expect(shCells[0][1].v).toBe(25);
      expect(shCells[0][2].v).toBe(25);
      expect(shCells[0][3].f).toBe('=SUM(A1:C1,10)');
      expect(shCells[1][0].v).toBe(25);
      expect(shCells[1][2].v).toBe(25);
      // Trailing 1020 empty columns and 1,048,574 empty rows were NOT materialized
      expect(shCells[0][10]).toBeUndefined();
      expect(shCells[5]).toBeUndefined();
    });
  });

  describe('4. `.xlsx` Password Encryption & Authenticated Open (`xlsx-encryption.ts`)', () => {
    it('encrypts .xlsx in OLE2 CFB envelope, enforces XLSX_PASSWORD_REQUIRED / XLSX_INVALID_PASSWORD / tamper detection, and restores full workbook + formulas + charts with valid password', async () => {
      const workbookWithChart: IWorkbookData & Record<string, any> = {
        ...createFinancialModelWorkbook(),
        __templateMetadata: {
          charts: [
            {
              id: 'chart-enc-1',
              sheetId: 'sheet1',
              title: '利润敏感度柱状图',
              chartType: 'column',
              categoryRange: 'A2:A4',
              valueRange: 'B2:B4',
              left: 320,
              top: 40,
              width: 380,
              height: 240,
            },
          ],
        },
      };

      const plainBytes = exportXlsxBytes(workbookWithChart);
      expect(isEncryptedXlsxBytes(plainBytes)).toBe(false);

      // Legacy BIFF8 .xls OLE2 CFB must NOT be misclassified as encrypted .xlsx
      const legacyXlsBytes = encodeWorkbookToBiff8XlsBytes(workbookWithChart);
      expect(legacyXlsBytes[0]).toBe(0xd0);
      expect(legacyXlsBytes[1]).toBe(0xcf);
      expect(isEncryptedXlsxBytes(legacyXlsBytes)).toBe(false);

      // Export encrypted .xlsx synchronously & with report
      const encryptedBytes = exportXlsxBytes(workbookWithChart, {
        password: 'Correct-Horse-Battery-2026!',
      });
      const reportEncrypted = await exportXlsxBytesWithReport(workbookWithChart, {
        password: 'Correct-Horse-Battery-2026!',
      });
      expect(isEncryptedXlsxBytes(encryptedBytes)).toBe(true);
      expect(isEncryptedXlsxBytes(reportEncrypted.bytes)).toBe(true);
      // OLE2 Compound File Binary magic header
      expect(Array.from(encryptedBytes.subarray(0, 8))).toEqual([
        0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1,
      ]);

      // 1. Missing password -> throws XlsxExportError('XLSX_PASSWORD_REQUIRED')
      await expect(importXlsxToSnapshot(encryptedBytes)).rejects.toThrow(XlsxExportError);
      await expect(importXlsxToSnapshot(encryptedBytes)).rejects.toMatchObject({
        code: 'XLSX_PASSWORD_REQUIRED',
      });
      await expect(parseXlsxBytesWithReport(encryptedBytes)).rejects.toMatchObject({
        code: 'XLSX_PASSWORD_REQUIRED',
      });

      // 2. Wrong password -> throws XlsxExportError('XLSX_INVALID_PASSWORD')
      await expect(
        importXlsxToSnapshot(encryptedBytes, { password: 'Wrong-Password' })
      ).rejects.toThrow(XlsxExportError);
      await expect(
        importXlsxToSnapshot(encryptedBytes, { password: 'Wrong-Password' })
      ).rejects.toMatchObject({
        code: 'XLSX_INVALID_PASSWORD',
      });

      // 3. Tampered ciphertext inside EncryptedPackage stream -> HMAC-SHA256 authentication tag rejects with XLSX_INVALID_PASSWORD
      const tampered = new Uint8Array(encryptedBytes);
      tampered[2048 + 32] ^= 0xff;
      expect(() => decryptXlsxBytes(tampered, 'Correct-Horse-Battery-2026!')).toThrow(
        XlsxExportError
      );
      try {
        decryptXlsxBytes(tampered, 'Correct-Horse-Battery-2026!');
      } catch (err: any) {
        expect(err.code).toBe('XLSX_INVALID_PASSWORD');
      }

      // 4. Correct password -> lossless decryption of full workbook + formulas + native OOXML charts!
      const decryptedRaw = decryptXlsxBytes(encryptedBytes, 'Correct-Horse-Battery-2026!');
      expect(decryptedRaw).toEqual(plainBytes);

      const restored = await importXlsxToSnapshot(encryptedBytes, {
        password: 'Correct-Horse-Battery-2026!',
      });
      const restoredSheet = restored.sheets?.['sheet-1'];
      expect(restoredSheet?.name).toBe('利润测算表');
      expect(restoredSheet?.cellData?.[1]?.[1]?.v).toBe(100);
      expect(restoredSheet?.cellData?.[4]?.[1]?.f).toBe('=B2*B3');
      expect(restoredSheet?.cellData?.[5]?.[1]?.f).toBe('=B5-B4');
      expect(restoredSheet?.cellData?.[5]?.[1]?.v).toBe(3800);

      const restoredCharts = (restored as any).__templateMetadata?.charts ?? [];
      expect(restoredCharts).toHaveLength(1);
      expect(restoredCharts[0]).toMatchObject({
        title: '利润敏感度柱状图',
        chartType: 'column',
      });
    });
  });
});
