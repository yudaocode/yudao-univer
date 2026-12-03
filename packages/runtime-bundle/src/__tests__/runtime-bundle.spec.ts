import {
  ICommandService,
  LocaleType,
  RedoCommand,
  UndoCommand,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { IDrawingManagerService, UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { ApplyImportedWorkbookDataCommand, UniverSheetsExtPlugin } from '@yudaocode/univer-sheets';
import { describe, expect, it } from 'vitest';
import { createVueDesignerController, loadUniverRuntime } from '../index';
import { bindSheetDrawingImportRender } from '../sheet-drawing-import-render';

describe('@yudaocode/univer-runtime-bundle', () => {
  it(
    'lazily resolves excel, word, and pdf entry modules with pure codec helpers',
    async () => {
      const [excelMod, wordMod, pdfMod] = await Promise.all([
        loadUniverRuntime('excel'),
        loadUniverRuntime('word'),
        loadUniverRuntime('pdf'),
      ]);

      expect(typeof excelMod.mountWorkbook).toBe('function');
      expect(typeof excelMod.encodeXlsx).toBe('function');
      expect(typeof excelMod.decodeXlsx).toBe('function');

      expect(typeof wordMod.mountDoc).toBe('function');
      expect(typeof wordMod.encodeDocx).toBe('function');
      expect(typeof wordMod.decodeDocx).toBe('function');

      expect(typeof pdfMod.mountPdf).toBe('function');
      expect(typeof pdfMod.encodePdf).toBe('function');
      expect(typeof pdfMod.toPdfmeTemplate).toBe('function');
    },
    30_000
  );

  it('creates a clean Vue3 / Vben5 lifecycle controller without requiring Vue runtime', () => {
    const ctrl = createVueDesignerController({
      onSave: async () => {},
    });
    expect(ctrl.getHandle()).toBeNull();
    expect(() => ctrl.unmount()).not.toThrow();
  });

  it('workbench save carries current template charts and leaves chart-free snapshots untouched', async () => {
    // browser-src sits outside this package's tsc rootDir, so load it dynamically
    const hooksPath = '../../browser-src/shared-hooks';
    const { syncSavedTemplateCharts } = await import(/* @vite-ignore */ hooksPath);
    const chart = { id: 'c1', chartType: 'column' };
    const plain = { id: 'wb', sheets: {} };
    expect(syncSavedTemplateCharts({ ...plain }, [])).toEqual(plain);
    expect(syncSavedTemplateCharts({ ...plain }, [chart])).toEqual({ ...plain, __templateMetadata: { charts: [chart] } });
    const imported = { ...plain, __templateMetadata: { printConfig: { paperSize: 'A4' }, charts: [chart] } };
    expect(syncSavedTemplateCharts(imported, [])).toEqual({
      ...plain,
      __templateMetadata: { printConfig: { paperSize: 'A4' }, charts: [] },
    });
  });
});

describe('in-place workbook import redraws sheet drawings', () => {
  const image = (unitId: string, subUnitId: string, drawingId: string) => ({
    [subUnitId]: {
      data: {
        [drawingId]: {
          unitId,
          subUnitId,
          drawingId,
          drawingType: 0,
          imageSourceType: 'BASE64',
          source: 'data:image/png;base64,AAAA',
          transform: { left: 10, top: 10, width: 40, height: 30 },
        },
      },
      order: [drawingId],
    },
  });

  it('notifies drawing add/remove on import, image-free overwrite, undo and redo', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverDrawingPlugin);
    univer.registerPlugin(UniverSheetsDrawingPlugin);
    univer.registerPlugin(UniverSheetsExtPlugin);
    const unitId = 'wb-draw';
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: unitId,
      sheetOrder: ['s0'],
      sheets: { s0: { id: 's0', name: '原表' } },
      resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify(image(unitId, 's0', 'old')) }],
    } as any);
    const injector = univer.__getInjector();
    bindSheetDrawingImportRender(injector);
    const drawingManager = injector.get(IDrawingManagerService);
    const added: string[] = [];
    const removed: string[] = [];
    drawingManager.add$.subscribe((ps) => ps.forEach((p) => added.push(`${p.subUnitId}/${p.drawingId}`)));
    drawingManager.remove$.subscribe((ps) => ps.forEach((p) => removed.push(`${p.subUnitId}/${p.drawingId}`)));
    const take = () => {
      const out = { added: [...added], removed: [...removed] };
      added.length = 0;
      removed.length = 0;
      return out;
    };
    const commandService = injector.get(ICommandService);

    commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId,
      workbookData: {
        sheetOrder: ['s1', 's2'],
        sheets: { s1: { id: 's1', name: '图一' } as any, s2: { id: 's2', name: '图二' } as any },
        resources: [
          {
            name: 'SHEET_DRAWING_PLUGIN',
            data: JSON.stringify({ ...image(unitId, 's1', 'img1'), ...image(unitId, 's2', 'img2') }),
          },
        ],
      },
    });
    expect(take()).toEqual({ added: ['s1/img1', 's2/img2'], removed: ['s0/old'] });

    // Image-free overwrite only clears previous images
    commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId,
      workbookData: { sheetOrder: ['p1'], sheets: { p1: { id: 'p1', name: '无图' } as any } },
    });
    expect(take()).toEqual({ added: [], removed: ['s1/img1', 's2/img2'] });

    await commandService.executeCommand(UndoCommand.id);
    expect(take()).toEqual({ added: ['s1/img1', 's2/img2'], removed: [] });
    await commandService.executeCommand(UndoCommand.id);
    expect(take()).toEqual({ added: ['s0/old'], removed: ['s1/img1', 's2/img2'] });
    await commandService.executeCommand(RedoCommand.id);
    expect(take()).toEqual({ added: ['s1/img1', 's2/img2'], removed: ['s0/old'] });

    univer.dispose();
  });
});
