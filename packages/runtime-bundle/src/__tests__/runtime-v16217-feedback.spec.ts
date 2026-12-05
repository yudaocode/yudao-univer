import {
  ICommandService,
  ILocalStorageService,
  RedoCommandId,
  UndoCommandId,
  Univer,
} from '@univerjs/core';
import { FindReplaceService, IFindReplaceService, UniverFindReplacePlugin } from '@univerjs/find-replace';
import { UniverUIPlugin } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  PdfElementType,
  UpdatePdfElementsMutation,
} from '@yudaocode/univer-pdfs';
import {
  IPdfsUIFeatureService,
  PdfsUIFeatureService,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import { SetSheetCellMetaCommand } from '@yudaocode/univer-sheets';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  mountDesigner,
} from '../index';

function spyHeadlessRegisterPlugin() {
  const originalRegister = Univer.prototype.registerPlugin;
  return vi
    .spyOn(Univer.prototype, 'registerPlugin')
    .mockImplementation(function (this: Univer, plugin: any, config?: any) {
      const pluginName = String(plugin?.pluginName ?? plugin?.name ?? 'unknown');
      if (plugin === UniverPdfsUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IPdfsUIFeatureService)) {
          injector.add([
            IPdfsUIFeatureService,
            { useFactory: () => new PdfsUIFeatureService(config?.features) },
          ]);
        }
        const cmdSvc = injector.get(ICommandService);
        cmdSvc.registerCommand(SetPdfInteractionModeOperation);
        cmdSvc.registerCommand(UpdatePdfUIFeaturesOperation);
        return;
      }
      if (plugin === UniverFindReplacePlugin) {
        const injector = this.__getInjector();
        if (!injector.has(IFindReplaceService)) {
          injector.add([IFindReplaceService, { useClass: FindReplaceService }]);
        }
        return;
      }
      if (plugin === UniverUIPlugin) {
        const injector = this.__getInjector();
        if (!injector.has(ILocalStorageService)) {
          const mem = new Map<string, unknown>();
          injector.add([
            ILocalStorageService,
            {
              useValue: {
                getItem: async <T>(k: string) => (mem.get(k) as T) ?? null,
                setItem: async <T>(k: string, v: T) => {
                  mem.set(k, v);
                  return v;
                },
                removeItem: async (k: string) => {
                  mem.delete(k);
                },
                clear: async () => {
                  mem.clear();
                },
                key: async (index: number) => Array.from(mem.keys())[index] ?? null,
                keys: async () => Array.from(mem.keys()),
                iterate: async () => undefined as any,
              },
            },
          ]);
        }
        return;
      }
      if (
        pluginName.includes('_UI_PLUGIN') ||
        pluginName.includes('UI_PLUGIN') ||
        pluginName.includes('CROSSHAIR') ||
        pluginName.includes('FIND_REPLACE')
      ) {
        return;
      }
      return originalRegister.call(this, plugin, config);
    });
}

describe('v1.6.217 Snapshot-Bound markSaved(token, options) & Baseline Monotonicity', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('1 + 2: editing B while saving A keeps B dirty; Undo back to A becomes clean; Undo past A to branched edit C stays dirty', async () => {
    spyHeadlessRegisterPlugin();
    const pdfHandle = await mountDesigner({} as HTMLElement, {
      type: 'pdf',
      mode: 'workbench',
    });

    try {
      const dirtyLog: boolean[] = [];
      const unsub = pdfHandle.onDirtyChange((d) => dirtyLog.push(d));
      expect(pdfHandle.isDirty()).toBe(false);

      const snap0 = pdfHandle.getSnapshot() as any;
      const pageId = snap0.document.pageOrder[0];

      // Edit A (undo depth 1)
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-a',
          type: PdfElementType.TEXT,
          content: '版本 A',
          transform: { left: 10, top: 10, width: 80, height: 20 },
        },
      });
      expect(pdfHandle.isDirty()).toBe(true);

      // Host reads snapshot A + saveToken A to start async persistence
      const { snapshot: snapA, saveToken: tokenA } = pdfHandle.getSnapshotWithSaveToken();
      expect(JSON.stringify(snapA)).toContain('版本 A');

      // While Save A is in flight, user continues editing -> Edit B (undo depth 2)
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-b',
          type: PdfElementType.TEXT,
          content: '版本 B',
          transform: { left: 10, top: 40, width: 80, height: 20 },
        },
      });
      expect(pdfHandle.isDirty()).toBe(true);

      // Save A completes -> markSaved(tokenA) advances baseline to A, NOT B!
      expect(pdfHandle.markSaved(tokenA)).toBe(true);
      expect(pdfHandle.isDirty()).toBe(true);

      // Undo B back to A -> matches saved baseline tokenA -> becomes clean!
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(false);

      // Undo A back to S0 -> diverges from saved baseline A -> dirty again!
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(true);

      // Redo A -> back at saved baseline A -> clean again!
      await pdfHandle.univerAPI.executeCommand(RedoCommandId);
      expect(pdfHandle.isDirty()).toBe(false);

      // Undo A back to S0, then perform a NEW edit C (same undo depth = 1, different branch!) -> MUST stay dirty!
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-c',
          type: PdfElementType.TEXT,
          content: '分支版本 C',
          transform: { left: 10, top: 70, width: 80, height: 20 },
        },
      });
      expect(pdfHandle.isDirty()).toBe(true);
      expect(dirtyLog).toEqual([true, false, true, false, true]);
      unsub();
    } finally {
      await pdfHandle.dispose();
    }
  });

  it('3 + 4 + 5: save failure leaves baseline untouched; loadSnapshot replacement during save keeps new snapshot dirty; foreign/invalid tokens are strictly isolated', async () => {
    spyHeadlessRegisterPlugin();
    const excel1 = await mountDesigner({} as HTMLElement, { type: 'excel', mode: 'workbench' });
    const excel2 = await mountDesigner({} as HTMLElement, { type: 'excel', mode: 'workbench' });

    try {
      // Edit on excel1
      await excel1.univerAPI.executeCommand(SetSheetCellMetaCommand.id, {
        unitId: excel1.unitId,
        row: 0,
        col: 0,
        meta: { expand: 'v' },
      });
      expect(excel1.isDirty()).toBe(true);

      // Case 3: Save failure -> token captured, markSaved NOT called -> baseline untouched, still dirty
      const { saveToken: failedToken } = excel1.getSnapshotWithSaveToken();
      expect(typeof failedToken).toBe('string');
      expect(excel1.isDirty()).toBe(true);

      // Case 5: Scope isolation -> passing excel1's token into excel2 throws FOREIGN_SAVE_TOKEN
      await excel2.univerAPI.executeCommand(SetSheetCellMetaCommand.id, {
        unitId: excel2.unitId,
        row: 1,
        col: 1,
        meta: { expand: 'h' },
      });
      expect(excel2.isDirty()).toBe(true);

      expect(() => excel2.markSaved(failedToken)).toThrow(BrowserSaveTokenError);
      try {
        excel2.markSaved(failedToken);
      } catch (err) {
        expect((err as BrowserSaveTokenError).code).toBe('FOREIGN_SAVE_TOKEN');
      }
      expect(excel2.isDirty()).toBe(true);

      // Optional ignoreForeignToken: true returns false without mutating excel2
      expect(excel2.markSaved(failedToken, { ignoreForeignToken: true })).toBe(false);
      expect(excel2.isDirty()).toBe(true);

      // Malformed / forged tokens throw INVALID_SAVE_TOKEN
      expect(() => excel2.markSaved('forged-token' as BrowserSaveToken)).toThrow(
        BrowserSaveTokenError
      );

      // Case 4: Snapshot replaced via loadSnapshot while Save A is in flight
      const replacementSnap = JSON.parse(JSON.stringify(excel1.getSnapshot()));
      replacementSnap.id = 'wb-replaced-during-save';
      await excel1.loadSnapshot(replacementSnap);
      expect(excel1.isDirty()).toBe(true);

      // Now Save A (from before loadSnapshot) succeeds and calls markSaved(failedToken):
      // Live workbook holds `replacementSnap`, NOT `A`, so `isDirty()` MUST remain `true`!
      expect(excel1.markSaved(failedToken)).toBe(true);
      expect(excel1.isDirty()).toBe(true);

      // Saving the newly loaded snapshot marks it clean
      const { saveToken: afterReplaceToken } = excel1.getSnapshotWithSaveToken();
      expect(excel1.markSaved(afterReplaceToken)).toBe(true);
      expect(excel1.isDirty()).toBe(false);
    } finally {
      await excel1.dispose();
      await excel2.dispose();
    }
  });

  it('6: non-undoable mutation occurring after tokenA capture keeps editor dirty even after markSaved(tokenA)', async () => {
    spyHeadlessRegisterPlugin();
    const pdfHandle = await mountDesigner({} as HTMLElement, {
      type: 'pdf',
      mode: 'workbench',
    });

    try {
      const snap0 = pdfHandle.getSnapshot() as any;
      const pageId = snap0.document.pageOrder[0];

      // Undoable edit A first (so undoCount = 1 > 0!)
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-mut-target',
          type: PdfElementType.TEXT,
          content: '初始文本',
          transform: { left: 15, top: 15, width: 100, height: 24 },
        },
      });
      const { saveToken: tokenA } = pdfHandle.getSnapshotWithSaveToken();

      // Now execute a direct non-undoable MUTATION (bypasses undoRedoService!) while Save A is in flight
      const cmdSvc = pdfHandle.univer.__getInjector().get(ICommandService);
      cmdSvc.syncExecuteCommand(UpdatePdfElementsMutation.id, {
        unitId: pdfHandle.unitId,
        pageId,
        updates: [{ id: 'el-mut-target', patch: { content: '不可撤销直接变更' } }],
      });

      // Save A finishes -> markSaved(tokenA) MUST keep isDirty() === true because of the non-undoable mutation!
      expect(pdfHandle.markSaved(tokenA)).toBe(true);
      expect(pdfHandle.isDirty()).toBe(true);

      // Even undoing the earlier undoable command cannot restore clean state across the non-undoable epoch
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(true);

      // Capturing and confirming a new token at the current epoch marks clean
      const tokenNow = pdfHandle.captureSaveToken();
      expect(pdfHandle.markSaved(tokenNow)).toBe(true);
      expect(pdfHandle.isDirty()).toBe(false);
    } finally {
      await pdfHandle.dispose();
    }
  });

  it('7 + 8: concurrent out-of-order save confirmations never overwrite a newer confirmed baseline (both default token order and host persistedVersion), while preserving zero-arg markSaved()', async () => {
    spyHeadlessRegisterPlugin();
    const pdfHandle = await mountDesigner({} as HTMLElement, {
      type: 'pdf',
      mode: 'workbench',
    });

    try {
      const snap0 = pdfHandle.getSnapshot() as any;
      const pageId = snap0.document.pageOrder[0];

      // Edit 1 -> Snapshot A (tokenA)
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-1',
          type: PdfElementType.TEXT,
          content: '并发保存 1',
          transform: { left: 10, top: 10, width: 90, height: 20 },
        },
      });
      const { saveToken: tokenA } = pdfHandle.getSnapshotWithSaveToken();

      // Edit 2 -> Snapshot B (tokenB)
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-2',
          type: PdfElementType.TEXT,
          content: '并发保存 2',
          transform: { left: 10, top: 35, width: 90, height: 20 },
        },
      });
      const { saveToken: tokenB } = pdfHandle.getSnapshotWithSaveToken();

      // 7a. Save B finishes FIRST -> markSaved(tokenB) marks B clean
      expect(pdfHandle.markSaved(tokenB)).toBe(true);
      expect(pdfHandle.isDirty()).toBe(false);

      // Save A's HTTP response arrives LATE -> markSaved(tokenA) MUST return false and NOT regress baseline to A!
      expect(pdfHandle.markSaved(tokenA)).toBe(false);
      expect(pdfHandle.isDirty()).toBe(false);

      // Undoing from B to A makes it dirty (proving baseline is still B, not A!)
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(true);
      await pdfHandle.univerAPI.executeCommand(RedoCommandId);
      expect(pdfHandle.isDirty()).toBe(false);

      // 7b. Host-controlled `persistedVersion`:
      // Suppose Edit 3 -> tokenC, Edit 4 -> tokenD.
      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-3',
          type: PdfElementType.TEXT,
          content: '并发保存 3',
          transform: { left: 10, top: 60, width: 90, height: 20 },
        },
      });
      const { saveToken: tokenC } = pdfHandle.getSnapshotWithSaveToken();

      await pdfHandle.univerAPI.executeCommand(AddPdfElementCommand.id, {
        unitId: pdfHandle.unitId,
        pageId,
        element: {
          id: 'el-4',
          type: PdfElementType.TEXT,
          content: '并发保存 4',
          transform: { left: 10, top: 85, width: 90, height: 20 },
        },
      });
      const { saveToken: tokenD } = pdfHandle.getSnapshotWithSaveToken();

      // Suppose on a last-write-wins server, D landed first (server rev 10) and C landed second (server rev 11):
      expect(pdfHandle.markSaved(tokenD, { persistedVersion: 10 })).toBe(true);
      expect(pdfHandle.isDirty()).toBe(false);
      // Host explicitly confirms C has newer server rev 11 -> baseline moves to C, so editor at D is now dirty!
      expect(pdfHandle.markSaved(tokenC, { persistedVersion: 11 })).toBe(true);
      expect(pdfHandle.isDirty()).toBe(true);
      // Stale retry with lower persistedVersion 10 is rejected
      expect(pdfHandle.markSaved(tokenD, { persistedVersion: 10 })).toBe(false);
      expect(pdfHandle.isDirty()).toBe(true);
      // Undo D back to C -> matches server rev 11 baseline -> clean!
      await pdfHandle.univerAPI.executeCommand(UndoCommandId);
      expect(pdfHandle.isDirty()).toBe(false);

      // 8. Zero-argument markSaved() remains backward-compatible and prevents older tokens from regressing it
      await pdfHandle.univerAPI.executeCommand(RedoCommandId);
      expect(pdfHandle.isDirty()).toBe(true);
      expect(pdfHandle.markSaved()).toBe(true);
      expect(pdfHandle.isDirty()).toBe(false);
      expect(pdfHandle.markSaved(tokenC)).toBe(false);
      expect(pdfHandle.isDirty()).toBe(false);
    } finally {
      await pdfHandle.dispose();
    }
  });
});
