import type { IDisposable, Injector } from '@univerjs/core';
import { ICommandService } from '@univerjs/core';
import { IDrawingManagerService } from '@univerjs/drawing';
import { ISheetDrawingService } from '@univerjs/sheets-drawing';
import {
  ReplaceWorkbookExtraConfigMutation,
  type IReplaceWorkbookExtraConfigMutationParams,
} from '@yudaocode/univer-sheets';

/**
 * In-place workbook import (and its undo/redo) reloads drawing data through the resource hook, which only
 * registers models. Re-send the add notifications the drawing render controller sends on mount so the
 * active sheet's images are drawn immediately; other sheets are drawn by the plugin on sheet switch.
 */
export function bindSheetDrawingImportRender(injector: Injector): IDisposable {
  return injector.get(ICommandService).onCommandExecuted((info) => {
    if (info.id !== ReplaceWorkbookExtraConfigMutation.id) return;
    const params = info.params as IReplaceWorkbookExtraConfigMutationParams | undefined;
    if (!params?.unitId || params.resources === undefined) return;
    injector.get(ISheetDrawingService).initializeNotification(params.unitId);
    injector.get(IDrawingManagerService).initializeNotification(params.unitId);
  });
}
