import {
  CellValueType,
  CommandType,
  generateRandomId,
  type IAccessor,
  type ICellData,
  type ICommand,
  ICommandService,
  type IMutation,
  type IMutationInfo,
  type IObjectMatrixPrimitiveType,
  IUndoRedoService,
  IUniverInstanceService,
  type IWorksheetData,
  LocaleService,
  LocaleType,
  type Nullable,
  sequenceExecute,
  Tools,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  AddMergeUndoMutationFactory,
  AddWorksheetMergeMutation,
  InsertSheetCommand,
  RemoveMergeUndoMutationFactory,
  RemoveWorksheetMergeMutation,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { ISheetIoService } from '../services/sheet-io.service';
import { ISheetTemplateService } from '../services/sheet-template.service';
import type { ISheetCellYudaoMeta, ISheetPivotConfig } from '../types/sheet-report';
import {
  compileWorksheetWithDataset,
  expandChartsWithRowRecords,
  type ISheetRowExpansionRecord,
} from '../utils/sheet-dataset-engine';
import {
  buildDeletedFillWorksheet,
  buildInsertedFillWorksheet,
  ensureSheetFillBaseline,
  getSheetFillTracking,
  type ISheetFillTrackingData,
  setSheetFillTracking,
} from '../utils/sheet-fill-engine';
import { buildPivotLinkedChart, buildPivotTableSheetData, getCellYudaoMeta } from '../utils/sheet-pro-analytics';

function getTargetWorkbook(accessor: IAccessor, unitId?: string): Workbook | null {
  const instanceService = accessor.get(IUniverInstanceService);
  if (unitId) {
    return instanceService.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null;
  }
  return instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ?? null;
}

function resolveTargetRowCol(accessor: IAccessor, row?: number, col?: number): { row: number; col: number } {
  if (typeof row === 'number' && typeof col === 'number') {
    return { row, col };
  }
  try {
    const selService = accessor.get(SheetsSelectionsService);
    const primary = selService.getCurrentLastSelectionPrimaryCell();
    if (primary) {
      return {
        row: row ?? primary.actualRow,
        col: col ?? primary.actualColumn,
      };
    }
  } catch {
    // Headless environment fallback
  }
  return { row: row ?? 0, col: col ?? 0 };
}

export interface IUpdateSheetFillTrackingMutationParams {
  unitId: string;
  subUnitId: string;
  tracking: ISheetFillTrackingData;
}

export const UpdateSheetFillTrackingMutation: IMutation<IUpdateSheetFillTrackingMutationParams> = {
  id: 'yudao-sheets.mutation.update-fill-tracking',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId || !params?.subUnitId) return false;
    const wb = getTargetWorkbook(accessor, params.unitId);
    const sheet = wb?.getSheetBySheetId(params.subUnitId);
    if (!sheet) return false;
    setSheetFillTracking(sheet.getConfig(), Tools.deepClone(params.tracking ?? {}));
    return true;
  },
};

function applyCompiledWorksheetAtomically(
  accessor: IAccessor,
  workbook: Workbook,
  subUnitId: string,
  nextSheetData: Partial<IWorksheetData>
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const unitId = workbook.getUnitId();
  const worksheet = workbook.getSheetBySheetId(subUnitId);
  if (!worksheet) return false;

  const prevConfig = worksheet.getConfig();
  const prevCells = prevConfig.cellData ?? {};
  const nextCells = nextSheetData.cellData ?? {};

  const mergedMatrix: IObjectMatrixPrimitiveType<Nullable<ICellData>> = {};
  const allRows = new Set<number>([
    ...Object.keys(prevCells).map(Number),
    ...Object.keys(nextCells).map(Number),
  ]);

  for (const r of allRows) {
    if (Number.isNaN(r)) continue;
    mergedMatrix[r] = {};
    const cols = new Set<number>([
      ...Object.keys(prevCells[r] ?? {}).map(Number),
      ...Object.keys(nextCells[r] ?? {}).map(Number),
    ]);
    for (const c of cols) {
      if (Number.isNaN(c)) continue;
      const prevCell = prevCells[r]?.[c];
      const nextCell = nextCells[r]?.[c];
      if (!nextCell) {
        mergedMatrix[r][c] = null;
      } else {
        mergedMatrix[r][c] = {
          ...nextCell,
          s: nextCell.s ?? (prevCell?.s ? null : undefined),
          f: nextCell.f ?? (prevCell?.f ? null : undefined),
          custom: nextCell.custom ?? (prevCell?.custom ? {} : undefined),
        };
      }
    }
  }

  const redoMutations: IMutationInfo[] = [];
  const undoMutations: IMutationInfo[] = [];

  const prevMerges = Tools.deepClone(prevConfig.mergeData ?? []);
  if (prevMerges.length > 0) {
    const rmMergeParams = {
      unitId,
      subUnitId,
      ranges: prevMerges,
    };
    undoMutations.unshift({
      id: AddWorksheetMergeMutation.id,
      params: RemoveMergeUndoMutationFactory(accessor, rmMergeParams),
    });
    redoMutations.push({
      id: RemoveWorksheetMergeMutation.id,
      params: rmMergeParams,
    });
  }

  const setRangeParams = {
    unitId,
    subUnitId,
    cellValue: mergedMatrix,
    isOverrideStyle: true,
  };
  undoMutations.unshift({
    id: SetRangeValuesMutation.id,
    params: SetRangeValuesUndoMutationFactory(accessor, setRangeParams),
  });
  redoMutations.push({
    id: SetRangeValuesMutation.id,
    params: setRangeParams,
  });

  const nextMerges = nextSheetData.mergeData ?? [];
  if (nextMerges.length > 0) {
    const addMergeParams = {
      unitId,
      subUnitId,
      ranges: nextMerges,
    };
    undoMutations.unshift({
      id: RemoveWorksheetMergeMutation.id,
      params: AddMergeUndoMutationFactory(accessor, addMergeParams),
    });
    redoMutations.push({
      id: AddWorksheetMergeMutation.id,
      params: addMergeParams,
    });
  }

  if (nextSheetData.custom && commandService.hasCommand(UpdateSheetFillTrackingMutation.id)) {
    const prevTracking = Tools.deepClone(getSheetFillTracking(prevConfig));
    const nextTracking = Tools.deepClone(getSheetFillTracking(nextSheetData));
    undoMutations.unshift({
      id: UpdateSheetFillTrackingMutation.id,
      params: { unitId, subUnitId, tracking: prevTracking },
    });
    redoMutations.push({
      id: UpdateSheetFillTrackingMutation.id,
      params: { unitId, subUnitId, tracking: nextTracking },
    });
  } else if (nextSheetData.custom) {
    prevConfig.custom = Tools.deepClone(nextSheetData.custom);
  }

  if (typeof nextSheetData.rowCount === 'number' && nextSheetData.rowCount > prevConfig.rowCount) {
    prevConfig.rowCount = nextSheetData.rowCount;
  }
  if (typeof nextSheetData.columnCount === 'number' && nextSheetData.columnCount > prevConfig.columnCount) {
    prevConfig.columnCount = nextSheetData.columnCount;
  }
  if (nextSheetData.columnData) {
    prevConfig.columnData = {
      ...prevConfig.columnData,
      ...nextSheetData.columnData,
    };
  }
  if (nextSheetData.rowData) {
    prevConfig.rowData = {
      ...prevConfig.rowData,
      ...nextSheetData.rowData,
    };
  }

  const res = sequenceExecute(redoMutations, commandService);
  if (res.result) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations,
      redoMutations,
    });
    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(unitId);
    } catch {
      // Optional service in minimal unit tests
    }
    return true;
  }
  return false;
}

function setSingleCellAtomically(
  accessor: IAccessor,
  workbook: Workbook,
  subUnitId: string,
  row: number,
  col: number,
  cellVal: ICellData
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const unitId = workbook.getUnitId();
  const setParams = {
    unitId,
    subUnitId,
    cellValue: {
      [row]: {
        [col]: cellVal,
      },
    },
  };
  const undoParams = SetRangeValuesUndoMutationFactory(accessor, setParams);
  const ok = commandService.syncExecuteCommand(SetRangeValuesMutation.id, setParams);
  if (ok) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: SetRangeValuesMutation.id, params: undoParams }],
      redoMutations: [{ id: SetRangeValuesMutation.id, params: setParams }],
    });
  }
  return ok;
}

export interface IBindSheetCellDatasetCommandParams {
  unitId?: string;
  subUnitId?: string;
  row?: number;
  col?: number;
  expression: string;
  syntax?: 'dollar' | 'hash';
}

export const BindSheetCellDatasetCommand: ICommand<IBindSheetCellDatasetCommandParams> = {
  id: 'yudao-sheets.command.bind-cell-dataset',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.expression) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const { row, col } = resolveTargetRowCol(accessor, params.row, params.col);
    const useHash =
      params.syntax === 'hash' ||
      (() => {
        try {
          return accessor.get(ISheetTemplateService).getTemplateMetadata(workbook.getUnitId())
            .placeholderSyntax === 'hash';
        } catch {
          return false;
        }
      })();

    const raw = params.expression;
    const token =
      raw.startsWith('${') || raw.startsWith('#{')
        ? raw
        : useHash
          ? `#{${raw}}`
          : `\${${raw}}`;

    const existing = sheet.getCellRaw(row, col);
    const ok = setSingleCellAtomically(accessor, workbook, sheet.getSheetId(), row, col, {
      v: token,
      t: CellValueType.STRING,
      custom: existing?.custom ? Tools.deepClone(existing.custom) : undefined,
    });
    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(workbook.getUnitId());
    } catch {
      // Ignore
    }
    return ok;
  },
};

export interface ISetSheetCellMetaCommandParams {
  unitId?: string;
  subUnitId?: string;
  row?: number;
  col?: number;
  /** Partial patch merged into `cell.custom.yudaoMeta` (pass `null` to clear all yudaoMeta on cell) */
  meta: Partial<ISheetCellYudaoMeta> | null;
}

export const SetSheetCellMetaCommand: ICommand<ISetSheetCellMetaCommandParams> = {
  id: 'yudao-sheets.command.set-cell-meta',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook || !params) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const { row, col } = resolveTargetRowCol(accessor, params.row, params.col);
    const existing = sheet.getCellRaw(row, col);
    const prevMeta = getCellYudaoMeta(existing) ?? {};
    const nextMeta: ISheetCellYudaoMeta | undefined =
      params.meta === null ? undefined : { ...prevMeta, ...params.meta };

    const templateService = accessor.get(ISheetTemplateService);
    const isAjContract = templateService.getSnapshotContract() === 'aj';
    const nextCustom: Record<string, unknown> = {
      ...((existing?.custom as Record<string, unknown> | undefined) ?? {}),
    };
    if (nextMeta) {
      if (isAjContract) {
        delete nextCustom.yudaoMeta;
        if (nextMeta.expand) nextCustom.expand = nextMeta.expand;
        if (typeof nextMeta.group === 'boolean') nextCustom.group = nextMeta.group ? '1' : '0';
        if (nextMeta.hideIf !== undefined) nextCustom.hideIf = nextMeta.hideIf;
      } else {
        nextCustom.yudaoMeta = nextMeta;
        if (nextMeta.expand) nextCustom.expand = nextMeta.expand;
        if (typeof nextMeta.group === 'boolean') nextCustom.group = nextMeta.group;
        if (nextMeta.hideIf !== undefined) nextCustom.hideIf = nextMeta.hideIf;
      }
    } else {
      delete nextCustom.yudaoMeta;
      delete nextCustom.expand;
      delete nextCustom.group;
      delete nextCustom.hideIf;
    }

    // Clear underlying text when diagonal header SVG is active so canvas text never overlaps diagonal labels
    const nextVal = nextMeta?.diagonal ? '' : (existing?.v ?? '');

    const ok = setSingleCellAtomically(accessor, workbook, sheet.getSheetId(), row, col, {
      ...Tools.deepClone(existing ?? {}),
      v: nextVal,
      custom: nextCustom,
    });
    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(workbook.getUnitId());
    } catch {
      // Ignore
    }
    return ok;
  },
};

export interface IFillSheetDatasetCommandParams {
  unitId?: string;
  subUnitId?: string;
  data: Record<string, unknown>;
}

export const FillSheetDatasetCommand: ICommand<IFillSheetDatasetCommandParams> = {
  id: 'yudao-sheets.command.fill-dataset',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.data) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const unitId = workbook.getUnitId();
    let loopBlocks: import('../types/sheet-report').ISheetLoopBlockConfig[] | undefined;
    try {
      const tplSvc = accessor.get(ISheetTemplateService);
      loopBlocks = tplSvc.getLoopBlocks(unitId);
      tplSvc.setActiveDataset(unitId, params.data);
    } catch {
      // Optional service
    }

    const expansionRecords: ISheetRowExpansionRecord[] = [];
    const compiledSheet = compileWorksheetWithDataset(
      sheet.getConfig(),
      params.data,
      expansionRecords,
      { loopBlocks, stylesMap: workbook.save().styles }
    );
    const ok = applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), compiledSheet);

    if (ok && expansionRecords.length > 0) {
      try {
        const tplSvc = accessor.get(ISheetTemplateService);
        const curCharts = tplSvc.getCharts(unitId);
        if (curCharts.length > 0) {
          tplSvc.setCharts(unitId, expandChartsWithRowRecords(curCharts, expansionRecords));
        }
      } catch {
        // Optional service
      }
    }
    return ok;
  },
};

export interface IGenerateSheetPivotCommandParams {
  unitId?: string;
  sourceSubUnitId?: string;
  pivotConfig: ISheetPivotConfig;
}

export const GenerateSheetPivotCommand: ICommand<IGenerateSheetPivotCommandParams> = {
  id: 'yudao-sheets.command.generate-pivot-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.pivotConfig) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const srcSheet = params.sourceSubUnitId
      ? workbook.getSheetBySheetId(params.sourceSubUnitId)
      : workbook.getActiveSheet();
    if (!srcSheet) return false;

    const unitId = workbook.getUnitId();
    const pivotSheetId = `pivot-${generateRandomId(5)}`;
    const pivotData = buildPivotTableSheetData(srcSheet.getConfig(), params.pivotConfig, pivotSheetId);
    try {
      accessor.get(LocaleService).t('__probe__');
    } catch {
      accessor.get(LocaleService).load({ [LocaleType.ZH_CN]: {}, [LocaleType.EN_US]: {} });
    }
    const cmdSvc = accessor.get(ICommandService);
    const inserted = cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
      unitId,
      index: workbook.getSheetSize(),
      sheet: pivotData,
    });
    if (inserted) {
      if (params.pivotConfig.withPivotChart !== false) {
        try {
          const linkedChart = buildPivotLinkedChart(pivotData, params.pivotConfig, pivotSheetId);
          if (linkedChart) {
            accessor.get(ISheetTemplateService).addOrUpdateChart(unitId, linkedChart);
          }
        } catch {
          // Optional template service
        }
      }
      cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId,
        subUnitId: pivotSheetId,
      });
    }
    return inserted;
  },
};

export interface IToggleSheetGroupCollapseCommandParams {
  unitId?: string;
  subUnitId?: string;
  collapsed: boolean;
}

/**
 * Collapses or expands grouped detail rows (rows inside vertical group merges after row 0 of each group).
 */
export const ToggleSheetGroupCollapseCommand: ICommand<IToggleSheetGroupCollapseCommandParams> = {
  id: 'yudao-sheets.command.toggle-group-collapse',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook || !params) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const cfg = sheet.getConfig();
    const merges = cfg.mergeData ?? [];
    cfg.rowData = cfg.rowData ?? {};
    let changed = false;

    for (const m of merges) {
      if (m.startColumn === m.endColumn && m.endRow > m.startRow) {
        for (let r = m.startRow + 1; r <= m.endRow; r++) {
          cfg.rowData[r] = {
            ...(cfg.rowData[r] ?? {}),
            hd: params.collapsed ? 1 : 0,
          };
          changed = true;
        }
      }
    }

    if (changed) {
      try {
        accessor.get(ISheetTemplateService).notifyCanvasRefresh(workbook.getUnitId());
      } catch {
        // Ignore
      }
    }
    return changed;
  },
};

export interface IToggleSheetTreeNodeCommandParams {
  unitId?: string;
  subUnitId?: string;
  sheetId?: string;
  rowIndex?: number;
  collapsed?: boolean;
}

/**
 * Collapses or expands descendant rows under a collapsible tree node (`sheets.command.toggle-tree-node`).
 */
export const ToggleSheetTreeNodeCommand: ICommand<IToggleSheetTreeNodeCommandParams> = {
  id: 'sheets.command.toggle-tree-node',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const targetSheetId = params?.sheetId ?? params?.subUnitId;
    const sheet = targetSheetId
      ? workbook.getSheetBySheetId(targetSheetId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const rowIndex =
      typeof params?.rowIndex === 'number'
        ? params.rowIndex
        : resolveTargetRowCol(accessor).row;

    const cfg = sheet.getConfig();
    const cells = cfg.cellData ?? {};
    const targetRowObj = cells[rowIndex];
    if (!targetRowObj) return false;

    let treeCell: ICellData | undefined;
    let nodeLevel = 0;
    for (const ck of Object.keys(targetRowObj).map(Number).sort((a, b) => a - b)) {
      const c = targetRowObj[ck];
      const custom = c?.custom as Record<string, any> | undefined;
      if (custom?.yudaoTreeHasChildren === true) {
        treeCell = c!;
        nodeLevel = Number(custom.yudaoTreeLevel ?? 0);
        break;
      }
    }

    if (!treeCell) return false;

    const prevCustom = (treeCell.custom ?? {}) as Record<string, any>;
    const nextCollapsed =
      typeof params?.collapsed === 'boolean'
        ? params.collapsed
        : !Boolean(prevCustom.yudaoTreeCollapsed);

    treeCell.custom = {
      ...prevCustom,
      yudaoTreeCollapsed: nextCollapsed,
    };

    cfg.rowData = cfg.rowData ?? {};
    const maxRow = Math.max(
      rowIndex,
      ...Object.keys(cells)
        .map(Number)
        .filter((n) => !Number.isNaN(n))
    );

    let hiddenBelowLevel: number | null = null;
    let changed = true;

    for (let r = rowIndex + 1; r <= maxRow; r++) {
      const rObj = cells[r];
      if (!rObj) break;

      let rLevel: number | null = null;
      let rCollapsed = false;
      for (const ck of Object.keys(rObj).map(Number)) {
        const cust = rObj[ck]?.custom as Record<string, any> | undefined;
        if (cust && typeof cust.yudaoTreeLevel === 'number') {
          if (rLevel === null || cust.yudaoTreeLevel < rLevel) {
            rLevel = cust.yudaoTreeLevel;
          }
          if (cust.yudaoTreeCollapsed === true) {
            rCollapsed = true;
          }
        }
      }

      if (rLevel === null || rLevel <= nodeLevel) {
        break;
      }

      if (nextCollapsed) {
        cfg.rowData[r] = { ...(cfg.rowData[r] ?? {}), hd: 1 };
      } else {
        if (hiddenBelowLevel !== null && rLevel <= hiddenBelowLevel) {
          hiddenBelowLevel = null;
        }
        cfg.rowData[r] = {
          ...(cfg.rowData[r] ?? {}),
          hd: hiddenBelowLevel !== null ? 1 : 0,
        };
        if (hiddenBelowLevel === null && rCollapsed) {
          hiddenBelowLevel = rLevel;
        }
      }
      changed = true;
    }

    if (changed) {
      try {
        accessor.get(ISheetTemplateService).notifyCanvasRefresh(workbook.getUnitId());
      } catch {
        // Ignore
      }
    }
    return changed;
  },
};

export interface IInsertSheetFillRowCommandParams {
  unitId?: string;
  subUnitId?: string;
  sheetId?: string;
  afterRowIndex?: number;
  initialValues?: Record<string, unknown>;
}

/**
 * Undo/Redo-safe dynamic fill row insertion (`yudao-sheets.command.insert-fill-row`).
 * Clones template fill row styles, `yudaoMeta.fillConfig`, and row-relative formulas,
 * stamps `_yudaoRowState: 'inserted'`, and rewrites downstream summary formulas.
 */
export const InsertSheetFillRowCommand: ICommand<IInsertSheetFillRowCommandParams> = {
  id: 'yudao-sheets.command.insert-fill-row',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const targetSid = params?.sheetId ?? params?.subUnitId;
    const sheet = targetSid
      ? workbook.getSheetBySheetId(targetSid)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    ensureSheetFillBaseline(sheet.getConfig());
    const built = buildInsertedFillWorksheet(sheet.getConfig(), {
      afterRowIndex: params?.afterRowIndex,
      initialValues: params?.initialValues,
    });
    if (!built) return false;

    return applyCompiledWorksheetAtomically(
      accessor,
      workbook,
      sheet.getSheetId(),
      built.nextSheet
    );
  },
};

export interface IDeleteSheetFillRowCommandParams {
  unitId?: string;
  subUnitId?: string;
  sheetId?: string;
  rowIndex?: number;
}

/**
 * Undo/Redo-safe dynamic fill row deletion (`yudao-sheets.command.delete-fill-row`).
 * Records deleted `'original'` rows in fill tracking metadata so `extractSheetFillChangeset`
 * accurately reports `{ inserted, updated, deleted }`.
 */
export const DeleteSheetFillRowCommand: ICommand<IDeleteSheetFillRowCommandParams> = {
  id: 'yudao-sheets.command.delete-fill-row',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const targetSid = params?.sheetId ?? params?.subUnitId;
    const sheet = targetSid
      ? workbook.getSheetBySheetId(targetSid)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const rowIndex =
      typeof params?.rowIndex === 'number'
        ? params.rowIndex
        : resolveTargetRowCol(accessor).row;

    ensureSheetFillBaseline(sheet.getConfig());
    const built = buildDeletedFillWorksheet(sheet.getConfig(), rowIndex);
    if (!built) return false;

    return applyCompiledWorksheetAtomically(
      accessor,
      workbook,
      sheet.getSheetId(),
      built.nextSheet
    );
  },
};

export interface IApplyImportedSheetDataCommandParams {
  unitId?: string;
  subUnitId?: string;
  worksheetData: Partial<IWorksheetData>;
  styles?: Record<string, Nullable<any>>;
}

export const ApplyImportedSheetDataCommand: ICommand<IApplyImportedSheetDataCommandParams> = {
  id: 'yudao-sheets.command.apply-imported-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.worksheetData) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const nextSheet = { ...params.worksheetData };
    if (params.styles && nextSheet.cellData) {
      const inlinedCells: IObjectMatrixPrimitiveType<ICellData> = {};
      for (const [rk, rowObj] of Object.entries(nextSheet.cellData)) {
        const r = Number(rk);
        if (Number.isNaN(r) || !rowObj) continue;
        inlinedCells[r] = {};
        for (const [ck, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
          const c = Number(ck);
          if (Number.isNaN(c) || !rawCell) continue;
          inlinedCells[r][c] =
            typeof rawCell.s === 'string' && params.styles[rawCell.s]
              ? { ...rawCell, s: params.styles[rawCell.s] }
              : rawCell;
        }
      }
      nextSheet.cellData = inlinedCells;
    }

    return applyCompiledWorksheetAtomically(
      accessor,
      workbook,
      sheet.getSheetId(),
      nextSheet
    );
  },
};

export interface ISaveSheetVersionCommandParams {
  unitId?: string;
  label?: string;
  author?: string;
}

export const SaveSheetVersionCommand: ICommand<ISaveSheetVersionCommandParams> = {
  id: 'yudao-sheets.command.save-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const tplSvc = accessor.get(ISheetTemplateService);
    const ver = tplSvc.saveVersionSnapshot(
      workbook.getUnitId(),
      workbook.save(),
      params?.label,
      params?.author
    );
    try {
      void accessor.get(ISheetIoService).getAdapter().onSaveVersion?.(ver);
    } catch {
      // Optional IO service
    }
    return true;
  },
};

export interface IRestoreSheetVersionCommandParams {
  unitId?: string;
  versionId: string;
}

export const RestoreSheetVersionCommand: ICommand<IRestoreSheetVersionCommandParams> = {
  id: 'yudao-sheets.command.restore-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.versionId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const ver = accessor.get(ISheetTemplateService).getVersionSnapshot(unitId, params.versionId);
    if (!ver) return false;
    const activeSheet = workbook.getActiveSheet();
    if (!activeSheet) return false;
    const targetSheetData =
      ver.snapshot.sheets?.[activeSheet.getSheetId()] ??
      Object.values(ver.snapshot.sheets ?? {})[0];
    if (!targetSheetData) return false;
    return applyCompiledWorksheetAtomically(
      accessor,
      workbook,
      activeSheet.getSheetId(),
      targetSheetData
    );
  },
};
