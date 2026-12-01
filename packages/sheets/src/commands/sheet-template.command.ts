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
import type {
  ISheetCellNote,
  ISheetCellYudaoMeta,
  ISheetConditionPropertyRule,
  ISheetFilterView,
  ISheetFloatingChart,
  ISheetFloatingShape,
  ISheetGoalSeekOptions,
  ISheetGoalSeekResult,
  ISheetOutlineGroup,
  ISheetPivotConfig,
  ISheetQueryParamField,
  ISheetSlicerConfig,
  ISheetTemplateMetadata,
  ISheetTimelineConfig,
} from '../types/sheet-report';
import {
  computeWorksheetVisibilityMaps,
  deduplicateWorksheetRows,
  recomputeOutlineLevels,
  splitWorksheetTextToColumns,
  trimWorksheetRangeWhitespace,
} from '../utils/sheet-bi-workbench';
import { buildChartSheetWorksheetData } from '../utils/sheet-chart-engine';
import {
  buildSortedWorksheetByColor,
  computeColorFilteredRowHiddenMap,
  evaluateFilterViewVisibleRows,
} from '../utils/sheet-conditional-and-views';
import {
  a1ToCellCoords,
  cellCoordsToA1,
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
import {
  applyScenarioToWorkbookData,
  goalSeekWorkbookData,
} from '../utils/sheet-formula-auditing';
import {
  applyConditionPropertiesToWorksheet,
} from '../utils/sheet-page-and-conditions';
import {
  buildPivotDrillDownSheetData,
  buildPivotLinkedChart,
  buildPivotTableSheetData,
  canMutateWorkbookStructure,
  getCellYudaoMeta,
} from '../utils/sheet-pro-analytics';
import {
  filterDatasetsWithQueryParams,
} from '../utils/sheet-query-and-analytics';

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
    let conditionProperties: ISheetConditionPropertyRule[] | undefined;
    let drillLinks: import('../types/sheet-report').ISheetDrillLink[] | undefined;
    let customGroupBuckets:
      | Record<string, import('../types/sheet-report').ISheetCustomGroupBucket[]>
      | undefined;
    try {
      const tplSvc = accessor.get(ISheetTemplateService);
      loopBlocks = tplSvc.getLoopBlocks(unitId);
      conditionProperties = tplSvc.getConditionProperties(unitId);
      drillLinks = tplSvc.getDrillLinks(unitId);
      customGroupBuckets = tplSvc.getCustomGroupBuckets(unitId);
      tplSvc.setActiveDataset(unitId, params.data);
    } catch {
      // Optional service
    }

    const expansionRecords: ISheetRowExpansionRecord[] = [];
    const compiledSheet = compileWorksheetWithDataset(
      sheet.getConfig(),
      params.data,
      expansionRecords,
      {
        loopBlocks,
        conditionProperties,
        drillLinks,
        customGroupBuckets,
        stylesMap: workbook.save().styles,
      }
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
  pivotSheetId?: string;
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
    const pivotSheetId = params.pivotSheetId || `pivot-${generateRandomId(5)}`;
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
      try {
        accessor.get(ISheetTemplateService).setPivotSource(unitId, pivotSheetId, {
          sourceSheetId: srcSheet.getSheetId(),
          config: Tools.deepClone(params.pivotConfig),
        });
      } catch {
        // Optional template service
      }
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

export interface IUpdateSheetTemplateMetadataMutationParams {
  unitId: string;
  metadata: ISheetTemplateMetadata;
}

export const UpdateSheetTemplateMetadataMutation: IMutation<IUpdateSheetTemplateMetadataMutationParams> = {
  id: 'yudao-sheets.mutation.update-template-metadata',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId) return false;
    accessor
      .get(ISheetTemplateService)
      .setTemplateMetadata(params.unitId, Tools.deepClone(params.metadata ?? {}));
    return true;
  },
};

export interface IUpdateSheetRowColHiddenMutationParams {
  unitId: string;
  subUnitId: string;
  rowHiddenMap?: Record<number, number>;
  colHiddenMap?: Record<number, number>;
}

export const UpdateSheetRowColHiddenMutation: IMutation<IUpdateSheetRowColHiddenMutationParams> = {
  id: 'yudao-sheets.mutation.update-row-col-hidden',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId || !params?.subUnitId) return false;
    const wb = getTargetWorkbook(accessor, params.unitId);
    const sheet = wb?.getSheetBySheetId(params.subUnitId);
    if (!sheet) return false;

    const cfg = sheet.getConfig();
    if (params.rowHiddenMap && Object.keys(params.rowHiddenMap).length > 0) {
      cfg.rowData = cfg.rowData ?? {};
      for (const [rk, hdVal] of Object.entries(params.rowHiddenMap)) {
        const r = Number(rk);
        if (Number.isNaN(r)) continue;
        cfg.rowData[r] = {
          ...(cfg.rowData[r] ?? {}),
          hd: hdVal ? 1 : 0,
        };
      }
    }

    if (params.colHiddenMap && Object.keys(params.colHiddenMap).length > 0) {
      cfg.columnData = cfg.columnData ?? {};
      for (const [ck, hdVal] of Object.entries(params.colHiddenMap)) {
        const c = Number(ck);
        if (Number.isNaN(c)) continue;
        cfg.columnData[c] = {
          ...(cfg.columnData[c] ?? {}),
          hd: hdVal ? 1 : 0,
        };
      }
    }

    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(params.unitId);
    } catch {
      // Optional service
    }
    return true;
  },
};

function executeMetadataAndVisibilityAtomically(
  accessor: IAccessor,
  workbook: Workbook,
  prevMeta: ISheetTemplateMetadata,
  nextMeta: ISheetTemplateMetadata,
  affectedSheetIds: string[]
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const unitId = workbook.getUnitId();

  const redoMutations: IMutationInfo[] = [
    {
      id: UpdateSheetTemplateMetadataMutation.id,
      params: { unitId, metadata: Tools.deepClone(nextMeta) },
    },
  ];
  const undoMutations: IMutationInfo[] = [
    {
      id: UpdateSheetTemplateMetadataMutation.id,
      params: { unitId, metadata: Tools.deepClone(prevMeta) },
    },
  ];

  const uniqueSheetIds = Array.from(new Set(affectedSheetIds.filter(Boolean)));
  for (const sid of uniqueSheetIds) {
    const sheet = workbook.getSheetBySheetId(sid);
    if (!sheet) continue;
    const cfg = sheet.getConfig();
    const { rowHiddenMap, colHiddenMap } = computeWorksheetVisibilityMaps({
      sheetId: sid,
      sheet: cfg,
      slicers: nextMeta.slicers ?? [],
      timelines: nextMeta.timelines ?? [],
      outlines: nextMeta.outlines ?? [],
      prevSlicers: prevMeta.slicers ?? [],
      prevTimelines: prevMeta.timelines ?? [],
      prevOutlines: prevMeta.outlines ?? [],
    });

    const hasRowUpdates = Object.keys(rowHiddenMap).length > 0;
    const hasColUpdates = Object.keys(colHiddenMap).length > 0;
    if (hasRowUpdates || hasColUpdates) {
      const prevRowHiddenMap: Record<number, number> = {};
      for (const rk of Object.keys(rowHiddenMap)) {
        const r = Number(rk);
        prevRowHiddenMap[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
      }
      const prevColHiddenMap: Record<number, number> = {};
      for (const ck of Object.keys(colHiddenMap)) {
        const c = Number(ck);
        prevColHiddenMap[c] = cfg.columnData?.[c]?.hd === 1 ? 1 : 0;
      }

      redoMutations.push({
        id: UpdateSheetRowColHiddenMutation.id,
        params: {
          unitId,
          subUnitId: sid,
          rowHiddenMap,
          colHiddenMap,
        },
      });
      undoMutations.unshift({
        id: UpdateSheetRowColHiddenMutation.id,
        params: {
          unitId,
          subUnitId: sid,
          rowHiddenMap: prevRowHiddenMap,
          colHiddenMap: prevColHiddenMap,
        },
      });
    }
  }

  const res = sequenceExecute(redoMutations, commandService);
  if (res.result) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations,
      redoMutations,
    });

    // Refresh any linked Pivot Sheets whose source sheet visibility changed
    const pivotSources = nextMeta.pivotSources ?? {};
    for (const slicer of nextMeta.slicers ?? []) {
      const linkedPivId = slicer.linkedPivotSheetId;
      if (!linkedPivId || !uniqueSheetIds.includes(slicer.sheetId)) continue;
      const prov = pivotSources[linkedPivId];
      const srcSheet = prov ? workbook.getSheetBySheetId(prov.sourceSheetId) : undefined;
      const pivSheet = workbook.getSheetBySheetId(linkedPivId);
      if (prov && srcSheet && pivSheet) {
        const nextPivotData = buildPivotTableSheetData(
          srcSheet.getConfig(),
          prov.config,
          linkedPivId
        );
        pivSheet.getConfig().cellData = nextPivotData.cellData ?? {};
      }
    }

    return true;
  }
  return false;
}

export interface IAddOrUpdateSheetSlicerCommandParams {
  unitId?: string;
  slicer: ISheetSlicerConfig;
}

export const AddOrUpdateSheetSlicerCommand: ICommand<IAddOrUpdateSheetSlicerCommandParams> = {
  id: 'yudao-sheets.command.add-or-update-slicer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.slicer?.id) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const targetSheetId =
      params.slicer.sheetId || workbook.getActiveSheet()?.getSheetId() || '';
    const normalizedSlicer: ISheetSlicerConfig = {
      ...Tools.deepClone(params.slicer),
      sheetId: targetSheetId,
    };

    const nextSlicers = [...(prevMeta.slicers ?? [])];
    const idx = nextSlicers.findIndex((s) => s.id === normalizedSlicer.id);
    const prevSheetId = idx >= 0 ? nextSlicers[idx].sheetId : undefined;
    if (idx >= 0) nextSlicers[idx] = normalizedSlicer;
    else nextSlicers.push(normalizedSlicer);

    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, slicers: nextSlicers };
    return executeMetadataAndVisibilityAtomically(
      accessor,
      workbook,
      prevMeta,
      nextMeta,
      [targetSheetId, ...(prevSheetId ? [prevSheetId] : [])]
    );
  },
};

export interface IRemoveSheetSlicerCommandParams {
  unitId?: string;
  slicerId: string;
}

export const RemoveSheetSlicerCommand: ICommand<IRemoveSheetSlicerCommandParams> = {
  id: 'yudao-sheets.command.remove-slicer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.slicerId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const existing = (prevMeta.slicers ?? []).find((s) => s.id === params.slicerId);
    if (!existing) return false;

    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      slicers: (prevMeta.slicers ?? []).filter((s) => s.id !== params.slicerId),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      existing.sheetId,
    ]);
  },
};

export interface IApplySheetSlicerSelectionCommandParams {
  unitId?: string;
  slicerId: string;
  selectedValues?: string[];
}

export const ApplySheetSlicerSelectionCommand: ICommand<IApplySheetSlicerSelectionCommandParams> = {
  id: 'yudao-sheets.command.apply-slicer-selection',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.slicerId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curList = [...(prevMeta.slicers ?? [])];
    const idx = curList.findIndex((s) => s.id === params.slicerId);
    if (idx < 0) return false;

    const updated: ISheetSlicerConfig = {
      ...curList[idx],
      selectedValues:
        params.selectedValues && params.selectedValues.length > 0
          ? [...params.selectedValues]
          : undefined,
    };
    curList[idx] = updated;
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, slicers: curList };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      updated.sheetId,
    ]);
  },
};

export interface IAddOrUpdateSheetTimelineCommandParams {
  unitId?: string;
  timeline: ISheetTimelineConfig;
}

export const AddOrUpdateSheetTimelineCommand: ICommand<IAddOrUpdateSheetTimelineCommandParams> = {
  id: 'yudao-sheets.command.add-or-update-timeline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.timeline?.id) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const targetSheetId =
      params.timeline.sheetId || workbook.getActiveSheet()?.getSheetId() || '';
    const normalizedTimeline: ISheetTimelineConfig = {
      ...Tools.deepClone(params.timeline),
      sheetId: targetSheetId,
    };

    const nextTimelines = [...(prevMeta.timelines ?? [])];
    const idx = nextTimelines.findIndex((t) => t.id === normalizedTimeline.id);
    const prevSheetId = idx >= 0 ? nextTimelines[idx].sheetId : undefined;
    if (idx >= 0) nextTimelines[idx] = normalizedTimeline;
    else nextTimelines.push(normalizedTimeline);

    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, timelines: nextTimelines };
    return executeMetadataAndVisibilityAtomically(
      accessor,
      workbook,
      prevMeta,
      nextMeta,
      [targetSheetId, ...(prevSheetId ? [prevSheetId] : [])]
    );
  },
};

export interface IRemoveSheetTimelineCommandParams {
  unitId?: string;
  timelineId: string;
}

export const RemoveSheetTimelineCommand: ICommand<IRemoveSheetTimelineCommandParams> = {
  id: 'yudao-sheets.command.remove-timeline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.timelineId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const existing = (prevMeta.timelines ?? []).find((t) => t.id === params.timelineId);
    if (!existing) return false;

    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      timelines: (prevMeta.timelines ?? []).filter((t) => t.id !== params.timelineId),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      existing.sheetId,
    ]);
  },
};

export interface IApplySheetTimelineFilterCommandParams {
  unitId?: string;
  timelineId: string;
  startDate?: string;
  endDate?: string;
}

export const ApplySheetTimelineFilterCommand: ICommand<IApplySheetTimelineFilterCommandParams> = {
  id: 'yudao-sheets.command.apply-timeline-filter',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.timelineId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curList = [...(prevMeta.timelines ?? [])];
    const idx = curList.findIndex((t) => t.id === params.timelineId);
    if (idx < 0) return false;

    const updated: ISheetTimelineConfig = {
      ...curList[idx],
      startDate: params.startDate?.trim() || undefined,
      endDate: params.endDate?.trim() || undefined,
    };
    curList[idx] = updated;
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, timelines: curList };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      updated.sheetId,
    ]);
  },
};

export interface IGroupSheetOutlineCommandParams {
  unitId?: string;
  sheetId?: string;
  outlineId?: string;
  dimension: 'row' | 'column';
  startIndex: number;
  endIndex: number;
}

export const GroupSheetOutlineCommand: ICommand<IGroupSheetOutlineCommandParams> = {
  id: 'yudao-sheets.command.group-outline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || (params.dimension !== 'row' && params.dimension !== 'column')) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.sheetId
      ? workbook.getSheetBySheetId(params.sheetId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const unitId = workbook.getUnitId();
    const targetSheetId = sheet.getSheetId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));

    const s = Math.max(0, Math.min(params.startIndex, params.endIndex));
    const e = Math.max(0, Math.max(params.startIndex, params.endIndex));
    const newGroup: ISheetOutlineGroup = {
      id: params.outlineId || `outline_${generateRandomId(6)}`,
      sheetId: targetSheetId,
      dimension: params.dimension,
      startIndex: s,
      endIndex: e,
      level: 1,
      collapsed: false,
    };

    const nextOutlines = recomputeOutlineLevels([...(prevMeta.outlines ?? []), newGroup]);
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, outlines: nextOutlines };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      targetSheetId,
    ]);
  },
};

export interface IUngroupSheetOutlineCommandParams {
  unitId?: string;
  outlineId: string;
}

export const UngroupSheetOutlineCommand: ICommand<IUngroupSheetOutlineCommandParams> = {
  id: 'yudao-sheets.command.ungroup-outline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.outlineId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const target = (prevMeta.outlines ?? []).find((o) => o.id === params.outlineId);
    if (!target) return false;

    const nextOutlines = recomputeOutlineLevels(
      (prevMeta.outlines ?? []).filter((o) => o.id !== params.outlineId)
    );
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, outlines: nextOutlines };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      target.sheetId,
    ]);
  },
};

export interface IToggleSheetOutlineCommandParams {
  unitId?: string;
  outlineId: string;
  collapsed?: boolean;
}

export const ToggleSheetOutlineCommand: ICommand<IToggleSheetOutlineCommandParams> = {
  id: 'yudao-sheets.command.toggle-outline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.outlineId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curList = [...(prevMeta.outlines ?? [])];
    const idx = curList.findIndex((o) => o.id === params.outlineId);
    if (idx < 0) return false;

    const nextCollapsed =
      typeof params.collapsed === 'boolean' ? params.collapsed : !Boolean(curList[idx].collapsed);
    curList[idx] = {
      ...curList[idx],
      collapsed: nextCollapsed,
    };
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, outlines: curList };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      curList[idx].sheetId,
    ]);
  },
};

export interface IExpandSheetOutlineToLevelCommandParams {
  unitId?: string;
  sheetId?: string;
  dimension: 'row' | 'column';
  maxVisibleLevel: number;
}

export const ExpandSheetOutlineToLevelCommand: ICommand<IExpandSheetOutlineToLevelCommandParams> = {
  id: 'yudao-sheets.command.expand-outline-to-level',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || (params.dimension !== 'row' && params.dimension !== 'column')) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.sheetId
      ? workbook.getSheetBySheetId(params.sheetId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const unitId = workbook.getUnitId();
    const targetSheetId = sheet.getSheetId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curList = prevMeta.outlines ?? [];
    if (!curList.some((o) => o.sheetId === targetSheetId && o.dimension === params.dimension)) {
      return false;
    }

    const nextOutlines = curList.map((o) => {
      if (o.sheetId !== targetSheetId || o.dimension !== params.dimension) return o;
      return {
        ...o,
        collapsed: o.level >= params.maxVisibleLevel,
      };
    });
    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, outlines: nextOutlines };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      targetSheetId,
    ]);
  },
};

export interface IDrillDownSheetPivotCellCommandParams {
  unitId?: string;
  pivotSheetId: string;
  row: number;
  col: number;
  detailSheetId?: string;
  onResult?: (newSheetId: string | null) => void;
}

export const DrillDownSheetPivotCellCommand: ICommand<IDrillDownSheetPivotCellCommandParams> = {
  id: 'yudao-sheets.command.drill-down-pivot-cell',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.pivotSheetId) {
      params?.onResult?.(null);
      return false;
    }
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) {
      params.onResult?.(null);
      return false;
    }
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prov = tplSvc.getPivotSource(unitId, params.pivotSheetId);
    if (!prov) {
      params.onResult?.(null);
      return false;
    }

    const srcSheet = workbook.getSheetBySheetId(prov.sourceSheetId);
    const pivSheet = workbook.getSheetBySheetId(params.pivotSheetId);
    if (!srcSheet || !pivSheet) {
      params.onResult?.(null);
      return false;
    }

    const detailSheetId = params.detailSheetId || `pivot-detail-${generateRandomId(5)}`;
    const existingNames = new Set(
      Object.values(workbook.save().sheets ?? {}).map((s) => s?.name ?? '')
    );
    let detailName = '透视钻取明细';
    let suffix = 2;
    while (existingNames.has(detailName)) {
      detailName = `透视钻取明细_${suffix++}`;
    }

    const detailData = buildPivotDrillDownSheetData(
      srcSheet.getConfig(),
      pivSheet.getConfig(),
      prov.config,
      params.row,
      params.col,
      detailSheetId,
      detailName
    );
    if (!detailData) {
      params.onResult?.(null);
      return false;
    }

    const cmdSvc = accessor.get(ICommandService);
    const inserted = cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
      unitId,
      index: workbook.getSheetSize(),
      sheet: detailData,
    });
    if (!inserted) {
      params.onResult?.(null);
      return false;
    }
    cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
      unitId,
      subUnitId: detailSheetId,
    });
    params.onResult?.(detailSheetId);
    return true;
  },
};

export interface IAddOrUpdateSheetShapeCommandParams {
  unitId?: string;
  shape: ISheetFloatingShape;
}

export const AddOrUpdateSheetShapeCommand: ICommand<IAddOrUpdateSheetShapeCommandParams> = {
  id: 'yudao-sheets.command.add-or-update-shape',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.shape?.id) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const targetSheetId =
      params.shape.sheetId || workbook.getActiveSheet()?.getSheetId() || '';
    const normalizedShape: ISheetFloatingShape = {
      ...Tools.deepClone(params.shape),
      sheetId: targetSheetId,
    };

    const nextShapes = [...(prevMeta.shapes ?? [])];
    const idx = nextShapes.findIndex((s) => s.id === normalizedShape.id);
    if (idx >= 0) nextShapes[idx] = normalizedShape;
    else nextShapes.push(normalizedShape);

    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, shapes: nextShapes };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface IRemoveSheetShapeCommandParams {
  unitId?: string;
  shapeId: string;
}

export const RemoveSheetShapeCommand: ICommand<IRemoveSheetShapeCommandParams> = {
  id: 'yudao-sheets.command.remove-shape',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.shapeId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    if (!(prevMeta.shapes ?? []).some((s) => s.id === params.shapeId)) return false;

    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      shapes: (prevMeta.shapes ?? []).filter((s) => s.id !== params.shapeId),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface IDeduplicateSheetRowsCommandParams {
  unitId?: string;
  sheetId?: string;
  rangeA1: string;
  keyColOffsets?: number[];
  hasHeader?: boolean;
  onResult?: (removedCount: number) => void;
}

export const DeduplicateSheetRowsCommand: ICommand<IDeduplicateSheetRowsCommandParams> = {
  id: 'yudao-sheets.command.deduplicate-rows',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rangeA1) {
      params?.onResult?.(0);
      return false;
    }
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) {
      params.onResult?.(0);
      return false;
    }

    const { nextSheet, removedCount } = deduplicateWorksheetRows(
      sheet.getConfig(),
      params.rangeA1,
      params.keyColOffsets,
      params.hasHeader
    );
    params.onResult?.(removedCount);
    if (removedCount === 0) return true;
    return applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), nextSheet);
  },
};

export interface ISplitSheetTextToColumnsCommandParams {
  unitId?: string;
  sheetId?: string;
  rangeA1: string;
  delimiter: string;
  onResult?: (splitCount: number) => void;
}

export const SplitSheetTextToColumnsCommand: ICommand<ISplitSheetTextToColumnsCommandParams> = {
  id: 'yudao-sheets.command.split-text-to-columns',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rangeA1 || !params.delimiter) {
      params?.onResult?.(0);
      return false;
    }
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) {
      params.onResult?.(0);
      return false;
    }

    const { nextSheet, splitCount } = splitWorksheetTextToColumns(
      sheet.getConfig(),
      params.rangeA1,
      params.delimiter
    );
    params.onResult?.(splitCount);
    if (splitCount === 0) return true;
    return applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), nextSheet);
  },
};

export interface ITrimSheetRangeWhitespaceCommandParams {
  unitId?: string;
  sheetId?: string;
  rangeA1: string;
  onResult?: (trimmedCount: number) => void;
}

export const TrimSheetRangeWhitespaceCommand: ICommand<ITrimSheetRangeWhitespaceCommandParams> = {
  id: 'yudao-sheets.command.trim-range-whitespace',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.rangeA1) {
      params?.onResult?.(0);
      return false;
    }
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) {
      params.onResult?.(0);
      return false;
    }

    const { nextSheet, trimmedCount } = trimWorksheetRangeWhitespace(
      sheet.getConfig(),
      params.rangeA1
    );
    params.onResult?.(trimmedCount);
    if (trimmedCount === 0) return true;
    return applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), nextSheet);
  },
};

export interface IInsertChartSheetCommandParams {
  unitId?: string;
  chart: Partial<ISheetFloatingChart> & Pick<ISheetFloatingChart, 'chartType' | 'categoryRange' | 'valueRange'>;
  name?: string;
  chartSheetId?: string;
  onResult?: (chartSheetId: string | null) => void;
}

export const InsertChartSheetCommand: ICommand<IInsertChartSheetCommandParams> = {
  id: 'yudao-sheets.command.insert-chart-sheet',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook || !params?.chart) {
      params?.onResult?.(null);
      return false;
    }
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = tplSvc.getTemplateMetadata(unitId);
    if (!canMutateWorkbookStructure(prevMeta)) {
      tplSvc.notifyProtectionBlocked(unitId, '工作簿结构已锁定，无法新建图表工作表');
      params.onResult?.(null);
      return false;
    }

    const srcSheetId =
      params.chart.sourceSheetId ||
      params.chart.sheetId ||
      workbook.getActiveSheet()?.getSheetId() ||
      workbook.save().sheetOrder?.[0] ||
      '';
    const chartSheetId = params.chartSheetId || `chart-sheet-${generateRandomId(5)}`;
    const chartId = params.chart.id || `chart_${chartSheetId}`;

    const existingNames = new Set(
      Object.values(workbook.save().sheets ?? {}).map((s) => s?.name ?? '')
    );
    let targetName = params.name?.trim() || params.chart.title?.trim() || '图表1';
    let idx = 2;
    while (existingNames.has(targetName)) {
      targetName = `${params.name?.trim() || '图表'}${idx++}`;
    }

    const normalizedChart: ISheetFloatingChart = {
      ...Tools.deepClone(params.chart),
      id: chartId,
      sheetId: chartSheetId,
      sourceSheetId: srcSheetId,
      isChartSheet: true,
      title: params.chart.title || targetName,
      chartType: params.chart.chartType,
      categoryRange: params.chart.categoryRange,
      valueRange: params.chart.valueRange,
      left: params.chart.left ?? 24,
      top: params.chart.top ?? 24,
      width: params.chart.width ?? 640,
      height: params.chart.height ?? 380,
    };

    const wsData = buildChartSheetWorksheetData(chartSheetId, targetName, normalizedChart);
    try {
      accessor.get(LocaleService).t('__probe__');
    } catch {
      accessor.get(LocaleService).load({ [LocaleType.ZH_CN]: {}, [LocaleType.EN_US]: {} });
    }
    const cmdSvc = accessor.get(ICommandService);
    const inserted = cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
      unitId,
      index: workbook.getSheetSize(),
      sheet: wsData,
    });
    if (!inserted) {
      params.onResult?.(null);
      return false;
    }

    const nextCharts = [...(prevMeta.charts ?? []).filter((c) => c.id !== chartId), normalizedChart];
    tplSvc.setTemplateMetadata(unitId, {
      ...prevMeta,
      charts: nextCharts,
      chartSheets: {
        ...(prevMeta.chartSheets ?? {}),
        [chartSheetId]: {
          isChartSheet: true,
          chartId,
          sourceSheetId: srcSheetId,
        },
      },
    });

    cmdSvc.syncExecuteCommand(SetWorksheetActiveOperation.id, {
      unitId,
      subUnitId: chartSheetId,
    });
    params.onResult?.(chartSheetId);
    return true;
  },
};

export interface ISaveSheetFilterViewCommandParams {
  unitId?: string;
  view: ISheetFilterView;
}

export const SaveSheetFilterViewCommand: ICommand<ISaveSheetFilterViewCommandParams> = {
  id: 'yudao-sheets.command.save-filter-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.view?.id) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const targetSheetId = params.view.sheetId || workbook.getActiveSheet()?.getSheetId() || '';
    const nextView: ISheetFilterView = {
      ...Tools.deepClone(params.view),
      sheetId: targetSheetId,
    };
    const nextViews = [...(prevMeta.filterViews ?? [])];
    const idx = nextViews.findIndex((v) => v.id === nextView.id);
    if (idx >= 0) nextViews[idx] = nextView;
    else nextViews.push(nextView);
    return executeMetadataAndVisibilityAtomically(
      accessor,
      workbook,
      prevMeta,
      { ...prevMeta, filterViews: nextViews },
      []
    );
  },
};

export interface IApplySheetFilterViewCommandParams {
  unitId?: string;
  viewId: string;
}

export const ApplySheetFilterViewCommand: ICommand<IApplySheetFilterViewCommandParams> = {
  id: 'yudao-sheets.command.apply-filter-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.viewId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(unitId);
    const view = (meta.filterViews ?? []).find((v) => v.id === params.viewId);
    if (!view) return false;
    const sheet = workbook.getSheetBySheetId(view.sheetId) ?? workbook.getActiveSheet();
    if (!sheet) return false;

    const cfg = sheet.getConfig();
    const evalRes = evaluateFilterViewVisibleRows(cfg, view, workbook.save().styles);
    const nextRowHidden: Record<number, number> = {};
    const prevRowHidden: Record<number, number> = {};
    for (const r of evalRes.visibleRows) {
      prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
      nextRowHidden[r] = 0;
    }
    for (const r of evalRes.hiddenRows) {
      prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
      nextRowHidden[r] = 1;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const subUnitId = sheet.getSheetId();
    const redoParams = { unitId, subUnitId, rowHiddenMap: nextRowHidden };
    const undoParams = { unitId, subUnitId, rowHiddenMap: prevRowHidden };
    const ok = commandService.syncExecuteCommand(UpdateSheetRowColHiddenMutation.id, redoParams);
    if (ok) {
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations: [{ id: UpdateSheetRowColHiddenMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdateSheetRowColHiddenMutation.id, params: redoParams }],
      });
    }
    return ok;
  },
};

export interface IRemoveSheetFilterViewCommandParams {
  unitId?: string;
  viewId: string;
}

export const RemoveSheetFilterViewCommand: ICommand<IRemoveSheetFilterViewCommandParams> = {
  id: 'yudao-sheets.command.remove-filter-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.viewId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    if (!(prevMeta.filterViews ?? []).some((v) => v.id === params.viewId)) return false;
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      filterViews: (prevMeta.filterViews ?? []).filter((v) => v.id !== params.viewId),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface ISortSheetRangeByColorCommandParams {
  unitId?: string;
  sheetId?: string;
  range: string;
  colIndex: number;
  mode: 'bg' | 'fg';
  targetColor: string;
}

export const SortSheetRangeByColorCommand: ICommand<ISortSheetRangeByColorCommandParams> = {
  id: 'yudao-sheets.command.sort-range-by-color',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.range || !params.targetColor) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) return false;

    const { nextSheet } = buildSortedWorksheetByColor(
      sheet.getConfig(),
      params.range,
      params.colIndex,
      params.mode,
      params.targetColor,
      { stylesMap: workbook.save().styles }
    );
    return applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), nextSheet);
  },
};

export interface IFilterSheetRowsByColorCommandParams {
  unitId?: string;
  sheetId?: string;
  range: string;
  colIndex: number;
  mode: 'bg' | 'fg';
  targetColor: string;
}

export const FilterSheetRowsByColorCommand: ICommand<IFilterSheetRowsByColorCommandParams> = {
  id: 'yudao-sheets.command.filter-rows-by-color',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.range || !params.targetColor) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) return false;

    const cfg = sheet.getConfig();
    const { rowHiddenMap } = computeColorFilteredRowHiddenMap(
      cfg,
      params.range,
      params.colIndex,
      params.mode,
      params.targetColor,
      { stylesMap: workbook.save().styles }
    );
    if (Object.keys(rowHiddenMap).length === 0) return false;

    const prevRowHidden: Record<number, number> = {};
    for (const rk of Object.keys(rowHiddenMap)) {
      const r = Number(rk);
      prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const unitId = workbook.getUnitId();
    const subUnitId = sheet.getSheetId();
    const redoParams = { unitId, subUnitId, rowHiddenMap };
    const undoParams = { unitId, subUnitId, rowHiddenMap: prevRowHidden };
    const ok = commandService.syncExecuteCommand(UpdateSheetRowColHiddenMutation.id, redoParams);
    if (ok) {
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations: [{ id: UpdateSheetRowColHiddenMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdateSheetRowColHiddenMutation.id, params: redoParams }],
      });
    }
    return ok;
  },
};

export interface IGoalSeekSheetCommandParams extends ISheetGoalSeekOptions {
  unitId?: string;
  onResult?: (res: ISheetGoalSeekResult) => void;
}

export const GoalSeekSheetCommand: ICommand<IGoalSeekSheetCommandParams> = {
  id: 'yudao-sheets.command.goal-seek',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.targetCell || !params.variableCell) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const snap = workbook.save();
    const targetSheetId =
      params.sheetId ?? workbook.getActiveSheet()?.getSheetId() ?? snap.sheetOrder?.[0] ?? '';
    const { nextWorkbook, result } = goalSeekWorkbookData(snap, {
      ...params,
      sheetId: targetSheetId,
    });
    params.onResult?.(result);
    if (!Number.isFinite(result.solution)) return false;

    const varRefPart = params.variableCell.includes('!')
      ? params.variableCell.slice(params.variableCell.indexOf('!') + 1)
      : params.variableCell;
    const coords = a1ToCellCoords(varRefPart);
    const sheet = workbook.getSheetBySheetId(targetSheetId) ?? workbook.getActiveSheet();
    if (!coords || !sheet) return false;

    const updatedSheetData = nextWorkbook.sheets?.[sheet.getSheetId()];
    if (updatedSheetData) {
      return applyCompiledWorksheetAtomically(
        accessor,
        workbook,
        sheet.getSheetId(),
        updatedSheetData
      );
    }
    return setSingleCellAtomically(accessor, workbook, sheet.getSheetId(), coords.row, coords.col, {
      v: result.solution,
      t: CellValueType.NUMBER,
    });
  },
};

export interface IApplySheetScenarioCommandParams {
  unitId?: string;
  scenarioId: string;
}

export const ApplySheetScenarioCommand: ICommand<IApplySheetScenarioCommandParams> = {
  id: 'yudao-sheets.command.apply-scenario',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.scenarioId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const meta = accessor.get(ISheetTemplateService).getTemplateMetadata(unitId);
    const sc = (meta.scenarios ?? []).find(
      (s) => s.id === params.scenarioId || s.name === params.scenarioId
    );
    if (!sc) return false;
    const nextWb = applyScenarioToWorkbookData(workbook.save(), sc);
    const nextSheet = nextWb.sheets?.[sc.sheetId];
    if (!nextSheet) return false;
    return applyCompiledWorksheetAtomically(accessor, workbook, sc.sheetId, nextSheet);
  },
};

export interface ISetSheetCellNoteCommandParams {
  unitId?: string;
  sheetId?: string;
  row: number;
  col: number;
  noteText: string | null;
}

export const SetSheetCellNoteCommand: ICommand<ISetSheetCellNoteCommandParams> = {
  id: 'yudao-sheets.command.set-cell-note',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    const sheet = params.sheetId
      ? workbook?.getSheetBySheetId(params.sheetId)
      : workbook?.getActiveSheet();
    if (!workbook || !sheet) return false;

    const unitId = workbook.getUnitId();
    const sid = sheet.getSheetId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const trimmed = params.noteText?.trim() ?? '';
    const ref = cellCoordsToA1(params.row, params.col);

    const existingNotes = (prevMeta.cellNotes ?? []).filter(
      (n) => !(n.sheetId === sid && n.row === params.row && n.col === params.col)
    );
    const nextNotes: ISheetCellNote[] = trimmed
      ? [...existingNotes, { sheetId: sid, row: params.row, col: params.col, cellRef: ref, text: trimmed }]
      : existingNotes;

    tplSvc.setTemplateMetadata(unitId, {
      ...prevMeta,
      cellNotes: nextNotes,
    });

    const curCell = sheet.getCellRaw(params.row, params.col);
    const nextCustom: Record<string, unknown> = {
      ...((curCell?.custom as Record<string, unknown> | undefined) ?? {}),
    };
    if (trimmed) nextCustom.yudaoNote = trimmed;
    else delete nextCustom.yudaoNote;

    return setSingleCellAtomically(accessor, workbook, sid, params.row, params.col, {
      ...Tools.deepClone(curCell ?? {}),
      custom: nextCustom,
    });
  },
};

export interface ISetWorkbookStructureLockCommandParams {
  unitId?: string;
  locked: boolean;
}

export const SetWorkbookStructureLockCommand: ICommand<ISetWorkbookStructureLockCommandParams> = {
  id: 'yudao-sheets.command.set-workbook-structure-lock',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      workbookStructureLocked: Boolean(params.locked),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface ISetSheetQueryParamFieldsCommandParams {
  unitId?: string;
  fields: ISheetQueryParamField[];
}

export const SetSheetQueryParamFieldsCommand: ICommand<ISetSheetQueryParamFieldsCommandParams> = {
  id: 'yudao-sheets.command.set-query-param-fields',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      queryParamFields: Tools.deepClone(params.fields ?? []),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface IApplySheetQueryParamsAndFillCommandParams {
  unitId?: string;
  subUnitId?: string;
  datasets: Record<string, unknown>;
  queryValues?: Record<string, unknown>;
}

export const ApplySheetQueryParamsAndFillCommand: ICommand<IApplySheetQueryParamsAndFillCommandParams> = {
  id: 'yudao-sheets.command.apply-query-params-and-fill',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.datasets) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const paramFields = tplSvc.getQueryParamFields(unitId);
    const filteredData = filterDatasetsWithQueryParams(
      params.datasets,
      params.queryValues ?? {},
      paramFields
    );
    return accessor.get(ICommandService).syncExecuteCommand(FillSheetDatasetCommand.id, {
      unitId,
      subUnitId: params.subUnitId,
      data: filteredData,
    });
  },
};

export interface ISetSheetConditionPropertiesCommandParams {
  unitId?: string;
  rules: ISheetConditionPropertyRule[];
}

export const SetSheetConditionPropertiesCommand: ICommand<ISetSheetConditionPropertiesCommandParams> = {
  id: 'yudao-sheets.command.set-condition-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      conditionProperties: Tools.deepClone(params.rules ?? []),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface IApplySheetConditionPropertiesCommandParams {
  unitId?: string;
  sheetId?: string;
  rules?: ISheetConditionPropertyRule[];
}

export const ApplySheetConditionPropertiesCommand: ICommand<IApplySheetConditionPropertiesCommandParams> = {
  id: 'yudao-sheets.command.apply-condition-properties',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const sheet = params?.sheetId
      ? workbook.getSheetBySheetId(params.sheetId)
      : workbook.getActiveSheet();
    if (!sheet) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const effectiveRules = params?.rules ?? tplSvc.getConditionProperties(unitId);
    const clonedSheet = Tools.deepClone(sheet.getConfig());
    const nextSheet = applyConditionPropertiesToWorksheet(clonedSheet, effectiveRules, {
      stylesMap: workbook.save().styles,
      dataset: tplSvc.getActiveDataset(unitId),
    });
    return applyCompiledWorksheetAtomically(accessor, workbook, sheet.getSheetId(), nextSheet);
  },
};
