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
  type IRange,
  IResourceManagerService,
  IUndoRedoService,
  IUniverInstanceService,
  type IWorkbookData,
  type IWorksheetData,
  LocaleService,
  LocaleType,
  mergeWorksheetSnapshotWithDefault,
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
  InsertSheetMutation,
  RemoveMergeUndoMutationFactory,
  RemoveSheetMutation,
  RemoveWorksheetMergeMutation,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { ISheetIoService } from '../services/sheet-io.service';
import { ISheetTemplateService } from '../services/sheet-template.service';
import {
  type ISheetCellNote,
  type ISheetCellYudaoMeta,
  type ISheetConditionPropertyRule,
  type ISheetFilterView,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetGoalSeekOptions,
  type ISheetGoalSeekResult,
  type ISheetMacroStep,
  type ISheetNamedFunction,
  type ISheetOutlineGroup,
  type ISheetPivotConfig,
  type ISheetQueryParamField,
  type ISheetRecordedMacro,
  type ISheetScenario,
  type ISheetSlicerConfig,
  type ISheetSparklineConfig,
  type ISheetTemplateMetadata,
  type ISheetTimelineConfig,
  type SheetSlicerSelectionMode,
  YUDAO_SHEETS_CHARTS,
  YUDAO_SHEETS_FILTER_VIEWS,
  YUDAO_SHEETS_MACROS,
  YUDAO_SHEETS_NAMED_FUNCTIONS,
  YUDAO_SHEETS_OUTLINES,
  YUDAO_SHEETS_PIVOTS,
  YUDAO_SHEETS_SCENARIOS,
  YUDAO_SHEETS_SHAPES,
  YUDAO_SHEETS_SLICERS,
  YUDAO_SHEETS_SPARKLINES,
  YUDAO_SHEETS_TIMELINES,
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
  colIndexToLetter,
  compileWorksheetWithDataset,
  expandChartsWithColRecords,
  expandChartsWithRowRecords,
  type ISheetColExpansionRecord,
  type ISheetRowExpansionRecord,
  parseA1Range,
  resolveSelectionMasterCell,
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
  applyWorkbookScenario,
  normalizeSheetScenario,
  readLiveUnitScenarios,
  type SheetScenarioInput,
} from '../utils/sheet-what-if';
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

function resolveTargetRowCol(
  accessor: IAccessor,
  row?: number,
  col?: number,
  mergeData?: ReadonlyArray<IRange> | null
): { row: number; col: number } {
  let rawRow = row;
  let rawCol = col;
  if (typeof rawRow !== 'number' || typeof rawCol !== 'number') {
    try {
      const selService = accessor.get(SheetsSelectionsService);
      const primary = selService.getCurrentLastSelectionPrimaryCell();
      if (primary) {
        rawRow = rawRow ?? primary.actualRow;
        rawCol = rawCol ?? primary.actualColumn;
      } else {
        const lastSel = selService.getCurrentLastSelection();
        if (lastSel?.range) {
          rawRow = rawRow ?? lastSel.range.startRow;
          rawCol = rawCol ?? lastSel.range.startColumn;
        }
      }
    } catch {
      // Headless environment fallback
    }
  }
  const resolved = resolveSelectionMasterCell(
    { row: rawRow ?? 0, col: rawCol ?? 0 },
    mergeData
  );
  return { row: resolved.row, col: resolved.col };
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
    if (!params || typeof params.expression !== 'string') return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet = params.subUnitId
      ? workbook.getSheetBySheetId(params.subUnitId)
      : workbook.getActiveSheet();
    if (!sheet) return false;

    const { row, col } = resolveTargetRowCol(
      accessor,
      params.row,
      params.col,
      sheet.getMergeData()
    );
    const raw = params.expression.trim();
    let token = '';
    if (raw !== '') {
      const useHash =
        params.syntax === 'hash' ||
        (params.syntax === undefined &&
          (() => {
            try {
              return (
                accessor
                  .get(ISheetTemplateService)
                  .getPlaceholderSyntax(workbook.getUnitId()) === 'hash'
              );
            } catch {
              return false;
            }
          })());

      token =
        raw.startsWith('${') || raw.startsWith('#{')
          ? raw
          : useHash
            ? `#{${raw}}`
            : `\${${raw}}`;
    }

    const existing = sheet.getCellRaw(row, col);
    const ok = setSingleCellAtomically(accessor, workbook, sheet.getSheetId(), row, col, {
      v: token,
      t: CellValueType.STRING,
      p: null,
      f: null,
      si: null,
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

function pruneEmptyMetaObject(raw: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(raw)) {
    if (v === undefined || v === null || v === '') continue;
    if (Array.isArray(v) && v.length === 0) continue;
    if (typeof v === 'object' && !Array.isArray(v) && Object.keys(v as object).length === 0) {
      continue;
    }
    out[k] = v;
  }
  return out;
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

    const { row, col } = resolveTargetRowCol(
      accessor,
      params.row,
      params.col,
      sheet.getMergeData()
    );
    const existing = sheet.getCellRaw(row, col);
    const prevMeta = getCellYudaoMeta(existing) ?? {};
    const mergedRaw =
      params.meta === null
        ? {}
        : pruneEmptyMetaObject({ ...prevMeta, ...params.meta } as Record<string, unknown>);
    const nextMeta: ISheetCellYudaoMeta | undefined =
      Object.keys(mergedRaw).length > 0 ? (mergedRaw as ISheetCellYudaoMeta) : undefined;

    const templateService = accessor.get(ISheetTemplateService);
    const isFlatLayout = templateService.getCellMetaLayout(workbook.getUnitId()) === 'flat';
    const nextCustom: Record<string, unknown> = {
      ...((existing?.custom as Record<string, unknown> | undefined) ?? {}),
    };
    // Always reset synced top-level mirror keys before re-applying `nextMeta`
    delete nextCustom.yudaoMeta;
    delete nextCustom.expand;
    delete nextCustom.group;
    delete nextCustom.hideIf;
    delete nextCustom.auto;

    if (nextMeta) {
      if (isFlatLayout) {
        if (nextMeta.expand) nextCustom.expand = nextMeta.expand;
        if (typeof nextMeta.group === 'boolean') nextCustom.group = nextMeta.group ? '1' : '0';
        if (nextMeta.hideIf) nextCustom.hideIf = nextMeta.hideIf;
        if (typeof nextMeta.auto === 'boolean') nextCustom.auto = nextMeta.auto ? '1' : '0';
      } else {
        nextCustom.yudaoMeta = nextMeta;
        if (nextMeta.expand) nextCustom.expand = nextMeta.expand;
        if (typeof nextMeta.group === 'boolean' && nextMeta.group) nextCustom.group = true;
        if (nextMeta.hideIf) nextCustom.hideIf = nextMeta.hideIf;
        if (nextMeta.auto === true) nextCustom.auto = true;
      }
    }

    const prunedCustom = pruneEmptyMetaObject(nextCustom);
    const hasCustomKeys = Object.keys(prunedCustom).length > 0;

    // Clear underlying text when diagonal header SVG is active so canvas text never overlaps diagonal labels
    const nextVal = nextMeta?.diagonal ? '' : (existing?.v ?? '');

    const ok = setSingleCellAtomically(accessor, workbook, sheet.getSheetId(), row, col, {
      ...Tools.deepClone(existing ?? {}),
      v: nextVal,
      custom: hasCustomKeys ? prunedCustom : (existing?.custom ? (null as any) : undefined),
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
    const subUnitId = sheet.getSheetId();
    const templateSnap = Tools.deepClone(workbook.save());
    let tplSvc: ISheetTemplateService | undefined;
    let tplMeta: ISheetTemplateMetadata | undefined;
    let loopBlocks: import('../types/sheet-report').ISheetLoopBlockConfig[] | undefined;
    let conditionProperties: ISheetConditionPropertyRule[] | undefined;
    let drillLinks: import('../types/sheet-report').ISheetDrillLink[] | undefined;
    let customGroupBuckets:
      | Record<string, import('../types/sheet-report').ISheetCustomGroupBucket[]>
      | undefined;
    let workingData: Record<string, unknown> = { ...(params.data ?? {}) };

    try {
      tplSvc = accessor.get(ISheetTemplateService);
      tplMeta = tplSvc.getTemplateMetadata(unitId);
      const beforeEvt: import('../types/sheet-report').ISheetBeforeCompileEvent = {
        unitId,
        subUnitId,
        snapshot: templateSnap,
        data: workingData,
        metadata: tplMeta,
        cancel: false,
      };
      tplSvc.emitBeforeCompile(beforeEvt);
      if (beforeEvt.cancel === true) {
        return false;
      }
      if (beforeEvt.data && typeof beforeEvt.data === 'object') {
        workingData = beforeEvt.data;
      }
      const hookFn = tplMeta.onBeforeCompile;
      if (hookFn) {
        const hookCtx = {
          snapshot: templateSnap,
          data: workingData,
          metadata: tplMeta,
          cancel: false,
        };
        const nextHookData = hookFn(hookCtx);
        if (hookCtx.cancel === true) {
          return false;
        }
        if (nextHookData && typeof nextHookData === 'object') {
          workingData = nextHookData;
        }
      }
      loopBlocks = tplSvc.getLoopBlocks(unitId);
      conditionProperties = tplSvc.getConditionProperties(unitId);
      drillLinks = tplSvc.getDrillLinks(unitId);
      customGroupBuckets = tplSvc.getCustomGroupBuckets(unitId);
      tplSvc.setActiveDataset(unitId, workingData);
    } catch {
      // Optional service
    }

    const expansionRecords: ISheetRowExpansionRecord[] = [];
    const colExpansionRecords: ISheetColExpansionRecord[] = [];
    const implicitExpand = tplSvc ? tplSvc.getImplicitExpand(unitId) : undefined;
    const compiledSheet = compileWorksheetWithDataset(
      sheet.getConfig(),
      workingData,
      expansionRecords,
      {
        loopBlocks,
        conditionProperties,
        drillLinks,
        customGroupBuckets,
        implicitExpand,
        printConfig: tplMeta?.printConfig,
        pageBreakAfterGroup: tplMeta?.printConfig?.pageBreakAfterGroup,
        colExpansionRecordsOut: colExpansionRecords,
        stylesMap: templateSnap.styles,
      }
    );
    const ok = applyCompiledWorksheetAtomically(accessor, workbook, subUnitId, compiledSheet);

    if (ok && tplSvc) {
      try {
        if (expansionRecords.length > 0 || colExpansionRecords.length > 0) {
          const curCharts = tplSvc.getCharts(unitId);
          if (curCharts.length > 0) {
            const afterCols = expandChartsWithColRecords(curCharts, colExpansionRecords);
            tplSvc.setCharts(unitId, expandChartsWithRowRecords(afterCols, expansionRecords));
          }
        }
        tplSvc.emitAfterCompile({
          unitId,
          subUnitId,
          template: templateSnap,
          compiled: workbook.save(),
          data: workingData,
          metadata: tplSvc.getTemplateMetadata(unitId),
        });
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
    const pivotSheetId = params.pivotSheetId || params.pivotConfig.targetSheetId || `pivot-${generateRandomId(5)}`;
    const pivotId = params.pivotConfig.id || `pivot_${generateRandomId(6)}`;
    const normalizedPivot: ISheetPivotConfig = {
      ...Tools.deepClone(params.pivotConfig),
      id: pivotId,
      sourceSheetId: params.pivotConfig.sourceSheetId || srcSheet.getSheetId(),
      targetSheetId: pivotSheetId,
      targetRow: params.pivotConfig.targetRow ?? 0,
      targetCol: params.pivotConfig.targetCol ?? 0,
    };
    const pivotData = buildPivotTableSheetData(srcSheet.getConfig(), normalizedPivot, pivotSheetId);
    try {
      accessor.get(LocaleService).t('__probe__');
    } catch {
      accessor.get(LocaleService).load({ [LocaleType.ZH_CN]: {}, [LocaleType.EN_US]: {} });
    }
    const cmdSvc = accessor.get(ICommandService);
    const existingTargetSheet = workbook.getSheetBySheetId(pivotSheetId);
    const inserted = existingTargetSheet
      ? applyCompiledWorksheetAtomically(accessor, workbook, pivotSheetId, pivotData)
      : cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
          unitId,
          index: workbook.getSheetSize(),
          sheet: pivotData,
        });
    if (inserted) {
      try {
        const tplSvc = accessor.get(ISheetTemplateService);
        tplSvc.setPivotSource(unitId, pivotSheetId, {
          sourceSheetId: srcSheet.getSheetId(),
          config: Tools.deepClone(normalizedPivot),
        });
        tplSvc.addOrUpdatePivot(unitId, normalizedPivot);
      } catch {
        // Optional template service
      }
      if (params.pivotConfig.withPivotChart !== false) {
        try {
          const linkedChart = buildPivotLinkedChart(pivotData, normalizedPivot, pivotSheetId);
          if (linkedChart) {
            linkedChart.pivotId = pivotId;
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

type IResourceList = Array<{ id?: string; name: string; data: string }>;

export interface IReplaceWorkbookExtraConfigMutationParams {
  unitId: string;
  name?: string;
  styles?: Record<string, Nullable<any>>;
  resources?: Array<{ id?: string; name: string; data: string }>;
  custom?: Record<string, unknown>;
  metadata?: ISheetTemplateMetadata;
}

export const ReplaceWorkbookExtraConfigMutation: IMutation<IReplaceWorkbookExtraConfigMutationParams> = {
  id: 'yudao-sheets.mutation.replace-workbook-extra-config',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const snap = (workbook as unknown as { _snapshot: IWorkbookData })._snapshot;
    if (snap) {
      if (params.name !== undefined) {
        snap.name = params.name;
      }
      if (params.styles !== undefined) {
        const nextStyles = Tools.deepClone(params.styles ?? {});
        snap.styles = nextStyles;
        const styleInternal = workbook.getStyles() as unknown as {
          _styles: Record<string, Nullable<any>>;
          _generateCacheMap?: () => void;
        };
        styleInternal._styles = nextStyles;
        styleInternal._generateCacheMap?.();
      }
      if (params.resources !== undefined) {
        snap.resources = Tools.deepClone(params.resources ?? []);
        // Reload only the live drawing model so later saves keep images; other hooks (e.g. permissions) stay untouched
        try {
          const drawingHook = accessor
            .get(IResourceManagerService)
            .getAllResourceHooks()
            .find((hook) => hook.pluginName === 'SHEET_DRAWING_PLUGIN');
          if (drawingHook) {
            drawingHook.onUnLoad(params.unitId);
            const data = snap.resources.find((r) => r.name === drawingHook.pluginName)?.data;
            if (data) {
              drawingHook.onLoad(params.unitId, drawingHook.parseJson(data));
            }
          }
        } catch {
          // Resource manager or drawing plugin unavailable
        }
      }
      if (params.custom !== undefined) {
        snap.custom = params.custom ? Tools.deepClone(params.custom) : undefined;
      }
    }

    if (params.metadata !== undefined) {
      try {
        accessor
          .get(ISheetTemplateService)
          .setTemplateMetadata(params.unitId, Tools.deepClone(params.metadata));
      } catch {
        // Optional template service in bare unit tests
      }
    }
    return true;
  },
};

export interface IApplyImportedWorkbookDataCommandParams {
  unitId?: string;
  workbookData: Partial<IWorkbookData>;
  metadata?: ISheetTemplateMetadata;
}

function extractImportedWorkbookMetadata(
  wbData: Partial<IWorkbookData>,
  explicitMeta?: ISheetTemplateMetadata
): ISheetTemplateMetadata | undefined {
  let merged: ISheetTemplateMetadata | undefined = explicitMeta
    ? Tools.deepClone(explicitMeta)
    : undefined;

  const attached = (wbData as any)?.__templateMetadata as ISheetTemplateMetadata | undefined;
  if (attached && typeof attached === 'object') {
    merged = { ...Tools.deepClone(attached), ...(merged ?? {}) };
  }

  const metaRes = wbData.resources?.find((r) => r.name === 'SHEET_TEMPLATE_METADATA_PLUGIN');
  if (metaRes?.data) {
    try {
      const parsed = JSON.parse(metaRes.data);
      if (parsed && typeof parsed === 'object') {
        merged = { ...(parsed as ISheetTemplateMetadata), ...(merged ?? {}) };
      }
    } catch {
      // Ignore malformed JSON
    }
  }

  const defNames = (wbData as any)?.definedNames;
  if (Array.isArray(defNames) && defNames.length > 0) {
    merged = {
      ...(merged ?? {}),
      definedNames: merged?.definedNames ?? Tools.deepClone(defNames),
    };
  }

  const readJsonResource = (name: string): any => {
    const item = wbData.resources?.find((r) => r.name === name);
    if (!item?.data) return undefined;
    try {
      return JSON.parse(item.data);
    } catch {
      return undefined;
    }
  };

  const outlinesRes = readJsonResource(YUDAO_SHEETS_OUTLINES);
  if (outlinesRes && !merged?.outlines?.length) {
    const list: ISheetOutlineGroup[] = Array.isArray(outlinesRes)
      ? outlinesRes
      : Object.values(outlinesRes).flatMap((v) => (Array.isArray(v) ? v : []));
    if (list.length > 0) {
      merged = { ...(merged ?? {}), outlines: Tools.deepClone(list) };
    }
  }

  const shapesRes = readJsonResource(YUDAO_SHEETS_SHAPES);
  if (shapesRes && !merged?.shapes?.length) {
    const list: ISheetFloatingShape[] = Array.isArray(shapesRes)
      ? shapesRes
      : Object.values(shapesRes).flatMap((v) => (Array.isArray(v) ? v : []));
    if (list.length > 0) {
      merged = { ...(merged ?? {}), shapes: Tools.deepClone(list) };
    }
  }

  const pivotsRes = readJsonResource(YUDAO_SHEETS_PIVOTS);
  if (pivotsRes && !merged?.pivots?.length) {
    const list: ISheetPivotConfig[] = Array.isArray(pivotsRes)
      ? pivotsRes
      : Object.values(pivotsRes).flatMap((v) => (Array.isArray(v) ? v : []));
    if (list.length > 0) {
      merged = { ...(merged ?? {}), pivots: Tools.deepClone(list) };
    }
  }

  const sparkRes = readJsonResource(YUDAO_SHEETS_SPARKLINES);
  if (sparkRes && typeof sparkRes === 'object' && !merged?.sparklines) {
    const bySheet: Record<string, ISheetSparklineConfig[]> = Array.isArray(sparkRes)
      ? sparkRes.reduce<Record<string, ISheetSparklineConfig[]>>((acc, s: any) => {
          const sid = String(s?.sheetId ?? wbData.sheetOrder?.[0] ?? '');
          if (sid) (acc[sid] ??= []).push(s);
          return acc;
        }, {})
      : (sparkRes as Record<string, ISheetSparklineConfig[]>);
    merged = { ...(merged ?? {}), sparklines: Tools.deepClone(bySheet) };
  }

  const scenariosRes = readJsonResource(YUDAO_SHEETS_SCENARIOS);
  if (Array.isArray(scenariosRes) && scenariosRes.length > 0 && !merged?.scenarioList?.length) {
    const defaultSid = wbData.sheetOrder?.[0] ?? Object.keys(wbData.sheets ?? {})[0] ?? 'sheet-1';
    merged = {
      ...(merged ?? {}),
      scenarioList: scenariosRes.map((s: any) => normalizeSheetScenario(s, defaultSid)),
    };
  }

  const macrosRes = readJsonResource(YUDAO_SHEETS_MACROS);
  if (Array.isArray(macrosRes) && macrosRes.length > 0 && !merged?.macros?.length) {
    merged = {
      ...(merged ?? {}),
      macros: Tools.deepClone(macrosRes as ISheetRecordedMacro[]),
    };
  }

  const slicersRes = readJsonResource(YUDAO_SHEETS_SLICERS);
  if (Array.isArray(slicersRes) && slicersRes.length > 0 && !merged?.slicers?.length) {
    merged = {
      ...(merged ?? {}),
      slicers: Tools.deepClone(slicersRes as ISheetSlicerConfig[]),
    };
  }

  const timelinesRes = readJsonResource(YUDAO_SHEETS_TIMELINES);
  if (Array.isArray(timelinesRes) && timelinesRes.length > 0 && !merged?.timelines?.length) {
    merged = {
      ...(merged ?? {}),
      timelines: Tools.deepClone(timelinesRes as ISheetTimelineConfig[]),
    };
  }

  const namedFnsRes = readJsonResource(YUDAO_SHEETS_NAMED_FUNCTIONS);
  if (Array.isArray(namedFnsRes) && namedFnsRes.length > 0 && !merged?.namedFunctions?.length) {
    merged = {
      ...(merged ?? {}),
      namedFunctions: Tools.deepClone(namedFnsRes as ISheetNamedFunction[]),
    };
  }

  const filterViewsRes = readJsonResource(YUDAO_SHEETS_FILTER_VIEWS);
  if (filterViewsRes && !merged?.filterViews?.length) {
    const rawList: ISheetFilterView[] = Array.isArray(filterViewsRes)
      ? (filterViewsRes as ISheetFilterView[])
      : Array.isArray((filterViewsRes as { filterViews?: ISheetFilterView[] }).filterViews)
        ? (filterViewsRes as { filterViews: ISheetFilterView[] }).filterViews
        : [];
    const activeMap: Record<string, string | null> = {};
    for (const fv of rawList) {
      if (fv?.isActive && fv.sheetId) {
        activeMap[fv.sheetId] = fv.id;
      }
    }
    if (
      !Array.isArray(filterViewsRes) &&
      typeof filterViewsRes === 'object' &&
      (filterViewsRes as { activeFilterViewBySheet?: Record<string, string | null> })
        .activeFilterViewBySheet
    ) {
      Object.assign(
        activeMap,
        (filterViewsRes as { activeFilterViewBySheet: Record<string, string | null> })
          .activeFilterViewBySheet
      );
    }
    if (rawList.length > 0) {
      merged = {
        ...(merged ?? {}),
        filterViews: Tools.deepClone(rawList),
        ...(Object.keys(activeMap).length > 0
          ? { activeFilterViewBySheet: { ...activeMap, ...(merged?.activeFilterViewBySheet ?? {}) } }
          : {}),
      };
    }
  }

  const chartsRes = readJsonResource(YUDAO_SHEETS_CHARTS);
  if (Array.isArray(chartsRes) && chartsRes.length > 0 && !merged?.charts?.length) {
    merged = {
      ...(merged ?? {}),
      charts: Tools.deepClone(chartsRes as ISheetFloatingChart[]),
    };
  }

  for (const [sid, sh] of Object.entries(wbData.sheets ?? {})) {
    const customObj = (sh?.custom ?? {}) as Record<string, any>;
    if (customObj.isChartSheet === true) {
      const cfg = customObj.chartConfig as ISheetFloatingChart | undefined;
      const chartId = String(customObj.chartId || cfg?.id || `chart_${sid}`);
      const sourceSheetId = String(customObj.sourceSheetId || cfg?.sourceSheetId || '');
      merged = {
        ...(merged ?? {}),
        chartSheets: {
          ...(merged?.chartSheets ?? {}),
          [sid]: {
            isChartSheet: true,
            chartId,
            sourceSheetId,
          },
        },
      };
      if (cfg && !(merged.charts ?? []).some((c) => c.id === chartId || c.sheetId === sid)) {
        merged.charts = [
          ...(merged.charts ?? []),
          { ...Tools.deepClone(cfg), id: chartId, sheetId: sid, sourceSheetId, isChartSheet: true },
        ];
      }
    }
  }

  return merged;
}

/**
 * Multi-worksheet workbook replacement command preserving ALL `1..N` worksheets
 * (`sheetOrder`, `sheets`, `hidden`, `freeze`, `tabColor`, `styles`, `resources`, `definedNames`, `metadata`)
 * with full Undo/Redo support.
 */
export const ApplyImportedWorkbookDataCommand: ICommand<IApplyImportedWorkbookDataCommandParams> = {
  id: 'yudao-sheets.command.apply-imported-workbook',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.workbookData?.sheets) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const unitId = workbook.getUnitId();
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const incomingSheetsMap = params.workbookData.sheets;
    const incomingOrder = (
      params.workbookData.sheetOrder && params.workbookData.sheetOrder.length > 0
        ? params.workbookData.sheetOrder
        : Object.keys(incomingSheetsMap)
    ).filter((sid) => Boolean(incomingSheetsMap[sid]));
    if (incomingOrder.length === 0) return false;

    const prevSnapshot = workbook.save();
    // Drawings live in the drawing plugin, not in the static snapshot: redo takes only the imported
    // file's drawings, undo restores the live drawings captured right now
    let liveDrawingJson: string | undefined;
    try {
      liveDrawingJson = accessor
        .get(IResourceManagerService)
        .getAllResourceHooks()
        .find((hook) => hook.pluginName === 'SHEET_DRAWING_PLUGIN')
        ?.toJson(unitId);
    } catch {
      // Resource manager unavailable
    }
    const withDrawing = (resources: IResourceList, drawingJson?: string): IResourceList => [
      ...resources.filter((r) => r.name !== 'SHEET_DRAWING_PLUGIN'),
      ...(drawingJson ? [{ name: 'SHEET_DRAWING_PLUGIN', data: drawingJson }] : []),
    ];
    const prevOrder = (
      prevSnapshot.sheetOrder && prevSnapshot.sheetOrder.length > 0
        ? prevSnapshot.sheetOrder
        : Object.keys(prevSnapshot.sheets ?? {})
    ).filter((sid) => Boolean(prevSnapshot.sheets?.[sid]));

    let prevMeta: ISheetTemplateMetadata | undefined;
    try {
      prevMeta = Tools.deepClone(accessor.get(ISheetTemplateService).getTemplateMetadata(unitId));
    } catch {
      prevMeta = undefined;
    }

    const nextMeta = extractImportedWorkbookMetadata(params.workbookData, params.metadata);
    const mergedNextMeta: ISheetTemplateMetadata | undefined =
      nextMeta !== undefined
        ? { ...(prevMeta ? { dicts: prevMeta.dicts, datasets: prevMeta.datasets } : {}), ...nextMeta }
        : prevMeta;

    const normalizedIncoming: IWorksheetData[] = incomingOrder.map((sid, idx) => {
      const raw = Tools.deepClone(incomingSheetsMap[sid]!) as Partial<IWorksheetData>;
      raw.id = raw.id || sid || `sheet-${idx + 1}`;
      raw.name = raw.name || `Sheet${idx + 1}`;
      return mergeWorksheetSnapshotWithDefault(raw);
    });

    const normalizedPrev: IWorksheetData[] = prevOrder.map((sid, idx) => {
      const raw = Tools.deepClone(prevSnapshot.sheets[sid]!) as Partial<IWorksheetData>;
      raw.id = raw.id || sid || `sheet-${idx + 1}`;
      raw.name = raw.name || `Sheet${idx + 1}`;
      return mergeWorksheetSnapshotWithDefault(raw);
    });

    const sentinelId = `__yudao_wb_swap_${generateRandomId(6)}`;
    const sentinelSheet = mergeWorksheetSnapshotWithDefault({
      id: sentinelId,
      name: '__swap__',
    });

    const redoMutations: IMutationInfo[] = [];
    const undoMutations: IMutationInfo[] = [];

    // Forward (Redo): insert sentinel -> remove old 1..M -> insert new 1..N -> remove sentinel -> extra config
    redoMutations.push({
      id: InsertSheetMutation.id,
      params: { unitId, index: prevOrder.length, sheet: Tools.deepClone(sentinelSheet) },
    });
    for (let i = prevOrder.length - 1; i >= 0; i--) {
      redoMutations.push({
        id: RemoveSheetMutation.id,
        params: { unitId, subUnitId: prevOrder[i] },
      });
    }
    normalizedIncoming.forEach((sh, idx) => {
      redoMutations.push({
        id: InsertSheetMutation.id,
        params: {
          unitId,
          index: idx,
          sheet: Tools.deepClone(sh),
          ...(idx === 0 && params.workbookData.styles
            ? { styles: Tools.deepClone(params.workbookData.styles) }
            : {}),
        },
      });
    });
    redoMutations.push({
      id: RemoveSheetMutation.id,
      params: { unitId, subUnitId: sentinelId },
    });
    if (commandService.hasCommand(ReplaceWorkbookExtraConfigMutation.id)) {
      redoMutations.push({
        id: ReplaceWorkbookExtraConfigMutation.id,
        params: {
          unitId,
          name: params.workbookData.name ?? prevSnapshot.name,
          styles: params.workbookData.styles ?? {},
          resources: withDrawing(
            params.workbookData.resources ?? prevSnapshot.resources ?? [],
            params.workbookData.resources?.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')?.data,
          ),
          custom: (params.workbookData as any).custom,
          metadata: mergedNextMeta,
        },
      });
    }

    // Reverse (Undo): insert sentinel -> remove new 1..N -> re-insert old 1..M -> remove sentinel -> restore extra config
    undoMutations.push({
      id: InsertSheetMutation.id,
      params: { unitId, index: normalizedIncoming.length, sheet: Tools.deepClone(sentinelSheet) },
    });
    for (let i = normalizedIncoming.length - 1; i >= 0; i--) {
      undoMutations.push({
        id: RemoveSheetMutation.id,
        params: { unitId, subUnitId: normalizedIncoming[i].id },
      });
    }
    normalizedPrev.forEach((sh, idx) => {
      undoMutations.push({
        id: InsertSheetMutation.id,
        params: {
          unitId,
          index: idx,
          sheet: Tools.deepClone(sh),
          ...(idx === 0 && prevSnapshot.styles
            ? { styles: Tools.deepClone(prevSnapshot.styles) }
            : {}),
        },
      });
    });
    undoMutations.push({
      id: RemoveSheetMutation.id,
      params: { unitId, subUnitId: sentinelId },
    });
    if (commandService.hasCommand(ReplaceWorkbookExtraConfigMutation.id)) {
      undoMutations.push({
        id: ReplaceWorkbookExtraConfigMutation.id,
        params: {
          unitId,
          name: prevSnapshot.name,
          styles: prevSnapshot.styles ?? {},
          resources: withDrawing(
            prevSnapshot.resources ?? [],
            liveDrawingJson ?? prevSnapshot.resources?.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')?.data,
          ),
          custom: (prevSnapshot as any).custom,
          metadata: prevMeta,
        },
      });
    }

    const res = sequenceExecute(redoMutations, commandService);
    if (!res.result) {
      return false;
    }

    // If `ReplaceWorkbookExtraConfigMutation` was not registered in a minimal test rig, apply metadata directly
    if (!commandService.hasCommand(ReplaceWorkbookExtraConfigMutation.id) && mergedNextMeta) {
      try {
        accessor.get(ISheetTemplateService).setTemplateMetadata(unitId, mergedNextMeta);
      } catch {
        // Ignore
      }
    }

    const firstVisible =
      normalizedIncoming.find((s) => !s.hidden)?.id ?? normalizedIncoming[0].id;
    try {
      commandService.syncExecuteCommand(SetWorksheetActiveOperation.id, {
        unitId,
        subUnitId: firstVisible,
      });
    } catch {
      // Optional UI operation in headless environment
    }

    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations,
      redoMutations,
    });

    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(unitId);
    } catch {
      // Ignore
    }
    return true;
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
    return ApplyImportedWorkbookDataCommand.handler(accessor, {
      unitId,
      workbookData: ver.snapshot,
    }) as boolean;
  },
};

export interface IUpdateSheetTemplateMetadataMutationParams {
  unitId: string;
  metadata: ISheetTemplateMetadata;
}

function syncMetadataResourcesToWorkbookSnapshot(
  workbook: Workbook | null | undefined,
  metadata: ISheetTemplateMetadata | undefined
): void {
  const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData } | null | undefined)
    ?._snapshot;
  if (!internalSnap) return;
  const managedNames = new Set<string>([
    YUDAO_SHEETS_SLICERS,
    YUDAO_SHEETS_TIMELINES,
    YUDAO_SHEETS_NAMED_FUNCTIONS,
    YUDAO_SHEETS_FILTER_VIEWS,
  ]);
  if (metadata?.sparklines !== undefined) {
    managedNames.add(YUDAO_SHEETS_SPARKLINES);
  }
  const others = (internalSnap.resources ?? []).filter((r) => !managedNames.has(r.name));
  const nextResources = [...others];
  if (metadata?.slicers && metadata.slicers.length > 0) {
    nextResources.push({
      name: YUDAO_SHEETS_SLICERS,
      data: JSON.stringify(metadata.slicers),
    });
  }
  if (metadata?.timelines && metadata.timelines.length > 0) {
    nextResources.push({
      name: YUDAO_SHEETS_TIMELINES,
      data: JSON.stringify(metadata.timelines),
    });
  }
  if (metadata?.namedFunctions && metadata.namedFunctions.length > 0) {
    nextResources.push({
      name: YUDAO_SHEETS_NAMED_FUNCTIONS,
      data: JSON.stringify(metadata.namedFunctions),
    });
  }
  if (metadata?.filterViews && metadata.filterViews.length > 0) {
    const activeMap = metadata.activeFilterViewBySheet ?? {};
    const enrichedViews = metadata.filterViews.map((fv) => ({
      ...fv,
      ...(activeMap[fv.sheetId] !== undefined
        ? { isActive: activeMap[fv.sheetId] === fv.id }
        : fv.isActive !== undefined
          ? { isActive: Boolean(fv.isActive) }
          : {}),
    }));
    nextResources.push({
      name: YUDAO_SHEETS_FILTER_VIEWS,
      data: JSON.stringify(enrichedViews),
    });
  }
  if (metadata?.sparklines && Object.keys(metadata.sparklines).length > 0) {
    nextResources.push({
      name: YUDAO_SHEETS_SPARKLINES,
      data: JSON.stringify(metadata.sparklines),
    });
  }
  internalSnap.resources = nextResources;
  const snapWithInlineMeta = internalSnap as unknown as Record<string, any>;
  if (snapWithInlineMeta.__templateMetadata && typeof snapWithInlineMeta.__templateMetadata === 'object') {
    snapWithInlineMeta.__templateMetadata = {
      ...snapWithInlineMeta.__templateMetadata,
      filterViews: Tools.deepClone(metadata?.filterViews ?? []),
      activeFilterViewBySheet: Tools.deepClone(metadata?.activeFilterViewBySheet ?? {}),
    };
  }
}

export const UpdateSheetTemplateMetadataMutation: IMutation<IUpdateSheetTemplateMetadataMutationParams> = {
  id: 'yudao-sheets.mutation.update-template-metadata',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId) return false;
    const nextMeta = Tools.deepClone(params.metadata ?? {});
    accessor.get(ISheetTemplateService).setTemplateMetadata(params.unitId, nextMeta);
    syncMetadataResourcesToWorkbookSnapshot(getTargetWorkbook(accessor, params.unitId), nextMeta);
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

interface IExplicitRowVisibilityPatch {
  subUnitId: string;
  prevRowHidden: Record<number, number>;
  nextRowHidden: Record<number, number>;
}

function executeMetadataAndVisibilityAtomically(
  accessor: IAccessor,
  workbook: Workbook,
  prevMeta: ISheetTemplateMetadata,
  nextMeta: ISheetTemplateMetadata,
  affectedSheets: Array<string | IExplicitRowVisibilityPatch>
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

  const stringSheetIds: string[] = [];
  for (const item of affectedSheets) {
    if (typeof item === 'string') {
      if (item) stringSheetIds.push(item);
    } else if (item && item.subUnitId) {
      if (Object.keys(item.nextRowHidden).length > 0) {
        redoMutations.push({
          id: UpdateSheetRowColHiddenMutation.id,
          params: {
            unitId,
            subUnitId: item.subUnitId,
            rowHiddenMap: item.nextRowHidden,
            colHiddenMap: {},
          },
        });
        undoMutations.unshift({
          id: UpdateSheetRowColHiddenMutation.id,
          params: {
            unitId,
            subUnitId: item.subUnitId,
            rowHiddenMap: item.prevRowHidden,
            colHiddenMap: {},
          },
        });
      }
    }
  }

  const uniqueSheetIds = Array.from(new Set(stringSheetIds));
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
    const resolveLinkedPivotSheetId = (refId?: string): string | undefined => {
      if (!refId) return undefined;
      if (pivotSources[refId]) return refId;
      const hitPivot = (nextMeta.pivots ?? []).find(
        (p) => p.id === refId || p.targetSheetId === refId
      );
      return hitPivot?.targetSheetId;
    };
    const linkedPivotSheetIds = new Set<string>();
    for (const slicer of nextMeta.slicers ?? []) {
      const resolvedPivSid = resolveLinkedPivotSheetId(slicer.linkedPivotSheetId || slicer.pivotId);
      if (resolvedPivSid && uniqueSheetIds.includes(slicer.sheetId)) {
        linkedPivotSheetIds.add(resolvedPivSid);
      }
    }
    for (const timeline of nextMeta.timelines ?? []) {
      const resolvedPivSid = resolveLinkedPivotSheetId(
        timeline.linkedPivotSheetId || timeline.pivotId
      );
      if (resolvedPivSid && uniqueSheetIds.includes(timeline.sheetId)) {
        linkedPivotSheetIds.add(resolvedPivSid);
      }
    }
    for (const linkedPivId of linkedPivotSheetIds) {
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
  selectionMode?: SheetSlicerSelectionMode;
  mode?: SheetSlicerSelectionMode;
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

    const nextMode = params.selectionMode ?? params.mode;
    const updated: ISheetSlicerConfig = {
      ...curList[idx],
      ...(nextMode ? { selectionMode: nextMode } : {}),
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

/** Alias for `GroupSheetOutlineCommand` */
export const AddSheetOutlineGroupCommand = GroupSheetOutlineCommand;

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
  outlineId?: string;
  /** Optional alias for `outlineId` */
  groupId?: string;
  collapsed?: boolean;
}

export const ToggleSheetOutlineCommand: ICommand<IToggleSheetOutlineCommandParams> = {
  id: 'yudao-sheets.command.toggle-outline',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const targetOutlineId = params?.outlineId || params?.groupId;
    if (!targetOutlineId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curList = [...(prevMeta.outlines ?? [])];
    const idx = curList.findIndex((o) => o.id === targetOutlineId);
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

/** Alias for `ToggleSheetOutlineCommand` */
export const ToggleSheetOutlineCollapseCommand = ToggleSheetOutlineCommand;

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
    let effectivePivotSheetId = params.pivotSheetId;
    let prov = tplSvc.getPivotSource(unitId, params.pivotSheetId);
    if (!prov) {
      const matchedPivot = tplSvc
        .getPivots(unitId)
        .find((p) => p.targetSheetId === params.pivotSheetId || p.id === params.pivotSheetId);
      if (matchedPivot?.sourceSheetId) {
        effectivePivotSheetId = matchedPivot.targetSheetId || params.pivotSheetId;
        prov = {
          sourceSheetId: matchedPivot.sourceSheetId,
          config: matchedPivot,
        };
      }
    }
    if (!prov) {
      params.onResult?.(null);
      return false;
    }

    const srcSheet = workbook.getSheetBySheetId(prov.sourceSheetId);
    const pivSheet = workbook.getSheetBySheetId(effectivePivotSheetId);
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

/** Alias for `AddOrUpdateSheetShapeCommand` */
export const UpdateSheetShapeCommand = AddOrUpdateSheetShapeCommand;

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
  chart: Partial<ISheetFloatingChart> & Pick<ISheetFloatingChart, 'chartType'>;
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

    let derivedSheetFromDataRange: string | undefined;
    let derivedCatRange = params.chart.categoryRange ?? '';
    let derivedValRange = params.chart.valueRange ?? '';
    const rawDataRangeInput = params.chart.dataRange as
      | string
      | { startRow: number; endRow: number; startColumn: number; endColumn: number; sheetId?: string }
      | undefined;
    const normalizedDataRangeStr =
      typeof rawDataRangeInput === 'string'
        ? rawDataRangeInput.trim()
        : rawDataRangeInput &&
            typeof rawDataRangeInput === 'object' &&
            typeof rawDataRangeInput.startRow === 'number'
          ? `${rawDataRangeInput.sheetId ? `${rawDataRangeInput.sheetId}!` : ''}${cellCoordsToA1(rawDataRangeInput.startRow, rawDataRangeInput.startColumn)}:${cellCoordsToA1(rawDataRangeInput.endRow, rawDataRangeInput.endColumn)}`
          : '';
    if ((!derivedCatRange || !derivedValRange) && normalizedDataRangeStr) {
      const rawDataRef = normalizedDataRangeStr;
      const bangIdx = rawDataRef.indexOf('!');
      const sheetPrefix = bangIdx >= 0 ? rawDataRef.slice(0, bangIdx + 1) : '';
      if (bangIdx >= 0) {
        const refSheetName = rawDataRef.slice(0, bangIdx).replace(/^'|'$/g, '').replace(/''/g, "'");
        const matched = Object.values(workbook.save().sheets ?? {}).find(
          (sh) => sh?.name === refSheetName || sh?.id === refSheetName
        );
        if (matched?.id) derivedSheetFromDataRange = matched.id;
      }
      const rangeBody = bangIdx >= 0 ? rawDataRef.slice(bangIdx + 1) : rawDataRef;
      const parsedRect = parseA1Range(rangeBody);
      if (parsedRect) {
        const hasHeader =
          params.chart.hasSeriesHeader !== false && parsedRect.endRow > parsedRect.startRow;
        const dataStartRow = hasHeader ? parsedRect.startRow + 1 : parsedRect.startRow;
        if (parsedRect.endColumn > parsedRect.startColumn) {
          if (!derivedCatRange) {
            derivedCatRange = `${sheetPrefix}${cellCoordsToA1(dataStartRow, parsedRect.startColumn)}:${cellCoordsToA1(parsedRect.endRow, parsedRect.startColumn)}`;
          }
          if (!derivedValRange) {
            derivedValRange = `${sheetPrefix}${cellCoordsToA1(dataStartRow, parsedRect.startColumn + 1)}:${cellCoordsToA1(parsedRect.endRow, parsedRect.endColumn)}`;
          }
        } else if (!derivedValRange) {
          derivedValRange = `${sheetPrefix}${colIndexToLetter(parsedRect.startColumn)}${dataStartRow + 1}:${colIndexToLetter(parsedRect.endColumn)}${parsedRect.endRow + 1}`;
        }
      }
    }

    const srcSheetId =
      params.chart.sourceSheetId ||
      derivedSheetFromDataRange ||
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
      ...(normalizedDataRangeStr ? { dataRange: normalizedDataRangeStr } : {}),
      categoryRange: derivedCatRange,
      valueRange: derivedValRange,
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
    const nextMeta: ISheetTemplateMetadata = {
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
    };
    tplSvc.setTemplateMetadata(unitId, nextMeta);
    syncMetadataResourcesToWorkbookSnapshot(workbook, nextMeta);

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
  sheetId?: string;
  viewId: string | null;
}

export const ApplySheetFilterViewCommand: ICommand<IApplySheetFilterViewCommandParams> = {
  id: 'yudao-sheets.command.apply-filter-view',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || params.viewId === undefined) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));

    if (params.viewId === null || params.viewId === '') {
      const targetSheet =
        (params.sheetId ? workbook.getSheetBySheetId(params.sheetId) : null) ??
        workbook.getActiveSheet();
      if (!targetSheet) return false;
      const sid = targetSheet.getSheetId();
      const cfg = targetSheet.getConfig();
      const sheetViews = (prevMeta.filterViews ?? []).filter((v) => v.sheetId === sid);
      const nextRowHidden: Record<number, number> = {};
      const prevRowHidden: Record<number, number> = {};

      for (const sv of sheetViews) {
        const parsed = parseA1Range(sv.range);
        if (!parsed) continue;
        for (let r = parsed.startRow; r <= parsed.endRow; r++) {
          prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
          nextRowHidden[r] = 0;
        }
      }

      const nextViews = (prevMeta.filterViews ?? []).map((v) =>
        v.sheetId === sid ? { ...v, isActive: false } : v
      );
      const nextActiveMap = {
        ...(prevMeta.activeFilterViewBySheet ?? {}),
        [sid]: null,
      };
      const nextMeta: ISheetTemplateMetadata = {
        ...prevMeta,
        filterViews: nextViews,
        activeFilterViewBySheet: nextActiveMap,
      };
      return executeMetadataAndVisibilityAtomically(
        accessor,
        workbook,
        prevMeta,
        nextMeta,
        Object.keys(nextRowHidden).length > 0
          ? [{ subUnitId: sid, prevRowHidden, nextRowHidden }]
          : []
      );
    }

    const view = (prevMeta.filterViews ?? []).find(
      (v) => v.id === params.viewId && (!params.sheetId || v.sheetId === params.sheetId)
    );
    if (!view) return false;
    const sheet = workbook.getSheetBySheetId(view.sheetId) ?? workbook.getActiveSheet();
    if (!sheet) return false;

    const sid = sheet.getSheetId();
    const cfg = sheet.getConfig();
    const nextRowHidden: Record<number, number> = {};
    const prevRowHidden: Record<number, number> = {};

    for (const sv of (prevMeta.filterViews ?? []).filter((v) => v.sheetId === sid)) {
      const parsed = parseA1Range(sv.range);
      if (!parsed) continue;
      for (let r = parsed.startRow; r <= parsed.endRow; r++) {
        prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
        nextRowHidden[r] = 0;
      }
    }

    const evalRes = evaluateFilterViewVisibleRows(cfg, view, workbook.save().styles);
    for (const r of evalRes.visibleRows) {
      if (prevRowHidden[r] === undefined) {
        prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
      }
      nextRowHidden[r] = 0;
    }
    for (const r of evalRes.hiddenRows) {
      if (prevRowHidden[r] === undefined) {
        prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
      }
      nextRowHidden[r] = 1;
    }

    const nextViews = (prevMeta.filterViews ?? []).map((v) =>
      v.sheetId === sid ? { ...v, isActive: v.id === view.id } : v
    );
    const nextActiveMap = {
      ...(prevMeta.activeFilterViewBySheet ?? {}),
      [sid]: view.id,
    };
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      filterViews: nextViews,
      activeFilterViewBySheet: nextActiveMap,
    };

    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, [
      { subUnitId: sid, prevRowHidden, nextRowHidden },
    ]);
  },
};

export interface IRemoveSheetFilterViewCommandParams {
  unitId?: string;
  sheetId?: string;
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
    const target = (prevMeta.filterViews ?? []).find(
      (v) => v.id === params.viewId && (!params.sheetId || v.sheetId === params.sheetId)
    );
    if (!target) return false;

    const wasActive =
      target.isActive === true ||
      prevMeta.activeFilterViewBySheet?.[target.sheetId] === target.id;
    const nextActiveMap = { ...(prevMeta.activeFilterViewBySheet ?? {}) };
    const visibilityUpdates: Array<{
      subUnitId: string;
      prevRowHidden: Record<number, number>;
      nextRowHidden: Record<number, number>;
    }> = [];

    if (wasActive) {
      nextActiveMap[target.sheetId] = null;
      const sheet = workbook.getSheetBySheetId(target.sheetId);
      const parsed = parseA1Range(target.range);
      if (sheet && parsed) {
        const cfg = sheet.getConfig();
        const prevRowHidden: Record<number, number> = {};
        const nextRowHidden: Record<number, number> = {};
        for (let r = parsed.startRow; r <= parsed.endRow; r++) {
          prevRowHidden[r] = cfg.rowData?.[r]?.hd === 1 ? 1 : 0;
          nextRowHidden[r] = 0;
        }
        visibilityUpdates.push({
          subUnitId: target.sheetId,
          prevRowHidden,
          nextRowHidden,
        });
      }
    }

    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      filterViews: (prevMeta.filterViews ?? []).filter((v) => v.id !== params.viewId),
      activeFilterViewBySheet: nextActiveMap,
    };
    return executeMetadataAndVisibilityAtomically(
      accessor,
      workbook,
      prevMeta,
      nextMeta,
      visibilityUpdates
    );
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
  scenarioId?: string;
  scenario?: SheetScenarioInput;
}

export const ApplySheetScenarioCommand: ICommand<IApplySheetScenarioCommandParams> = {
  id: 'yudao-sheets.command.apply-scenario',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.scenarioId && !params?.scenario) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const snap = workbook.save();
    const defaultSid =
      workbook.getActiveSheet()?.getSheetId() ?? snap.sheetOrder?.[0] ?? 'sheet-1';

    let targetScenario: ISheetScenario | undefined;
    if (params.scenario) {
      targetScenario = normalizeSheetScenario(params.scenario, defaultSid);
    } else if (params.scenarioId) {
      const liveList = readLiveUnitScenarios(accessor, workbook);
      targetScenario = liveList.find(
        (s) => s.id === params.scenarioId || s.name === params.scenarioId
      );
      if (!targetScenario) {
        try {
          const meta = accessor.get(ISheetTemplateService).getTemplateMetadata(unitId);
          const legacy = (meta.scenarios ?? []).find(
            (s) => s.id === params.scenarioId || s.name === params.scenarioId
          );
          if (legacy) {
            const legacyWb = applyScenarioToWorkbookData(snap, legacy);
            const legacySheet = legacyWb.sheets?.[legacy.sheetId];
            if (!legacySheet) return false;
            return applyCompiledWorksheetAtomically(accessor, workbook, legacy.sheetId, legacySheet);
          }
        } catch {
          // Optional template service
        }
      }
    }

    if (!targetScenario) return false;

    const nextWb = applyWorkbookScenario(snap, targetScenario);
    const affectedSheetIds = new Set<string>();
    const primarySid = targetScenario.sheetId || defaultSid;
    if (nextWb.sheets?.[primarySid]) {
      affectedSheetIds.add(primarySid);
    }
    for (const sid of Object.keys(nextWb.sheets ?? {})) {
      const beforeJson = JSON.stringify(snap.sheets?.[sid]?.cellData ?? {});
      const afterJson = JSON.stringify(nextWb.sheets?.[sid]?.cellData ?? {});
      if (beforeJson !== afterJson) {
        affectedSheetIds.add(sid);
      }
    }

    if (affectedSheetIds.size === 0) return true;
    let allOk = true;
    for (const sid of affectedSheetIds) {
      const nextSheet = nextWb.sheets?.[sid];
      if (nextSheet) {
        const ok = applyCompiledWorksheetAtomically(accessor, workbook, sid, nextSheet);
        if (!ok) allOk = false;
      }
    }
    return allOk;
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
    const master = resolveSelectionMasterCell(
      { row: params.row, col: params.col },
      sheet.getMergeData()
    );
    const r = master.row;
    const c = master.col;
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const trimmed = params.noteText?.trim() ?? '';
    const ref = cellCoordsToA1(r, c);

    const existingNotes = (prevMeta.cellNotes ?? []).filter(
      (n) => !(n.sheetId === sid && n.row === r && n.col === c)
    );
    const nextNotes: ISheetCellNote[] = trimmed
      ? [...existingNotes, { sheetId: sid, row: r, col: c, cellRef: ref, text: trimmed }]
      : existingNotes;

    tplSvc.setTemplateMetadata(unitId, {
      ...prevMeta,
      cellNotes: nextNotes,
    });

    const curCell = sheet.getCellRaw(r, c);
    const nextCustom: Record<string, unknown> = {
      ...((curCell?.custom as Record<string, unknown> | undefined) ?? {}),
    };
    if (trimmed) nextCustom.yudaoNote = trimmed;
    else delete nextCustom.yudaoNote;

    const prunedCustom = pruneEmptyMetaObject(nextCustom);
    return setSingleCellAtomically(accessor, workbook, sid, r, c, {
      ...Tools.deepClone(curCell ?? {}),
      custom:
        Object.keys(prunedCustom).length > 0
          ? prunedCustom
          : curCell?.custom
            ? (null as any)
            : undefined,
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

export interface IUpdateSheetChartCommandParams {
  unitId?: string;
  chartId?: string;
  chart?: ISheetFloatingChart;
  patch?: Partial<ISheetFloatingChart>;
}

export const UpdateSheetChartCommand: ICommand<IUpdateSheetChartCommandParams> = {
  id: 'yudao-sheets.command.update-chart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.chart && !params?.chartId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    const curCharts = [...(prevMeta.charts ?? [])];
    const targetId = params.chart?.id ?? params.chartId!;
    const idx = curCharts.findIndex((c) => c.id === targetId);
    const activeSid = workbook.getActiveSheet()?.getSheetId() || '';

    if (idx >= 0) {
      curCharts[idx] = {
        ...curCharts[idx],
        ...(params.chart ? Tools.deepClone(params.chart) : {}),
        ...(params.patch ? Tools.deepClone(params.patch) : {}),
        id: targetId,
      };
    } else if (params.chart) {
      curCharts.push({
        ...Tools.deepClone(params.chart),
        id: targetId,
        sheetId: params.chart.sheetId || activeSid,
      });
    } else {
      return false;
    }

    const nextMeta: ISheetTemplateMetadata = { ...prevMeta, charts: curCharts };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

/** Alias for `UpdateSheetChartCommand` */
export const AddOrUpdateSheetChartCommand = UpdateSheetChartCommand;

export interface IRemoveSheetChartCommandParams {
  unitId?: string;
  chartId: string;
}

export const RemoveSheetChartCommand: ICommand<IRemoveSheetChartCommandParams> = {
  id: 'yudao-sheets.command.remove-chart',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.chartId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));
    if (!(prevMeta.charts ?? []).some((c) => c.id === params.chartId)) return false;
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      charts: (prevMeta.charts ?? []).filter((c) => c.id !== params.chartId),
    };
    return executeMetadataAndVisibilityAtomically(accessor, workbook, prevMeta, nextMeta, []);
  },
};

export interface IRefreshSheetPivotCommandParams {
  unitId?: string;
  pivotId?: string;
  pivotConfig?: ISheetPivotConfig;
}

export const RefreshSheetPivotCommand: ICommand<IRefreshSheetPivotCommandParams> = {
  id: 'yudao-sheets.command.refresh-pivot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;
    const unitId = workbook.getUnitId();
    const tplSvc = accessor.get(ISheetTemplateService);
    const allPivots = tplSvc.getPivots(unitId);
    const basePivot =
      params?.pivotConfig ??
      (params?.pivotId ? allPivots.find((p) => p.id === params.pivotId) : allPivots[0]);
    if (!basePivot) return false;

    const pid = basePivot.id || params?.pivotId || `pivot_${generateRandomId(6)}`;
    let srcSheetId = basePivot.sourceSheetId;
    if (!srcSheetId && basePivot.sourceRange?.includes('!')) {
      const sheetName = basePivot.sourceRange
        .slice(0, basePivot.sourceRange.indexOf('!'))
        .replace(/^'|'$/g, '');
      const hit = Object.values(workbook.save().sheets ?? {}).find(
        (s) => s?.name === sheetName || s?.id === sheetName
      );
      if (hit?.id) srcSheetId = hit.id;
    }
    const srcSheet =
      (srcSheetId ? workbook.getSheetBySheetId(srcSheetId) : undefined) ??
      workbook.getActiveSheet();
    if (!srcSheet) return false;

    const targetSheetId = basePivot.targetSheetId || `pivot-${generateRandomId(5)}`;
    const normalizedPivot: ISheetPivotConfig = {
      ...Tools.deepClone(basePivot),
      id: pid,
      sourceSheetId: srcSheet.getSheetId(),
      targetSheetId,
      targetRow: basePivot.targetRow ?? 0,
      targetCol: basePivot.targetCol ?? 0,
    };

    const pivotData = buildPivotTableSheetData(srcSheet.getConfig(), normalizedPivot, targetSheetId);
    const existingTarget = workbook.getSheetBySheetId(targetSheetId);
    let ok = false;
    if (existingTarget) {
      const mergedSheet =
        (normalizedPivot.targetRow ?? 0) > 0 || (normalizedPivot.targetCol ?? 0) > 0
          ? {
              ...Tools.deepClone(existingTarget.getConfig()),
              cellData: {
                ...Tools.deepClone(existingTarget.getConfig().cellData ?? {}),
                ...(pivotData.cellData ?? {}),
              },
            }
          : pivotData;
      ok = applyCompiledWorksheetAtomically(accessor, workbook, targetSheetId, mergedSheet);
    } else {
      const cmdSvc = accessor.get(ICommandService);
      ok = cmdSvc.syncExecuteCommand(InsertSheetCommand.id, {
        unitId,
        index: workbook.getSheetSize(),
        sheet: pivotData,
      });
    }

    if (ok) {
      tplSvc.addOrUpdatePivot(unitId, normalizedPivot);
      tplSvc.setPivotSource(unitId, targetSheetId, {
        sourceSheetId: srcSheet.getSheetId(),
        config: Tools.deepClone(normalizedPivot),
      });

      // Refresh any PivotCharts linked via `pivotId`
      const curCharts = tplSvc.getCharts(unitId);
      let chartsUpdated = false;
      const nextCharts = curCharts.map((ch) => {
        if (ch.pivotId !== pid) return ch;
        const rebuilt = buildPivotLinkedChart(pivotData, normalizedPivot, targetSheetId);
        if (!rebuilt) return ch;
        chartsUpdated = true;
        return {
          ...ch,
          sourceSheetId: targetSheetId,
          categoryRange: rebuilt.categoryRange,
          valueRange: rebuilt.valueRange,
        };
      });
      if (chartsUpdated) {
        tplSvc.setCharts(unitId, nextCharts);
      }
    }
    return ok;
  },
};

export interface IUpdateSheetSparklineGroupCommandParams {
  unitId?: string;
  sheetId: string;
  groupId: string;
  memberLocations?: string[];
  patch?: {
    type?: 'line' | 'column' | 'winloss';
    color?: string;
  };
  configs?: ISheetSparklineConfig[];
}

export const UpdateSheetSparklineGroupCommand: ICommand<IUpdateSheetSparklineGroupCommandParams> = {
  id: 'yudao-sheets.command.update-sparkline-group',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.sheetId || !params.groupId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;
    const sheet =
      workbook.getSheetBySheetId(params.sheetId) ??
      workbook.getSheetBySheetName(params.sheetId) ??
      workbook.getActiveSheet();
    if (!sheet) return false;

    const unitId = workbook.getUnitId();
    const resolvedSheetId = sheet.getSheetId();
    const sheetName = sheet.getName();
    const tplSvc = accessor.get(ISheetTemplateService);
    const prevMeta = Tools.deepClone(tplSvc.getTemplateMetadata(unitId));

    const nextSparklinesMap: Record<string, ISheetSparklineConfig[]> = Tools.deepClone(
      prevMeta.sparklines ?? {}
    );

    if (!nextSparklinesMap[resolvedSheetId]) {
      const rawSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot ?? workbook.save();
      const sparkResEntry = rawSnap.resources?.find((r) => r.name === YUDAO_SHEETS_SPARKLINES);
      if (sparkResEntry?.data) {
        try {
          const parsed = JSON.parse(sparkResEntry.data);
          if (Array.isArray(parsed)) {
            for (const item of parsed) {
              const sid = String(item?.sheetId ?? resolvedSheetId);
              (nextSparklinesMap[sid] ??= []).push(Tools.deepClone(item));
            }
          } else if (parsed && typeof parsed === 'object') {
            for (const [k, list] of Object.entries(parsed as Record<string, ISheetSparklineConfig[]>)) {
              if (Array.isArray(list)) {
                const targetKey = k === sheetName ? resolvedSheetId : k;
                nextSparklinesMap[targetKey] = Tools.deepClone(list);
              }
            }
          }
        } catch {
          // Ignore malformed JSON
        }
      }
    }

    const sheetList = [...(nextSparklinesMap[resolvedSheetId] ?? [])];
    const seenLocs = new Set(
      sheetList
        .map((sp) => (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase())
        .filter(Boolean)
    );
    const cellData = sheet.getConfig().cellData ?? {};
    for (const [rk, rowObj] of Object.entries(cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        const spMeta = getCellYudaoMeta(cell)?.sparkline;
        if (!spMeta?.dataRange) continue;
        const locRef = (spMeta.sqref || spMeta.locationRef || spMeta.location || cellCoordsToA1(r, c)).trim();
        if (!seenLocs.has(locRef.toUpperCase())) {
          seenLocs.add(locRef.toUpperCase());
          sheetList.push({
            ...Tools.deepClone(spMeta),
            location: locRef,
            locationRef: locRef,
            sqref: locRef,
            sheetId: resolvedSheetId,
          });
        }
      }
    }

    const undoSparklinesMap: Record<string, ISheetSparklineConfig[]> = {
      ...Tools.deepClone(nextSparklinesMap),
      ...(sheetList.length > 0 ? { [resolvedSheetId]: Tools.deepClone(sheetList) } : {}),
    };
    const undoMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      sparklines: undoSparklinesMap,
    };

    const memberLocSet = new Set(
      (params.memberLocations ?? []).map((loc) => loc.trim().toUpperCase()).filter(Boolean)
    );
    const normalizedPatchType: 'line' | 'column' | 'winloss' | undefined = params.patch?.type
      ? params.patch.type === 'column'
        ? 'column'
        : params.patch.type === 'winloss'
          ? 'winloss'
          : 'line'
      : undefined;

    let matchedAny = false;
    const updatedForCells: ISheetSparklineConfig[] = [];

    if (params.configs && params.configs.length > 0) {
      const filtered = sheetList.filter((sp, idx) => {
        const locKey = (sp.sqref || sp.locationRef || sp.location || `idx_${idx}`).trim().toUpperCase();
        if (sp.groupId) return sp.groupId !== params.groupId;
        return !memberLocSet.has(locKey);
      });
      for (const item of params.configs) {
        const nextItem: ISheetSparklineConfig = {
          ...Tools.deepClone(item),
          groupId: params.groupId,
          sheetId: resolvedSheetId,
        };
        filtered.push(nextItem);
        updatedForCells.push(nextItem);
      }
      nextSparklinesMap[resolvedSheetId] = filtered;
      matchedAny = true;
    } else {
      const nextList = sheetList.map((sp, idx) => {
        const locKey = (sp.sqref || sp.locationRef || sp.location || `idx_${idx}`).trim().toUpperCase();
        const isMatch = sp.groupId
          ? sp.groupId === params.groupId
          : memberLocSet.has(locKey);
        if (!isMatch) return sp;
        matchedAny = true;
        const nextItem: ISheetSparklineConfig = {
          ...Tools.deepClone(sp),
          groupId: params.groupId,
          sheetId: resolvedSheetId,
          ...(normalizedPatchType ? { type: normalizedPatchType } : {}),
          ...(params.patch?.color !== undefined
            ? { color: params.patch.color, colorSeries: params.patch.color }
            : {}),
        };
        updatedForCells.push(nextItem);
        return nextItem;
      });
      if (!matchedAny) return false;
      nextSparklinesMap[resolvedSheetId] = nextList;
    }

    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      sparklines: nextSparklinesMap,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoMutations: IMutationInfo[] = [
      {
        id: UpdateSheetTemplateMetadataMutation.id,
        params: { unitId, metadata: Tools.deepClone(nextMeta) },
      },
    ];
    const undoMutations: IMutationInfo[] = [
      {
        id: UpdateSheetTemplateMetadataMutation.id,
        params: { unitId, metadata: Tools.deepClone(undoMeta) },
      },
    ];

    if (tplSvc.getCellMetaLayout(unitId) !== 'flat' && updatedForCells.length > 0) {
      const cellValuePatch: IObjectMatrixPrimitiveType<Nullable<ICellData>> = {};
      let hasCellPatch = false;
      for (const sp of updatedForCells) {
        const rawSqref = (sp.sqref || sp.locationRef || sp.location || '').trim();
        if (!rawSqref) continue;
        for (const token of rawSqref.split(/\s+/).filter(Boolean)) {
          const rng = parseA1Range(token);
          if (!rng) continue;
          for (let r = rng.startRow; r <= rng.endRow; r++) {
            for (let c = rng.startColumn; c <= rng.endColumn; c++) {
              const curCell = sheet.getCellRaw(r, c);
              const curCustom = (curCell?.custom as Record<string, any> | undefined) ?? {};
              const curMeta = (curCustom.yudaoMeta as Record<string, any> | undefined) ?? {};
              cellValuePatch[r] = cellValuePatch[r] ?? {};
              cellValuePatch[r][c] = {
                ...Tools.deepClone(curCell ?? {}),
                custom: {
                  ...Tools.deepClone(curCustom),
                  yudaoMeta: {
                    ...Tools.deepClone(curMeta),
                    sparkline: Tools.deepClone(sp),
                  },
                },
              };
              hasCellPatch = true;
            }
          }
        }
      }
      if (hasCellPatch) {
        const setParams = {
          unitId,
          subUnitId: resolvedSheetId,
          cellValue: cellValuePatch,
        };
        const undoSetParams = SetRangeValuesUndoMutationFactory(accessor, setParams);
        redoMutations.push({ id: SetRangeValuesMutation.id, params: setParams });
        undoMutations.unshift({ id: SetRangeValuesMutation.id, params: undoSetParams });
      }
    }

    const res = sequenceExecute(redoMutations, commandService);
    if (res.result) {
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations,
        redoMutations,
      });
      return true;
    }
    return false;
  },
};
