import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SetWorksheetActiveOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { useDependency, useInjector, useObservable } from '@univerjs/ui';
import {
  a1ToCellCoords,
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplyImportedSheetDataCommand,
  ApplyImportedWorkbookDataCommand,
  ApplySheetFilterViewCommand,
  ApplySheetScenarioCommand,
  BindSheetCellDatasetCommand,
  buildPivotLinkedChart,
  buildWatchWindowSnapshot,
  cellCoordsToA1,
  colIndexToLetter,
  DeduplicateSheetRowsCommand,
  DeleteSheetFillRowCommand,
  DeleteSheetMacroCommand,
  DeleteSheetScenarioCommand,
  evaluateFormulaSteps,
  ExpandSheetOutlineToLevelCommand,
  exportSheetReportPackage,
  extractCellPlaceholders,
  extractSheetFillChangeset,
  extractSheetFillValues,
  GenerateScenarioSummaryCommand,
  GenerateSheetPivotCommand,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  getCellYudaoMeta,
  getWorkbookMacros,
  getWorkbookScenarios,
  GoalSeekSheetCommand,
  GroupSheetOutlineCommand,
  importExcelIntoFillWorkbook,
  importSheetReportPackage,
  InsertChartSheetCommand,
  InsertSheetFillRowCommand,
  type IOneVariableDataTableResult,
  type ISheetCellDatasetFilterCondition,
  type ISheetCellYudaoMeta,
  type ISheetChartTrendlineObject,
  type ISheetDataAlertRule,
  type ISheetFilterCriterion,
  type ISheetFilterView,
  type ISheetFloatingChart,
  type ISheetGoalSeekResult,
  ISheetIoService,
  type ISheetMacroRecordingState,
  ISheetMacroService,
  type ISheetPivotCalculatedField,
  type ISheetPivotConfig,
  type ISheetPivotFilterField,
  type ISheetPivotValueField,
  type ISheetPrintConfig,
  type ISheetQueryParamField,
  type ISheetRecordedMacro,
  type ISheetScenarioChangingCell,
  ISheetTemplateService,
  type ITwoVariableDataTableResult,
  parseA1Range,
  RefreshSheetPivotCommand,
  RemoveSheetChartCommand,
  RemoveSheetFilterViewCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  ReplaySheetMacroCommand,
  resolveSelectionMasterCell,
  RestoreSheetVersionCommand,
  RunSheetDataTableCommand,
  SaveSheetFilterViewCommand,
  SaveSheetScenarioCommand,
  SaveSheetVersionCommand,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  SetSheetQueryParamFieldsCommand,
  SetWorkbookStructureLockCommand,
  SHEET_CHART_TYPE_GROUPS,
  type SheetBarcodeFormat,
  type SheetCalcExcludeMode,
  type SheetCellFilterOperator,
  type SheetChartLegendPosition,
  type SheetChartLegendPositionInput,
  type SheetChartTrendlineType,
  type SheetFillWidgetType,
  type SheetFloatingChartType,
  type SheetFloatingShapeType,
  type SheetPivotAggFunc,
  type SheetPivotDateGroupBy,
  type SheetPivotValueShowAs,
  type SheetPrintPaperPreset,
  type SheetPrintScaleMode,
  type SheetQueryParamWidget,
  type SheetQuerySearchMode,
  type SheetRichRenderType,
  type SheetSlicerSelectionMode,
  type SheetTimelineGranularity,
  type SheetValidatorPreset,
  SplitSheetTextToColumnsCommand,
  StartSheetMacroRecordCommand,
  StopSheetMacroRecordCommand,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetTreeNodeCommand,
  traceFormulaDependents,
  traceFormulaPrecedents,
  TrimSheetRangeWhitespaceCommand,
  UngroupSheetOutlineCommand,
  UpdateSheetChartCommand,
  validateSheetFillFormAsync,
} from '@yudaocode/univer-sheets';
import React, { useEffect, useState } from 'react';
import { useSheetsUILocale } from '../../locale/use-sheets-ui-locale';
import { OpenSheetModalOperation } from '../../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../../services/sheets-ui-feature.service';

type InspectorSubTab = 'bind' | 'visual' | 'analytics' | 'fill';

export const SheetInspectorPanel: React.FC = () => {
  const { t } = useSheetsUILocale();
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(SheetsSelectionsService);
  const templateService = useDependency(ISheetTemplateService);
  const ioService = useDependency(ISheetIoService);
  const featureService = useDependency(ISheetsUIFeatureService);
  const injector = useInjector();
  const macroService = (() => {
    try {
      return injector.get(ISheetMacroService);
    } catch {
      return undefined;
    }
  })();

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const metaVersion = useObservable(templateService.metadataChange$, '');
  const protWarn = useObservable(templateService.protectionWarning$, null);
  const defaultMacroRecState: ISheetMacroRecordingState = {
    recording: false,
    stepCount: 0,
    steps: [],
  };
  const macroRecState = useObservable(macroService?.recordingState$, defaultMacroRecState);
  const macroListVer = useObservable(macroService?.macrosChange$, '');

  const workbook = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET),
    instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET),
    false,
    [instanceService]
  );

  const [subTab, setSubTab] = useState<InspectorSubTab>('bind');
  const [selTick, setSelTick] = useState(0);
  const [chartType, setChartType] = useState<SheetFloatingChartType>('column');
  const [chartTitle, setChartTitle] = useState('明细金额趋势对比');
  const [chartCatRange, setChartCatRange] = useState('B6:B6');
  const [chartValRange, setChartValRange] = useState('F6:F6');
  const [chartTrendline, setChartTrendline] = useState<SheetChartTrendlineType>('none');
  const [chartLogScale, setChartLogScale] = useState(false);
  const [chartMultiLevelCat, setChartMultiLevelCat] = useState(false);
  const [chartThreeD, setChartThreeD] = useState(false);
  const [chartSmooth, setChartSmooth] = useState(false);
  const [chartShowLegend, setChartShowLegend] = useState(true);
  const [chartLegendPos, setChartLegendPos] = useState<SheetChartLegendPosition>('right');
  const [auditOutput, setAuditOutput] = useState('');
  const [goalTargetCell, setGoalTargetCell] = useState('F10');
  const [goalTargetValue, setGoalTargetValue] = useState('1000');
  const [goalVariableCell, setGoalVariableCell] = useState('D6');
  const [pivotRowCol, setPivotRowCol] = useState(1);
  const [pivotColCol, setPivotColCol] = useState(-1);
  const [pivotValCol, setPivotValCol] = useState(5);
  const [pivotAgg, setPivotAgg] = useState<SheetPivotAggFunc>('SUM');
  const [pivotShowAs, setPivotShowAs] = useState<SheetPivotValueShowAs>('normal');
  const [pivotDateGroup, setPivotDateGroup] = useState<'' | SheetPivotDateGroupBy>('');
  const [withPivotChart, setWithPivotChart] = useState(true);
  const [slicerRange, setSlicerRange] = useState('A5:F15');
  const [slicerCol, setSlicerCol] = useState(0);
  const [slicerTitle, setSlicerTitle] = useState('维度筛选');
  const [slicerMode, setSlicerMode] = useState<SheetSlicerSelectionMode>('include');
  const [slicerColumns, setSlicerColumns] = useState(1);
  const [timelineRange, setTimelineRange] = useState('A5:F15');
  const [timelineCol, setTimelineCol] = useState(0);
  const [timelineTitle, setTimelineTitle] = useState('日期时间轴');
  const [timelineGranularity, setTimelineGranularity] = useState<SheetTimelineGranularity>('month');
  const [shapeType, setShapeType] = useState<SheetFloatingShapeType>('roundRect');
  const [shapeFormula, setShapeFormula] = useState('=SUM(F6:F9)');
  const [shapeText, setShapeText] = useState('汇总指标');
  const [fillResultMsg, setFillResultMsg] = useState('');
  const [fillResultOk, setFillResultOk] = useState(true);
  const [verLabel, setVerLabel] = useState('');
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiStatusMsg, setAiStatusMsg] = useState('');
  const [pkgStatusMsg, setPkgStatusMsg] = useState('');
  const [qpName, setQpName] = useState('dept');
  const [qpLabel, setQpLabel] = useState('所属部门');
  const [qpWidget, setQpWidget] = useState<SheetQueryParamWidget>('text');
  const [qpSearchMode, setQpSearchMode] = useState<SheetQuerySearchMode>('fuzzy');
  const [qpDatasetCode, setQpDatasetCode] = useState('');
  const [qpTargetField, setQpTargetField] = useState('');
  const [qpDefaultVal, setQpDefaultVal] = useState('');
  const [selectedChartId, setSelectedChartId] = useState('');
  const [selectedPivotId, setSelectedPivotId] = useState('__new__');
  const [pivotSourceRange, setPivotSourceRange] = useState('');
  const [pivotChipTarget, setPivotChipTarget] = useState<'rows' | 'cols' | 'values' | 'filters'>('rows');
  const [pivotRowFields, setPivotRowFields] = useState<number[]>([1]);
  const [pivotColFields, setPivotColFields] = useState<number[]>([]);
  const [pivotValueFields, setPivotValueFields] = useState<ISheetPivotValueField[]>([
    { colIndex: 5, aggFunc: 'sum' },
  ]);
  const [pivotFilterFields, setPivotFilterFields] = useState<ISheetPivotFilterField[]>([]);
  const [pivotCalcFields, setPivotCalcFields] = useState<ISheetPivotCalculatedField[]>([]);
  const [calcFieldName, setCalcFieldName] = useState('');
  const [calcFieldFormula, setCalcFieldFormula] = useState('');
  const [watchInputRef, setWatchInputRef] = useState('');
  const [evalSteps, setEvalSteps] = useState<string[]>([]);
  const [evalStepIdx, setEvalStepIdx] = useState(0);
  const [evalCellKey, setEvalCellKey] = useState('');
  const [scenarioNameInput, setScenarioNameInput] = useState('乐观增长方案');
  const [scenarioCellsInput, setScenarioCellsInput] = useState('B2=120, B3=0.18');
  const [scenarioResultsInput, setScenarioResultsInput] = useState('F10');
  const [scenarioCommentInput, setScenarioCommentInput] = useState('');
  const [whatIfMode, setWhatIfMode] = useState<'1var' | '2var'>('1var');
  const [dtInputCell, setDtInputCell] = useState('B2');
  const [dtInputValues, setDtInputValues] = useState('80, 100, 120');
  const [dtFormulaCells, setDtFormulaCells] = useState('F10');
  const [dtColInputCell, setDtColInputCell] = useState('B3');
  const [dtColValues, setDtColValues] = useState('10, 20, 30');
  const [dtOutputTopLeft, setDtOutputTopLeft] = useState('H2');
  const [whatIfStatusMsg, setWhatIfStatusMsg] = useState('');
  const [macroNameInput, setMacroNameInput] = useState('');
  const [macroStatusMsg, setMacroStatusMsg] = useState('');
  const [previewMacro, setPreviewMacro] = useState<ISheetRecordedMacro | null>(null);
  const [fvNameInput, setFvNameInput] = useState('');
  const [fvRangeInput, setFvRangeInput] = useState('');
  const [fvRenameInput, setFvRenameInput] = useState('');
  const [fvRuleCol, setFvRuleCol] = useState(0);
  const [fvRuleOp, setFvRuleOp] = useState<'in' | 'contains' | '>' | '>=' | '<' | '<=' | '==' | '!='>('in');
  const [fvRuleVal, setFvRuleVal] = useState('');
  const [fvSortOrder, setFvSortOrder] = useState<'none' | 'asc' | 'desc'>('none');
  const [fvStatusMsg, setFvStatusMsg] = useState('');
  const [preprocessRangeInput, setPreprocessRangeInput] = useState('');
  const [preprocessDelimPreset, setPreprocessDelimPreset] = useState<
    'comma' | 'tab' | 'semicolon' | 'space' | 'pipe' | 'custom'
  >('comma');
  const [preprocessCustomDelim, setPreprocessCustomDelim] = useState(',');
  const [preprocessHasHeader, setPreprocessHasHeader] = useState(true);
  const [preprocessStatusMsg, setPreprocessStatusMsg] = useState('');

  useEffect(() => {
    const sub = selectionService.selectionChanged$.subscribe(() => setSelTick((v) => v + 1));
    const disp = commandService.onCommandExecuted((info) => {
      if (
        info.id === SetRangeValuesMutation.id ||
        info.id === SetWorksheetActiveOperation.id ||
        info.id === ToggleSheetTreeNodeCommand.id ||
        info.id.startsWith('yudao-sheets')
      ) {
        setSelTick((v) => v + 1);
      }
    });
    return () => {
      sub.unsubscribe();
      disp.dispose();
    };
  }, [selectionService, commandService]);

  if (!workbook) return null;
  void selTick;
  void metaVersion;
  void macroListVer;

  const unitId = workbook.getUnitId();
  const sheet = workbook.getActiveSheet();
  if (!sheet) return null;

  const primary = selectionService.getCurrentLastSelectionPrimaryCell();
  const resolvedMaster = resolveSelectionMasterCell(primary, sheet.getMergeData());
  const activeRow = resolvedMaster.row;
  const activeCol = resolvedMaster.col;
  const activeRef = cellCoordsToA1(activeRow, activeCol);
  const activeCell = sheet.getCellRaw(activeRow, activeCol);
  const cellMeta = getCellYudaoMeta(activeCell) ?? {};

  const selections = selectionService.getCurrentSelections();
  let numericCount = 0;
  let nonEmptyCount = 0;
  let numericSum = 0;
  if (selections.length > 0) {
    const rng = selections[selections.length - 1].range;
    for (let r = rng.startRow; r <= Math.min(rng.endRow, rng.startRow + 200); r++) {
      for (let c = rng.startColumn; c <= Math.min(rng.endColumn, rng.startColumn + 50); c++) {
        const raw = sheet.getCellRaw(r, c);
        if (raw?.v !== undefined && raw?.v !== null && raw?.v !== '') {
          nonEmptyCount++;
          const num = Number(raw.v);
          if (typeof raw.v === 'number' || (!Number.isNaN(num) && String(raw.v).trim() !== '')) {
            numericCount++;
            numericSum += num;
          }
        }
      }
    }
  }

  const metadata = templateService.getTemplateMetadata(unitId);
  const effectiveSyntax = templateService.getPlaceholderSyntax(unitId);
  const effectiveImplicitExpand = templateService.getImplicitExpand(unitId);
  const parseSyntax = features.contextualCellBinding ? effectiveSyntax : 'any';
  const allFields = (metadata.datasets ?? []).flatMap((g) => g.fields);
  const boundCount = scanWorkbookBoundCells(workbook.save(), metadata.sampleData, {
    implicitExpand: effectiveImplicitExpand,
    placeholderSyntax: parseSyntax,
  }).length;
  const printCfg = metadata.printConfig ?? {};
  const protectionCfg = metadata.protection;
  const charts = metadata.charts ?? [];
  const pivots = metadata.pivots ?? [];
  const currentSheetId = sheet.getSheetId();
  const sheetFilterViews: ISheetFilterView[] = (metadata.filterViews ?? []).filter(
    (v) => v.sheetId === currentSheetId
  );
  const activeFilterViewId: string = (() => {
    const explicit = metadata.activeFilterViewBySheet?.[currentSheetId];
    if (explicit !== undefined) {
      return explicit && sheetFilterViews.some((v) => v.id === explicit) ? explicit : '';
    }
    return sheetFilterViews.find((v) => v.isActive)?.id ?? '';
  })();
  const activeFilterViewObj: ISheetFilterView | undefined =
    sheetFilterViews.find((v) => v.id === activeFilterViewId) ?? sheetFilterViews[0];

  const defaultSelectionOrSheetRangeA1 = (() => {
    if (selections.length > 0) {
      const selR = selections[selections.length - 1].range;
      if (selR.endRow > selR.startRow || selR.endColumn > selR.startColumn) {
        return `${cellCoordsToA1(selR.startRow, selR.startColumn)}:${cellCoordsToA1(selR.endRow, selR.endColumn)}`;
      }
    }
    const rawCells = sheet.getConfig().cellData ?? {};
    const popRows = Object.keys(rawCells)
      .map(Number)
      .filter((n) => Number.isFinite(n))
      .sort((a, b) => a - b);
    if (popRows.length > 0) {
      let minC = Number.POSITIVE_INFINITY;
      let maxC = 0;
      for (const r of popRows) {
        for (const ck of Object.keys(rawCells[r] ?? {})) {
          const cn = Number(ck);
          if (Number.isFinite(cn)) {
            minC = Math.min(minC, cn);
            maxC = Math.max(maxC, cn);
          }
        }
      }
      if (Number.isFinite(minC)) {
        return `${cellCoordsToA1(popRows[0], minC)}:${cellCoordsToA1(popRows[popRows.length - 1], maxC)}`;
      }
    }
    return `${activeRef}:${activeRef}`;
  })();

  const effectiveFvRangeA1 = (fvRangeInput.trim() || defaultSelectionOrSheetRangeA1).trim();
  const effectivePreprocessRangeA1 = (
    preprocessRangeInput.trim() || defaultSelectionOrSheetRangeA1
  ).trim();
  const parsedEditFvRange = parseA1Range(
    (activeFilterViewObj?.range || effectiveFvRangeA1).replace(/^.*!/, '')
  ) ?? { startRow: 0, endRow: 10, startColumn: 0, endColumn: 5 };
  const fvColumns: Array<{ colIndex: number; label: string }> = [];
  for (
    let c = parsedEditFvRange.startColumn;
    c <= Math.min(parsedEditFvRange.endColumn, parsedEditFvRange.startColumn + 30);
    c++
  ) {
    const hVal = sheet.getCellRaw(parsedEditFvRange.startRow, c)?.v;
    const hStr = hVal !== undefined && hVal !== null ? String(hVal).trim() : '';
    fvColumns.push({
      colIndex: c,
      label: hStr ? `${hStr} (${colIndexToLetter(c)})` : `${colIndexToLetter(c)}`,
    });
  }
  const editingChart: ISheetFloatingChart | undefined =
    charts.find((c) => c.id === selectedChartId) ?? charts[0];
  const activePivot: ISheetPivotConfig | undefined =
    selectedPivotId !== '__new__' ? pivots.find((p) => p.id === selectedPivotId) : undefined;
  const pivotSrcSheet =
    (activePivot?.sourceSheetId ? workbook.getSheetBySheetId(activePivot.sourceSheetId) : null) ??
    sheet;
  const rawPivotRangePart = (pivotSourceRange || activePivot?.sourceRange || '')
    .trim()
    .replace(/^.*!/, '');
  const parsedPivotRange = rawPivotRangePart ? parseA1Range(rawPivotRangePart) : null;
  const pivotHeaderRow = parsedPivotRange ? parsedPivotRange.startRow : 0;
  const pivotStartCol = parsedPivotRange ? parsedPivotRange.startColumn : 0;
  const pivotEndCol = (() => {
    if (parsedPivotRange) {
      return Math.max(parsedPivotRange.startColumn, parsedPivotRange.endColumn);
    }
    let maxCol = 6;
    for (let c = 0; c < 20; c++) {
      const v = pivotSrcSheet.getCellRaw(0, c)?.v;
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        maxCol = Math.max(maxCol, c);
      }
    }
    return maxCol;
  })();
  const pivotSourceColumns: Array<{ colIndex: number; label: string; rawHeader: string }> = [];
  for (let c = pivotStartCol; c <= pivotEndCol; c++) {
    const hdrVal = pivotSrcSheet.getCellRaw(pivotHeaderRow, c)?.v;
    const hdrStr = hdrVal !== undefined && hdrVal !== null ? String(hdrVal).trim() : '';
    pivotSourceColumns.push({
      colIndex: c,
      rawHeader: hdrStr || `${colIndexToLetter(c)}列`,
      label: hdrStr ? `${hdrStr} (${colIndexToLetter(c)})` : `${colIndexToLetter(c)} 列`,
    });
  }
  const resolvePivotFieldCol = (fieldOrIdx: number | string | undefined, fallback = 0): number => {
    if (typeof fieldOrIdx === 'number' && Number.isFinite(fieldOrIdx)) return fieldOrIdx;
    if (typeof fieldOrIdx === 'string') {
      const tStr = fieldOrIdx.trim();
      if (/^\d+$/.test(tStr)) return Number(tStr);
      const hit = pivotSourceColumns.find(
        (col) => col.rawHeader.toLowerCase() === tStr.toLowerCase()
      );
      if (hit) return hit.colIndex;
    }
    return fallback;
  };
  const getPivotColumnLabel = (colIdx: number): string =>
    pivotSourceColumns.find((col) => col.colIndex === colIdx)?.rawHeader ??
    `${colIndexToLetter(Math.max(0, colIdx))}列`;
  const getPivotFilterChoices = (colIdx: number): string[] => {
    const startR = pivotHeaderRow + 1;
    const endR = parsedPivotRange
      ? Math.min(parsedPivotRange.endRow, startR + 200)
      : Math.min(pivotSrcSheet.getRowCount() - 1, startR + 150);
    const seen = new Set<string>();
    for (let r = startR; r <= endR; r++) {
      const val = pivotSrcSheet.getCellRaw(r, colIdx)?.v;
      if (val !== undefined && val !== null && String(val).trim() !== '') {
        seen.add(String(val).trim());
        if (seen.size >= 24) break;
      }
    }
    return Array.from(seen);
  };
  const activeAlertRule = cellMeta.alertRules?.[0];

  const singleExprRe =
    features.contextualCellBinding && effectiveSyntax === 'hash'
      ? /^#\{([#$]?\s*[\p{L}\p{N}_][\p{L}\p{N}_.\[\]-]*)\}$/u
      : features.contextualCellBinding && effectiveSyntax === 'dollar'
        ? /^\$\{([#$]?\s*[\p{L}\p{N}_][\p{L}\p{N}_.\[\]-]*)\}$/u
        : /^(?:\$|#)\{([#$]?\s*[\p{L}\p{N}_][\p{L}\p{N}_.\[\]-]*)\}$/u;
  const currentExprMatch =
    typeof activeCell?.v === 'string' ? activeCell.v.trim().match(singleExprRe) : null;
  const currentBoundKey = currentExprMatch?.[1]?.trim() ?? '';
  const isMergedCell = Boolean(resolvedMaster.mergeRange);
  const restrictMergedExpand = features.contextualCellBinding && isMergedCell;
  const cellPlaceholders = extractCellPlaceholders(activeCell, { syntax: parseSyntax });
  const isDynamicBoundCell = features.contextualCellBinding
    ? cellPlaceholders.length > 0
    : true;
  const showStaticAutoOption = !features.contextualCellBinding || !isDynamicBoundCell;
  const hasExplicitListToken =
    typeof activeCell?.v === 'string' &&
    (activeCell.v.includes('${#') || activeCell.v.includes('#{#') || activeCell.v.includes('[].'));
  const resolvedExpandValue: NonNullable<ISheetCellYudaoMeta['expand']> =
    cellMeta.expand ?? (hasExplicitListToken ? 'v' : effectiveImplicitExpand);

  const patchCellMeta = (patch: Partial<ISheetCellYudaoMeta> | null) => {
    commandService.syncExecuteCommand(SetSheetCellMetaCommand.id, {
      unitId,
      subUnitId: sheet.getSheetId(),
      row: activeRow,
      col: activeCol,
      meta: patch,
    });
  };

  const handleImportExcelToFill = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const res = await importExcelIntoFillWorkbook(workbook.save(), bytes, {
          sheetId: sheet.getSheetId(),
        });
        const nextSheet = res.snapshot.sheets?.[sheet.getSheetId()];
        if (nextSheet) {
          commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
            unitId,
            subUnitId: sheet.getSheetId(),
            worksheetData: nextSheet,
          });
        }
        const cs = extractSheetFillChangeset(workbook.save());
        setFillResultOk(res.validation.valid);
        setFillResultMsg(
          res.validation.valid
            ? `Excel 导入回填 ${res.importedRowCount} 行，变更集：新增 ${cs.inserted.length} / 修改 ${cs.updated.length} / 删除 ${cs.deleted.length}`
            : `已导入 ${res.importedRowCount} 行，存在 ${res.validation.errors.length} 处校验待修正`
        );
      } catch (err: any) {
        setFillResultOk(false);
        setFillResultMsg(`Excel 导入回填失败：${err?.message || String(err)}`);
      }
    };
    input.click();
  };

  const handleGenerateAiFormula = async () => {
    try {
      const adapter = templateService.getAiCopilotAdapter();
      const formula = adapter?.generateFormula
        ? await adapter.generateFormula(aiPrompt || '对B2:B10求和', {
            unitId,
            sheetId: sheet.getSheetId(),
            activeCellRef: activeRef,
            datasets: metadata.datasets,
          })
        : generateSheetFormulaByPrompt(aiPrompt || '对B2:B10求和');
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: sheet.getSheetId(),
        range: {
          startRow: activeRow,
          endRow: activeRow,
          startColumn: activeCol,
          endColumn: activeCol,
        },
        value: { f: formula, v: null, p: null, si: null },
      });
      setAiStatusMsg(`已写入公式 ${formula} -> ${activeRef}`);
    } catch (err: any) {
      setAiStatusMsg(`生成公式失败：${err?.message || String(err)}`);
    }
  };

  const handleGenerateAiTemplate = async () => {
    try {
      const promptText = aiPrompt || '按部门分组统计金额求和并加人民币大写';
      const adapter = templateService.getAiCopilotAdapter();
      const generated = adapter?.generateTemplate
        ? await adapter.generateTemplate(promptText, {
            unitId,
            sheetId: sheet.getSheetId(),
            datasets: metadata.datasets,
          })
        : generateSheetReportByPrompt(promptText, metadata.datasets);
      const sheetCount =
        generated.sheetOrder?.length ?? Object.keys(generated.sheets ?? {}).length;
      if (sheetCount > 1) {
        commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
          unitId,
          workbookData: generated,
        });
        setAiStatusMsg('已根据指令生成多工作表智能报表模板');
      } else {
        const firstId = generated.sheetOrder?.[0] ?? Object.keys(generated.sheets ?? {})[0];
        const firstSheet = firstId ? generated.sheets?.[firstId] : undefined;
        if (firstSheet) {
          commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
            unitId,
            subUnitId: sheet.getSheetId(),
            worksheetData: firstSheet,
            styles: generated.styles,
          });
          setAiStatusMsg('已根据指令生成智能报表模板');
        }
      }
    } catch (err: any) {
      setAiStatusMsg(`智能建表失败：${err?.message || String(err)}`);
    }
  };

  const handleExportReportPackage = () => {
    try {
      const json = exportSheetReportPackage(
        workbook.save(),
        templateService.getTemplateMetadata(unitId)
      );
      const blob = new Blob([json], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${workbook.name || 'report'}.yudao-sheet.json`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      setPkgStatusMsg('已导出报表迁移包 (.yudao-sheet.json)');
    } catch (err: any) {
      setPkgStatusMsg(`导出迁移包失败：${err?.message || String(err)}`);
    }
  };

  const handleImportReportPackage = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.json';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      try {
        const text = await file.text();
        const pkg = importSheetReportPackage(text);
        if (pkg.metadata.sampleData) {
          templateService.setActiveDataset(unitId, pkg.metadata.sampleData);
        }
        commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
          unitId,
          workbookData: pkg.workbook,
          metadata: pkg.metadata,
        });
        setPkgStatusMsg(`已导入报表迁移包「${file.name}」`);
      } catch (err: any) {
        setPkgStatusMsg(`导入迁移包失败：${err?.message || String(err)}`);
      }
    };
    input.click();
  };

  const availableSubTabs: Array<{ id: InspectorSubTab; label: string }> = [
    { id: 'bind', label: t('yudaoSheets.inspector.subTabBind') },
    ...(features.visualTab
      ? [{ id: 'visual' as const, label: t('yudaoSheets.inspector.subTabVisual') }]
      : []),
    ...(features.analyticsTab
      ? [{ id: 'analytics' as const, label: t('yudaoSheets.inspector.subTabAnalytics') }]
      : []),
    ...(features.fillTab
      ? [{ id: 'fill' as const, label: t('yudaoSheets.inspector.subTabFill') }]
      : []),
  ];
  const activeSubTab: InspectorSubTab = availableSubTabs.some((tItem) => tItem.id === subTab)
    ? subTab
    : 'bind';

  return (
    <div className="yudao-sheet-inspector">
      {/* Active Cell Summary Card */}
      <div className="yudao-sheet-section" style={{ padding: '8px 10px' }}>
        <div className="yudao-sheet-section-title">
          <span>
            {t('yudaoSheets.inspector.activeCellLabel')}
            {activeRef}
          </span>
          <span style={{ fontSize: 11, fontWeight: 400, color: '#7D8698' }}>{sheet.getName()}</span>
        </div>
        <div style={{ fontSize: 11.5, color: '#4E5565', lineHeight: 1.45, wordBreak: 'break-all' }}>
          <span>
            {t('yudaoSheets.inspector.valueLabel')}
            <code style={{ color: '#31363F' }}>
              {activeCell?.v == null || activeCell?.v === ''
                ? t('yudaoSheets.inspector.emptyValue')
                : String(activeCell.v)}
            </code>
          </span>
          {Boolean(activeCell?.f) && (
            <span style={{ marginLeft: 8 }}>
              {t('yudaoSheets.inspector.formulaLabel')}
              <code style={{ color: '#2C53F1' }}>{String(activeCell?.f)}</code>
            </span>
          )}
        </div>
        {nonEmptyCount > 1 && (
          <div
            style={{
              background: '#F3F5FF',
              border: '1px solid #D2DAFA',
              borderRadius: 6,
              padding: '4px 8px',
              fontSize: 11,
              color: '#2C53F1',
              display: 'flex',
              justifyContent: 'space-between',
            }}
          >
            <span>
              {t('yudaoSheets.inspector.countLabel')}: {nonEmptyCount}
            </span>
            {numericCount > 0 && (
              <>
                <span>
                  {t('yudaoSheets.inspector.sumLabel')}: {Math.round(numericSum * 100) / 100}
                </span>
                <span>
                  {t('yudaoSheets.inspector.avgLabel')}:{' '}
                  {Math.round((numericSum / numericCount) * 100) / 100}
                </span>
              </>
            )}
          </div>
        )}
      </div>

      {/* Sub-Navigation when Enterprise Features are Active */}
      {features.datasetBinding && availableSubTabs.length > 1 && (
        <div
          className="yudao-sheet-segmented"
          style={{ gridTemplateColumns: `repeat(${availableSubTabs.length}, 1fr)` }}
        >
          {availableSubTabs.map((item) => (
            <button
              key={item.id}
              type="button"
              className={`yudao-sheet-segmented-item ${activeSubTab === item.id ? 'is-active' : ''}`}
              style={{ padding: '4px 2px', fontSize: 11 }}
              onClick={() => setSubTab(item.id)}
            >
              {item.label}
            </button>
          ))}
        </div>
      )}

      {/* SubTab 1: Dataset Binding, Independent Zones, LoopBlocks, Collapsible Tree, Grouping */}
      {features.datasetBinding && activeSubTab === 'bind' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>{t('yudaoSheets.inspector.datasetSectionTitle')}</span>
            <span
              style={{
                fontSize: 10.5,
                fontWeight: 500,
                padding: '1px 6px',
                borderRadius: 999,
                background: '#F3F5FF',
                color: '#2C53F1',
              }}
            >
              全表 {boundCount} 处
            </span>
          </div>

          {features.syntaxSelector && (
            <label className="yudao-sheet-field-row">
              <span>占位符语法规范</span>
              <select
                value={effectiveSyntax}
                onChange={(e) =>
                  templateService.setTemplateMetadata(unitId, {
                    ...metadata,
                    placeholderSyntax: e.target.value as 'dollar' | 'hash',
                  })
                }
              >
                <option value="dollar">${'{set.field}'}（美元花括号语法）</option>
                <option value="hash">#{'{set.field}'}（井号花括号语法）</option>
              </select>
            </label>
          )}

          <label className="yudao-sheet-field-row">
            <span>绑定字段写入 {activeRef}</span>
            <select
              value={currentBoundKey}
              onChange={(e) => {
                const val = e.target.value;
                commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
                  unitId,
                  subUnitId: sheet.getSheetId(),
                  row: activeRow,
                  col: activeCol,
                  expression: val,
                });
              }}
            >
              <option value="">-- 未绑定（普通单元格） --</option>
              {currentBoundKey && !allFields.some((f) => f.key === currentBoundKey) && (
                <option value={currentBoundKey}>{currentBoundKey}（当前已绑定字段）</option>
              )}
              {allFields.map((f) => (
                <option key={f.key} value={f.key}>
                  {f.label} ({f.key})
                </option>
              ))}
            </select>
          </label>

          {isDynamicBoundCell && (
            <label className="yudao-sheet-field-row">
              <span>扩展方向（支持交叉表横向裂变列）</span>
              <select
                value={resolvedExpandValue}
                onChange={(e) =>
                  patchCellMeta({ expand: e.target.value as ISheetCellYudaoMeta['expand'] })
                }
              >
                <option value="v">纵向向下扩展行 (List)</option>
                <option value="h" disabled={restrictMergedExpand && resolvedExpandValue !== 'h'}>
                  横向向右扩展列 (Cross-Tab 交叉表)
                </option>
                {(features.advancedCellBinding || resolvedExpandValue === 'none') && (
                  <option value="none">不扩展（静态单值替换）</option>
                )}
              </select>
            </label>
          )}

          {features.advancedCellBinding && isDynamicBoundCell && (
          <>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
            <label className="yudao-sheet-field-row">
              <span>左父格 (leftParentCell)</span>
              <input
                type="text"
                placeholder="如 A6 或 none"
                value={cellMeta.leftParentCell ?? ''}
                onChange={(e) =>
                  patchCellMeta({ leftParentCell: e.target.value.trim() || undefined })
                }
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>上父格 (topParentCell)</span>
              <input
                type="text"
                placeholder="如 B5 或 none"
                value={cellMeta.topParentCell ?? ''}
                onChange={(e) =>
                  patchCellMeta({ topParentCell: e.target.value.trim() || undefined })
                }
              />
            </label>
          </div>

          {/* Per-Cell Dataset Filter Conditions Editor */}
          <div
            style={{
              background: '#F9FAFB',
              border: '1px solid #E3E5EA',
              borderRadius: 6,
              padding: '6px 8px',
              display: 'flex',
              flexDirection: 'column',
              gap: 5,
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 11, fontWeight: 600, color: '#31363F' }}>
                {t('yudaoSheets.inspector.cellFilterTitle')}
              </span>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => {
                  const nextList: ISheetCellDatasetFilterCondition[] = [
                    ...(cellMeta.cellFilterConditions ?? []),
                    {
                      id: `cf_${generateRandomId(5)}`,
                      property: '',
                      operator: '==',
                      value: '',
                      join: 'and',
                    },
                  ];
                  patchCellMeta({ cellFilterConditions: nextList });
                }}
              >
                {t('yudaoSheets.inspector.cellFilterAddBtn')}
              </button>
            </div>
            {(cellMeta.cellFilterConditions ?? []).length === 0 ? (
              <div style={{ fontSize: 10.5, color: '#7D8698' }}>
                {t('yudaoSheets.inspector.cellFilterEmptyHint')}
              </div>
            ) : (
              (cellMeta.cellFilterConditions ?? []).map((cond, idx) => (
                <div
                  key={cond.id ?? idx}
                  style={{ display: 'grid', gridTemplateColumns: '44px 1fr 56px 1fr 20px', gap: 4, alignItems: 'center' }}
                >
                  <select
                    style={{ fontSize: 10.5, padding: '2px 2px', height: 24 }}
                    value={cond.join ?? 'and'}
                    disabled={idx === 0}
                    onChange={(e) => {
                      const next = [...(cellMeta.cellFilterConditions ?? [])];
                      next[idx] = { ...cond, join: e.target.value as 'and' | 'or' };
                      patchCellMeta({ cellFilterConditions: next });
                    }}
                  >
                    <option value="and">AND</option>
                    <option value="or">OR</option>
                  </select>
                  <input
                    type="text"
                    placeholder={t('yudaoSheets.inspector.cellFilterFieldPlaceholder')}
                    style={{ fontSize: 11, padding: '2px 5px', height: 24 }}
                    value={cond.property}
                    onChange={(e) => {
                      const next = [...(cellMeta.cellFilterConditions ?? [])];
                      next[idx] = { ...cond, property: e.target.value };
                      patchCellMeta({ cellFilterConditions: next });
                    }}
                  />
                  <select
                    style={{ fontSize: 10.5, padding: '2px 2px', height: 24 }}
                    value={cond.operator}
                    onChange={(e) => {
                      const next = [...(cellMeta.cellFilterConditions ?? [])];
                      next[idx] = { ...cond, operator: e.target.value as SheetCellFilterOperator };
                      patchCellMeta({ cellFilterConditions: next });
                    }}
                  >
                    <option value="==">==</option>
                    <option value="!=">!=</option>
                    <option value=">">&gt;</option>
                    <option value=">=">&gt;=</option>
                    <option value="<">&lt;</option>
                    <option value="<=">&lt;=</option>
                    <option value="in">in</option>
                    <option value="notIn">notIn</option>
                    <option value="contains">contains</option>
                    <option value="like">like</option>
                  </select>
                  <input
                    type="text"
                    placeholder={t('yudaoSheets.inspector.cellFilterValuePlaceholder')}
                    style={{ fontSize: 11, padding: '2px 5px', height: 24 }}
                    value={cond.value == null ? '' : String(cond.value)}
                    onChange={(e) => {
                      const next = [...(cellMeta.cellFilterConditions ?? [])];
                      next[idx] = { ...cond, value: e.target.value };
                      patchCellMeta({ cellFilterConditions: next });
                    }}
                  />
                  <button
                    type="button"
                    className="yudao-sheet-btn"
                    style={{ padding: 0, width: 20, height: 24, fontSize: 11 }}
                    onClick={() => {
                      const next = (cellMeta.cellFilterConditions ?? []).filter((_, i) => i !== idx);
                      patchCellMeta({ cellFilterConditions: next.length > 0 ? next : undefined });
                    }}
                  >
                    ×
                  </button>
                </div>
              ))
            )}
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
            <label className="yudao-sheet-field-row">
              <span>独立扩展分区 (zoneId)</span>
              <input
                type="text"
                placeholder="如 left / right（并排多表）"
                value={cellMeta.zoneId ?? ''}
                onChange={(e) => {
                  const zid = e.target.value.trim();
                  patchCellMeta({
                    zoneId: zid || undefined,
                    independentZone: zid ? true : undefined,
                    zoneMode: zid ? 'independent' : undefined,
                  });
                }}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>汇总计算排除 (calcExclude)</span>
              <select
                value={cellMeta.calcExclude ?? 'none'}
                onChange={(e) =>
                  patchCellMeta({
                    calcExclude:
                      e.target.value === 'none'
                        ? undefined
                        : (e.target.value as SheetCalcExcludeMode),
                  })
                }
              >
                <option value="none">正常参与汇总</option>
                <option value="negatives">排除负数 (negatives)</option>
                <option value="zeros">排除零值 (zeros)</option>
                <option value="all">完全排除 (all)</option>
              </select>
            </label>
          </div>
          </>
          )}

          <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
            {isDynamicBoundCell && (
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(cellMeta.group)}
                  disabled={restrictMergedExpand && !cellMeta.group}
                  onChange={(e) => patchCellMeta({ group: e.target.checked })}
                />
                <span>相邻相同分组值自动纵向合并单元格 (Group)</span>
              </label>
            )}
            {isDynamicBoundCell && restrictMergedExpand && (
              <div style={{ fontSize: 11, color: '#7D8698' }}>
                {t('yudaoSheets.inspector.mergedCellExpandHint')}
              </div>
            )}

            {features.advancedCellBinding && isDynamicBoundCell && (
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(cellMeta.autoSeq)}
                  onChange={(e) => patchCellMeta({ autoSeq: e.target.checked || undefined })}
                />
                <span>自动生成递增序号 (=SEQ / 按组重排)</span>
              </label>
            )}

            {showStaticAutoOption && (
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(cellMeta.auto)}
                  onChange={(e) =>
                    patchCellMeta({
                      auto:
                        templateService.getCellMetaLayout(unitId) === 'flat'
                          ? e.target.checked
                          : e.target.checked || undefined,
                    })
                  }
                />
                <span>伴随同行列表自动复制扩展 (auto)</span>
              </label>
            )}

            {features.advancedCellBinding && isDynamicBoundCell && (
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(cellMeta.treeConfig?.enabled)}
                  onChange={(e) => {
                    if (!e.target.checked) {
                      patchCellMeta({ treeConfig: undefined });
                    } else {
                      patchCellMeta({
                        treeConfig: {
                          enabled: true,
                          idField: cellMeta.treeConfig?.idField || 'id',
                          parentIdField: cellMeta.treeConfig?.parentIdField || 'parentId',
                          indentSpaces: 2,
                          defaultCollapsed: false,
                        },
                      });
                    }
                  }}
                />
                <span>启用树形折叠报表 (左父格/树形折叠)</span>
              </label>
            )}
          </div>

          {features.advancedCellBinding && cellMeta.treeConfig?.enabled && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label className="yudao-sheet-field-row">
                <span>节点主键字段 (idField)</span>
                <input
                  type="text"
                  value={cellMeta.treeConfig.idField}
                  onChange={(e) =>
                    patchCellMeta({
                      treeConfig: { ...cellMeta.treeConfig!, idField: e.target.value },
                    })
                  }
                />
              </label>
              <label className="yudao-sheet-field-row">
                <span>父节点字段 (parentIdField)</span>
                <input
                  type="text"
                  value={cellMeta.treeConfig.parentIdField}
                  onChange={(e) =>
                    patchCellMeta({
                      treeConfig: { ...cellMeta.treeConfig!, parentIdField: e.target.value },
                    })
                  }
                />
              </label>
            </div>
          )}

          {(features.advancedCellBinding || features.loopBlocks) && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              {features.advancedCellBinding && (
                <label className="yudao-sheet-field-row">
                  <span>分组小计 (Subtotal)</span>
                  <select
                    value={cellMeta.subtotal ?? 'NONE'}
                    onChange={(e) =>
                      patchCellMeta({
                        subtotal:
                          e.target.value === 'NONE'
                            ? undefined
                            : (e.target.value as ISheetCellYudaoMeta['subtotal']),
                      })
                    }
                  >
                    <option value="NONE">无分组小计</option>
                    <option value="SUM">组末求和 (SUM)</option>
                    <option value="AVG">组末均值 (AVG)</option>
                    <option value="MAX">组末最大 (MAX)</option>
                    <option value="MIN">组末最小 (MIN)</option>
                    <option value="COUNT">组末计数 (COUNT)</option>
                  </select>
                </label>
              )}
              {features.loopBlocks && (
                <label className="yudao-sheet-field-row">
                  <span>区域循环块行数 (LoopBlock)</span>
                  <select
                    value={cellMeta.loopBlockSpanRows ?? 1}
                    onChange={(e) => {
                      const n = Number(e.target.value);
                      patchCellMeta({
                        loopBlockSpanRows: n > 1 ? n : undefined,
                        loopBlockGapRows: n > 1 ? 1 : undefined,
                      });
                    }}
                  >
                    <option value={1}>1 行（常规单行列表）</option>
                    <option value={2}>2 行块循环（标签卡）</option>
                    <option value={3}>3 行块循环（标准工资条）</option>
                    <option value={4}>4 行块循环（凭证/工牌）</option>
                  </select>
                </label>
              )}
            </div>
          )}

          {features.loopBlocks && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label className="yudao-sheet-field-row">
                <span>横向平铺卡片列数 (tileColumns)</span>
                <select
                  value={cellMeta.loopBlockTileColumns ?? 1}
                  onChange={(e) => {
                    const cols = Number(e.target.value);
                    patchCellMeta({
                      loopBlockTileColumns: cols >= 2 ? cols : undefined,
                      loopBlockTileGapCols: cols >= 2 ? 1 : undefined,
                      loopBlockSpanRows:
                        cols >= 2 && (!cellMeta.loopBlockSpanRows || cellMeta.loopBlockSpanRows < 2)
                          ? 2
                          : cellMeta.loopBlockSpanRows,
                    });
                  }}
                >
                  <option value={1}>1 列（纵向流式排列）</option>
                  <option value={2}>2 列横向平铺卡片</option>
                  <option value={3}>3 列横向平铺标签</option>
                  <option value={4}>4 列横向平铺工牌</option>
                </select>
              </label>
              <label className="yudao-sheet-field-row">
                <span>主子块嵌套子表字段</span>
                <input
                  type="text"
                  placeholder="如 items（主子套打）"
                  value={cellMeta.loopBlockSubListField ?? ''}
                  onChange={(e) =>
                    patchCellMeta({ loopBlockSubListField: e.target.value.trim() || undefined })
                  }
                />
              </label>
            </div>
          )}

          {(isDynamicBoundCell || Boolean(cellMeta.hideIf)) && (
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: features.advancedCellBinding ? '1fr 1fr' : '1fr',
                gap: 6,
              }}
            >
              <label className="yudao-sheet-field-row">
                <span>条件隐藏行 (hideIf)</span>
                <input
                  type="text"
                  placeholder="如 ==0 或 <=0"
                  value={cellMeta.hideIf ?? ''}
                  onChange={(e) => patchCellMeta({ hideIf: e.target.value || undefined })}
                />
              </label>
              {features.advancedCellBinding && (
                <label className="yudao-sheet-field-row">
                  <span>票据补足 N 倍数空行</span>
                  <input
                    type="number"
                    min={0}
                    max={50}
                    placeholder="0 不补"
                    value={cellMeta.padBlankRowsToMultipleOf ?? 0}
                    onChange={(e) => {
                      const n = Number(e.target.value);
                      patchCellMeta({ padBlankRowsToMultipleOf: n > 1 ? n : undefined });
                    }}
                  />
                </label>
              )}
            </div>
          )}

          {features.advancedCellBinding && (
            <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ flex: 1 }}
                onClick={() =>
                  commandService.syncExecuteCommand(ToggleSheetGroupCollapseCommand.id, {
                    unitId,
                    collapsed: true,
                  })
                }
              >
                收起分组
              </button>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ flex: 1 }}
                onClick={() =>
                  commandService.syncExecuteCommand(ToggleSheetGroupCollapseCommand.id, {
                    unitId,
                    collapsed: false,
                  })
                }
              >
                展开分组
              </button>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ flex: 1 }}
                title="折叠或展开当前选中行的树形子节点"
                onClick={() =>
                  commandService.syncExecuteCommand(ToggleSheetTreeNodeCommand.id, {
                    unitId,
                    sheetId: sheet.getSheetId(),
                    rowIndex: activeRow,
                  })
                }
              >
                树折叠切换
              </button>
            </div>
          )}

          {features.outlines && (
            <>
              <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

              <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
                行列分级大纲组合 (Outline Levels)
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
                <button
                  type="button"
                  className="yudao-sheet-btn"
                  onClick={() => {
                    const lastSel = selections[selections.length - 1]?.range;
                    const sRow = lastSel ? lastSel.startRow : activeRow;
                    const eRow = lastSel ? lastSel.endRow : activeRow + 2;
                    commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
                      unitId,
                      sheetId: sheet.getSheetId(),
                      dimension: 'row',
                      startIndex: sRow,
                      endIndex: eRow,
                    });
                  }}
                >
                  组合选区行
                </button>
                <button
                  type="button"
                  className="yudao-sheet-btn"
                  onClick={() => {
                    const lastSel = selections[selections.length - 1]?.range;
                    const sCol = lastSel ? lastSel.startColumn : activeCol;
                    const eCol = lastSel ? lastSel.endColumn : activeCol + 1;
                    commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
                      unitId,
                      sheetId: sheet.getSheetId(),
                      dimension: 'column',
                      startIndex: sCol,
                      endIndex: eCol,
                    });
                  }}
                >
                  组合选区列
                </button>
                <button
                  type="button"
                  className="yudao-sheet-btn"
                  onClick={() => {
                    const sheetOutlines = templateService.getOutlines(unitId, sheet.getSheetId());
                    const hit = sheetOutlines[sheetOutlines.length - 1];
                    if (hit) {
                      commandService.syncExecuteCommand(UngroupSheetOutlineCommand.id, {
                        unitId,
                        outlineId: hit.id,
                      });
                    }
                  }}
                >
                  取消组合
                </button>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6, fontSize: 11, color: '#4E5565' }}>
                <span>行大纲层级:</span>
                <span style={{ display: 'inline-flex', gap: 4 }}>
                  {[1, 2, 3].map((lvl) => (
                    <button
                      key={`r_${lvl}`}
                      type="button"
                      className="yudao-sheet-btn"
                      style={{ padding: '2px 8px', fontSize: 10.5 }}
                      onClick={() =>
                        commandService.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
                          unitId,
                          sheetId: sheet.getSheetId(),
                          dimension: 'row',
                          maxVisibleLevel: lvl,
                        })
                      }
                    >
                      {lvl}
                    </button>
                  ))}
                </span>
                <span>列大纲层级:</span>
                <span style={{ display: 'inline-flex', gap: 4 }}>
                  {[1, 2, 3].map((lvl) => (
                    <button
                      key={`c_${lvl}`}
                      type="button"
                      className="yudao-sheet-btn"
                      style={{ padding: '2px 8px', fontSize: 10.5 }}
                      onClick={() =>
                        commandService.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
                          unitId,
                          sheetId: sheet.getSheetId(),
                          dimension: 'column',
                          maxVisibleLevel: lvl,
                        })
                      }
                    >
                      {lvl}
                    </button>
                  ))}
                </span>
              </div>
            </>
          )}

          {features.queryParamsConfig && (
            <>
              <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
                  查询参数栏配置 (Query Params)
                </span>
                <span style={{ fontSize: 10.5, color: '#7D8698' }}>
                  已配 {(metadata.queryParamFields ?? []).length} 项
                </span>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>参数编码 (name)</span>
                  <input
                    type="text"
                    placeholder="如 dept"
                    value={qpName}
                    onChange={(e) => setQpName(e.target.value)}
                  />
                </label>
                <label className="yudao-sheet-field-row">
                  <span>显示标签 (label)</span>
                  <input
                    type="text"
                    placeholder="如 所属部门"
                    value={qpLabel}
                    onChange={(e) => setQpLabel(e.target.value)}
                  />
                </label>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>控件类型 (widget)</span>
                  <select
                    value={qpWidget}
                    onChange={(e) => setQpWidget(e.target.value as SheetQueryParamWidget)}
                  >
                    <option value="text">文本输入 (text)</option>
                    <option value="number">数值输入 (number)</option>
                    <option value="select">下拉单选 (select)</option>
                    <option value="multiSelect">下拉多选 (multiSelect)</option>
                    <option value="date">日期选择 (date)</option>
                    <option value="dateRange">日期区间 (dateRange)</option>
                    <option value="cascader">级联选择 (cascader)</option>
                  </select>
                </label>
                <label className="yudao-sheet-field-row">
                  <span>匹配方式 (searchMode)</span>
                  <select
                    value={qpSearchMode}
                    onChange={(e) => setQpSearchMode(e.target.value as SheetQuerySearchMode)}
                  >
                    <option value="exact">精确等于 (exact)</option>
                    <option value="ne">不等于 (ne)</option>
                    <option value="fuzzy">模糊包含 (fuzzy)</option>
                    <option value="leftLike">结尾匹配 (leftLike)</option>
                    <option value="rightLike">前缀匹配 (rightLike)</option>
                    <option value="range">区间过滤 (range)</option>
                    <option value="in">集合包含 (in)</option>
                    <option value="notIn">集合排除 (notIn)</option>
                    <option value="gt">大于 (gt)</option>
                    <option value="gte">大于等于 (gte)</option>
                    <option value="lt">小于 (lt)</option>
                    <option value="lte">小于等于 (lte)</option>
                    <option value="empty">为空 (empty)</option>
                    <option value="notEmpty">非空 (notEmpty)</option>
                  </select>
                </label>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
                <input
                  type="text"
                  placeholder="数据集编码(可选)"
                  style={{ fontSize: 11, padding: '4px 6px', border: '1px solid #E3E5EA', borderRadius: 6 }}
                  value={qpDatasetCode}
                  onChange={(e) => setQpDatasetCode(e.target.value)}
                />
                <input
                  type="text"
                  placeholder="目标字段(默认同name)"
                  style={{ fontSize: 11, padding: '4px 6px', border: '1px solid #E3E5EA', borderRadius: 6 }}
                  value={qpTargetField}
                  onChange={(e) => setQpTargetField(e.target.value)}
                />
                <input
                  type="text"
                  placeholder="默认值(可选)"
                  style={{ fontSize: 11, padding: '4px 6px', border: '1px solid #E3E5EA', borderRadius: 6 }}
                  value={qpDefaultVal}
                  onChange={(e) => setQpDefaultVal(e.target.value)}
                />
              </div>
              <button
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                onClick={() => {
                  const cleanName = qpName.trim();
                  if (!cleanName) return;
                  const curFields = [...(metadata.queryParamFields ?? [])];
                  const nextField: ISheetQueryParamField = {
                    name: cleanName,
                    label: qpLabel.trim() || cleanName,
                    widget: qpWidget,
                    searchMode: qpSearchMode,
                    datasetCode: qpDatasetCode.trim() || undefined,
                    targetField: qpTargetField.trim() || undefined,
                    defaultValue: qpDefaultVal.trim() !== '' ? qpDefaultVal.trim() : undefined,
                  };
                  const idx = curFields.findIndex((f) => f.name === cleanName);
                  if (idx >= 0) curFields[idx] = nextField;
                  else curFields.push(nextField);
                  commandService.syncExecuteCommand(SetSheetQueryParamFieldsCommand.id, {
                    unitId,
                    fields: curFields,
                  });
                }}
              >
                + 添加/更新查询参数
              </button>
              {(metadata.queryParamFields ?? []).length > 0 && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  {(metadata.queryParamFields ?? []).map((qf) => (
                    <div
                      key={qf.name}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        fontSize: 11,
                        padding: '4px 6px',
                        borderRadius: 5,
                        background: '#F9FAFB',
                        border: '1px solid #E3E5EA',
                        color: '#31363F',
                      }}
                    >
                      <span>
                        <strong>{qf.label}</strong> (<code>${`{param.${qf.name}}`}</code> · {qf.widget} /{' '}
                        {qf.searchMode ?? 'exact'})
                      </span>
                      <button
                        type="button"
                        className="yudao-sheet-btn"
                        style={{ padding: '1px 6px', fontSize: 10.5 }}
                        onClick={() => {
                          const nextList = (metadata.queryParamFields ?? []).filter(
                            (item) => item.name !== qf.name
                          );
                          commandService.syncExecuteCommand(SetSheetQueryParamFieldsCommand.id, {
                            unitId,
                            fields: nextList,
                          });
                        }}
                      >
                        移除
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </>
          )}
        </div>
      )}

      {/* SubTab 2: Diagonal Header, QRCode/Barcode/CNMONEY, Sparklines & Data Alerts */}
      {features.datasetBinding && activeSubTab === 'visual' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">斜线表头 · 条码 · 迷你图 · 预警</div>

          <label className="yudao-sheet-field-row">
            <span>中国式斜线表头（用 | 分隔 2 栏或 3 栏）</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 92 }}
                value={cellMeta.diagonal?.type ?? 'none'}
                onChange={(e) => {
                  const v = e.target.value;
                  if (v === 'none') {
                    patchCellMeta({ diagonal: undefined });
                  } else {
                    patchCellMeta({
                      diagonal: {
                        type: v as 'single' | 'double',
                        text:
                          cellMeta.diagonal?.text ||
                          (v === 'double' ? '品类|金额|季度' : '品类|项目'),
                      },
                    });
                  }
                }}
              >
                <option value="none">无斜线</option>
                <option value="single">单斜线(2栏)</option>
                <option value="double">双斜线(3栏)</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                placeholder="如：部门|月份"
                disabled={!cellMeta.diagonal}
                value={cellMeta.diagonal?.text ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    diagonal: {
                      type: cellMeta.diagonal?.type ?? 'single',
                      text: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>

          <label className="yudao-sheet-field-row">
            <span>{t('yudaoSheets.inspector.renderTypeLabel')}</span>
            <select
              value={cellMeta.renderType ?? 'text'}
              onChange={(e) =>
                patchCellMeta({
                  renderType:
                    e.target.value === 'text'
                      ? undefined
                      : (e.target.value as SheetRichRenderType),
                })
              }
            >
              <option value="text">{t('yudaoSheets.inspector.renderTypeText')}</option>
              <option value="qrcode">{t('yudaoSheets.inspector.renderTypeQrcode')}</option>
              <option value="barcode">{t('yudaoSheets.inspector.renderTypeBarcode')}</option>
              <option value="image">{t('yudaoSheets.inspector.renderTypeImage')}</option>
              <option value="progress">{t('yudaoSheets.inspector.renderTypeProgress')}</option>
              <option value="rate">{t('yudaoSheets.inspector.renderTypeRate')}</option>
              <option value="tag">{t('yudaoSheets.inspector.renderTypeTag')}</option>
              <option value="cnMoney">{t('yudaoSheets.inspector.renderTypeCnMoney')}</option>
            </select>
          </label>

          {cellMeta.renderType === 'qrcode' && (
            <>
              <label className="yudao-sheet-field-row">
                <span>QRCode 纠错等级 (ISO/IEC 18004)</span>
                <select
                  value={cellMeta.qrLogoDataUrl ? 'H' : (cellMeta.qrErrorLevel ?? 'M')}
                  onChange={(e) =>
                    patchCellMeta({
                      qrErrorLevel: e.target.value as 'L' | 'M' | 'Q' | 'H',
                    })
                  }
                >
                  <option value="L">L (7% 纠错 · 最高容量)</option>
                  <option value="M">M (15% 纠错 · 标准推荐)</option>
                  <option value="Q">Q (25% 纠错 · 抗污损)</option>
                  <option value="H">H (30% 纠错 · 工业级)</option>
                </select>
              </label>
              <label className="yudao-sheet-field-row">
                <span>{t('yudaoSheets.inspector.qrLogoUrlLabel')}</span>
                <input
                  type="text"
                  placeholder="data:image/png;base64,... 或图片 URL"
                  value={cellMeta.qrLogoDataUrl ?? ''}
                  onChange={(e) =>
                    patchCellMeta({
                      qrLogoDataUrl: e.target.value.trim() || undefined,
                      ...(e.target.value.trim() ? { qrErrorLevel: 'H' } : {}),
                    })
                  }
                />
              </label>
              {Boolean(cellMeta.qrLogoDataUrl) && (
                <label className="yudao-sheet-field-row">
                  <span>{t('yudaoSheets.inspector.qrLogoRatioLabel')}</span>
                  <input
                    type="number"
                    min={0.12}
                    max={0.3}
                    step={0.02}
                    value={cellMeta.qrLogoSizeRatio ?? 0.22}
                    onChange={(e) =>
                      patchCellMeta({
                        qrLogoSizeRatio: Math.max(
                          0.12,
                          Math.min(0.3, Number(e.target.value) || 0.22)
                        ),
                      })
                    }
                  />
                </label>
              )}
            </>
          )}

          {cellMeta.renderType === 'progress' && (
            <>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                <label className="yudao-sheet-field-row">
                  <span>{t('yudaoSheets.inspector.progressColorLabel')}</span>
                  <input
                    type="text"
                    placeholder="#2C53F1"
                    value={cellMeta.progressColor ?? '#2C53F1'}
                    onChange={(e) =>
                      patchCellMeta({ progressColor: e.target.value.trim() || undefined })
                    }
                  />
                </label>
                <label className="yudao-sheet-field-row">
                  <span>{t('yudaoSheets.inspector.progressTrackColorLabel')}</span>
                  <input
                    type="text"
                    placeholder="#EEEFF1"
                    value={cellMeta.progressTrackColor ?? '#EEEFF1'}
                    onChange={(e) =>
                      patchCellMeta({ progressTrackColor: e.target.value.trim() || undefined })
                    }
                  />
                </label>
              </div>
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5 }}>
                <input
                  type="checkbox"
                  checked={cellMeta.progressShowText !== false}
                  onChange={(e) => patchCellMeta({ progressShowText: e.target.checked })}
                />
                <span>{t('yudaoSheets.inspector.progressShowTextLabel')}</span>
              </label>
            </>
          )}

          {cellMeta.renderType === 'rate' && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label className="yudao-sheet-field-row">
                <span>{t('yudaoSheets.inspector.rateMaxLabel')}</span>
                <input
                  type="number"
                  min={1}
                  max={10}
                  value={cellMeta.rateMax ?? 5}
                  onChange={(e) =>
                    patchCellMeta({
                      rateMax: Math.max(1, Math.min(10, Math.round(Number(e.target.value) || 5))),
                    })
                  }
                />
              </label>
              <label className="yudao-sheet-field-row">
                <span>{t('yudaoSheets.inspector.rateColorLabel')}</span>
                <input
                  type="text"
                  placeholder="#F59E0B"
                  value={cellMeta.rateColor ?? '#F59E0B'}
                  onChange={(e) =>
                    patchCellMeta({ rateColor: e.target.value.trim() || undefined })
                  }
                />
              </label>
            </div>
          )}

          {cellMeta.renderType === 'tag' && (
            <label className="yudao-sheet-field-row">
              <span>{t('yudaoSheets.inspector.tagColorLabel')}</span>
              <input
                type="text"
                placeholder="#2C53F1"
                value={cellMeta.tagColor ?? '#2C53F1'}
                onChange={(e) =>
                  patchCellMeta({ tagColor: e.target.value.trim() || undefined })
                }
              />
            </label>
          )}

          {cellMeta.renderType === 'barcode' && (
            <>
              <label className="yudao-sheet-field-row">
                <span>工业条形码/高密二维码码制规范（9 种标准码制）</span>
                <select
                  value={cellMeta.barcodeFormat ?? 'CODE128'}
                  onChange={(e) =>
                    patchCellMeta({ barcodeFormat: e.target.value as SheetBarcodeFormat })
                  }
                >
                  <option value="CODE128">CODE128（通用物流/单号）</option>
                  <option value="GS1_128">GS1_128（医疗器械/供应链 AI 追溯码）</option>
                  <option value="DATAMATRIX">DATAMATRIX（电子元器件 ECC200 二维码）</option>
                  <option value="PDF417">PDF417（航空登机牌/堆叠高密条码）</option>
                  <option value="EAN13">EAN-13（13位零售商品码）</option>
                  <option value="EAN8">EAN-8（8位短商品码）</option>
                  <option value="UPC">UPC-A（北美商超码）</option>
                  <option value="CODE39">CODE39（资产/车架码）</option>
                  <option value="ITF14">ITF-14（物流外箱条码）</option>
                </select>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5 }}>
                <input
                  type="checkbox"
                  checked={cellMeta.showBarcodeText !== false}
                  onChange={(e) => patchCellMeta({ showBarcodeText: e.target.checked })}
                />
                <span>条码底部显示可读字符 (showBarcodeText)</span>
              </label>
            </>
          )}

          <label className="yudao-sheet-field-row">
            <span>单元格迷你图 Sparkline</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 98 }}
                value={
                  cellMeta.sparkline?.type === 'winloss'
                    ? 'winLoss'
                    : (cellMeta.sparkline?.type ?? 'none')
                }
                onChange={(e) => {
                  const t = e.target.value;
                  if (t === 'none') {
                    patchCellMeta({ sparkline: undefined });
                  } else {
                    patchCellMeta({
                      sparkline: {
                        ...cellMeta.sparkline,
                        type: t as 'line' | 'bar' | 'winLoss',
                        dataRange: cellMeta.sparkline?.dataRange || 'D6:F6',
                        color: cellMeta.sparkline?.color || '#2C53F1',
                        negativeColor: cellMeta.sparkline?.negativeColor || '#7D8698',
                      },
                    });
                  }
                }}
              >
                <option value="none">无迷你图</option>
                <option value="line">折线图</option>
                <option value="bar">柱状图</option>
                <option value="winLoss">盈亏图 (Win/Loss)</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                placeholder="数据范围 如 D6:F6"
                disabled={!cellMeta.sparkline}
                value={cellMeta.sparkline?.dataRange ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    sparkline: {
                      ...cellMeta.sparkline,
                      type: cellMeta.sparkline?.type ?? 'line',
                      dataRange: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>

          {cellMeta.sparkline && (
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 4, fontSize: 11, color: '#4E5565' }}>
              {[
                { key: 'showHighPoint' as const, label: '高点' },
                { key: 'showLowPoint' as const, label: '低点' },
                { key: 'showFirstPoint' as const, label: '首点' },
                { key: 'showLastPoint' as const, label: '末点' },
              ].map((pt) => (
                <label key={pt.key} style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(cellMeta.sparkline?.[pt.key])}
                    onChange={(e) =>
                      patchCellMeta({
                        sparkline: {
                          ...cellMeta.sparkline!,
                          [pt.key]: e.target.checked || undefined,
                        },
                      })
                    }
                  />
                  <span>{pt.label}</span>
                </label>
              ))}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            公式驱动浮动图形 (Formula Shapes)
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>图形样式</span>
              <select
                value={shapeType}
                onChange={(e) => setShapeType(e.target.value as SheetFloatingShapeType)}
              >
                <option value="rect">矩形 (Rect)</option>
                <option value="roundRect">圆角卡 (RoundRect)</option>
                <option value="ellipse">椭圆 (Ellipse)</option>
                <option value="diamond">菱形 (Diamond)</option>
                <option value="arrow">右向箭头 (Arrow)</option>
                <option value="callout">标注气泡 (Callout)</option>
                <option value="line">连接直线 (Line)</option>
                <option value="connector">箭头连接线 (Connector)</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>公式或静态文本</span>
              <input
                type="text"
                placeholder="如 =SUM(F6:F9) 或 =F10"
                value={shapeFormula}
                onChange={(e) => setShapeFormula(e.target.value)}
              />
            </label>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              style={{ flex: 1, minWidth: 0, fontSize: 11, padding: '4px 6px', border: '1px solid #E3E5EA', borderRadius: 6 }}
              placeholder="前缀模板如 合计: {value}"
              value={shapeText}
              onChange={(e) => setShapeText(e.target.value)}
            />
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={() => {
                const rawF = shapeFormula.trim();
                const isF = rawF.startsWith('=');
                commandService.syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
                  unitId,
                  shape: {
                    id: `shape-${generateRandomId(5)}`,
                    sheetId: sheet.getSheetId(),
                    shapeType,
                    formula: isF ? rawF : undefined,
                    text: isF
                      ? shapeText.includes('{value}')
                        ? shapeText
                        : undefined
                      : rawF || shapeText,
                    fillColor: '#F3F5FF',
                    strokeColor: '#2C53F1',
                    textColor: '#1B1C1F',
                    left: 360,
                    top: 56,
                    width: 148,
                    height: shapeType === 'line' || shapeType === 'connector' ? 36 : 60,
                    ...(shapeType === 'connector' ? { arrowEnd: true } : {}),
                  },
                });
              }}
            >
              + 插入图形
            </button>
          </div>

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontWeight: 600 }}>
            <input
              type="checkbox"
              checked={Boolean(activeAlertRule)}
              onChange={(e) => {
                if (!e.target.checked) {
                  patchCellMeta({ alertRules: undefined });
                } else {
                  patchCellMeta({
                    alertRules: [
                      {
                        operator: '<',
                        threshold: 0,
                        fontColor: '#dc2626',
                        bgColor: '#fee2e2',
                        bold: true,
                        scope: 'row',
                      },
                    ],
                  });
                }
              }}
            />
            <span>启用数据条件预警着色 (支持整行预警高亮)</span>
          </label>

          {activeAlertRule && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
              <label className="yudao-sheet-field-row">
                <span>运算符</span>
                <select
                  value={activeAlertRule.operator}
                  onChange={(e) =>
                    patchCellMeta({
                      alertRules: [
                        {
                          ...activeAlertRule,
                          operator: e.target.value as ISheetDataAlertRule['operator'],
                        },
                      ],
                    })
                  }
                >
                  <option value=">">&gt; 大于</option>
                  <option value=">=">&gt;= 大于等于</option>
                  <option value="<">&lt; 小于</option>
                  <option value="<=">&lt;= 小于等于</option>
                  <option value="==">== 等于</option>
                  <option value="!=">!= 不等于</option>
                  <option value="contains">包含文本</option>
                </select>
              </label>
              <label className="yudao-sheet-field-row">
                <span>预警阈值</span>
                <input
                  type="text"
                  value={String(activeAlertRule.threshold)}
                  onChange={(e) => {
                    const raw = e.target.value;
                    const asNum = Number(raw);
                    patchCellMeta({
                      alertRules: [
                        {
                          ...activeAlertRule,
                          threshold:
                            raw.trim() !== '' && Number.isFinite(asNum) ? asNum : raw,
                        },
                      ],
                    });
                  }}
                />
              </label>
              <label className="yudao-sheet-field-row">
                <span>着色范围</span>
                <select
                  value={activeAlertRule.scope ?? 'cell'}
                  onChange={(e) =>
                    patchCellMeta({
                      alertRules: [
                        {
                          ...activeAlertRule,
                          scope: e.target.value as 'cell' | 'row',
                        },
                      ],
                    })
                  }
                >
                  <option value="cell">当前单元格</option>
                  <option value="row">整行高亮</option>
                </select>
              </label>
            </div>
          )}
        </div>
      )}

      {/* SubTab 3: 12 Enterprise Floating Charts & 2D Pivot Table Generator */}
      {features.datasetBinding && activeSubTab === 'analytics' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>浮动图表 & 透视表</span>
            <span
              style={{
                fontSize: 10.5,
                fontWeight: 500,
                padding: '1px 6px',
                borderRadius: 999,
                background: '#F3F5FF',
                color: '#2C53F1',
              }}
            >
              {charts.length} 个图表
            </span>
          </div>

          <label className="yudao-sheet-field-row">
            <span>新增浮动图表（支持 8 大类 45 种专业矢量图表）</span>
            <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 0.85fr', gap: 4 }}>
              <select
                value={chartType}
                onChange={(e) => setChartType(e.target.value as SheetFloatingChartType)}
              >
                {SHEET_CHART_TYPE_GROUPS.map((grp) => (
                  <optgroup key={grp.category} label={grp.label}>
                    {grp.options.map((opt) => (
                      <option key={opt.value} value={opt.value}>
                        {opt.label}
                      </option>
                    ))}
                  </optgroup>
                ))}
              </select>
              <input
                type="text"
                value={chartTitle}
                onChange={(e) => setChartTitle(e.target.value)}
                placeholder="图表标题"
              />
            </div>
          </label>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>分类标签区间</span>
              <input
                type="text"
                value={chartCatRange}
                onChange={(e) => setChartCatRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>数值系列区间</span>
              <input
                type="text"
                value={chartValRange}
                onChange={(e) => setChartValRange(e.target.value)}
              />
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1.1fr 0.9fr', gap: 4, alignItems: 'end' }}>
            <label className="yudao-sheet-field-row">
              <span>趋势拟合线 (Trendline)</span>
              <select
                value={chartTrendline}
                onChange={(e) => setChartTrendline(e.target.value as SheetChartTrendlineType)}
              >
                <option value="none">无趋势线</option>
                <option value="linear">线性回归 (Linear)</option>
                <option value="movingAverage">移动平均 (MA)</option>
                <option value="exponential">指数拟合 (Exp)</option>
              </select>
            </label>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, paddingBottom: 4, fontSize: 11, color: '#31363F' }}>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={chartSmooth || chartType.endsWith('Smooth')}
                  onChange={(e) => setChartSmooth(e.target.checked)}
                />
                <span>平滑曲线</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input
                  data-testid="yudao-chart-log-scale-checkbox"
                  type="checkbox"
                  checked={chartLogScale}
                  onChange={(e) => setChartLogScale(e.target.checked)}
                />
                <span>对数轴</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input
                  data-testid="yudao-chart-multilevel-checkbox"
                  type="checkbox"
                  checked={chartMultiLevelCat}
                  onChange={(e) => setChartMultiLevelCat(e.target.checked)}
                />
                <span>多级分类</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={chartThreeD}
                  onChange={(e) => setChartThreeD(e.target.checked)}
                />
                <span>3D 投影</span>
              </label>
            </div>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '0.9fr 1.1fr', gap: 4, alignItems: 'end' }}>
            <label
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 6,
                paddingBottom: 4,
                fontSize: 11,
                color: '#31363F',
                cursor: 'pointer',
              }}
            >
              <input
                type="checkbox"
                checked={chartShowLegend}
                onChange={(e) => setChartShowLegend(e.target.checked)}
              />
              <span>显示图例</span>
            </label>
            <label className="yudao-sheet-field-row">
              <span>图例位置</span>
              <select
                value={chartLegendPos}
                disabled={!chartShowLegend}
                onChange={(e) => setChartLegendPos(e.target.value as SheetChartLegendPosition)}
              >
                <option value="right">右侧 (Right)</option>
                <option value="top">顶部 (Top)</option>
                <option value="bottom">底部 (Bottom)</option>
                <option value="left">左侧 (Left)</option>
                <option value="topRight">右上角 (TopRight)</option>
              </select>
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={() => {
                const isSmoothEnabled =
                  chartType.startsWith('line') && (chartSmooth || chartType.endsWith('Smooth'));
                const newId = `chart-${generateRandomId(5)}`;
                commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                  unitId,
                  chart: {
                    id: newId,
                    sheetId: sheet.getSheetId(),
                    title: chartTitle || '业务统计图',
                    chartType,
                    categoryRange: chartCatRange || 'B6:B9',
                    valueRange: chartValRange || 'F6:F9',
                    smooth: isSmoothEnabled ? true : undefined,
                    showLegend: chartShowLegend,
                    legendPosition: chartShowLegend ? chartLegendPos : 'none',
                    trendline: chartTrendline !== 'none' ? chartTrendline : undefined,
                    ...(chartType === 'combo'
                      ? { comboLineSeriesIndices: [1], secondarySeriesIndices: [1] }
                      : {}),
                    yAxisScale: chartLogScale ? 'log' : 'linear',
                    valueAxisScale: chartLogScale ? 'log' : 'linear',
                    ...(chartLogScale ? { valueAxisLogBase: 10, logBase: 10 } : {}),
                    ...(chartMultiLevelCat
                      ? { multiLevelCategories: true, multiLevelCategoryAxis: true }
                      : {}),
                    threeD: chartThreeD ? { rotX: 15, rotY: 20 } : undefined,
                    left: 520,
                    top: 48 + charts.length * 24,
                    width: 280,
                    height: 175,
                  },
                });
                setSelectedChartId(newId);
              }}
            >
              + 插入浮动图表
            </button>
            <button
              type="button"
              data-testid="yudao-insert-chart-sheet-btn"
              className="yudao-sheet-btn"
              onClick={() => {
                const isSmoothEnabled =
                  chartType.startsWith('line') && (chartSmooth || chartType.endsWith('Smooth'));
                commandService.syncExecuteCommand(InsertChartSheetCommand.id, {
                  unitId,
                  name: chartTitle || '图表工作表',
                  chart: {
                    id: `chart-${generateRandomId(5)}`,
                    sourceSheetId: sheet.getSheetId(),
                    title: chartTitle || '独立图表页',
                    chartType,
                    categoryRange: chartCatRange || 'B6:B9',
                    valueRange: chartValRange || 'F6:F9',
                    smooth: isSmoothEnabled ? true : undefined,
                    showLegend: chartShowLegend,
                    legendPosition: chartShowLegend ? chartLegendPos : undefined,
                    trendline: chartTrendline !== 'none' ? chartTrendline : undefined,
                    yAxisScale: chartLogScale ? 'log' : 'linear',
                    valueAxisScale: chartLogScale ? 'log' : 'linear',
                    ...(chartLogScale ? { valueAxisLogBase: 10, logBase: 10 } : {}),
                    ...(chartMultiLevelCat
                      ? { multiLevelCategories: true, multiLevelCategoryAxis: true }
                      : {}),
                    threeD: chartThreeD ? { rotX: 15, rotY: 20 } : undefined,
                    left: 24,
                    top: 24,
                    width: 640,
                    height: 380,
                  },
                });
              }}
            >
              {t('yudaoSheets.inspector.chartSheetCreateBtn')}
            </button>
          </div>

          {editingChart && (
            <div
              data-testid="yudao-chart-inspector"
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 6,
                padding: '7px 8px',
                borderRadius: 6,
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
              }}
            >
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}>
                <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
                  图表配置器 (Chart Inspector)
                </span>
                <button
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '1px 6px', fontSize: 10.5, color: '#DC2626' }}
                  onClick={() => {
                    commandService.syncExecuteCommand(RemoveSheetChartCommand.id, {
                      unitId,
                      chartId: editingChart.id,
                    });
                  }}
                >
                  删除图表
                </button>
              </div>

              <label className="yudao-sheet-field-row">
                <span>选择已有图表</span>
                <select
                  data-testid="yudao-chart-inspector-select"
                  value={editingChart.id}
                  onChange={(e) => setSelectedChartId(e.target.value)}
                >
                  {charts.map((c) => (
                    <option key={c.id} value={c.id}>
                      {c.title || c.id} ({c.chartType}
                      {c.pivotId ? ' · 透视图' : ''})
                    </option>
                  ))}
                </select>
              </label>

              <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 0.85fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>图表类型</span>
                  <select
                    data-testid="yudao-chart-inspector-type"
                    value={editingChart.chartType}
                    onChange={(e) => {
                      const nextType = e.target.value as SheetFloatingChartType;
                      commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                        unitId,
                        chart: {
                          ...editingChart,
                          chartType: nextType,
                          ...(nextType === 'combo' && !editingChart.comboLineSeriesIndices?.length
                            ? {
                                comboLineSeriesIndices: [1],
                                secondarySeriesIndices: editingChart.secondarySeriesIndices?.length
                                  ? editingChart.secondarySeriesIndices
                                  : [1],
                              }
                            : {}),
                        },
                      });
                    }}
                  >
                    {SHEET_CHART_TYPE_GROUPS.map((grp) => (
                      <optgroup key={grp.category} label={grp.label}>
                        {grp.options.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </optgroup>
                    ))}
                  </select>
                </label>
                <label className="yudao-sheet-field-row">
                  <span>标题</span>
                  <input
                    type="text"
                    value={editingChart.title}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                        unitId,
                        chart: { ...editingChart, title: e.target.value },
                      })
                    }
                  />
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>X / 分类区间</span>
                  <input
                    data-testid="yudao-chart-inspector-cat-range"
                    type="text"
                    value={editingChart.categoryRange}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                        unitId,
                        chart: { ...editingChart, categoryRange: e.target.value },
                      })
                    }
                  />
                </label>
                <label className="yudao-sheet-field-row">
                  <span>Y / 系列区间</span>
                  <input
                    data-testid="yudao-chart-inspector-val-range"
                    type="text"
                    value={editingChart.valueRange}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                        unitId,
                        chart: { ...editingChart, valueRange: e.target.value },
                      })
                    }
                  />
                </label>
              </div>

              {(() => {
                const trObj: ISheetChartTrendlineObject | undefined =
                  typeof editingChart.trendline === 'object' && editingChart.trendline
                    ? editingChart.trendline
                    : typeof editingChart.trendline === 'string' && editingChart.trendline !== 'none'
                      ? {
                          type:
                            editingChart.trendline === 'movingAverage'
                              ? 'movingAvg'
                              : editingChart.trendline,
                        }
                      : undefined;
                const trType = trObj?.type ?? 'none';
                const errObj = Array.isArray(editingChart.errorBars)
                  ? editingChart.errorBars[0]
                    ? {
                        type:
                          editingChart.errorBars[0].valueType === 'fixed'
                            ? ('fixedVal' as const)
                            : editingChart.errorBars[0].valueType === 'stdev'
                              ? ('stdDev' as const)
                              : ('percentage' as const),
                        value: editingChart.errorBars[0].value,
                      }
                    : undefined
                  : editingChart.errorBars;
                const errType = errObj?.type ?? 'none';
                const legVal: SheetChartLegendPositionInput =
                  editingChart.showLegend === false || editingChart.legendPosition === 'none'
                    ? 'none'
                    : editingChart.legendPosition === 'bottom' || editingChart.legendPosition === 'b'
                      ? 'b'
                      : editingChart.legendPosition === 'top' || editingChart.legendPosition === 't'
                        ? 't'
                        : editingChart.legendPosition === 'left' || editingChart.legendPosition === 'l'
                          ? 'l'
                          : 'r';
                const hasSecondary = (editingChart.secondarySeriesIndices?.length ?? 0) > 0;

                return (
                  <>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                      <label className="yudao-sheet-field-row">
                        <span>趋势线类型</span>
                        <select
                          data-testid="yudao-chart-inspector-trendline"
                          value={trType}
                          onChange={(e) => {
                            const val = e.target.value;
                            const nextTr: ISheetChartTrendlineObject | undefined =
                              val === 'none'
                                ? undefined
                                : {
                                    type: val as ISheetChartTrendlineObject['type'],
                                    ...(val === 'polynomial' ? { order: trObj?.order ?? 2 } : {}),
                                    ...(val === 'movingAvg' ? { period: trObj?.period ?? 2 } : {}),
                                    displayEquation: trObj?.displayEquation,
                                    displayRSqr: trObj?.displayRSqr,
                                  };
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: { ...editingChart, trendline: nextTr },
                            });
                          }}
                        >
                          <option value="none">无趋势线</option>
                          <option value="linear">线性 (Linear)</option>
                          <option value="exponential">指数 (Exponential)</option>
                          <option value="polynomial">多项式 (Polynomial)</option>
                          <option value="movingAvg">移动平均 (MovingAvg)</option>
                        </select>
                      </label>

                      <label className="yudao-sheet-field-row">
                        <span>误差线 (Error Bars)</span>
                        <select
                          data-testid="yudao-chart-inspector-errbars"
                          value={errType}
                          onChange={(e) => {
                            const val = e.target.value;
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: {
                                ...editingChart,
                                errorBars:
                                  val === 'none'
                                    ? undefined
                                    : {
                                        type: val as 'percentage' | 'fixedVal' | 'stdDev',
                                        value:
                                          errObj?.value ??
                                          (val === 'percentage' ? 10 : val === 'fixedVal' ? 5 : 1),
                                      },
                              },
                            });
                          }}
                        >
                          <option value="none">无误差线</option>
                          <option value="percentage">百分比 (%)</option>
                          <option value="fixedVal">固定值 (Fixed)</option>
                          <option value="stdDev">标准差 (StdDev)</option>
                        </select>
                      </label>
                    </div>

                    {(trType === 'polynomial' || trType === 'movingAvg' || errType !== 'none') && (
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                        {trType === 'polynomial' && (
                          <label className="yudao-sheet-field-row">
                            <span>多项式阶数 (2-6)</span>
                            <input
                              type="number"
                              min={2}
                              max={6}
                              value={trObj?.order ?? 2}
                              onChange={(e) =>
                                commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                                  unitId,
                                  chart: {
                                    ...editingChart,
                                    trendline: {
                                      ...trObj!,
                                      order: Math.max(2, Math.min(6, Number(e.target.value) || 2)),
                                    },
                                  },
                                })
                              }
                            />
                          </label>
                        )}
                        {trType === 'movingAvg' && (
                          <label className="yudao-sheet-field-row">
                            <span>移动平均周期</span>
                            <input
                              type="number"
                              min={2}
                              max={12}
                              value={trObj?.period ?? 2}
                              onChange={(e) =>
                                commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                                  unitId,
                                  chart: {
                                    ...editingChart,
                                    trendline: {
                                      ...trObj!,
                                      period: Math.max(2, Math.min(12, Number(e.target.value) || 2)),
                                    },
                                  },
                                })
                              }
                            />
                          </label>
                        )}
                        {errType !== 'none' && (
                          <label className="yudao-sheet-field-row">
                            <span>误差数值</span>
                            <input
                              type="number"
                              min={0}
                              step="0.5"
                              value={errObj?.value ?? 10}
                              onChange={(e) =>
                                commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                                  unitId,
                                  chart: {
                                    ...editingChart,
                                    errorBars: {
                                      type: errType as 'percentage' | 'fixedVal' | 'stdDev',
                                      value: Math.max(0, Number(e.target.value) || 0),
                                    },
                                  },
                                })
                              }
                            />
                          </label>
                        )}
                      </div>
                    )}

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr auto', gap: 6, alignItems: 'end' }}>
                      <label className="yudao-sheet-field-row">
                        <span>图例位置</span>
                        <select
                          data-testid="yudao-chart-inspector-legend"
                          value={legVal}
                          onChange={(e) => {
                            const nextPos = e.target.value as SheetChartLegendPositionInput;
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: {
                                ...editingChart,
                                showLegend: nextPos !== 'none',
                                legendPosition: nextPos,
                              },
                            });
                          }}
                        >
                          <option value="r">右侧 (Right)</option>
                          <option value="t">顶部 (Top)</option>
                          <option value="b">底部 (Bottom)</option>
                          <option value="l">左侧 (Left)</option>
                          <option value="none">隐藏图例 (None)</option>
                        </select>
                      </label>
                      <label className="yudao-sheet-field-row">
                        <span>主色</span>
                        <input
                          type="color"
                          style={{ width: 38, height: 25, padding: 1 }}
                          value={editingChart.palette?.[0] ?? '#2C53F1'}
                          onChange={(e) => {
                            const rest = editingChart.palette?.slice(1) ?? [
                              '#10B981',
                              '#F59E0B',
                              '#EF4444',
                              '#8B5CF6',
                            ];
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: {
                                ...editingChart,
                                palette: [e.target.value, ...rest],
                              },
                            });
                          }}
                        />
                      </label>
                    </div>

                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10, fontSize: 11, color: '#31363F' }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                        <input
                          data-testid="yudao-chart-inspector-secondary-axis"
                          type="checkbox"
                          checked={hasSecondary}
                          onChange={(e) =>
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: {
                                ...editingChart,
                                secondarySeriesIndices: e.target.checked ? [1] : undefined,
                                ...(e.target.checked && editingChart.chartType === 'combo'
                                  ? {
                                      comboLineSeriesIndices: editingChart.comboLineSeriesIndices?.length
                                        ? editingChart.comboLineSeriesIndices
                                        : [1],
                                    }
                                  : {}),
                              },
                            })
                          }
                        />
                        <span>双轴次坐标轴 (右侧轴)</span>
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={Boolean(editingChart.showDataLabels || editingChart.dataLabels?.showVal)}
                          onChange={(e) =>
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: {
                                ...editingChart,
                                showDataLabels: e.target.checked,
                                dataLabels: {
                                  ...editingChart.dataLabels,
                                  showVal: e.target.checked,
                                },
                              },
                            })
                          }
                        />
                        <span>显示数据标签</span>
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={Boolean(editingChart.smooth)}
                          onChange={(e) =>
                            commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                              unitId,
                              chart: { ...editingChart, smooth: e.target.checked },
                            })
                          }
                        />
                        <span>平滑曲线</span>
                      </label>
                    </div>
                  </>
                );
              })()}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <div
            data-testid="yudao-pivot-configurator"
            style={{ display: 'flex', flexDirection: 'column', gap: 6 }}
          >
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}>
              <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
                四象限数据透视表配置面板
              </span>
              {pivots.length > 0 && (
                <span
                  style={{
                    fontSize: 10,
                    padding: '1px 6px',
                    borderRadius: 999,
                    background: '#EEF2FF',
                    color: '#2C53F1',
                  }}
                >
                  {pivots.length} 个透视表
                </span>
              )}
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
              <label className="yudao-sheet-field-row">
                <span>透视表实例</span>
                <select
                  data-testid="yudao-pivot-instance-select"
                  value={activePivot ? activePivot.id! : '__new__'}
                  onChange={(e) => {
                    const nextId = e.target.value;
                    setSelectedPivotId(nextId);
                    const found = pivots.find((p) => p.id === nextId);
                    if (found) {
                      setPivotSourceRange(found.sourceRange ?? '');
                      const rows = (found.rowFields ?? found.rowDimCols ?? []).map((f) =>
                        resolvePivotFieldCol(f, 0)
                      );
                      const cols = (found.columnFields ?? found.colDimCols ?? []).map((f) =>
                        resolvePivotFieldCol(f, 0)
                      );
                      const vals: ISheetPivotValueField[] =
                        found.valueFields && found.valueFields.length > 0
                          ? found.valueFields.map((vf) => ({
                              ...vf,
                              colIndex: resolvePivotFieldCol(vf.colIndex ?? vf.field, 0),
                            }))
                          : [{ colIndex: found.valueCol ?? 0, aggFunc: found.aggFunc ?? 'SUM' }];
                      setPivotRowFields(rows);
                      setPivotColFields(cols);
                      setPivotValueFields(vals);
                      setPivotFilterFields(
                        (found.filterFields ?? []).map((ff) => ({
                          ...ff,
                          colIndex: resolvePivotFieldCol(ff.colIndex ?? ff.field, 0),
                        }))
                      );
                      setPivotCalcFields(found.calculatedFields ?? []);
                      if (rows[0] !== undefined) setPivotRowCol(rows[0]);
                      setPivotColCol(cols[0] ?? -1);
                      if (vals[0]) {
                        setPivotValCol(resolvePivotFieldCol(vals[0].colIndex ?? vals[0].field, 0));
                        setPivotAgg(vals[0].aggFunc);
                      }
                    }
                  }}
                >
                  <option value="__new__">+ 新建数据透视表</option>
                  {pivots.map((p, idx) => (
                    <option key={p.id ?? idx} value={p.id ?? `__idx_${idx}`}>
                      {p.name || p.targetSheetName || `PivotTable${idx + 1}`}
                    </option>
                  ))}
                </select>
              </label>
              <label className="yudao-sheet-field-row">
                <span>数据源区间 (可选)</span>
                <input
                  type="text"
                  placeholder="默认整表如 A1:F20"
                  value={pivotSourceRange}
                  onChange={(e) => setPivotSourceRange(e.target.value)}
                />
              </label>
            </div>

            {/* Source Field Chips with Target Quadrant Picker */}
            <div
              style={{
                padding: '5px 6px',
                borderRadius: 6,
                background: '#F8FAFC',
                border: '1px solid #E2E8F0',
                display: 'flex',
                flexDirection: 'column',
                gap: 4,
              }}
            >
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}>
                <span style={{ fontSize: 10.5, fontWeight: 600, color: '#475569' }}>
                  源字段列表（点击添加至：
                </span>
                <div style={{ display: 'flex', gap: 2 }}>
                  {(
                    [
                      { key: 'rows', label: '行' },
                      { key: 'cols', label: '列' },
                      { key: 'values', label: '值' },
                      { key: 'filters', label: '筛选' },
                    ] as const
                  ).map((q) => (
                    <button
                      key={q.key}
                      type="button"
                      onClick={() => setPivotChipTarget(q.key)}
                      style={{
                        fontSize: 10,
                        padding: '1px 5px',
                        borderRadius: 4,
                        border: '1px solid',
                        borderColor: pivotChipTarget === q.key ? '#2C53F1' : '#CBD5E1',
                        background: pivotChipTarget === q.key ? '#EEF2FF' : '#FFFFFF',
                        color: pivotChipTarget === q.key ? '#2C53F1' : '#475569',
                        cursor: 'pointer',
                      }}
                    >
                      {q.label}
                    </button>
                  ))}
                </div>
              </div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                {pivotSourceColumns.map((col) => (
                  <button
                    key={col.colIndex}
                    type="button"
                    onClick={() => {
                      if (pivotChipTarget === 'rows') {
                        if (!pivotRowFields.includes(col.colIndex)) {
                          const next = [...pivotRowFields, col.colIndex];
                          setPivotRowFields(next);
                          setPivotRowCol(next[0]);
                        }
                      } else if (pivotChipTarget === 'cols') {
                        if (!pivotColFields.includes(col.colIndex)) {
                          const next = [...pivotColFields, col.colIndex];
                          setPivotColFields(next);
                          setPivotColCol(next[0]);
                        }
                      } else if (pivotChipTarget === 'values') {
                        const next = [
                          ...pivotValueFields,
                          { colIndex: col.colIndex, aggFunc: 'sum' as SheetPivotAggFunc },
                        ];
                        setPivotValueFields(next);
                        setPivotValCol(col.colIndex);
                      } else if (!pivotFilterFields.some((f) => f.colIndex === col.colIndex)) {
                        setPivotFilterFields([...pivotFilterFields, { colIndex: col.colIndex }]);
                      }
                    }}
                    style={{
                      fontSize: 10.5,
                      padding: '2px 6px',
                      borderRadius: 999,
                      border: '1px solid #CBD5E1',
                      background: '#FFFFFF',
                      color: '#1E293B',
                      cursor: 'pointer',
                    }}
                  >
                    + {col.label}
                  </button>
                ))}
              </div>
            </div>

            {/* 4-Quadrant Matrix: Filters, Columns, Rows, Values */}
            <div
              data-testid="yudao-pivot-quadrants"
              style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}
            >
              {/* Quadrant 1: Filters */}
              <div
                style={{
                  padding: '5px 6px',
                  borderRadius: 6,
                  border: '1px solid #E2E8F0',
                  background: '#FFFFFF',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 4,
                  minHeight: 74,
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                  <span style={{ fontSize: 10.5, fontWeight: 600, color: '#334155' }}>筛选器 (Filters)</span>
                  <select
                    value=""
                    style={{ fontSize: 10, padding: '0 2px', maxWidth: 68 }}
                    onChange={(e) => {
                      if (e.target.value === '') return;
                      const c = Number(e.target.value);
                      if (!pivotFilterFields.some((f) => f.colIndex === c)) {
                        setPivotFilterFields([...pivotFilterFields, { colIndex: c }]);
                      }
                    }}
                  >
                    <option value="">+ 字段</option>
                    {pivotSourceColumns.map((c) => (
                      <option key={c.colIndex} value={c.colIndex}>
                        {c.label}
                      </option>
                    ))}
                  </select>
                </div>
                {pivotFilterFields.length === 0 && (
                  <span style={{ fontSize: 10, color: '#94A3B8' }}>未设置报表筛选</span>
                )}
                {pivotFilterFields.map((ff, ffIdx) => {
                  const ffCol = resolvePivotFieldCol(ff.colIndex ?? ff.field, 0);
                  const choices = getPivotFilterChoices(ffCol);
                  return (
                    <div
                      key={`${ffCol}-${ffIdx}`}
                      style={{
                        display: 'flex',
                        flexDirection: 'column',
                        gap: 2,
                        padding: '3px 4px',
                        borderRadius: 4,
                        background: '#F8FAFC',
                        fontSize: 10,
                      }}
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                        <span style={{ fontWeight: 500, color: '#1E293B' }}>
                          {getPivotColumnLabel(ffCol)}
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            setPivotFilterFields(
                              pivotFilterFields.filter((_, idx) => idx !== ffIdx)
                            )
                          }
                          style={{
                            border: 'none',
                            background: 'transparent',
                            color: '#64748B',
                            cursor: 'pointer',
                            fontSize: 11,
                            padding: '0 2px',
                          }}
                        >
                          ×
                        </button>
                      </div>
                      <select
                        value={ff.selectedValues?.length === 1 ? ff.selectedValues[0] : '__all__'}
                        style={{ fontSize: 10, padding: '1px 2px' }}
                        onChange={(e) => {
                          const v = e.target.value;
                          setPivotFilterFields(
                            pivotFilterFields.map((item, idx) =>
                              idx === ffIdx
                                ? { ...item, selectedValues: v === '__all__' ? undefined : [v] }
                                : item
                            )
                          );
                        }}
                      >
                        <option value="__all__">(全部值)</option>
                        {choices.map((val) => (
                          <option key={val} value={val}>
                            {val}
                          </option>
                        ))}
                      </select>
                    </div>
                  );
                })}
              </div>

              {/* Quadrant 2: Columns */}
              <div
                style={{
                  padding: '5px 6px',
                  borderRadius: 6,
                  border: '1px solid #E2E8F0',
                  background: '#FFFFFF',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 4,
                  minHeight: 74,
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                  <span style={{ fontSize: 10.5, fontWeight: 600, color: '#334155' }}>列维度 (Columns)</span>
                  <select
                    value=""
                    style={{ fontSize: 10, padding: '0 2px', maxWidth: 68 }}
                    onChange={(e) => {
                      if (e.target.value === '') return;
                      const c = Number(e.target.value);
                      if (!pivotColFields.includes(c)) {
                        const next = [...pivotColFields, c];
                        setPivotColFields(next);
                        setPivotColCol(next[0]);
                      }
                    }}
                  >
                    <option value="">+ 字段</option>
                    {pivotSourceColumns.map((c) => (
                      <option key={c.colIndex} value={c.colIndex}>
                        {c.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 3 }}>
                  {pivotColFields.length === 0 && (
                    <span style={{ fontSize: 10, color: '#94A3B8' }}>无交叉列（一维汇总）</span>
                  )}
                  {pivotColFields.map((colIdx) => (
                    <span
                      key={colIdx}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 3,
                        fontSize: 10,
                        padding: '2px 5px',
                        borderRadius: 4,
                        background: '#EEF2FF',
                        color: '#2C53F1',
                      }}
                    >
                      {getPivotColumnLabel(colIdx)}
                      <button
                        type="button"
                        onClick={() => {
                          const next = pivotColFields.filter((x) => x !== colIdx);
                          setPivotColFields(next);
                          setPivotColCol(next[0] ?? -1);
                        }}
                        style={{
                          border: 'none',
                          background: 'transparent',
                          color: '#2C53F1',
                          cursor: 'pointer',
                          padding: 0,
                          fontSize: 11,
                        }}
                      >
                        ×
                      </button>
                    </span>
                  ))}
                </div>
              </div>

              {/* Quadrant 3: Rows */}
              <div
                style={{
                  padding: '5px 6px',
                  borderRadius: 6,
                  border: '1px solid #E2E8F0',
                  background: '#FFFFFF',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 4,
                  minHeight: 74,
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                  <span style={{ fontSize: 10.5, fontWeight: 600, color: '#334155' }}>行维度 (Rows)</span>
                  <select
                    value=""
                    style={{ fontSize: 10, padding: '0 2px', maxWidth: 68 }}
                    onChange={(e) => {
                      if (e.target.value === '') return;
                      const c = Number(e.target.value);
                      if (!pivotRowFields.includes(c)) {
                        const next = [...pivotRowFields, c];
                        setPivotRowFields(next);
                        setPivotRowCol(next[0]);
                      }
                    }}
                  >
                    <option value="">+ 字段</option>
                    {pivotSourceColumns.map((c) => (
                      <option key={c.colIndex} value={c.colIndex}>
                        {c.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 3 }}>
                  {pivotRowFields.map((colIdx) => (
                    <span
                      key={colIdx}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 3,
                        fontSize: 10,
                        padding: '2px 5px',
                        borderRadius: 4,
                        background: '#ECFDF5',
                        color: '#047857',
                      }}
                    >
                      {getPivotColumnLabel(colIdx)}
                      {pivotRowFields.length > 1 && (
                        <button
                          type="button"
                          onClick={() => {
                            const next = pivotRowFields.filter((x) => x !== colIdx);
                            setPivotRowFields(next);
                            if (next[0] !== undefined) setPivotRowCol(next[0]);
                          }}
                          style={{
                            border: 'none',
                            background: 'transparent',
                            color: '#047857',
                            cursor: 'pointer',
                            padding: 0,
                            fontSize: 11,
                          }}
                        >
                          ×
                        </button>
                      )}
                    </span>
                  ))}
                </div>
              </div>

              {/* Quadrant 4: Values */}
              <div
                style={{
                  padding: '5px 6px',
                  borderRadius: 6,
                  border: '1px solid #E2E8F0',
                  background: '#FFFFFF',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 4,
                  minHeight: 74,
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                  <span style={{ fontSize: 10.5, fontWeight: 600, color: '#334155' }}>值指标 (Values)</span>
                  <select
                    value=""
                    style={{ fontSize: 10, padding: '0 2px', maxWidth: 68 }}
                    onChange={(e) => {
                      if (e.target.value === '') return;
                      const c = Number(e.target.value);
                      const next = [
                        ...pivotValueFields,
                        { colIndex: c, aggFunc: 'sum' as SheetPivotAggFunc },
                      ];
                      setPivotValueFields(next);
                      setPivotValCol(c);
                    }}
                  >
                    <option value="">+ 字段</option>
                    {pivotSourceColumns.map((c) => (
                      <option key={c.colIndex} value={c.colIndex}>
                        {c.label}
                      </option>
                    ))}
                  </select>
                </div>
                {pivotValueFields.map((vf, idx) => {
                  const vfCol = resolvePivotFieldCol(vf.colIndex ?? vf.field, 0);
                  return (
                  <div
                    key={`${vfCol}-${idx}`}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: 2,
                      padding: '2px 4px',
                      borderRadius: 4,
                      background: '#FFFBEB',
                      fontSize: 10,
                    }}
                  >
                    <span
                      style={{
                        color: '#92400E',
                        fontWeight: 500,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {getPivotColumnLabel(vfCol)}
                    </span>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 2 }}>
                      <select
                        value={vf.aggFunc.toLowerCase()}
                        style={{ fontSize: 10, padding: '0 2px' }}
                        onChange={(e) => {
                          const nextAgg = e.target.value as SheetPivotAggFunc;
                          const next = pivotValueFields.map((item, i) =>
                            i === idx ? { ...item, aggFunc: nextAgg } : item
                          );
                          setPivotValueFields(next);
                          if (idx === 0) setPivotAgg(nextAgg.toUpperCase() as SheetPivotAggFunc);
                        }}
                      >
                        <option value="sum">求和</option>
                        <option value="count">计数</option>
                        <option value="avg">平均</option>
                        <option value="max">最大</option>
                        <option value="min">最小</option>
                        <option value="stdev">标准差</option>
                        <option value="var">方差</option>
                      </select>
                      {pivotValueFields.length > 1 && (
                        <button
                          type="button"
                          onClick={() =>
                            setPivotValueFields(pivotValueFields.filter((_, i) => i !== idx))
                          }
                          style={{
                            border: 'none',
                            background: 'transparent',
                            color: '#92400E',
                            cursor: 'pointer',
                            padding: 0,
                            fontSize: 11,
                          }}
                        >
                          ×
                        </button>
                      )}
                    </div>
                  </div>
                  );
                })}
              </div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
              <label className="yudao-sheet-field-row">
                <span>{t('yudaoSheets.inspector.pivotShowAsLabel')}</span>
                <select
                  data-testid="yudao-pivot-show-values-as"
                  value={pivotShowAs}
                  onChange={(e) => {
                    const nextMode = e.target.value as SheetPivotValueShowAs;
                    setPivotShowAs(nextMode);
                    setPivotValueFields((prev) =>
                      prev.map((vf) => ({ ...vf, showValuesAs: nextMode }))
                    );
                  }}
                >
                  <option value="normal">{t('yudaoSheets.inspector.pivotShowAsNormal')}</option>
                  <option value="percentOfGrandTotal">
                    {t('yudaoSheets.inspector.pivotShowAsPctGrand')}
                  </option>
                  <option value="percentOfRowTotal">
                    {t('yudaoSheets.inspector.pivotShowAsPctRow')}
                  </option>
                  <option value="percentOfColumnTotal">
                    {t('yudaoSheets.inspector.pivotShowAsPctCol')}
                  </option>
                  <option value="runningTotal">
                    {t('yudaoSheets.inspector.pivotShowAsRunningTotal')}
                  </option>
                  <option value="rankAsc">{t('yudaoSheets.inspector.pivotShowAsRankAsc')}</option>
                  <option value="rankDesc">{t('yudaoSheets.inspector.pivotShowAsRankDesc')}</option>
                  <option value="diffFromPrev">
                    {t('yudaoSheets.inspector.pivotShowAsDiffPrev')}
                  </option>
                </select>
              </label>
              <label className="yudao-sheet-field-row">
                <span>行日期分组</span>
                <select
                  value={pivotDateGroup}
                  onChange={(e) => setPivotDateGroup(e.target.value as '' | SheetPivotDateGroupBy)}
                >
                  <option value="">不按日期分组</option>
                  <option value="year">按年份 (YYYY年)</option>
                  <option value="quarter">按季度 (YYYY-QN)</option>
                  <option value="month">按月份 (YYYY-MM)</option>
                </select>
              </label>
            </div>

            {/* Calculated Fields */}
            <div
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 4,
                padding: '5px 6px',
                borderRadius: 6,
                background: '#F8FAFC',
                border: '1px solid #E2E8F0',
              }}
            >
              <span style={{ fontSize: 10.5, fontWeight: 600, color: '#334155' }}>
                计算字段 (Calculated Fields)
              </span>
              <div style={{ display: 'grid', gridTemplateColumns: '0.8fr 1.2fr auto', gap: 4 }}>
                <input
                  type="text"
                  placeholder="名称如 毛利率"
                  style={{ fontSize: 10.5, padding: '3px 5px' }}
                  value={calcFieldName}
                  onChange={(e) => setCalcFieldName(e.target.value)}
                />
                <input
                  type="text"
                  placeholder="公式如 利润 / 销售额"
                  style={{ fontSize: 10.5, padding: '3px 5px' }}
                  value={calcFieldFormula}
                  onChange={(e) => setCalcFieldFormula(e.target.value)}
                />
                <button
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '2px 6px', fontSize: 10.5 }}
                  onClick={() => {
                    const n = calcFieldName.trim();
                    const f = calcFieldFormula.trim();
                    if (!n || !f) return;
                    setPivotCalcFields([
                      ...pivotCalcFields.filter((c) => c.name !== n),
                      { name: n, formula: f },
                    ]);
                    setCalcFieldName('');
                    setCalcFieldFormula('');
                  }}
                >
                  + 添加
                </button>
              </div>
              {pivotCalcFields.length > 0 && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                  {pivotCalcFields.map((cf) => (
                    <span
                      key={cf.name}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 4,
                        fontSize: 10,
                        padding: '2px 6px',
                        borderRadius: 4,
                        background: '#F3E8FF',
                        color: '#6B21A8',
                      }}
                    >
                      {cf.name} = {cf.formula}
                      <button
                        type="button"
                        onClick={() =>
                          setPivotCalcFields(pivotCalcFields.filter((x) => x.name !== cf.name))
                        }
                        style={{
                          border: 'none',
                          background: 'transparent',
                          color: '#6B21A8',
                          cursor: 'pointer',
                          padding: 0,
                          fontSize: 11,
                        }}
                      >
                        ×
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>

            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11 }}>
              <input
                type="checkbox"
                checked={withPivotChart}
                onChange={(e) => setWithPivotChart(e.target.checked)}
              />
              <span>新建时同步生成联动透视图 (PivotChart)</span>
            </label>

            <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 0.85fr', gap: 4 }}>
              <button
                data-testid="yudao-pivot-apply-btn"
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                onClick={() => {
                  const effectiveRows = pivotRowFields.length > 0 ? pivotRowFields : [pivotRowCol];
                  const effectiveVals: ISheetPivotValueField[] =
                    pivotValueFields.length > 0
                      ? pivotValueFields
                      : [{ colIndex: pivotValCol, aggFunc: pivotAgg }];
                  const firstVal = effectiveVals[0];
                  const builtConfig: ISheetPivotConfig = {
                    ...(activePivot ?? {}),
                    ...(pivotSourceRange.trim() ? { sourceRange: pivotSourceRange.trim() } : {}),
                    rowDimCols: effectiveRows,
                    rowFields: effectiveRows,
                    colDimCols: pivotColFields,
                    columnFields: pivotColFields,
                    valueCol: firstVal.colIndex,
                    aggFunc: firstVal.aggFunc.toUpperCase() as SheetPivotAggFunc,
                    valueFields: effectiveVals,
                    filterFields: pivotFilterFields.length > 0 ? pivotFilterFields : undefined,
                    calculatedFields: pivotCalcFields.length > 0 ? pivotCalcFields : undefined,
                    valueShowAs: pivotShowAs,
                    ...(pivotDateGroup ? { dateGroupBy: pivotDateGroup } : {}),
                    showSubtotals: true,
                    withPivotChart,
                    pivotChartType: chartType,
                  };
                  if (activePivot?.id) {
                    templateService.addOrUpdatePivot(unitId, builtConfig);
                    commandService.syncExecuteCommand(RefreshSheetPivotCommand.id, {
                      unitId,
                      pivotId: activePivot.id,
                    });
                  } else {
                    commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
                      unitId,
                      sourceSubUnitId: sheet.getSheetId(),
                      pivotConfig: builtConfig,
                    });
                  }
                }}
              >
                {activePivot ? '应用并刷新透视表' : `生成透视表${withPivotChart ? ' + 透视图' : ''}`}
              </button>
              <button
                data-testid="yudao-pivot-create-chart-btn"
                type="button"
                className="yudao-sheet-btn"
                onClick={() => {
                  const targetPivot = activePivot ?? pivots[pivots.length - 1];
                  if (targetPivot?.targetSheetId) {
                    const pivotSheet = workbook.getSheetBySheetId(targetPivot.targetSheetId);
                    if (pivotSheet) {
                      const pSnap = pivotSheet.getConfig();
                      const linked = buildPivotLinkedChart(
                        pSnap,
                        { ...targetPivot, pivotChartType: chartType },
                        targetPivot.targetSheetId
                      );
                      if (linked) {
                        commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
                          unitId,
                          chart: linked,
                        });
                        setSelectedChartId(linked.id);
                        return;
                      }
                    }
                  }
                  commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
                    unitId,
                    sourceSubUnitId: sheet.getSheetId(),
                    pivotConfig: {
                      ...(pivotSourceRange.trim() ? { sourceRange: pivotSourceRange.trim() } : {}),
                      rowDimCols: pivotRowFields.length > 0 ? pivotRowFields : [pivotRowCol],
                      rowFields: pivotRowFields.length > 0 ? pivotRowFields : [pivotRowCol],
                      colDimCols: pivotColFields,
                      columnFields: pivotColFields,
                      valueCol: pivotValueFields[0]?.colIndex ?? pivotValCol,
                      aggFunc: (pivotValueFields[0]?.aggFunc ?? pivotAgg).toUpperCase() as SheetPivotAggFunc,
                      valueFields: pivotValueFields,
                      filterFields: pivotFilterFields.length > 0 ? pivotFilterFields : undefined,
                      calculatedFields: pivotCalcFields.length > 0 ? pivotCalcFields : undefined,
                      showSubtotals: true,
                      withPivotChart: true,
                      pivotChartType: chartType,
                    },
                  });
                }}
              >
                + 创建透视图
              </button>
            </div>
          </div>

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            {t('yudaoSheets.inspector.slicerSectionTitle')}
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1.1fr 0.75fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>数据区间</span>
              <input
                data-testid="yudao-inspector-slicer-range"
                type="text"
                value={slicerRange}
                onChange={(e) => setSlicerRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>筛选列</span>
              <select
                data-testid="yudao-inspector-slicer-col"
                value={slicerCol}
                onChange={(e) => setSlicerCol(Number(e.target.value))}
              >
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>切片器标题</span>
              <input
                data-testid="yudao-inspector-slicer-title"
                type="text"
                value={slicerTitle}
                onChange={(e) => setSlicerTitle(e.target.value)}
              />
            </label>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>选择模式</span>
              <select
                data-testid="yudao-inspector-slicer-mode"
                value={slicerMode}
                onChange={(e) => setSlicerMode(e.target.value as SheetSlicerSelectionMode)}
              >
                <option value="include">{t('yudaoSheets.inspector.slicerModeInclude')}</option>
                <option value="exclude">{t('yudaoSheets.inspector.slicerModeExclude')}</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>分栏列数</span>
              <select
                data-testid="yudao-inspector-slicer-columns"
                value={slicerColumns}
                onChange={(e) => setSlicerColumns(Number(e.target.value))}
              >
                {[1, 2, 3, 4].map((n) => (
                  <option key={n} value={n}>
                    {n} 列
                  </option>
                ))}
              </select>
            </label>
          </div>
          <button
            type="button"
            data-testid="yudao-inspector-create-slicer-btn"
            className="yudao-sheet-btn is-soft-primary"
            onClick={() => {
              const curSlicers = templateService.getSlicers(unitId);
              commandService.syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
                unitId,
                slicer: {
                  id: `slicer-${generateRandomId(5)}`,
                  sheetId: sheet.getSheetId(),
                  title: slicerTitle || `${colIndexToLetter(slicerCol)} 列切片器`,
                  sourceRange: slicerRange || 'A5:F15',
                  columnIndex: slicerCol,
                  selectionMode: slicerMode,
                  columns: slicerColumns,
                  left: 520,
                  top: 240 + curSlicers.length * 24,
                  width: 220,
                  height: 148,
                },
              });
            }}
          >
            {t('yudaoSheets.inspector.slicerCreateBtn')}
          </button>

          {(metadata.slicers ?? []).length > 0 && (
            <div
              data-testid="yudao-inspector-slicer-list"
              style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}
            >
              {(metadata.slicers ?? []).map((sl) => (
                <span
                  key={sl.id}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 4,
                    fontSize: 10.5,
                    padding: '2px 6px',
                    borderRadius: 4,
                    background: '#F3F5FF',
                    color: '#2C53F1',
                  }}
                >
                  <span>{sl.title}</span>
                  <button
                    type="button"
                    data-testid={`yudao-inspector-remove-slicer-${sl.id}`}
                    onClick={() =>
                      commandService.syncExecuteCommand(RemoveSheetSlicerCommand.id, {
                        unitId,
                        slicerId: sl.id,
                      })
                    }
                    style={{
                      border: 'none',
                      background: 'transparent',
                      color: '#2C53F1',
                      cursor: 'pointer',
                      padding: 0,
                      fontSize: 11,
                    }}
                  >
                    ×
                  </button>
                </span>
              ))}
            </div>
          )}

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 0.7fr 0.8fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>日期区间</span>
              <input
                data-testid="yudao-inspector-timeline-range"
                type="text"
                value={timelineRange}
                onChange={(e) => setTimelineRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>日期列</span>
              <select
                data-testid="yudao-inspector-timeline-col"
                value={timelineCol}
                onChange={(e) => setTimelineCol(Number(e.target.value))}
              >
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>时间粒度</span>
              <select
                data-testid="yudao-inspector-timeline-granularity"
                value={timelineGranularity}
                onChange={(e) =>
                  setTimelineGranularity(e.target.value as SheetTimelineGranularity)
                }
              >
                <option value="year">YEAR (按年)</option>
                <option value="quarter">QUARTER (按季)</option>
                <option value="month">MONTH (按月)</option>
                <option value="day">DAY (按日)</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>时间轴标题</span>
              <input
                data-testid="yudao-inspector-timeline-title"
                type="text"
                value={timelineTitle}
                onChange={(e) => setTimelineTitle(e.target.value)}
              />
            </label>
          </div>
          <button
            type="button"
            data-testid="yudao-inspector-create-timeline-btn"
            className="yudao-sheet-btn"
            onClick={() => {
              const curTimelines = templateService.getTimelines(unitId);
              commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
                unitId,
                timeline: {
                  id: `timeline-${generateRandomId(5)}`,
                  sheetId: sheet.getSheetId(),
                  title: timelineTitle || '日期时间轴',
                  sourceRange: timelineRange || 'A5:F15',
                  dateColumnIndex: timelineCol,
                  granularity: timelineGranularity,
                  left: 520,
                  top: 396 + curTimelines.length * 24,
                  width: 280,
                  height: 108,
                },
              });
            }}
          >
            {t('yudaoSheets.inspector.timelineCreateBtn')}
          </button>

          {(metadata.timelines ?? []).length > 0 && (
            <div
              data-testid="yudao-inspector-timeline-list"
              style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}
            >
              {(metadata.timelines ?? []).map((tl) => (
                <span
                  key={tl.id}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 4,
                    fontSize: 10.5,
                    padding: '2px 6px',
                    borderRadius: 4,
                    background: '#ECFDF5',
                    color: '#047857',
                  }}
                >
                  <span>
                    {tl.title} ({tl.granularity.toUpperCase()})
                  </span>
                  <button
                    type="button"
                    data-testid={`yudao-inspector-remove-timeline-${tl.id}`}
                    onClick={() =>
                      commandService.syncExecuteCommand(RemoveSheetTimelineCommand.id, {
                        unitId,
                        timelineId: tl.id,
                      })
                    }
                    style={{
                      border: 'none',
                      background: 'transparent',
                      color: '#047857',
                      cursor: 'pointer',
                      padding: 0,
                      fontSize: 11,
                    }}
                  >
                    ×
                  </button>
                </span>
              ))}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          {/* Formula Auditing, Step-by-Step Evaluator, Watch Window & Goal Seek */}
          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            公式求值与监视窗口 ({activeRef})
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const nodes = traceFormulaPrecedents(
                  workbook.save(),
                  sheet.getSheetId(),
                  activeRow,
                  activeCol
                );
                setAuditOutput(
                  nodes.length > 0
                    ? `引用源: ${nodes.map((n) => `${n.sheetName}!${n.cellRef}`).join(' -> ')}`
                    : `${activeRef} 无前置公式引用单元格`
                );
              }}
            >
              追踪引用单元格
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const nodes = traceFormulaDependents(
                  workbook.save(),
                  sheet.getSheetId(),
                  activeRow,
                  activeCol
                );
                setAuditOutput(
                  nodes.length > 0
                    ? `从属项: ${nodes.map((n) => `${n.sheetName}!${n.cellRef}`).join(', ')}`
                    : `${activeRef} 无从属依赖公式`
                );
              }}
            >
              追踪从属单元格
            </button>
          </div>

          <div
            data-testid="yudao-formula-step-evaluator"
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: 5,
              padding: '6px 7px',
              borderRadius: 6,
              background: '#F8FAFC',
              border: '1px solid #E2E8F0',
            }}
          >
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr auto', gap: 4 }}>
              <button
                data-testid="yudao-formula-step-into"
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                onClick={() => {
                  const key = `${sheet.getSheetId()}:${activeRef}`;
                  const steps = evaluateFormulaSteps(
                    workbook.save(),
                    sheet.getSheetId(),
                    activeRow,
                    activeCol
                  );
                  setEvalCellKey(key);
                  setEvalSteps(steps);
                  const nextIdx =
                    evalCellKey === key && evalSteps.length === steps.length
                      ? Math.min(steps.length - 1, evalStepIdx + 1)
                      : 0;
                  setEvalStepIdx(nextIdx);
                  setAuditOutput(steps.join(' => '));
                }}
              >
                步入求值 (Step Into)
              </button>
              <button
                data-testid="yudao-formula-eval-next"
                type="button"
                className="yudao-sheet-btn"
                onClick={() => {
                  const key = `${sheet.getSheetId()}:${activeRef}`;
                  const steps =
                    evalCellKey === key && evalSteps.length > 0
                      ? evalSteps
                      : evaluateFormulaSteps(
                          workbook.save(),
                          sheet.getSheetId(),
                          activeRow,
                          activeCol
                        );
                  const nextIdx =
                    evalCellKey === key ? Math.min(steps.length - 1, evalStepIdx + 1) : 0;
                  setEvalCellKey(key);
                  setEvalSteps(steps);
                  setEvalStepIdx(nextIdx);
                  setAuditOutput(steps[nextIdx] ?? '');
                }}
              >
                下一步求值 (Next)
              </button>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 7px', fontSize: 10.5 }}
                onClick={() => {
                  setEvalStepIdx(0);
                }}
              >
                重置
              </button>
            </div>
            {evalSteps.length > 0 && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 3, fontSize: 10.5 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', color: '#475569' }}>
                  <span>当前求值子表达式 ({evalCellKey.split(':')[1] ?? activeRef})</span>
                  <span style={{ fontWeight: 600, color: '#2C53F1' }}>
                    步骤 {Math.min(evalStepIdx + 1, evalSteps.length)} / {evalSteps.length}
                  </span>
                </div>
                <div
                  data-testid="yudao-formula-current-step"
                  style={{
                    padding: '4px 6px',
                    borderRadius: 4,
                    background: '#EEF2FF',
                    border: '1px solid #C7D2FE',
                    color: '#1E1B4B',
                    fontFamily: 'monospace',
                    wordBreak: 'break-all',
                  }}
                >
                  {evalSteps[Math.min(evalStepIdx, evalSteps.length - 1)]}
                </div>
              </div>
            )}
          </div>

          <div
            data-testid="yudao-formula-watch-window"
            style={{ display: 'flex', flexDirection: 'column', gap: 4 }}
          >
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}>
              <span style={{ fontSize: 11, fontWeight: 600, color: '#4E5565' }}>
                监视窗口 ({(metadata.watchCells ?? []).length} 项)
              </span>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 8px', fontSize: 10.5 }}
                onClick={() => {
                  const curList = metadata.watchCells ?? [];
                  const sid = sheet.getSheetId();
                  if (curList.some((w) => w.sheetId === sid && w.row === activeRow && w.col === activeCol)) {
                    return;
                  }
                  templateService.setTemplateMetadata(unitId, {
                    ...metadata,
                    watchCells: [
                      ...curList,
                      {
                        id: `watch-${generateRandomId(5)}`,
                        sheetId: sid,
                        row: activeRow,
                        col: activeCol,
                        cellRef: activeRef,
                      },
                    ],
                  });
                }}
              >
                + 监视当前格 {activeRef}
              </button>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr auto', gap: 4 }}>
              <input
                data-testid="yudao-watch-ref-input"
                type="text"
                placeholder="输入引用如 Sheet1!D10 或 F10"
                style={{ fontSize: 11, padding: '3px 6px' }}
                value={watchInputRef}
                onChange={(e) => setWatchInputRef(e.target.value)}
              />
              <button
                data-testid="yudao-watch-add-input-btn"
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                style={{ padding: '2px 8px', fontSize: 10.5 }}
                onClick={() => {
                  const raw = watchInputRef.trim();
                  if (!raw) return;
                  let targetSheet = sheet;
                  let cellPart = raw;
                  const bangIdx = raw.lastIndexOf('!');
                  if (bangIdx > 0) {
                    const sheetToken = raw
                      .slice(0, bangIdx)
                      .trim()
                      .replace(/^'+|'+$/g, '');
                    cellPart = raw.slice(bangIdx + 1).trim();
                    const snap = workbook.save();
                    for (const sid of snap.sheetOrder ?? Object.keys(snap.sheets ?? {})) {
                      const ws = workbook.getSheetBySheetId(sid);
                      if (ws && (ws.getName() === sheetToken || ws.getSheetId() === sheetToken)) {
                        targetSheet = ws;
                        break;
                      }
                    }
                  }
                  const cleanCell = cellPart.replace(/\$/g, '').toUpperCase();
                  const coords = a1ToCellCoords(cleanCell);
                  if (!coords) return;
                  const sid = targetSheet.getSheetId();
                  const curList = metadata.watchCells ?? [];
                  if (
                    curList.some(
                      (w) => w.sheetId === sid && w.row === coords.row && w.col === coords.col
                    )
                  ) {
                    setWatchInputRef('');
                    return;
                  }
                  templateService.setTemplateMetadata(unitId, {
                    ...metadata,
                    watchCells: [
                      ...curList,
                      {
                        id: `watch-${generateRandomId(5)}`,
                        sheetId: sid,
                        row: coords.row,
                        col: coords.col,
                        cellRef: cellCoordsToA1(coords.row, coords.col),
                      },
                    ],
                  });
                  setWatchInputRef('');
                }}
              >
                + 添加监视
              </button>
            </div>
          </div>

          {(metadata.watchCells ?? []).length > 0 && (
            <div
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 3,
                padding: '5px 6px',
                borderRadius: 6,
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
                fontSize: 10.5,
              }}
            >
              {buildWatchWindowSnapshot(workbook.save(), metadata.watchCells ?? []).map((item) => (
                <div
                  key={item.id}
                  style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}
                >
                  <span style={{ color: '#1B1C1F', fontWeight: 500 }}>
                    {item.sheetName}!{item.cellRef}: <code>{String(item.value ?? '')}</code>
                    {item.formula ? <span style={{ color: '#7D8698' }}> ({item.formula})</span> : null}
                  </span>
                  <button
                    type="button"
                    className="yudao-sheet-btn"
                    style={{ padding: '1px 5px', fontSize: 10 }}
                    onClick={() => {
                      templateService.setTemplateMetadata(unitId, {
                        ...metadata,
                        watchCells: (metadata.watchCells ?? []).filter((w) => w.id !== item.id),
                      });
                    }}
                  >
                    移除
                  </button>
                </div>
              ))}
            </div>
          )}

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr auto', gap: 4, alignItems: 'end' }}>
            <label className="yudao-sheet-field-row">
              <span>目标格</span>
              <input
                type="text"
                value={goalTargetCell}
                onChange={(e) => setGoalTargetCell(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>目标值</span>
              <input
                type="number"
                value={goalTargetValue}
                onChange={(e) => setGoalTargetValue(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>可变格</span>
              <input
                type="text"
                value={goalVariableCell}
                onChange={(e) => setGoalVariableCell(e.target.value)}
              />
            </label>
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              style={{ height: 26 }}
              onClick={() => {
                commandService.syncExecuteCommand(GoalSeekSheetCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  targetCell: goalTargetCell,
                  targetValue: Number(goalTargetValue) || 0,
                  variableCell: goalVariableCell,
                  onResult: (res: ISheetGoalSeekResult) => {
                    setAuditOutput(
                      `单变量求解: ${goalVariableCell} = ${Math.round(res.solution * 10000) / 10000} (${res.converged ? '已收敛' : '近似解'}, 迭代 ${res.iterations} 次)`
                    );
                  },
                });
              }}
            >
              求解
            </button>
          </div>

          {auditOutput && (
            <div
              style={{
                fontSize: 10.5,
                padding: '5px 7px',
                borderRadius: 6,
                background: '#F3F5FF',
                border: '1px solid #D2DAFA',
                color: '#31363F',
                lineHeight: 1.4,
                wordBreak: 'break-all',
              }}
            >
              {auditOutput}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          {/* What-If Data Tables & Scenario Manager */}
          <div
            data-testid="yudao-whatif-scenarios-card"
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: 6,
              padding: '7px 8px',
              borderRadius: 6,
              background: '#F8FAFC',
              border: '1px solid #E2E8F0',
            }}
          >
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 6,
              }}
            >
              <span
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: 5,
                  fontSize: 11.5,
                  fontWeight: 600,
                  color: '#1B1C1F',
                }}
              >
                <svg
                  width="13"
                  height="13"
                  viewBox="0 0 16 16"
                  fill="none"
                  aria-hidden="true"
                >
                  <rect
                    x="1.5"
                    y="2.5"
                    width="13"
                    height="11"
                    rx="2"
                    stroke="#2C53F1"
                    strokeWidth="1.3"
                  />
                  <path d="M1.5 6H14.5M6 6V13.5" stroke="#2C53F1" strokeWidth="1.2" />
                </svg>
                <span>模拟分析与方案管理器</span>
              </span>
              <span style={{ fontSize: 10, color: '#64748B' }}>
                {getWorkbookScenarios(workbook).length} 个方案
              </span>
            </div>

            {/* Scenario CRUD + Summary Sheet */}
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
              <label className="yudao-sheet-field-row">
                <span>方案名称</span>
                <input
                  data-testid="yudao-scenario-name-input"
                  type="text"
                  placeholder="如：乐观增长方案"
                  value={scenarioNameInput}
                  onChange={(e) => setScenarioNameInput(e.target.value)}
                />
              </label>
              <label className="yudao-sheet-field-row">
                <span>结果目标格 (逗号分隔)</span>
                <input
                  data-testid="yudao-scenario-results-input"
                  type="text"
                  placeholder="如 F10, G10"
                  value={scenarioResultsInput}
                  onChange={(e) => setScenarioResultsInput(e.target.value)}
                />
              </label>
            </div>

            <label className="yudao-sheet-field-row">
              <span>可变单元格赋值 (格式: B2=120, B3=0.18)</span>
              <input
                data-testid="yudao-scenario-cells-input"
                type="text"
                placeholder="如 B2=120, B3=0.18"
                value={scenarioCellsInput}
                onChange={(e) => setScenarioCellsInput(e.target.value)}
              />
            </label>

            <label className="yudao-sheet-field-row">
              <span>方案备注 (可选)</span>
              <input
                data-testid="yudao-scenario-comment-input"
                type="text"
                placeholder="记录假设前提条件"
                value={scenarioCommentInput}
                onChange={(e) => setScenarioCommentInput(e.target.value)}
              />
            </label>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1.2fr', gap: 4 }}>
              <button
                data-testid="yudao-scenario-save-btn"
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                onClick={() => {
                  const changingCells: ISheetScenarioChangingCell[] = scenarioCellsInput
                    .split(/[,;\n]+/)
                    .map((seg) => seg.trim())
                    .filter(Boolean)
                    .map((pair) => {
                      const eqIdx = pair.indexOf('=');
                      if (eqIdx <= 0) return null;
                      const cellA1 = pair.slice(0, eqIdx).trim();
                      const rawVal = pair.slice(eqIdx + 1).trim();
                      if (!cellA1) return null;
                      if (/^true$/i.test(rawVal)) return { cellA1, value: true };
                      if (/^false$/i.test(rawVal)) return { cellA1, value: false };
                      const asNum = Number(rawVal);
                      return {
                        cellA1,
                        value: rawVal !== '' && Number.isFinite(asNum) ? asNum : rawVal,
                      };
                    })
                    .filter((item): item is ISheetScenarioChangingCell => item !== null);

                  if (changingCells.length === 0) {
                    setWhatIfStatusMsg('请填写至少一项可变单元格（例如 B2=120）');
                    return;
                  }
                  const resultCells = scenarioResultsInput
                    .split(/[,;\s]+/)
                    .map((s) => s.trim())
                    .filter(Boolean);

                  const ok = commandService.syncExecuteCommand(SaveSheetScenarioCommand.id, {
                    unitId,
                    scenario: {
                      name: scenarioNameInput.trim() || '未命名方案',
                      comment: scenarioCommentInput.trim() || undefined,
                      sheetId: sheet.getSheetId(),
                      changingCells,
                      resultCells: resultCells.length > 0 ? resultCells : undefined,
                    },
                  });
                  if (ok) {
                    setWhatIfStatusMsg(
                      `已保存方案「${scenarioNameInput.trim() || '未命名方案'}」（${changingCells.length} 项可变格）`
                    );
                  }
                }}
              >
                保存方案
              </button>
              <button
                data-testid="yudao-scenario-summary-btn"
                type="button"
                className="yudao-sheet-btn"
                onClick={() => {
                  const resultCellsA1 = scenarioResultsInput
                    .split(/[,;\s]+/)
                    .map((s) => s.trim())
                    .filter(Boolean);
                  const ok = commandService.syncExecuteCommand(
                    GenerateScenarioSummaryCommand.id,
                    {
                      unitId,
                      sheetId: sheet.getSheetId(),
                      resultCellsA1: resultCellsA1.length > 0 ? resultCellsA1 : undefined,
                    }
                  );
                  setWhatIfStatusMsg(
                    ok ? '已生成/更新「方案摘要」对比工作表' : '生成方案摘要失败'
                  );
                }}
              >
                一键生成方案摘要表
              </button>
            </div>

            {getWorkbookScenarios(workbook).length > 0 && (
              <div
                data-testid="yudao-scenario-list"
                style={{ display: 'flex', flexDirection: 'column', gap: 3 }}
              >
                {getWorkbookScenarios(workbook).map((sc) => (
                  <div
                    key={sc.id}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: 4,
                      padding: '4px 6px',
                      borderRadius: 5,
                      background: '#FFFFFF',
                      border: '1px solid #E2E8F0',
                      fontSize: 10.5,
                    }}
                  >
                    <div style={{ minWidth: 0, flex: 1 }}>
                      <div style={{ fontWeight: 600, color: '#1E293B' }}>{sc.name}</div>
                      <div style={{ color: '#64748B', fontSize: 10 }}>
                        {sc.changingCells
                          .map((c) => `${c.cellA1}=${String(c.value)}`)
                          .join(', ')}
                      </div>
                    </div>
                    <div style={{ display: 'flex', gap: 3 }}>
                      <button
                        data-testid={`yudao-scenario-apply-${sc.id}`}
                        type="button"
                        className="yudao-sheet-btn is-soft-primary"
                        style={{ padding: '1px 6px', fontSize: 10 }}
                        onClick={() => {
                          const ok = commandService.syncExecuteCommand(
                            ApplySheetScenarioCommand.id,
                            {
                              unitId,
                              scenarioId: sc.id,
                            }
                          );
                          if (ok) {
                            setWhatIfStatusMsg(`已切换应用方案「${sc.name}」`);
                          }
                        }}
                      >
                        切换
                      </button>
                      <button
                        data-testid={`yudao-scenario-delete-${sc.id}`}
                        type="button"
                        className="yudao-sheet-btn"
                        style={{ padding: '1px 5px', fontSize: 10 }}
                        onClick={() => {
                          commandService.syncExecuteCommand(DeleteSheetScenarioCommand.id, {
                            unitId,
                            scenarioId: sc.id,
                          });
                          setWhatIfStatusMsg(`已删除方案「${sc.name}」`);
                        }}
                      >
                        删除
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}

            {/* 1-Var / 2-Var Sensitivity Data Table */}
            <div
              style={{
                borderTop: '1px dashed #CBD5E1',
                paddingTop: 5,
                display: 'flex',
                flexDirection: 'column',
                gap: 5,
              }}
            >
              <div
                className="yudao-sheet-segmented"
                style={{ gridTemplateColumns: '1fr 1fr' }}
              >
                <button
                  data-testid="yudao-datatable-mode-1var"
                  type="button"
                  className={`yudao-sheet-segmented-item ${whatIfMode === '1var' ? 'is-active' : ''}`}
                  style={{ padding: '3px 4px', fontSize: 10.5 }}
                  onClick={() => setWhatIfMode('1var')}
                >
                  单变量模拟运算表
                </button>
                <button
                  data-testid="yudao-datatable-mode-2var"
                  type="button"
                  className={`yudao-sheet-segmented-item ${whatIfMode === '2var' ? 'is-active' : ''}`}
                  style={{ padding: '3px 4px', fontSize: 10.5 }}
                  onClick={() => setWhatIfMode('2var')}
                >
                  双变量交叉模拟表
                </button>
              </div>

              {whatIfMode === '1var' ? (
                <>
                  <div style={{ display: 'grid', gridTemplateColumns: '0.9fr 1.4fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>输入变量格</span>
                      <input
                        data-testid="yudao-dt-input-cell"
                        type="text"
                        value={dtInputCell}
                        onChange={(e) => setDtInputCell(e.target.value)}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>候选输入序列 (逗号分隔)</span>
                      <input
                        data-testid="yudao-dt-input-values"
                        type="text"
                        value={dtInputValues}
                        onChange={(e) => setDtInputValues(e.target.value)}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>目标公式格 (可多个)</span>
                      <input
                        data-testid="yudao-dt-formula-cells"
                        type="text"
                        value={dtFormulaCells}
                        onChange={(e) => setDtFormulaCells(e.target.value)}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>输出左上角 (可选)</span>
                      <input
                        data-testid="yudao-dt-output-cell"
                        type="text"
                        placeholder="如 H2"
                        value={dtOutputTopLeft}
                        onChange={(e) => setDtOutputTopLeft(e.target.value)}
                      />
                    </label>
                  </div>
                </>
              ) : (
                <>
                  <div style={{ display: 'grid', gridTemplateColumns: '0.9fr 1.4fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>行变量格</span>
                      <input
                        data-testid="yudao-dt-row-input-cell"
                        type="text"
                        value={dtInputCell}
                        onChange={(e) => setDtInputCell(e.target.value)}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>行候选值 (逗号分隔)</span>
                      <input
                        data-testid="yudao-dt-row-values"
                        type="text"
                        value={dtInputValues}
                        onChange={(e) => setDtInputValues(e.target.value)}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '0.9fr 1.4fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>列变量格</span>
                      <input
                        data-testid="yudao-dt-col-input-cell"
                        type="text"
                        value={dtColInputCell}
                        onChange={(e) => setDtColInputCell(e.target.value)}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>列候选值 (逗号分隔)</span>
                      <input
                        data-testid="yudao-dt-col-values"
                        type="text"
                        value={dtColValues}
                        onChange={(e) => setDtColValues(e.target.value)}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>目标公式格</span>
                      <input
                        data-testid="yudao-dt-target-formula"
                        type="text"
                        value={dtFormulaCells}
                        onChange={(e) => setDtFormulaCells(e.target.value)}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>输出左上角 (可选)</span>
                      <input
                        data-testid="yudao-dt-output-cell"
                        type="text"
                        placeholder="如 H2"
                        value={dtOutputTopLeft}
                        onChange={(e) => setDtOutputTopLeft(e.target.value)}
                      />
                    </label>
                  </div>
                </>
              )}

              <button
                data-testid="yudao-datatable-run-btn"
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                onClick={() => {
                  const parseCandidateValues = (raw: string): Array<number | string> =>
                    raw
                      .split(/[,;]+/)
                      .map((s) => s.trim())
                      .filter(Boolean)
                      .map((tok) => {
                        const n = Number(tok);
                        return Number.isFinite(n) ? n : tok;
                      });

                  if (whatIfMode === '1var') {
                    const inputVals = parseCandidateValues(dtInputValues);
                    const fCells = dtFormulaCells
                      .split(/[,;\s]+/)
                      .map((s) => s.trim())
                      .filter(Boolean);
                    commandService.syncExecuteCommand(RunSheetDataTableCommand.id, {
                      unitId,
                      mode: '1var',
                      sheetId: sheet.getSheetId(),
                      inputCellA1: dtInputCell.trim(),
                      inputValues: inputVals,
                      formulaCellsA1: fCells,
                      outputTopLeftA1: dtOutputTopLeft.trim() || undefined,
                      onResult: (res: IOneVariableDataTableResult) => {
                        setWhatIfStatusMsg(
                          `单变量模拟完成 (${res.matrix.length}×${res.formulaCellsA1.length})${res.outputRangeA1 ? ` -> 已写入 ${res.outputRangeA1}` : ''}: ${res.matrix.map((r) => `[${r.join(', ')}]`).join(' ')}`
                        );
                      },
                    });
                  } else {
                    const rVals = parseCandidateValues(dtInputValues);
                    const cVals = parseCandidateValues(dtColValues);
                    const targetF =
                      dtFormulaCells
                        .split(/[,;\s]+/)
                        .map((s) => s.trim())
                        .filter(Boolean)[0] ?? 'F10';
                    commandService.syncExecuteCommand(RunSheetDataTableCommand.id, {
                      unitId,
                      mode: '2var',
                      sheetId: sheet.getSheetId(),
                      rowInputCellA1: dtInputCell.trim(),
                      colInputCellA1: dtColInputCell.trim(),
                      rowValues: rVals,
                      colValues: cVals,
                      targetFormulaA1: targetF,
                      outputTopLeftA1: dtOutputTopLeft.trim() || undefined,
                      onResult: (res: ITwoVariableDataTableResult) => {
                        setWhatIfStatusMsg(
                          `双变量模拟完成 (${res.colValues.length}×${res.rowValues.length})${res.outputRangeA1 ? ` -> 已写入 ${res.outputRangeA1}` : ''}: ${res.matrix.map((r) => `[${r.join(', ')}]`).join(' ')}`
                        );
                      },
                    });
                  }
                }}
              >
                计算并输出模拟运算表
              </button>
            </div>

            {whatIfStatusMsg && (
              <div
                data-testid="yudao-whatif-status"
                style={{
                  fontSize: 10.5,
                  padding: '4px 6px',
                  borderRadius: 5,
                  background: '#EEF2FF',
                  border: '1px solid #C7D2FE',
                  color: '#1E1B4B',
                  lineHeight: 1.35,
                  wordBreak: 'break-all',
                }}
              >
                {whatIfStatusMsg}
              </div>
            )}
          </div>
        </div>
      )}

      {/* SubTab 4: Online Data Fill (20 Widgets + Chinese Presets), Dynamic Rows, Protection & Drill-down */}
      {features.datasetBinding && activeSubTab === 'fill' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">在线数据填报 & 区域保护</div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(cellMeta.fillConfig?.editable)}
              onChange={(e) => {
                if (!e.target.checked) {
                  patchCellMeta({ fillConfig: undefined });
                } else {
                  patchCellMeta({
                    fillConfig: {
                      editable: true,
                      fieldKey: `field_${activeRef.toLowerCase()}`,
                      widget: 'text',
                      required: true,
                    },
                  });
                }
              }}
            />
            <span>允许填报回写 {activeRef}（右上角显示填报角标）</span>
          </label>

          {cellMeta.fillConfig?.editable && (
            <>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>回写字段名 (fieldKey)</span>
                  <input
                    type="text"
                    value={cellMeta.fillConfig.fieldKey}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: { ...cellMeta.fillConfig!, fieldKey: e.target.value },
                      })
                    }
                  />
                </label>
                <label className="yudao-sheet-field-row">
                  <span>控件类型 (20 种填报组件)</span>
                  <select
                    value={cellMeta.fillConfig.widget}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: {
                          ...cellMeta.fillConfig!,
                          widget: e.target.value as SheetFillWidgetType,
                        },
                      })
                    }
                  >
                    <option value="text">单行文本 (text)</option>
                    <option value="textarea">多行文本 (textarea)</option>
                    <option value="number">数值输入 (number)</option>
                    <option value="money">千分位金额 (money)</option>
                    <option value="date">日期选择 (date)</option>
                    <option value="datetime">日期时间 (datetime)</option>
                    <option value="time">时间选择 (time)</option>
                    <option value="select">下拉字典枚举 (select)</option>
                    <option value="checkboxGroup">多选框组 (checkboxGroup)</option>
                    <option value="radio">单选按钮组 (radio)</option>
                    <option value="switch">布尔开关 (switch)</option>
                    <option value="cascader">省市区级联 (cascader)</option>
                    <option value="treeSelect">树形选择器 (treeSelect)</option>
                    <option value="userPicker">人员选择器 (userPicker)</option>
                    <option value="deptPicker">部门选择器 (deptPicker)</option>
                    <option value="rolePicker">角色选择器 (rolePicker)</option>
                    <option value="location">地理定位坐标 (location)</option>
                    <option value="imageUpload">图片上传 (imageUpload)</option>
                    <option value="fileUpload">附件上传 (fileUpload)</option>
                    <option value="color">颜色选择器 (color)</option>
                  </select>
                </label>
              </div>

              <label className="yudao-sheet-field-row">
                <span>内置中国业务校验规则 (validatorPreset)</span>
                <select
                  value={cellMeta.fillConfig.validatorPreset ?? 'none'}
                  onChange={(e) =>
                    patchCellMeta({
                      fillConfig: {
                        ...cellMeta.fillConfig!,
                        validatorPreset:
                          e.target.value === 'none'
                            ? undefined
                            : (e.target.value as SheetValidatorPreset),
                      },
                    })
                  }
                >
                  <option value="none">无预设正则校验</option>
                  <option value="idCard">身份证号（18位校验位 idCard）</option>
                  <option value="mobile">手机号码（11位大陆号 mobile）</option>
                  <option value="creditCode">统一社会信用代码（18位 creditCode）</option>
                  <option value="plateNumber">机动车车牌号（蓝牌/新能源绿牌 plateNumber）</option>
                  <option value="email">电子邮箱（email）</option>
                  <option value="postalCode">邮政编码（6位 postalCode）</option>
                </select>
              </label>

              <div style={{ display: 'flex', gap: 12 }}>
                <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(cellMeta.fillConfig.required)}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: { ...cellMeta.fillConfig!, required: e.target.checked },
                      })
                    }
                  />
                  <span>必填校验</span>
                </label>
                <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(cellMeta.fillConfig.unique || cellMeta.fillConfig.checkUnique)}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: {
                          ...cellMeta.fillConfig!,
                          unique: e.target.checked || undefined,
                        },
                      })
                    }
                  />
                  <span>唯一性校验 (unique)</span>
                </label>
              </div>
            </>
          )}

          {/* Dynamic Fill Row Actions: Insert Row / Delete Row / Import Excel */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1.3fr', gap: 4 }}>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const ok = commandService.syncExecuteCommand(InsertSheetFillRowCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  afterRowIndex: activeRow,
                });
                setFillResultOk(ok);
                setFillResultMsg(
                  ok ? '已在当前行下方克隆插入明细填报行（支持撤销）' : '未检测到可克隆的填报模板行'
                );
              }}
            >
              + 插入行
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const ok = commandService.syncExecuteCommand(DeleteSheetFillRowCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  rowIndex: activeRow,
                });
                setFillResultOk(ok);
                setFillResultMsg(
                  ok ? `已删除第 ${activeRow + 1} 行并记录变更集` : '当前行无法删除'
                );
              }}
            >
              删除行
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={handleImportExcelToFill}
            >
              Excel 导入回填
            </button>
          </div>

          <button
            type="button"
            className="yudao-sheet-btn is-soft-primary"
            onClick={async () => {
              const snap = workbook.save();
              const res = await validateSheetFillFormAsync(snap, ioService);
              if (!res.valid) {
                setFillResultOk(false);
                setFillResultMsg(`校验未通过：${res.errors.map((e) => e.message).join('；')}`);
                return;
              }
              const cs = extractSheetFillChangeset(snap);
              const beforeRes = await ioService.checkBeforeSubmit(cs);
              if (!beforeRes.allow) {
                setFillResultOk(false);
                setFillResultMsg(beforeRes.message || '提交被前置拦截钩子 (onBeforeSubmit) 阻止');
                return;
              }
              const payload = extractSheetFillValues(snap);
              await ioService.submitFillData(payload);
              setFillResultOk(true);
              setFillResultMsg(
                `校验通过：单值 ${Object.keys(payload.fields).length} 项 · 变更集(增${cs.inserted.length}/改${cs.updated.length}/删${cs.deleted.length})`
              );
            }}
          >
            校验全表填报项并提取入库数据
          </button>

          {fillResultMsg && (
            <div
              style={{
                fontSize: 11,
                padding: '6px 8px',
                borderRadius: 6,
                background: fillResultOk ? '#F3F5FF' : '#FEF2F2',
                border: `1px solid ${fillResultOk ? '#D2DAFA' : '#FECACA'}`,
                color: fillResultOk ? '#2C53F1' : '#B91C1C',
                lineHeight: 1.45,
              }}
            >
              {fillResultMsg}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          {/* Sheet & Range Edit Protection Lock */}
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontWeight: 600 }}>
            <input
              type="checkbox"
              checked={Boolean(protectionCfg?.enabled)}
              onChange={(e) => {
                templateService.setSheetProtection(unitId, {
                  enabled: e.target.checked,
                  lockedSheet: true,
                  editableRanges: protectionCfg?.editableRanges?.length
                    ? protectionCfg.editableRanges
                    : [`${activeRef}:${activeRef}`],
                });
              }}
            />
            <span>区域保护（锁定非填报区域禁止修改）</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontWeight: 600 }}>
            <input
              type="checkbox"
              checked={Boolean(metadata.workbookStructureLocked)}
              onChange={(e) => {
                commandService.syncExecuteCommand(SetWorkbookStructureLockCommand.id, {
                  unitId,
                  locked: e.target.checked,
                });
              }}
            />
            <span>工作簿结构锁定（禁止增删/重命名/移动工作表）</span>
          </label>

          {protectionCfg?.enabled && (
            <label className="yudao-sheet-field-row">
              <span>允许编辑区间（逗号分隔，如 B6:E20, C3）</span>
              <input
                type="text"
                placeholder="如 B6:E20, F2"
                value={(protectionCfg.editableRanges ?? []).join(', ')}
                onChange={(e) =>
                  templateService.setSheetProtection(unitId, {
                    ...protectionCfg,
                    editableRanges: e.target.value
                      .split(',')
                      .map((s) => s.trim())
                      .filter(Boolean),
                  })
                }
              />
            </label>
          )}

          {protWarn && protWarn.unitId === unitId && (
            <div
              style={{
                fontSize: 10.5,
                padding: '5px 7px',
                borderRadius: 5,
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
                color: '#4E5565',
              }}
            >
              {protWarn.message}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <label className="yudao-sheet-field-row">
            <span>单元格点击钻取 / 图表联动（左下蓝标）</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 96 }}
                value={cellMeta.drillDown?.mode ?? 'none'}
                onChange={(e) => {
                  const m = e.target.value;
                  if (m === 'none') {
                    patchCellMeta({ drillDown: undefined });
                  } else {
                    patchCellMeta({
                      drillDown: {
                        mode: m as 'report' | 'url' | 'chart',
                        target:
                          m === 'chart'
                            ? charts[0]?.id || 'chart-1'
                            : m === 'url'
                              ? 'https://iocoder.cn?q={value}'
                              : 'RPT_ORDER_DETAIL',
                      },
                    });
                  }
                }}
              >
                <option value="none">无钻取</option>
                <option value="chart">联动图表</option>
                <option value="report">子报表</option>
                <option value="url">外部链接</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                disabled={!cellMeta.drillDown}
                placeholder="目标报表编码 / 图表ID / URL"
                value={cellMeta.drillDown?.target ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    drillDown: {
                      mode: cellMeta.drillDown?.mode ?? 'report',
                      target: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>
        </div>
      )}

      {/* Compact AI Copilot Helper Box */}
      {features.aiCopilot && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>AI 助手（公式与智能建表）</span>
            <span
              style={{
                fontSize: 10,
                fontWeight: 500,
                padding: '1px 6px',
                borderRadius: 999,
                background: '#EEEFF1',
                color: '#4E5565',
              }}
            >
              离线规则 + SPI
            </span>
          </div>
          <input
            type="text"
            style={{
              width: '100%',
              boxSizing: 'border-box',
              fontSize: 11.5,
              padding: '5px 7px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
              outline: 'none',
            }}
            placeholder="如：按部门分组统计金额求和并加人民币大写"
            value={aiPrompt}
            onChange={(e) => setAiPrompt(e.target.value)}
          />
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
            <button type="button" className="yudao-sheet-btn" onClick={handleGenerateAiFormula}>
              生成公式
            </button>
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={handleGenerateAiTemplate}
            >
              智能建表
            </button>
          </div>
          {aiStatusMsg && (
            <div style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.35 }}>{aiStatusMsg}</div>
          )}
        </div>
      )}

      {/* Print & Pre-printed Overlay Section */}
      {features.printTemplate && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">套打纸张 · 缩放 · 水印 · 页码</div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>纸张与针式票据预设</span>
              <select
                value={printCfg.paperOrientation ?? 'A4_LANDSCAPE'}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    paperOrientation: e.target.value as SheetPrintPaperPreset,
                  })
                }
              >
                <option value="A4_LANDSCAPE">A4 横向</option>
                <option value="A4_PORTRAIT">A4 纵向</option>
                <option value="A3_LANDSCAPE">A3 横向</option>
                <option value="INVOICE_240_140">240×140mm 二等分</option>
                <option value="INVOICE_240_93">240×93mm 三等分</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>打印缩放模式</span>
              <select
                value={printCfg.scaleMode ?? 'all'}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    scaleMode: e.target.value as SheetPrintScaleMode,
                  })
                }
              >
                <option value="all">标准分页</option>
                <option value="fitWidth">适应页宽</option>
                <option value="fitSinglePage">缩至一页</option>
                <option value="currentPage">当前页</option>
              </select>
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>打印输出范围 (printScope)</span>
              <select
                value={printCfg.printScope ?? 'activeSheet'}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    printScope: e.target.value as ISheetPrintConfig['printScope'],
                  })
                }
              >
                <option value="activeSheet">当前工作表</option>
                <option value="allSheets">全部可见工作表</option>
                <option value="selection">仅选区范围</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>XLSX 分表行数上限</span>
              <input
                type="number"
                min={0}
                placeholder="0 不分表"
                value={printCfg.maxRowsPerSheet ?? 0}
                onChange={(e) => {
                  const n = Number(e.target.value);
                  templateService.patchPrintConfig(unitId, {
                    maxRowsPerSheet: n > 0 ? n : undefined,
                  });
                }}
              />
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>重复表头行 (thead)</span>
              <input
                type="number"
                min={0}
                max={20}
                value={printCfg.repeatHeaderRow ?? 5}
                onChange={(e) => {
                  const n = Number(e.target.value);
                  templateService.patchPrintConfig(unitId, {
                    repeatHeaderRow: n > 0 ? n : null,
                  });
                }}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>防伪斜向水印文字</span>
              <input
                type="text"
                placeholder="如：内部资料"
                value={printCfg.watermarkText ?? ''}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    watermarkText: e.target.value,
                  })
                }
              />
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>图片水印 URL (可选)</span>
              <input
                type="text"
                placeholder="data:image/... 或 URL"
                value={printCfg.watermarkImageUrl ?? ''}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    watermarkImageUrl: e.target.value,
                  })
                }
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>固定背景图 URL (可选)</span>
              <input
                type="text"
                placeholder="背景纹理/红头底图 URL"
                value={printCfg.backgroundImageUrl ?? ''}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    backgroundImageUrl: e.target.value,
                  })
                }
              />
            </label>
          </div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(printCfg.repeatFreezeInPrint)}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  repeatFreezeInPrint: e.target.checked,
                })
              }
            />
            <span>自动将冻结首行作为跨页重复表头 (repeatFreezeInPrint)</span>
          </label>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>分栏折行报表（价目/清册）</span>
              <select
                value={printCfg.multiColumnCount ?? 1}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    multiColumnCount: Number(e.target.value) as 1 | 2 | 3 | 4,
                  })
                }
              >
                <option value={1}>1 栏（标准通栏）</option>
                <option value={2}>2 栏左右并排折行</option>
                <option value={3}>3 栏紧凑清单折行</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>每栏折行行数</span>
              <input
                type="number"
                min={5}
                max={100}
                disabled={!printCfg.multiColumnCount || printCfg.multiColumnCount <= 1}
                value={printCfg.multiColumnRowsPerCol ?? 25}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    multiColumnRowsPerCol: Math.max(5, Number(e.target.value) || 25),
                  })
                }
              />
            </label>
          </div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(printCfg.pinFooterToBottom)}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  pinFooterToBottom: e.target.checked,
                  repeatFooterRows:
                    e.target.checked && !printCfg.repeatFooterRows ? 1 : printCfg.repeatFooterRows,
                })
              }
            />
            <span>尾行签字栏贴底固定打印 (pinFooterToBottom)</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(printCfg.pageBreakAfterGroup)}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  pageBreakAfterGroup: e.target.checked,
                })
              }
            />
            <span>按一级纵向分组自动换页 (pageBreakAfterGroup)</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={printCfg.showPageNumbers !== false}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  showPageNumbers: e.target.checked,
                })
              }
            />
            <span>打印页脚显示页码 (Page X / Total)</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={printCfg.showPageBreakLines !== false}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  showPageBreakLines: e.target.checked,
                })
              }
            />
            <span>画布实时显示绿色打印分页边界虚线</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(printCfg.wordFormStyle)}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  wordFormStyle: e.target.checked,
                })
              }
            />
            <span>类 Word 文书无边框打印模式</span>
          </label>

          <button
            type="button"
            className="yudao-sheet-btn is-soft-primary"
            onClick={() =>
              commandService.syncExecuteCommand(OpenSheetModalOperation.id, { tab: 'print' })
            }
          >
            打开套打与分页打印预览
          </button>
        </div>
      )}

      {/* Independent Filter Views (Collaborator-Isolated customSheetViews) */}
      <div className="yudao-sheet-section" data-testid="yudao-filter-view-card">
        <div className="yudao-sheet-section-title">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path
                d="M2.2 3h11.6L9.3 8.1v4.9l-2.6-1.3V8.1L2.2 3Z"
                stroke="#2C53F1"
                strokeWidth="1.4"
                strokeLinejoin="round"
              />
            </svg>
            <span>{t('yudaoSheets.inspector.filterViewSectionTitle')}</span>
          </span>
          <span
            data-testid="yudao-fv-count-badge"
            style={{
              fontSize: 10,
              fontWeight: 500,
              padding: '1px 6px',
              borderRadius: 999,
              background: activeFilterViewId ? '#ECFDF5' : '#F3F5FF',
              color: activeFilterViewId ? '#059669' : '#2C53F1',
            }}
          >
            {activeFilterViewId
              ? `${sheetFilterViews.find((v) => v.id === activeFilterViewId)?.name ?? 'Active'}`
              : `${sheetFilterViews.length}`}
          </span>
        </div>

        <div style={{ display: 'flex', gap: 4 }}>
          <select
            data-testid="yudao-fv-active-select"
            style={{
              flex: 1,
              minWidth: 0,
              fontSize: 11.5,
              padding: '4px 6px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
            }}
            value={activeFilterViewId}
            onChange={(e) => {
              const nextId = e.target.value || null;
              commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
                unitId,
                sheetId: currentSheetId,
                viewId: nextId,
              });
              const picked = nextId ? sheetFilterViews.find((v) => v.id === nextId) : undefined;
              if (picked) {
                setFvRenameInput(picked.name);
                setFvStatusMsg(`已切换筛选视图「${picked.name}」(${picked.range})`);
              } else {
                setFvStatusMsg('已退出独立筛选视图，恢复默认视图');
              }
            }}
          >
            <option value="">{t('yudaoSheets.inspector.filterViewDefaultLabel')}</option>
            {sheetFilterViews.map((fv) => (
              <option key={fv.id} value={fv.id}>
                {fv.name} ({fv.range})
              </option>
            ))}
          </select>
          {activeFilterViewId && (
            <button
              data-testid="yudao-fv-exit-btn"
              type="button"
              className="yudao-sheet-btn"
              style={{ padding: '3px 7px', fontSize: 10.5 }}
              onClick={() => {
                commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
                  unitId,
                  sheetId: currentSheetId,
                  viewId: null,
                });
                setFvStatusMsg('已退出独立筛选视图，恢复默认视图');
              }}
            >
              {t('yudaoSheets.inspector.filterViewExitBtn')}
            </button>
          )}
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.9fr auto', gap: 4 }}>
          <input
            data-testid="yudao-fv-name-input"
            type="text"
            style={{
              minWidth: 0,
              fontSize: 11.5,
              padding: '4px 6px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
            }}
            placeholder={t('yudaoSheets.inspector.filterViewNamePlaceholder')}
            value={fvNameInput}
            onChange={(e) => setFvNameInput(e.target.value)}
          />
          <input
            data-testid="yudao-fv-range-input"
            type="text"
            style={{
              minWidth: 0,
              fontSize: 11.5,
              padding: '4px 6px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
            }}
            placeholder="A1:D20"
            value={fvRangeInput || defaultSelectionOrSheetRangeA1}
            onChange={(e) => setFvRangeInput(e.target.value)}
          />
          <button
            data-testid="yudao-fv-create-btn"
            type="button"
            className="yudao-sheet-btn is-soft-primary"
            style={{ padding: '4px 7px', fontSize: 11 }}
            onClick={() => {
              const newId = `fv_${generateRandomId(6)}`;
              const cleanName =
                fvNameInput.trim() || `筛选视图 ${sheetFilterViews.length + 1}`;
              const parsedR = parseA1Range(effectiveFvRangeA1.replace(/^.*!/, ''));
              const normRange = parsedR
                ? `${cellCoordsToA1(parsedR.startRow, parsedR.startColumn)}:${cellCoordsToA1(parsedR.endRow, parsedR.endColumn)}`
                : effectiveFvRangeA1;
              const newView: ISheetFilterView = {
                id: newId,
                name: cleanName,
                sheetId: currentSheetId,
                range: normRange,
                criteriaByCol: {},
                isActive: true,
              };
              commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
                unitId,
                view: newView,
              });
              commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
                unitId,
                sheetId: currentSheetId,
                viewId: newId,
              });
              setFvNameInput('');
              setFvRenameInput(cleanName);
              setFvRuleCol(parsedR?.startColumn ?? 0);
              setFvStatusMsg(`已创建并激活筛选视图「${cleanName}」(${normRange})`);
            }}
          >
            {t('yudaoSheets.inspector.filterViewCreateBtn')}
          </button>
        </div>

        {sheetFilterViews.length === 0 ? (
          <div style={{ fontSize: 10.5, color: '#7D8698', lineHeight: 1.4 }}>
            {t('yudaoSheets.inspector.filterViewEmptyHint')}
          </div>
        ) : (
          activeFilterViewObj && (
            <div
              data-testid="yudao-fv-editor"
              style={{
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
                borderRadius: 6,
                padding: '6px 8px',
                display: 'flex',
                flexDirection: 'column',
                gap: 5,
              }}
            >
              <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                <input
                  data-testid="yudao-fv-rename-input"
                  type="text"
                  style={{
                    flex: 1,
                    minWidth: 0,
                    fontSize: 11,
                    padding: '3px 6px',
                    borderRadius: 5,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                    color: '#1B1C1F',
                  }}
                  value={fvRenameInput || activeFilterViewObj.name}
                  onChange={(e) => setFvRenameInput(e.target.value)}
                />
                <button
                  data-testid="yudao-fv-rename-btn"
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '2px 6px', fontSize: 10.5 }}
                  onClick={() => {
                    const nextName = (fvRenameInput || activeFilterViewObj.name).trim();
                    if (!nextName) return;
                    commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
                      unitId,
                      view: { ...activeFilterViewObj, name: nextName },
                    });
                    setFvStatusMsg(`已将筛选视图重命名为「${nextName}」`);
                  }}
                >
                  {t('yudaoSheets.inspector.filterViewRenameBtn')}
                </button>
                <button
                  data-testid="yudao-fv-delete-btn"
                  type="button"
                  className="yudao-sheet-btn"
                  style={{
                    padding: '2px 6px',
                    fontSize: 10.5,
                    color: '#DC2626',
                    borderColor: '#FECACA',
                  }}
                  onClick={() => {
                    const removedName = activeFilterViewObj.name;
                    commandService.syncExecuteCommand(RemoveSheetFilterViewCommand.id, {
                      unitId,
                      viewId: activeFilterViewObj.id,
                    });
                    setFvRenameInput('');
                    setFvStatusMsg(`已删除筛选视图「${removedName}」`);
                  }}
                >
                  {t('yudaoSheets.inspector.filterViewDeleteBtn')}
                </button>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 0.9fr', gap: 4 }}>
                <select
                  data-testid="yudao-fv-col-select"
                  style={{
                    fontSize: 11,
                    padding: '3px 4px',
                    borderRadius: 5,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                  }}
                  value={
                    fvColumns.some((c) => c.colIndex === fvRuleCol)
                      ? fvRuleCol
                      : (fvColumns[0]?.colIndex ?? 0)
                  }
                  onChange={(e) => setFvRuleCol(Number(e.target.value))}
                >
                  {fvColumns.map((col) => (
                    <option key={col.colIndex} value={col.colIndex}>
                      {col.label}
                    </option>
                  ))}
                </select>
                <select
                  data-testid="yudao-fv-op-select"
                  style={{
                    fontSize: 11,
                    padding: '3px 4px',
                    borderRadius: 5,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                  }}
                  value={fvRuleOp}
                  onChange={(e) => setFvRuleOp(e.target.value as any)}
                >
                  <option value="in">值集合 (in)</option>
                  <option value="contains">包含 (contains)</option>
                  <option value="==">等于 (==)</option>
                  <option value="!=">不等于 (!=)</option>
                  <option value=">">大于 (&gt;)</option>
                  <option value=">=">大于等于 (&gt;=)</option>
                  <option value="<">小于 (&lt;)</option>
                  <option value="<=">小于等于 (&lt;=)</option>
                </select>
                <select
                  data-testid="yudao-fv-sort-select"
                  style={{
                    fontSize: 11,
                    padding: '3px 4px',
                    borderRadius: 5,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                  }}
                  value={fvSortOrder}
                  onChange={(e) => setFvSortOrder(e.target.value as 'none' | 'asc' | 'desc')}
                >
                  <option value="none">不排序</option>
                  <option value="asc">升序 A-Z</option>
                  <option value="desc">降序 Z-A</option>
                </select>
              </div>

              <div style={{ display: 'flex', gap: 4 }}>
                <input
                  data-testid="yudao-fv-val-input"
                  type="text"
                  style={{
                    flex: 1,
                    minWidth: 0,
                    fontSize: 11,
                    padding: '3px 6px',
                    borderRadius: 5,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                  }}
                  placeholder={t('yudaoSheets.inspector.filterViewValuePlaceholder')}
                  value={fvRuleVal}
                  onChange={(e) => setFvRuleVal(e.target.value)}
                />
                <button
                  data-testid="yudao-fv-apply-rule-btn"
                  type="button"
                  className="yudao-sheet-btn is-soft-primary"
                  style={{ padding: '3px 7px', fontSize: 10.5 }}
                  onClick={() => {
                    const targetCol = fvColumns.some((c) => c.colIndex === fvRuleCol)
                      ? fvRuleCol
                      : (fvColumns[0]?.colIndex ?? 0);
                    const nextCriteria: Record<
                      number,
                      ISheetFilterCriterion | Array<string | number>
                    > = {
                      ...(activeFilterViewObj.criteriaByCol ?? {}),
                    };
                    const trimmedVal = fvRuleVal.trim();
                    if (trimmedVal) {
                      if (fvRuleOp === 'in') {
                        const vals = trimmedVal
                          .split(',')
                          .map((s) => s.trim())
                          .filter(Boolean);
                        nextCriteria[targetCol] = { values: vals };
                      } else {
                        const asNum = Number(trimmedVal);
                        const parsedThreshold =
                          Number.isFinite(asNum) && fvRuleOp !== 'contains'
                            ? asNum
                            : trimmedVal;
                        nextCriteria[targetCol] = {
                          operator: fvRuleOp,
                          threshold: parsedThreshold,
                          value: parsedThreshold,
                        };
                      }
                    }
                    const nextSort =
                      fvSortOrder === 'none'
                        ? activeFilterViewObj.sortSpec
                        : {
                            colIndex: targetCol,
                            order: fvSortOrder,
                            ascending: fvSortOrder === 'asc',
                          };
                    const updatedView: ISheetFilterView = {
                      ...activeFilterViewObj,
                      criteriaByCol: nextCriteria,
                      ...(nextSort ? { sortSpec: nextSort } : {}),
                    };
                    commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
                      unitId,
                      view: updatedView,
                    });
                    commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
                      unitId,
                      sheetId: currentSheetId,
                      viewId: updatedView.id,
                    });
                    setFvStatusMsg(
                      `已更新视图「${updatedView.name}」列 ${colIndexToLetter(targetCol)} 筛选/排序条件`
                    );
                  }}
                >
                  {t('yudaoSheets.inspector.filterViewApplyRuleBtn')}
                </button>
                <button
                  data-testid="yudao-fv-clear-rule-btn"
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '3px 6px', fontSize: 10.5 }}
                  onClick={() => {
                    const cleared: ISheetFilterView = {
                      ...activeFilterViewObj,
                      criteriaByCol: {},
                    };
                    delete cleared.sortSpec;
                    commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
                      unitId,
                      view: cleared,
                    });
                    if (activeFilterViewId === cleared.id) {
                      commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
                        unitId,
                        sheetId: currentSheetId,
                        viewId: cleared.id,
                      });
                    }
                    setFvRuleVal('');
                    setFvSortOrder('none');
                    setFvStatusMsg(`已清空视图「${cleared.name}」的全部筛选与排序条件`);
                  }}
                >
                  {t('yudaoSheets.inspector.filterViewClearRuleBtn')}
                </button>
              </div>
            </div>
          )
        )}

        {fvStatusMsg && (
          <div
            data-testid="yudao-fv-status"
            style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.35 }}
          >
            {fvStatusMsg}
          </div>
        )}
      </div>

      {/* Data Preprocess & Text to Columns (Split / Deduplicate / Trim Whitespace) */}
      <div className="yudao-sheet-section" data-testid="yudao-preprocess-card">
        <div className="yudao-sheet-section-title">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <rect
                x="2"
                y="2.5"
                width="12"
                height="11"
                rx="1.5"
                stroke="#2C53F1"
                strokeWidth="1.3"
              />
              <path d="M8 2.5v11M2 7.8h12" stroke="#2C53F1" strokeWidth="1.2" />
            </svg>
            <span>{t('yudaoSheets.inspector.preprocessSectionTitle')}</span>
          </span>
          <span style={{ fontSize: 10.5, fontWeight: 400, color: '#7D8698' }}>
            {effectivePreprocessRangeA1}
          </span>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1.2fr', gap: 4 }}>
          <label className="yudao-sheet-field-row">
            <span>{t('yudaoSheets.inspector.preprocessRangeLabel')}</span>
            <input
              data-testid="yudao-preprocess-range-input"
              type="text"
              placeholder="A1:C20"
              value={preprocessRangeInput || defaultSelectionOrSheetRangeA1}
              onChange={(e) => setPreprocessRangeInput(e.target.value)}
            />
          </label>
          <label className="yudao-sheet-field-row">
            <span>{t('yudaoSheets.inspector.preprocessDelimiterLabel')}</span>
            <select
              data-testid="yudao-preprocess-delimiter-select"
              value={preprocessDelimPreset}
              onChange={(e) =>
                setPreprocessDelimPreset(
                  e.target.value as
                    | 'comma'
                    | 'tab'
                    | 'semicolon'
                    | 'space'
                    | 'pipe'
                    | 'custom'
                )
              }
            >
              <option value="comma">{t('yudaoSheets.inspector.preprocessDelimComma')}</option>
              <option value="tab">{t('yudaoSheets.inspector.preprocessDelimTab')}</option>
              <option value="semicolon">
                {t('yudaoSheets.inspector.preprocessDelimSemicolon')}
              </option>
              <option value="space">{t('yudaoSheets.inspector.preprocessDelimSpace')}</option>
              <option value="pipe">{t('yudaoSheets.inspector.preprocessDelimPipe')}</option>
              <option value="custom">{t('yudaoSheets.inspector.preprocessDelimCustom')}</option>
            </select>
          </label>
        </div>

        {preprocessDelimPreset === 'custom' && (
          <input
            data-testid="yudao-preprocess-custom-delimiter"
            type="text"
            style={{
              fontSize: 11.5,
              padding: '4px 6px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
            }}
            placeholder={t('yudaoSheets.inspector.preprocessCustomPlaceholder')}
            value={preprocessCustomDelim}
            onChange={(e) => setPreprocessCustomDelim(e.target.value)}
          />
        )}

        <label
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 6,
            fontSize: 11,
            color: '#4E5565',
            cursor: 'pointer',
          }}
        >
          <input
            data-testid="yudao-preprocess-has-header"
            type="checkbox"
            checked={preprocessHasHeader}
            onChange={(e) => setPreprocessHasHeader(e.target.checked)}
          />
          <span>{t('yudaoSheets.inspector.preprocessHasHeaderLabel')}</span>
        </label>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
          <button
            data-testid="yudao-preprocess-split-btn"
            type="button"
            className="yudao-sheet-btn is-soft-primary"
            onClick={() => {
              const resolvedDelimiter =
                preprocessDelimPreset === 'comma'
                  ? ','
                  : preprocessDelimPreset === 'tab'
                    ? '\t'
                    : preprocessDelimPreset === 'semicolon'
                      ? ';'
                      : preprocessDelimPreset === 'space'
                        ? ' '
                        : preprocessDelimPreset === 'pipe'
                          ? '|'
                          : preprocessCustomDelim || ',';
              let splitCount = 0;
              commandService.syncExecuteCommand(SplitSheetTextToColumnsCommand.id, {
                unitId,
                sheetId: currentSheetId,
                rangeA1: effectivePreprocessRangeA1,
                delimiter: resolvedDelimiter,
                onResult: (n: number) => {
                  splitCount = n;
                },
              });
              setPreprocessStatusMsg(
                `分列完成 (${effectivePreprocessRangeA1})：共拆分 ${splitCount} 行文本`
              );
            }}
          >
            {t('yudaoSheets.inspector.preprocessSplitBtn')}
          </button>
          <button
            data-testid="yudao-preprocess-dedup-btn"
            type="button"
            className="yudao-sheet-btn"
            onClick={() => {
              let removedRows = 0;
              commandService.syncExecuteCommand(DeduplicateSheetRowsCommand.id, {
                unitId,
                sheetId: currentSheetId,
                rangeA1: effectivePreprocessRangeA1,
                hasHeader: preprocessHasHeader,
                onResult: (n: number) => {
                  removedRows = n;
                },
              });
              setPreprocessStatusMsg(
                `去重完成 (${effectivePreprocessRangeA1})：共移除 ${removedRows} 行重复记录`
              );
            }}
          >
            {t('yudaoSheets.inspector.preprocessDedupBtn')}
          </button>
          <button
            data-testid="yudao-preprocess-trim-btn"
            type="button"
            className="yudao-sheet-btn"
            onClick={() => {
              let trimmedCells = 0;
              commandService.syncExecuteCommand(TrimSheetRangeWhitespaceCommand.id, {
                unitId,
                sheetId: currentSheetId,
                rangeA1: effectivePreprocessRangeA1,
                onResult: (n: number) => {
                  trimmedCells = n;
                },
              });
              setPreprocessStatusMsg(
                `去空格完成 (${effectivePreprocessRangeA1})：共清理 ${trimmedCells} 个单元格空白字符`
              );
            }}
          >
            {t('yudaoSheets.inspector.preprocessTrimBtn')}
          </button>
        </div>

        {preprocessStatusMsg && (
          <div
            data-testid="yudao-preprocess-status"
            style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.35 }}
          >
            {preprocessStatusMsg}
          </div>
        )}
      </div>

      {/* Action Macro Recorder & Script Replay */}
      <div className="yudao-sheet-section" data-testid="yudao-macro-recorder-card">
        <div className="yudao-sheet-section-title">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <circle
                cx="8"
                cy="8"
                r="6"
                stroke={macroRecState.recording ? '#DC2626' : '#2C53F1'}
                strokeWidth="1.4"
              />
              {macroRecState.recording ? (
                <rect x="5.5" y="5.5" width="5" height="5" rx="1" fill="#DC2626" />
              ) : (
                <polygon points="6.5,5 11.5,8 6.5,11" fill="#2C53F1" />
              )}
            </svg>
            <span>操作宏录制与回放</span>
          </span>
          <span
            data-testid="yudao-macro-badge"
            style={{
              fontSize: 10,
              fontWeight: 500,
              padding: '1px 6px',
              borderRadius: 999,
              background: macroRecState.recording ? '#FEF2F2' : '#F3F5FF',
              color: macroRecState.recording ? '#DC2626' : '#2C53F1',
            }}
          >
            {macroRecState.recording
              ? `录制中 (${macroRecState.stepCount} 步)`
              : `${(macroService ? macroService.getMacros(unitId) : getWorkbookMacros(workbook)).length} 个宏`}
          </span>
        </div>

        <div style={{ display: 'flex', gap: 4 }}>
          <input
            data-testid="yudao-macro-name-input"
            type="text"
            style={{
              flex: 1,
              minWidth: 0,
              fontSize: 11.5,
              padding: '4px 6px',
              borderRadius: 6,
              border: '1px solid #E3E5EA',
              background: '#FFFFFF',
              color: '#1B1C1F',
              outline: 'none',
            }}
            placeholder="宏名称（如：月度报表清洗）"
            value={macroNameInput}
            onChange={(e) => setMacroNameInput(e.target.value)}
          />
          {!macroRecState.recording ? (
            <button
              data-testid="yudao-macro-start-btn"
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={() => {
                commandService.syncExecuteCommand(StartSheetMacroRecordCommand.id, {
                  unitId,
                  name: macroNameInput.trim() || undefined,
                });
                setMacroStatusMsg('已开始录制工作表操作（仅记录数据/样式/分析变更，忽略选区滚动）');
              }}
            >
              开始录制
            </button>
          ) : (
            <button
              data-testid="yudao-macro-stop-btn"
              type="button"
              className="yudao-sheet-btn"
              style={{ borderColor: '#FCA5A5', color: '#B91C1C', background: '#FEF2F2' }}
              onClick={() => {
                commandService.syncExecuteCommand(StopSheetMacroRecordCommand.id, {
                  unitId,
                  name: macroNameInput.trim() || undefined,
                  onSaved: (saved: ISheetRecordedMacro) => {
                    setMacroStatusMsg(`已保存操作宏「${saved.name}」（共 ${saved.steps.length} 步）`);
                    setMacroNameInput('');
                  },
                });
              }}
            >
              停止保存
            </button>
          )}
        </div>

        {(macroService ? macroService.getMacros(unitId) : getWorkbookMacros(workbook)).map((m) => (
          <div
            key={m.id}
            data-testid={`yudao-macro-item-${m.id}`}
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: 6,
              padding: '4px 6px',
              background: '#FFFFFF',
              border: '1px solid #E3E5EA',
              borderRadius: 6,
              fontSize: 11,
            }}
          >
            <div style={{ minWidth: 0, flex: 1 }}>
              <div style={{ fontWeight: 600, color: '#1B1C1F' }}>{m.name}</div>
              <div style={{ color: '#7D8698', fontSize: 10 }}>{m.steps.length} 步自动化指令</div>
            </div>
            <div style={{ display: 'flex', gap: 3 }}>
              <button
                data-testid={`yudao-macro-replay-${m.id}`}
                type="button"
                className="yudao-sheet-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => {
                  const ok = commandService.syncExecuteCommand(ReplaySheetMacroCommand.id, {
                    unitId,
                    macroId: m.id,
                    sheetId: sheet.getSheetId(),
                  });
                  setMacroStatusMsg(
                    ok
                      ? `已在工作表「${sheet.getName()}」一键回放宏「${m.name}」`
                      : `回放宏「${m.name}」失败`
                  );
                }}
              >
                一键回放
              </button>
              <button
                data-testid={`yudao-macro-view-script-${m.id}`}
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => setPreviewMacro(previewMacro?.id === m.id ? null : m)}
              >
                查看脚本
              </button>
              <button
                data-testid={`yudao-macro-delete-${m.id}`}
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 5px', fontSize: 10.5 }}
                onClick={() => {
                  commandService.syncExecuteCommand(DeleteSheetMacroCommand.id, {
                    unitId,
                    macroId: m.id,
                  });
                  if (previewMacro?.id === m.id) setPreviewMacro(null);
                  setMacroStatusMsg(`已删除宏「${m.name}」`);
                }}
              >
                删除
              </button>
            </div>
          </div>
        ))}

        {previewMacro && (
          <div
            data-testid="yudao-macro-script-modal"
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: 5,
              padding: '6px 8px',
              borderRadius: 6,
              background: '#0F172A',
              color: '#E2E8F0',
              fontSize: 10.5,
            }}
          >
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 6,
              }}
            >
              <span style={{ fontWeight: 600, color: '#F8FAFC' }}>
                Facade 脚本预览：{previewMacro.name}
              </span>
              <div style={{ display: 'flex', gap: 4 }}>
                <button
                  data-testid="yudao-macro-script-copy-btn"
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '1px 6px', fontSize: 10 }}
                  onClick={() => {
                    void globalThis.navigator?.clipboard?.writeText?.(
                      previewMacro.generatedScript
                    );
                    setMacroStatusMsg(`已复制「${previewMacro.name}」自动化脚本`);
                  }}
                >
                  复制代码
                </button>
                <button
                  data-testid="yudao-macro-script-close-btn"
                  type="button"
                  className="yudao-sheet-btn"
                  style={{ padding: '1px 6px', fontSize: 10 }}
                  onClick={() => setPreviewMacro(null)}
                >
                  关闭
                </button>
              </div>
            </div>
            <pre
              data-testid="yudao-macro-script-code"
              style={{
                margin: 0,
                padding: '6px',
                borderRadius: 4,
                background: '#1E293B',
                color: '#93C5FD',
                fontFamily: 'monospace',
                fontSize: 10,
                lineHeight: 1.45,
                maxHeight: 160,
                overflow: 'auto',
                whiteSpace: 'pre-wrap',
                wordBreak: 'break-all',
              }}
            >
              {previewMacro.generatedScript}
            </pre>
          </div>
        )}

        {macroStatusMsg && (
          <div
            data-testid="yudao-macro-status"
            style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.35 }}
          >
            {macroStatusMsg}
          </div>
        )}
      </div>

      {/* Milestone Version History & Portable Report Migration */}
      {features.versionHistory && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>版本历史与报表迁移包</span>
            <span style={{ fontSize: 10.5, fontWeight: 400, color: '#7D8698' }}>
              {templateService.listVersionSnapshots(unitId).length} 个快照
            </span>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              style={{
                flex: 1,
                minWidth: 0,
                fontSize: 11.5,
                padding: '4px 6px',
                borderRadius: 6,
                border: '1px solid #E3E5EA',
                background: '#FFFFFF',
                color: '#1B1C1F',
                outline: 'none',
              }}
              placeholder="里程碑备注（可选）"
              value={verLabel}
              onChange={(e) => setVerLabel(e.target.value)}
            />
            <button
              type="button"
              className="yudao-sheet-btn is-soft-primary"
              onClick={() => {
                commandService.syncExecuteCommand(SaveSheetVersionCommand.id, {
                  unitId,
                  label: verLabel || undefined,
                });
                setVerLabel('');
              }}
            >
              保存版本
            </button>
          </div>
          {templateService.listVersionSnapshots(unitId).slice(0, 4).map((v) => (
            <div
              key={v.id}
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 6,
                padding: '4px 6px',
                background: '#FFFFFF',
                border: '1px solid #E3E5EA',
                borderRadius: 6,
                fontSize: 11,
              }}
            >
              <div style={{ minWidth: 0 }}>
                <div style={{ fontWeight: 600, color: '#1B1C1F' }}>{v.label}</div>
                <div style={{ color: '#7D8698', fontSize: 10 }}>{v.summary}</div>
              </div>
              <button
                type="button"
                className="yudao-sheet-btn"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() =>
                  commandService.syncExecuteCommand(RestoreSheetVersionCommand.id, {
                    unitId,
                    versionId: v.id,
                  })
                }
              >
                回滚
              </button>
            </div>
          ))}

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={handleExportReportPackage}
            >
              导出报表迁移包 (.json)
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={handleImportReportPackage}
            >
              导入报表迁移包 (.json)
            </button>
          </div>
          {pkgStatusMsg && (
            <div style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.35 }}>{pkgStatusMsg}</div>
          )}
        </div>
      )}

      {features.builtinPreviewModal && (
        <button
          type="button"
          className="yudao-sheet-btn"
          onClick={() =>
            commandService.syncExecuteCommand(OpenSheetModalOperation.id, { tab: 'export' })
          }
        >
          打开动态展开预览 & 导出 XLSX / PDF
        </button>
      )}
    </div>
  );
};
