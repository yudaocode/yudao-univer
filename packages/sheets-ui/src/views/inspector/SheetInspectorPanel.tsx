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
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplyImportedSheetDataCommand,
  ApplyImportedWorkbookDataCommand,
  BindSheetCellDatasetCommand,
  buildWatchWindowSnapshot,
  cellCoordsToA1,
  colIndexToLetter,
  DeleteSheetFillRowCommand,
  evaluateFormulaSteps,
  ExpandSheetOutlineToLevelCommand,
  exportSheetReportPackage,
  extractCellPlaceholders,
  extractSheetFillChangeset,
  extractSheetFillValues,
  GenerateSheetPivotCommand,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  getCellYudaoMeta,
  GoalSeekSheetCommand,
  GroupSheetOutlineCommand,
  importExcelIntoFillWorkbook,
  importSheetReportPackage,
  InsertChartSheetCommand,
  InsertSheetFillRowCommand,
  type ISheetCellDatasetFilterCondition,
  type ISheetCellYudaoMeta,
  type ISheetDataAlertRule,
  type ISheetGoalSeekResult,
  ISheetIoService,
  type ISheetPrintConfig,
  type ISheetQueryParamField,
  ISheetTemplateService,
  resolveSelectionMasterCell,
  RestoreSheetVersionCommand,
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
  type SheetTimelineGranularity,
  type SheetValidatorPreset,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetTreeNodeCommand,
  traceFormulaDependents,
  traceFormulaPrecedents,
  UngroupSheetOutlineCommand,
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

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const metaVersion = useObservable(templateService.metadataChange$, '');
  const protWarn = useObservable(templateService.protectionWarning$, null);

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
  const [timelineRange, setTimelineRange] = useState('A5:F15');
  const [timelineCol, setTimelineCol] = useState(0);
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
                    height: 60,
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
                  type="checkbox"
                  checked={chartLogScale}
                  onChange={(e) => setChartLogScale(e.target.checked)}
                />
                <span>对数轴</span>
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
                templateService.addOrUpdateChart(unitId, {
                  id: `chart-${generateRandomId(5)}`,
                  sheetId: sheet.getSheetId(),
                  title: chartTitle || '业务统计图',
                  chartType,
                  categoryRange: chartCatRange || 'B6:B9',
                  valueRange: chartValRange || 'F6:F9',
                  smooth: isSmoothEnabled ? true : undefined,
                  showLegend: chartShowLegend,
                  legendPosition: chartShowLegend ? chartLegendPos : undefined,
                  trendline: chartTrendline !== 'none' ? chartTrendline : undefined,
                  yAxisScale: chartLogScale ? 'log' : 'linear',
                  threeD: chartThreeD ? { rotX: 15, rotY: 20 } : undefined,
                  left: 520,
                  top: 48 + charts.length * 24,
                  width: 280,
                  height: 175,
                });
              }}
            >
              + 插入浮动图表
            </button>
            <button
              type="button"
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
                    threeD: chartThreeD ? { rotX: 15, rotY: 20 } : undefined,
                    left: 24,
                    top: 24,
                    width: 640,
                    height: 380,
                  },
                });
              }}
            >
              + 新建图表工作表
            </button>
          </div>

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            一键生成 2D 数据透视表（11 种统计聚合 + 值显示方式）
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>行维度列</span>
              <select value={pivotRowCol} onChange={(e) => setPivotRowCol(Number(e.target.value))}>
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>列维度（可选交叉）</span>
              <select value={pivotColCol} onChange={(e) => setPivotColCol(Number(e.target.value))}>
                <option value={-1}>无（一维汇总）</option>
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>统计数值列</span>
              <select value={pivotValCol} onChange={(e) => setPivotValCol(Number(e.target.value))}>
                {[0, 1, 2, 3, 4, 5, 6].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>聚合函数 (11 种)</span>
              <select
                value={pivotAgg}
                onChange={(e) => setPivotAgg(e.target.value as SheetPivotAggFunc)}
              >
                <option value="SUM">求和 (SUM)</option>
                <option value="COUNT">数值计数 (COUNT)</option>
                <option value="COUNTA">非空计数 (COUNTA)</option>
                <option value="AVG">均值 (AVG)</option>
                <option value="MAX">最大值 (MAX)</option>
                <option value="MIN">最小值 (MIN)</option>
                <option value="PRODUCT">乘积 (PRODUCT)</option>
                <option value="STDEV">样本标准差 (STDEV)</option>
                <option value="STDEVP">总体标准差 (STDEVP)</option>
                <option value="VAR">样本方差 (VAR)</option>
                <option value="VARP">总体方差 (VARP)</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>值显示方式</span>
              <select
                value={pivotShowAs}
                onChange={(e) => setPivotShowAs(e.target.value as SheetPivotValueShowAs)}
              >
                <option value="normal">常规汇总值</option>
                <option value="percentOfGrandTotal">占总计百分比</option>
                <option value="percentOfRow">占行汇总百分比</option>
                <option value="percentOfColumn">占列汇总百分比</option>
                <option value="runningTotal">按列累计值</option>
                <option value="rankDesc">降序排名</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>行维度日期分组</span>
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
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5 }}>
            <input
              type="checkbox"
              checked={withPivotChart}
              onChange={(e) => setWithPivotChart(e.target.checked)}
            />
            <span>同步生成透视联动图表 (Pivot Chart)</span>
          </label>
          <button
            type="button"
            className="yudao-sheet-btn"
            onClick={() =>
              commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
                unitId,
                sourceSubUnitId: sheet.getSheetId(),
                pivotConfig: {
                  rowDimCols: [pivotRowCol],
                  colDimCols: pivotColCol >= 0 ? [pivotColCol] : [],
                  valueCol: pivotValCol,
                  aggFunc: pivotAgg,
                  valueShowAs: pivotShowAs,
                  ...(pivotDateGroup ? { dateGroupBy: pivotDateGroup } : {}),
                  showSubtotals: true,
                  withPivotChart,
                  pivotChartType: chartType,
                },
              })
            }
          >
            生成交叉透视表 Sheet{withPivotChart ? ' + 联动透视图' : ''}
          </button>

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            交互式切片器 & 日期时间轴筛选
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>数据区间</span>
              <input
                type="text"
                value={slicerRange}
                onChange={(e) => setSlicerRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>筛选列</span>
              <select value={slicerCol} onChange={(e) => setSlicerCol(Number(e.target.value))}>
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
                type="text"
                value={slicerTitle}
                onChange={(e) => setSlicerTitle(e.target.value)}
              />
            </label>
          </div>
          <button
            type="button"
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
                  left: 520,
                  top: 240 + curSlicers.length * 24,
                  width: 220,
                  height: 132,
                },
              });
            }}
          >
            + 插入交互切片器 (Slicer)
          </button>

          <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>日期区间</span>
              <input
                type="text"
                value={timelineRange}
                onChange={(e) => setTimelineRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>日期列</span>
              <select value={timelineCol} onChange={(e) => setTimelineCol(Number(e.target.value))}>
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
                value={timelineGranularity}
                onChange={(e) => setTimelineGranularity(e.target.value as SheetTimelineGranularity)}
              >
                <option value="year">按年 (Year)</option>
                <option value="quarter">按季 (Quarter)</option>
                <option value="month">按月 (Month)</option>
                <option value="day">按日 (Day)</option>
              </select>
            </label>
          </div>
          <button
            type="button"
            className="yudao-sheet-btn"
            onClick={() => {
              const curTimelines = templateService.getTimelines(unitId);
              commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
                unitId,
                timeline: {
                  id: `timeline-${generateRandomId(5)}`,
                  sheetId: sheet.getSheetId(),
                  title: '日期时间轴',
                  sourceRange: timelineRange || 'A5:F15',
                  dateColumnIndex: timelineCol,
                  granularity: timelineGranularity,
                  left: 520,
                  top: 384 + curTimelines.length * 24,
                  width: 260,
                  height: 86,
                },
              });
            }}
          >
            + 插入日期时间轴 (Timeline)
          </button>

          <hr style={{ border: 'none', borderTop: '1px solid #E3E5EA', margin: '4px 0' }} />

          {/* Formula Auditing, Watch Window & Goal Seek */}
          <div style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
            公式审核 · 监视窗口 · 单变量求解 ({activeRef})
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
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
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const steps = evaluateFormulaSteps(
                  workbook.save(),
                  sheet.getSheetId(),
                  activeRow,
                  activeCol
                );
                setAuditOutput(steps.join(' => '));
              }}
            >
              公式分步求值
            </button>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 4 }}>
            <span style={{ fontSize: 11, color: '#4E5565' }}>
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
              + 监视当前单元格 {activeRef}
            </button>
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
