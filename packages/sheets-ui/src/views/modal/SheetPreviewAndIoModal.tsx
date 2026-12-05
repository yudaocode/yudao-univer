import {
  ICommandService,
  IUniverInstanceService,
  type IWorkbookData,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  ApplyImportedWorkbookDataCommand,
  ApplySheetQueryParamsAndFillCommand,
  compileWorkbookWithDataset,
  exportSheetPrintHtml,
  exportSheetReportPackage,
  FillSheetDatasetCommand,
  filterDatasetsWithQueryParams,
  generateMockDatasetForTemplate,
  importSheetReportPackage,
  inferSheetFileFormat,
  inspectWorkbookExportCapabilities,
  type ISheetImportWarning,
  ISheetIoService,
  type ISheetPrintConfig,
  type ISheetQueryParamField,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  paginateWorkbookSnapshot,
  type SheetExportFormat,
  type SheetPrintScaleMode,
} from '@yudaocode/univer-sheets';
import React, { useEffect, useRef, useState } from 'react';
import { useSheetsUILocale } from '../../locale/use-sheets-ui-locale';
import { mergeImportedTemplateMetadata } from '../../operations/sheets-ui.operation';
import {
  ISheetsUIFeatureService,
  type SheetModalTabMode,
} from '../../services/sheets-ui-feature.service';

interface IPendingStagedImport {
  snapshot: Partial<IWorkbookData>;
  warnings: ISheetImportWarning[];
  executedBy: 'browser' | 'server';
  fileName: string;
}

type LastIoActionState =
  | { kind: 'import'; file: File }
  | { kind: 'export'; format: SheetExportFormat };

export const SheetPreviewAndIoModal: React.FC = () => {
  const { t } = useSheetsUILocale();
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const ioService = useDependency(ISheetIoService);
  const templateService = useDependency(ISheetTemplateService);
  const featureService = useDependency(ISheetsUIFeatureService);

  const open = useObservable(featureService.modalOpen$, featureService.isModalOpen());
  const rawTab = useObservable(featureService.modalTab$, featureService.getModalTab());
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const ioModalCfg = useObservable(
    featureService.ioModalConfig$,
    featureService.getIoModalConfig()
  );
  const ioAdapter = useObservable(ioService.adapter$, ioService.getAdapter());

  const visibleTabs: SheetModalTabMode[] =
    Array.isArray(ioModalCfg.tabs) && ioModalCfg.tabs.length > 0
      ? ioModalCfg.tabs
      : [
          'import',
          'export',
          ...(features.printTemplate ? (['print'] as const) : []),
          'json',
        ];
  const tab: SheetModalTabMode = visibleTabs.includes(rawTab)
    ? rawTab
    : (visibleTabs[0] ?? 'export');
  const showPipelineBadge = ioModalCfg.showPipelineBadge !== false;
  const allowImportSection = visibleTabs.includes('import');
  const allowExportSection = visibleTabs.includes('export') || visibleTabs.includes('print');
  const defaultIoTargetPref = useObservable(
    ioService.defaultIoTarget$,
    ioService.getDefaultIoTarget()
  );

  const workbook = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET),
    instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET),
    false,
    [instanceService]
  );

  const [datasetText, setDatasetText] = useState('{}');
  const [previewHtml, setPreviewHtml] = useState('');
  const [jsonText, setJsonText] = useState('');
  const [statusTip, setStatusTip] = useState('');
  const [ioTarget, setIoTarget] = useState<'browser' | 'server'>('browser');
  const [exportFormat, setExportFormat] = useState<SheetExportFormat>('xlsx');
  const [selectedImportFile, setSelectedImportFile] = useState<File | null>(null);
  const [pendingImport, setPendingImport] = useState<IPendingStagedImport | null>(null);
  const [ioError, setIoError] = useState<string | null>(null);
  const [lastIoAction, setLastIoAction] = useState<LastIoActionState | null>(null);
  const [skipDatasetOnExport, setSkipDatasetOnExport] = useState(false);
  const [paginationEnabled, setPaginationEnabled] = useState(false);
  const [pageIndex, setPageIndex] = useState(1);
  const [pageSize, setPageSize] = useState(50);
  const [pageSummary, setPageSummary] = useState<{ totalRows: number; totalPages: number }>({
    totalRows: 0,
    totalPages: 1,
  });
  const [queryValues, setQueryValues] = useState<Record<string, unknown>>({});
  const metaVersion = useObservable(templateService.metadataChange$, '');
  void metaVersion;
  void defaultIoTargetPref;
  const userTouchedTargetRef = useRef(false);
  const prevOpenRef = useRef(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const importRequestIdRef = useRef(0);
  const importAbortControllerRef = useRef<AbortController | null>(null);

  const invalidateInFlightImport = () => {
    importRequestIdRef.current += 1;
    if (importAbortControllerRef.current) {
      importAbortControllerRef.current.abort();
      importAbortControllerRef.current = null;
    }
  };
  const [printCfg, setPrintCfg] = useState<ISheetPrintConfig>({
    paperOrientation: 'A4_LANDSCAPE',
    scaleMode: 'all',
    currentPageIndex: 1,
    repeatHeaderRow: 5,
    pinFooterRow: null,
    repeatFooterRows: 0,
    pinFooterToBottom: false,
    pageBreakAfterGroup: false,
    showGridlines: true,
    wordFormStyle: false,
    headerTitle: '企业采购与库存结算报表',
    showPageFooter: true,
    showPageNumbers: true,
    pageNumberAlign: 'right',
    pageNumberStartPage: 1,
    startPageNumber: 1,
    watermarkText: '',
    watermarkImageUrl: '',
    backgroundImageUrl: '',
    overlayBackgroundUrl: '',
    excludeBackgroundOnPrint: true,
    repeatFreezeInPrint: false,
    printScope: 'activeSheet',
    maxRowsPerSheet: undefined,
    trimBlank: true,
  });

  const printIframeRef = useRef<HTMLIFrameElement | null>(null);

  const buildInitialQueryValues = (fields: ISheetQueryParamField[]): Record<string, unknown> => {
    const init: Record<string, unknown> = {};
    for (const f of fields) {
      if (!f.name) continue;
      if (f.defaultValue !== undefined) {
        init[f.name] = f.defaultValue;
      } else if (f.widget === 'dateRange') {
        init[f.name] = ['', ''];
      } else {
        init[f.name] = '';
      }
    }
    return init;
  };

  const renderPreviewSnapshotHtml = (
    snap: ReturnType<Workbook['save']>,
    dataObj: Record<string, unknown> | undefined,
    cfg: ISheetPrintConfig,
    enablePaging: boolean,
    targetPage: number,
    targetPageSize: number,
    activeQueryVals?: Record<string, unknown>
  ) => {
    const activeSheetId = workbook?.getActiveSheet()?.getSheetId();
    const unitId = workbook?.getUnitId();
    const tplMeta = unitId ? templateService.getTemplateMetadata(unitId) : undefined;
    const loopBlocks = unitId ? templateService.getLoopBlocks(unitId) : undefined;
    const conditionProperties = unitId ? templateService.getConditionProperties(unitId) : undefined;
    const drillLinks = unitId ? templateService.getDrillLinks(unitId) : undefined;
    const customGroupBuckets = unitId ? templateService.getCustomGroupBuckets(unitId) : undefined;
    const queryParamFields = unitId ? templateService.getQueryParamFields(unitId) : [];

    const effectiveData =
      dataObj && queryParamFields.length > 0
        ? filterDatasetsWithQueryParams(dataObj, activeQueryVals ?? queryValues, queryParamFields, {
            matchType: tplMeta?.queryMatchType,
            conditions: tplMeta?.queryConditions,
          })
        : dataObj;

    const compiled = effectiveData
      ? compileWorkbookWithDataset(snap, effectiveData, {
          metadata: tplMeta,
          printConfig: cfg,
          implicitExpand: unitId ? templateService.getImplicitExpand(unitId) : undefined,
          loopBlocks,
          conditionProperties,
          drillLinks,
          customGroupBuckets,
          datasetLinks: tplMeta?.datasetLinks,
          subReports: tplMeta?.subReports,
          onBeforeCompile: ioAdapter.onBeforeCompile,
          onAfterCompile: ioAdapter.onAfterCompile,
          formatCellDisplay: ioAdapter.formatCellDisplay,
        })
      : snap;
    if (enablePaging) {
      const headerRows = cfg.repeatHeaderRow != null && cfg.repeatHeaderRow > 0 ? cfg.repeatHeaderRow : 1;
      const paged = paginateWorkbookSnapshot(compiled, {
        page: targetPage,
        pageSize: targetPageSize,
        headerRows,
        sheetId: activeSheetId,
      });
      setPageSummary({ totalRows: paged.totalDataRows, totalPages: paged.totalPages });
      if (paged.currentPage !== targetPage) {
        setPageIndex(paged.currentPage);
      }
      return exportSheetPrintHtml(paged.snapshot, {
        sheetId: activeSheetId,
        printConfig: cfg,
      });
    }
    return exportSheetPrintHtml(compiled, {
      sheetId: activeSheetId,
      printConfig: cfg,
    });
  };

  useEffect(() => {
    const sub = templateService.printDialogState$.subscribe((state) => {
      if (!state || !workbook || state.unitId !== workbook.getUnitId()) return;
      if (state.open) {
        featureService.openModal('print');
      } else if (featureService.isModalOpen() && featureService.getModalTab() === 'print') {
        featureService.closeModal();
      }
    });
    return () => sub.unsubscribe();
  }, [templateService, featureService, workbook]);

  useEffect(() => {
    return () => {
      importRequestIdRef.current += 1;
      if (importAbortControllerRef.current) {
        importAbortControllerRef.current.abort();
        importAbortControllerRef.current = null;
      }
    };
  }, []);

  useEffect(() => {
    const justOpened = open && !prevOpenRef.current;
    const justClosed = !open && prevOpenRef.current;
    prevOpenRef.current = open;
    if (justClosed) {
      invalidateInFlightImport();
      return;
    }
    if (!open || !workbook) return;
    if (!justOpened) return;

    invalidateInFlightImport();

    const snap = workbook.save();
    const meta = templateService.getTemplateMetadata(workbook.getUnitId());
    const initialData = meta.sampleData ?? {};
    const mergedPrintCfg: ISheetPrintConfig = {
      ...meta.printConfig,
      paperOrientation: meta.printConfig?.paperOrientation ?? 'A4_LANDSCAPE',
      scaleMode: meta.printConfig?.scaleMode ?? 'all',
      currentPageIndex: meta.printConfig?.currentPageIndex ?? 1,
      repeatHeaderRow: meta.printConfig?.repeatHeaderRow ?? 5,
      pinFooterRow: meta.printConfig?.pinFooterRow ?? null,
      repeatFooterRows: meta.printConfig?.repeatFooterRows ?? 0,
      pinFooterToBottom: meta.printConfig?.pinFooterToBottom ?? false,
      pageBreakAfterGroup: meta.printConfig?.pageBreakAfterGroup ?? false,
      padBlankRowsToMultipleOf: meta.printConfig?.padBlankRowsToMultipleOf,
      multiColumnCount: meta.printConfig?.multiColumnCount,
      multiColumnRowsPerCol: meta.printConfig?.multiColumnRowsPerCol,
      columnMarginPt: meta.printConfig?.columnMarginPt,
      fixedRowsPerPage: meta.printConfig?.fixedRowsPerPage,
      showGridlines: meta.printConfig?.showGridlines ?? true,
      showPageBreakLines: meta.printConfig?.showPageBreakLines,
      wordFormStyle: meta.printConfig?.wordFormStyle ?? false,
      headerTitle: meta.printConfig?.headerTitle ?? `${snap.name || '报表'} · 打印输出`,
      headerLeft: meta.printConfig?.headerLeft,
      headerCenter: meta.printConfig?.headerCenter,
      headerRight: meta.printConfig?.headerRight,
      footerLeft: meta.printConfig?.footerLeft,
      footerCenter: meta.printConfig?.footerCenter,
      footerRight: meta.printConfig?.footerRight,
      showPageFooter: meta.printConfig?.showPageFooter ?? true,
      showPageNumbers: meta.printConfig?.showPageNumbers ?? true,
      pageNumberAlign: meta.printConfig?.pageNumberAlign ?? 'right',
      pageNumberStartPage: meta.printConfig?.pageNumberStartPage ?? 1,
      startPageNumber: meta.printConfig?.startPageNumber ?? 1,
      watermarkText: meta.printConfig?.watermarkText ?? '',
      watermarkImageUrl: meta.printConfig?.watermarkImageUrl ?? '',
      backgroundImageUrl: meta.printConfig?.backgroundImageUrl ?? '',
      overlayBackgroundUrl: meta.printConfig?.overlayBackgroundUrl ?? '',
      excludeBackgroundOnPrint: meta.printConfig?.excludeBackgroundOnPrint ?? true,
      repeatFreezeInPrint: meta.printConfig?.repeatFreezeInPrint ?? false,
      printScope: meta.printConfig?.printScope ?? 'activeSheet',
      selectionRange: meta.printConfig?.selectionRange,
      maxRowsPerSheet: meta.printConfig?.maxRowsPerSheet,
      trimBlank: meta.printConfig?.trimBlank ?? true,
    };

    setPrintCfg(mergedPrintCfg);
    const initQ = buildInitialQueryValues(meta.queryParamFields ?? []);
    setQueryValues(initQ);
    setDatasetText(JSON.stringify(initialData, null, 2));
    setPreviewHtml(
      renderPreviewSnapshotHtml(
        snap,
        features.datasetBinding ? initialData : undefined,
        mergedPrintCfg,
        paginationEnabled,
        pageIndex,
        pageSize,
        initQ
      )
    );
    setJsonText(JSON.stringify(snap, null, 2));

    userTouchedTargetRef.current = false;
    const initExportFmt: SheetExportFormat = tab === 'print' ? 'pdf' : 'xlsx';
    setExportFormat(initExportFmt);
    const caps = ioService.getIoCapabilities();
    const initOp: 'import' | 'export' = tab === 'import' ? 'import' : 'export';
    const initFmt: SheetExportFormat = initOp === 'import' ? 'xlsx' : initExportFmt;
    setIoTarget(caps.formats[initOp]?.[initFmt]?.defaultTarget ?? caps.recommendedDefaultTarget);
    setSelectedImportFile(null);
    setPendingImport(null);
    setIoError(null);
    setLastIoAction(null);
    setStatusTip('');
  }, [open, tab, workbook, features.datasetBinding, templateService, ioService]);

  useEffect(() => {
    if (!open || userTouchedTargetRef.current) return;
    const caps = ioService.getIoCapabilities();
    const op: 'import' | 'export' = tab === 'import' ? 'import' : 'export';
    const fmt: SheetExportFormat =
      op === 'import'
        ? selectedImportFile
          ? inferSheetFileFormat(selectedImportFile.name)
          : 'xlsx'
        : exportFormat;
    const nextDefault = caps.formats[op]?.[fmt]?.defaultTarget ?? caps.recommendedDefaultTarget;
    setIoTarget(nextDefault);
  }, [open, tab, exportFormat, selectedImportFile, ioAdapter, defaultIoTargetPref, ioService]);

  if (!open || !workbook) return null;

  const ioCaps = ioService.getIoCapabilities();
  const isCustomBackendAdapter = Boolean(
    ioAdapter.exportSheet || ioAdapter.importSheet || ioAdapter.onSave
  );
  const exportCapReport = inspectWorkbookExportCapabilities(workbook.save());
  const snapSizeKb = (exportCapReport.snapshotByteSize / 1024).toFixed(1);

  const activeIoOp: 'import' | 'export' = tab === 'import' ? 'import' : 'export';
  const activeIoFormat: SheetExportFormat =
    activeIoOp === 'import'
      ? selectedImportFile
        ? inferSheetFileFormat(selectedImportFile.name)
        : 'xlsx'
      : exportFormat;
  const activeFormatCap = ioCaps.formats[activeIoOp]?.[activeIoFormat];
  const browserAvailabilityLabel =
    (activeFormatCap ? activeFormatCap.browser : true) ? '可用' : '不支持当前格式';
  const serverHasOpHook =
    activeIoOp === 'import' ? ioCaps.server.importSheet : ioCaps.server.exportSheet;
  const serverAvailabilityLabel = !serverHasOpHook
    ? '未接入'
    : activeFormatCap && !activeFormatCap.server
      ? '不支持当前格式'
      : '可用';

  const queryParamFields = templateService.getQueryParamFields(workbook.getUnitId());

  const rebuildPreview = (
    nextCfg?: ISheetPrintConfig,
    nextPaging?: { enabled: boolean; page: number; pageSize: number },
    nextQueryVals?: Record<string, unknown>
  ) => {
    try {
      const parsedData = features.datasetBinding ? JSON.parse(datasetText) : undefined;
      const effectiveCfg = nextCfg ?? printCfg;
      const effPaging = nextPaging ?? {
        enabled: paginationEnabled,
        page: pageIndex,
        pageSize,
      };
      templateService.patchPrintConfig(workbook.getUnitId(), effectiveCfg);
      setPreviewHtml(
        renderPreviewSnapshotHtml(
          workbook.save(),
          parsedData,
          effectiveCfg,
          effPaging.enabled,
          effPaging.page,
          effPaging.pageSize,
          nextQueryVals ?? queryValues
        )
      );
      setStatusTip('已刷新报表预览');
    } catch (err: any) {
      setStatusTip(`JSON 解析失败: ${err?.message || String(err)}`);
    }
  };

  const handleApplyToSheet = () => {
    try {
      const parsed = JSON.parse(datasetText);
      if (queryParamFields.length > 0) {
        commandService.syncExecuteCommand(ApplySheetQueryParamsAndFillCommand.id, {
          unitId: workbook.getUnitId(),
          datasets: parsed,
          queryValues,
        });
      } else {
        commandService.syncExecuteCommand(FillSheetDatasetCommand.id, {
          unitId: workbook.getUnitId(),
          data: parsed,
        });
      }
      setStatusTip('已将数据集展开写入当前工作表（自动扩充浮动图表区间，支持 Ctrl+Z 撤销）');
      setPreviewHtml(
        renderPreviewSnapshotHtml(
          workbook.save(),
          undefined,
          printCfg,
          paginationEnabled,
          pageIndex,
          pageSize
        )
      );
    } catch (err: any) {
      setStatusTip(`填充失败: ${err?.message || String(err)}`);
    }
  };

  const handleGenerateMockDataset = () => {
    const generated = generateMockDatasetForTemplate(workbook.save(), 5);
    const jsonStr = JSON.stringify(generated, null, 2);
    setDatasetText(jsonStr);
    setPreviewHtml(
      renderPreviewSnapshotHtml(
        workbook.save(),
        generated,
        printCfg,
        paginationEnabled,
        pageIndex,
        pageSize,
        queryValues
      )
    );
    setStatusTip('已根据模板占位符自动生成类型化模拟数据集');
  };

  const triggerBrowserBlobDownload = (blob: Blob, downloadFileName: string) => {
    if (typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
      return;
    }
    const url = URL.createObjectURL(blob);
    if (typeof document !== 'undefined') {
      const a = document.createElement('a');
      a.href = url;
      a.download = downloadFileName;
      a.click();
    }
    setTimeout(() => {
      if (typeof URL.revokeObjectURL === 'function') {
        URL.revokeObjectURL(url);
      }
    }, 1000);
  };

  const handleDownload = async (
    format: SheetExportFormat,
    targetOverride?: 'browser' | 'server'
  ) => {
    const effectiveTarget = targetOverride ?? ioTarget;
    setExportFormat(format);
    setLastIoAction({ kind: 'export', format });
    setIoError(null);
    try {
      const unitId = workbook.getUnitId();
      const rawParsedData =
        format !== 'xml' && features.datasetBinding && !skipDatasetOnExport
          ? JSON.parse(datasetText)
          : undefined;
      const parsedData =
        rawParsedData && queryParamFields.length > 0
          ? filterDatasetsWithQueryParams(rawParsedData, queryValues, queryParamFields)
          : rawParsedData;
      const bytes = await ioService.exportSheet({
        unitId,
        snapshot: workbook.save(),
        format,
        sheetId: workbook.getActiveSheet()?.getSheetId(),
        data: parsedData,
        printConfig: printCfg,
        metadata: templateService.getTemplateMetadata(unitId),
        implicitExpand: templateService.getImplicitExpand(unitId),
        target: effectiveTarget,
      });
      const mime =
        format === 'xlsx'
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          : format === 'xls'
            ? 'application/vnd.ms-excel'
            : format === 'pdf'
              ? 'application/pdf'
              : format === 'docx'
                ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                : format === 'xml'
                  ? 'application/xml;charset=utf-8'
                  : format === 'html'
                    ? 'text/html;charset=utf-8'
                    : format === 'json'
                      ? 'application/json;charset=utf-8'
                      : 'text/csv;charset=utf-8';
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: mime });
      const ext = format === 'xml' ? 'report.xml' : format;
      triggerBrowserBlobDownload(blob, `${workbook.name || 'workbook'}.${ext}`);
      const channelLabel =
        effectiveTarget === 'server' ? `服务端 (${ioAdapter.name})` : '浏览器本地引擎';
      setStatusTip(`已通过 ${channelLabel} 导出 .${ext} 文件`);
    } catch (err: any) {
      const exactMessage = err?.message || String(err);
      setIoError(exactMessage);
      setStatusTip(`导出失败: ${exactMessage}`);
    }
  };

  const runStagedImport = async (
    file: File,
    targetOverride?: 'browser' | 'server'
  ) => {
    const requestId = ++importRequestIdRef.current;
    if (importAbortControllerRef.current) {
      importAbortControllerRef.current.abort();
    }
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    importAbortControllerRef.current = controller;

    const effectiveTarget = targetOverride ?? ioTarget;
    setSelectedImportFile(file);
    setLastIoAction({ kind: 'import', file });
    setIoError(null);
    setPendingImport(null);
    try {
      const unitId = workbook.getUnitId();
      const outcome = await ioService.importSheetWithReport(file, {
        unitId,
        target: effectiveTarget,
        signal: controller?.signal,
      });
      if (requestId !== importRequestIdRef.current) {
        return;
      }
      const snapshot = outcome.snapshot ?? outcome.workbookData;
      setPendingImport({
        snapshot,
        warnings: outcome.warnings,
        executedBy: outcome.executedBy,
        fileName: outcome.fileName || file.name,
      });
      setStatusTip(
        `已通过${outcome.executedBy === 'server' ? '服务端处理' : '浏览器处理'}完成解析「${outcome.fileName || file.name}」，请确认后应用到设计器`
      );
    } catch (err: any) {
      if (requestId !== importRequestIdRef.current || err?.name === 'AbortError') {
        return;
      }
      const exactMessage = err?.message || String(err);
      setIoError(exactMessage);
      setStatusTip(`导入失败: ${exactMessage}`);
    }
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (e.target) {
      e.target.value = '';
    }
    if (!file) return;
    void runStagedImport(file);
  };

  const handleConfirmStagedImport = () => {
    if (!pendingImport) return;
    const unitId = workbook.getUnitId();
    const imported = pendingImport.snapshot as Record<string, any> | null | undefined;
    const sheetsMap =
      imported && typeof imported === 'object' && imported.sheets && typeof imported.sheets === 'object'
        ? (imported.sheets as Record<string, unknown>)
        : null;
    const validSheetIds = sheetsMap
      ? (Array.isArray(imported?.sheetOrder) && imported.sheetOrder.length > 0
          ? (imported.sheetOrder as string[])
          : Object.keys(sheetsMap)
        ).filter((sid) => Boolean(sheetsMap[sid]))
      : [];

    if (!imported || !sheetsMap || validSheetIds.length === 0) {
      const errMsg = '导入应用失败：暂存的工作簿快照不包含任何有效工作表，已保留当前工作簿内容';
      setIoError(errMsg);
      setStatusTip(errMsg);
      return;
    }

    const prevMeta = templateService.getTemplateMetadata(unitId);
    const xmlMeta = (imported.__templateMetadata ?? {}) as Partial<ISheetTemplateMetadata>;
    const mergedBase = mergeImportedTemplateMetadata(prevMeta, xmlMeta);
    const nextMeta: ISheetTemplateMetadata = {
      ...mergedBase,
      ...(imported.definedNames ? { definedNames: imported.definedNames } : {}),
      ...(typeof imported.workbookStructureLocked === 'boolean'
        ? { workbookStructureLocked: imported.workbookStructureLocked }
        : {}),
      ...(imported.conditionalRules ? { conditionalRules: imported.conditionalRules } : {}),
      ...(imported.cellNotes ? { cellNotes: imported.cellNotes } : {}),
    };
    const applied = commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId,
      workbookData: imported,
      metadata: nextMeta,
    });
    if (!applied) {
      const errMsg = '导入应用失败：无法写入当前工作簿（快照无效或受保护锁定），当前工作簿未发生变更';
      setIoError(errMsg);
      setStatusTip(errMsg);
      return;
    }

    const effectivePrintCfg = nextMeta.printConfig
      ? { ...printCfg, ...nextMeta.printConfig }
      : printCfg;
    if (nextMeta.printConfig) {
      setPrintCfg(effectivePrintCfg);
    }
    setPendingImport(null);
    setIoError(null);
    setJsonText(JSON.stringify(workbook.save(), null, 2));
    setPreviewHtml(
      renderPreviewSnapshotHtml(
        workbook.save(),
        undefined,
        effectivePrintCfg,
        paginationEnabled,
        pageIndex,
        pageSize
      )
    );
    setStatusTip('已应用到当前设计器（未落库，请使用保存操作持久化）');
  };

  const handleCancelStagedImport = () => {
    invalidateInFlightImport();
    setPendingImport(null);
    setIoError(null);
    setStatusTip('已取消本次导入，当前工作簿未发生变更');
  };

  const handleSwitchTargetAndRetry = () => {
    const nextTarget: 'browser' | 'server' = ioTarget === 'server' ? 'browser' : 'server';
    userTouchedTargetRef.current = true;
    setIoTarget(nextTarget);
    setIoError(null);
    if (lastIoAction?.kind === 'import') {
      const retryFile = lastIoAction.file ?? selectedImportFile;
      if (retryFile) {
        void runStagedImport(retryFile, nextTarget);
      }
      return;
    }
    if (lastIoAction?.kind === 'export') {
      void handleDownload(lastIoAction.format, nextTarget);
      return;
    }
    if (selectedImportFile && tab === 'import') {
      void runStagedImport(selectedImportFile, nextTarget);
      return;
    }
    void handleDownload(exportFormat, nextTarget);
  };

  const handleExportReportPackage = () => {
    try {
      const unitId = workbook.getUnitId();
      const json = exportSheetReportPackage(
        workbook.save(),
        templateService.getTemplateMetadata(unitId)
      );
      const blob = new Blob([json], { type: 'application/json;charset=utf-8' });
      triggerBrowserBlobDownload(blob, `${workbook.name || 'report'}.yudao-sheet.json`);
      setStatusTip('已导出完整报表迁移包 (.yudao-sheet.json)');
    } catch (err: any) {
      setStatusTip(`导出迁移包失败: ${err?.message || String(err)}`);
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
        const unitId = workbook.getUnitId();
        if (pkg.metadata.sampleData) {
          templateService.setActiveDataset(unitId, pkg.metadata.sampleData);
          setDatasetText(JSON.stringify(pkg.metadata.sampleData, null, 2));
        }
        commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
          unitId,
          workbookData: pkg.workbook,
          metadata: pkg.metadata,
        });
        setJsonText(JSON.stringify(workbook.save(), null, 2));
        rebuildPreview();
        setStatusTip(`已导入报表迁移包「${file.name}」（含全工作簿多表、循环块、图表与打印参数）`);
      } catch (err: any) {
        setStatusTip(`导入迁移包失败: ${err?.message || String(err)}`);
      }
    };
    input.click();
  };

  const handleSaveToHost = async () => {
    try {
      const ok = await ioService.saveToHost({
        unitId: workbook.getUnitId(),
        snapshot: workbook.save(),
      });
      setStatusTip(
        ok
          ? `已通过后端保存钩子 (${ioAdapter.name || 'custom'}) 持久化报表模板`
          : '当前未配置 onSave 宿主保存钩子'
      );
    } catch (err: any) {
      setStatusTip(`保存失败: ${err?.message || String(err)}`);
    }
  };

  const handleCloseModal = () => {
    invalidateInFlightImport();
    const unitId = workbook.getUnitId();
    if (tab === 'print' || templateService.isPrintDialogOpen(unitId)) {
      templateService.closePrintDialog(unitId, true);
    }
    featureService.closeModal();
  };

  const handleBrowserPrint = () => {
    const win = printIframeRef.current?.contentWindow;
    if (win) {
      win.focus();
      win.print();
      const unitId = workbook.getUnitId();
      templateService.confirmPrint(unitId, printCfg);
      ioService.notifyAfterPrint(unitId);
      setStatusTip('已唤起浏览器矢量打印并触发 onAfterPrint / onSheetPrintConfirmed 打印完成回调');
    }
  };

  const stagedSheetSummary = pendingImport
    ? (() => {
        const sheetsObj = pendingImport.snapshot.sheets ?? {};
        const orderedIds =
          pendingImport.snapshot.sheetOrder && pendingImport.snapshot.sheetOrder.length > 0
            ? pendingImport.snapshot.sheetOrder.filter((id) => Boolean(sheetsObj[id]))
            : Object.keys(sheetsObj);
        const names = orderedIds.map((id, idx) => sheetsObj[id]?.name || `Sheet${idx + 1}`);
        return { count: names.length, names };
      })()
    : null;

  return (
    <div
      className="yudao-sheet-modal-backdrop"
      data-testid="yudao-io-modal"
      onClick={handleCloseModal}
    >
      <div className="yudao-sheet-modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="yudao-sheet-modal-header">
          <div className="yudao-sheet-modal-tabs" data-testid="yudao-io-modal-tabs">
            {visibleTabs.map((tMode) => {
              const labelKey =
                tMode === 'import'
                  ? 'yudaoSheets.modal.tabImport'
                  : tMode === 'export'
                    ? 'yudaoSheets.modal.tabExport'
                    : tMode === 'print'
                      ? 'yudaoSheets.modal.tabPrint'
                      : 'yudaoSheets.modal.tabJson';
              return (
                <button
                  key={tMode}
                  type="button"
                  data-testid={`yudao-io-tab-${tMode}`}
                  className={`yudao-sheet-modal-tab ${tab === tMode ? 'is-active' : ''}`}
                  onClick={() => featureService.setModalTab(tMode)}
                >
                  {t(labelKey)}
                </button>
              );
            })}
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            {showPipelineBadge && (
              <span
                data-testid="yudao-io-pipeline-badge"
                style={{
                  fontSize: 11,
                  padding: '3px 8px',
                  borderRadius: 999,
                  background: isCustomBackendAdapter ? '#F3F5FF' : '#EEEFF1',
                  color: isCustomBackendAdapter ? '#2C53F1' : '#4E5565',
                  border: `1px solid ${isCustomBackendAdapter ? '#D2DAFA' : 'transparent'}`,
                  fontWeight: 500,
                }}
              >
                {t('yudaoSheets.modal.ioPipelinePrefix')}: {ioAdapter.name || 'frontend-default'}
              </span>
            )}
            <button
              type="button"
              data-testid="yudao-io-close-btn"
              className="yudao-sheet-btn"
              onClick={handleCloseModal}
            >
              ×
            </button>
          </div>
        </div>

        {tab === 'import' || tab === 'export' || tab === 'print' ? (
          <div style={{ flex: 1, minHeight: 0, display: 'flex' }}>
            <div
              style={{
                width: (tab === 'export' || tab === 'import') && features.datasetBinding ? 336 : 318,
                borderRight: '1px solid #E3E5EA',
                padding: 14,
                display: 'flex',
                flexDirection: 'column',
                gap: 8,
                background: '#F9FAFB',
                overflowY: 'auto',
              }}
            >
              {tab === 'import' ? (
                <div style={{ fontSize: 12, color: '#4E5565', lineHeight: 1.55 }}>
                  支持预检解析本地或服务端 <code>.xlsx</code> / <code>.xls</code> / <code>.csv</code> / <code>.xml</code> / <code>.json</code> 文件，确认兼容性报告后再应用至当前设计器，避免误覆盖正在编辑的工作簿。
                </div>
              ) : tab === 'export' ? (
                features.datasetBinding ? (
                  <>
                    <div style={{ fontSize: 12, fontWeight: 600, color: '#1B1C1F' }}>
                      测试数据集 JSON（支持并排分区、主子块、平铺卡片与公式重写）
                    </div>
                    <textarea
                      className="yudao-sheet-code-area"
                      value={datasetText}
                      onChange={(e) => setDatasetText(e.target.value)}
                    />
                    <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                      <button type="button" className="yudao-sheet-btn" onClick={() => rebuildPreview()}>
                        {t('yudaoSheets.modal.refreshPreviewBtn')}
                      </button>
                      <button type="button" className="yudao-sheet-btn" onClick={handleGenerateMockDataset}>
                        {t('yudaoSheets.modal.mockDatasetBtn')}
                      </button>
                      <button type="button" className="yudao-sheet-btn" onClick={handleApplyToSheet}>
                        {t('yudaoSheets.modal.applyToSheetBtn')}
                      </button>
                    </div>
                  </>
                ) : (
                  <div style={{ fontSize: 12, color: '#4E5565', lineHeight: 1.6 }}>
                    当前处于纯净电子表格模式。内置零外部依赖的 OOXML 与矢量 PDF 引擎，可直接导出保留公式、合并单元格、字体颜色与边框的标准{' '}
                    <code>.xlsx</code> 与 <code>.pdf</code> 文件。
                  </div>
                )
              ) : (
                <>
                  <div style={{ fontSize: 12, fontWeight: 600, color: '#1B1C1F' }}>
                    打印纸张、缩放模式、物理套打与页码配置
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                    <label className="yudao-sheet-field-row">
                      <span>纸张与针式票据规格</span>
                      <select
                        value={printCfg.paperOrientation}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            paperOrientation: e.target.value as ISheetPrintConfig['paperOrientation'],
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      >
                        <option value="A4_LANDSCAPE">A4 横向</option>
                        <option value="A4_PORTRAIT">A4 纵向</option>
                        <option value="A3_LANDSCAPE">A3 横向</option>
                        <option value="INVOICE_240_140">240×140mm 二等分</option>
                        <option value="INVOICE_240_93">240×93mm 三等分</option>
                      </select>
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>打印/PDF 缩放模式</span>
                      <select
                        value={printCfg.scaleMode ?? 'all'}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            scaleMode: e.target.value as SheetPrintScaleMode,
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      >
                        <option value="all">标准分页</option>
                        <option value="fitWidth">适应页宽</option>
                        <option value="fitSinglePage">缩至一页</option>
                        <option value="currentPage">当前页</option>
                      </select>
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                    <label className="yudao-sheet-field-row">
                      <span>重复表头行 (thead)</span>
                      <input
                        type="number"
                        min={0}
                        max={20}
                        value={printCfg.repeatHeaderRow ?? 0}
                        onChange={(e) => {
                          const n = Number(e.target.value);
                          const next = { ...printCfg, repeatHeaderRow: n > 0 ? n : null };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>重复尾行数 (tfoot)</span>
                      <input
                        type="number"
                        min={0}
                        max={10}
                        value={printCfg.repeatFooterRows ?? 0}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            repeatFooterRows: Math.max(0, Number(e.target.value) || 0),
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 6 }}>
                    <label className="yudao-sheet-field-row">
                      <span>多栏列数</span>
                      <input
                        type="number"
                        min={1}
                        max={4}
                        value={printCfg.multiColumnCount ?? 1}
                        onChange={(e) => {
                          const n = Math.max(1, Math.min(4, Number(e.target.value) || 1));
                          const next: ISheetPrintConfig = {
                            ...printCfg,
                            multiColumnCount: n > 1 ? (n as 2 | 3 | 4) : undefined,
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>栏间距 (pt)</span>
                      <input
                        type="number"
                        min={0}
                        max={72}
                        value={printCfg.columnMarginPt ?? 12}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            columnMarginPt: Math.max(0, Number(e.target.value) || 0),
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>定行分页</span>
                      <input
                        type="number"
                        min={0}
                        max={200}
                        placeholder="自动"
                        value={printCfg.fixedRowsPerPage ?? ''}
                        onChange={(e) => {
                          const raw = e.target.value.trim();
                          const n = raw === '' ? 0 : Math.max(0, Number(raw) || 0);
                          const next = {
                            ...printCfg,
                            fixedRowsPerPage: n > 0 ? n : undefined,
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                    <label className="yudao-sheet-field-row">
                      <span>编页起始物理页</span>
                      <input
                        type="number"
                        min={1}
                        max={99}
                        title="如设为 2 可跳过第 1 页封面不编页码"
                        value={printCfg.pageNumberStartPage ?? 1}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            pageNumberStartPage: Math.max(1, Number(e.target.value) || 1),
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>页码对齐方式</span>
                      <select
                        value={printCfg.pageNumberAlign ?? 'right'}
                        onChange={(e) => {
                          const next = {
                            ...printCfg,
                            pageNumberAlign: e.target.value as 'left' | 'center' | 'right',
                          };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      >
                        <option value="left">居左</option>
                        <option value="center">居中</option>
                        <option value="right">居右</option>
                      </select>
                    </label>
                  </div>
                  <label className="yudao-sheet-field-row">
                    <span>打印页眉标题</span>
                    <input
                      type="text"
                      value={printCfg.headerTitle}
                      onChange={(e) => {
                        const next = { ...printCfg, headerTitle: e.target.value };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                  </label>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>页眉左 (&amp;D/&amp;F)</span>
                      <input
                        type="text"
                        placeholder="如 &D"
                        value={printCfg.headerLeft ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, headerLeft: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>页眉中</span>
                      <input
                        type="text"
                        placeholder="如 &A"
                        value={printCfg.headerCenter ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, headerCenter: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>页眉右 (&amp;P/&amp;N)</span>
                      <input
                        type="text"
                        placeholder="如 第&P/&N页"
                        value={printCfg.headerRight ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, headerRight: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 4 }}>
                    <label className="yudao-sheet-field-row">
                      <span>页脚左</span>
                      <input
                        type="text"
                        placeholder="制表部门"
                        value={printCfg.footerLeft ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, footerLeft: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>页脚中</span>
                      <input
                        type="text"
                        placeholder="&F"
                        value={printCfg.footerCenter ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, footerCenter: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                    <label className="yudao-sheet-field-row">
                      <span>页脚右</span>
                      <input
                        type="text"
                        placeholder="#[PAGE]/#[PAGES]"
                        value={printCfg.footerRight ?? ''}
                        onChange={(e) => {
                          const next = { ...printCfg, footerRight: e.target.value };
                          setPrintCfg(next);
                          rebuildPreview(next);
                        }}
                      />
                    </label>
                  </div>
                  <label className="yudao-sheet-field-row">
                    <span>斜向防伪平铺水印文字</span>
                    <input
                      type="text"
                      placeholder="如：企业报表 · 内部资料"
                      value={printCfg.watermarkText ?? ''}
                      onChange={(e) => {
                        const next = { ...printCfg, watermarkText: e.target.value };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                  </label>
                  <label className="yudao-sheet-field-row">
                    <span>物理套打校准底图 URL（可选）</span>
                    <input
                      type="text"
                      placeholder="输入预印发票/证书扫描件图片 URL"
                      value={printCfg.overlayBackgroundUrl ?? ''}
                      onChange={(e) => {
                        const next = { ...printCfg, overlayBackgroundUrl: e.target.value };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={Boolean(printCfg.pinFooterToBottom)}
                      onChange={(e) => {
                        const next = { ...printCfg, pinFooterToBottom: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>尾行贴底固定打印 (pinFooterToBottom)</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={Boolean(printCfg.pageBreakAfterGroup)}
                      onChange={(e) => {
                        const next = { ...printCfg, pageBreakAfterGroup: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>按组自动分页 (pageBreakAfterGroup)</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={printCfg.showPageNumbers !== false}
                      onChange={(e) => {
                        const next = { ...printCfg, showPageNumbers: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>显示页码 (showPageNumbers)</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={printCfg.excludeBackgroundOnPrint ?? true}
                      onChange={(e) => {
                        const next = { ...printCfg, excludeBackgroundOnPrint: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>套打模式：仅预览参考底图，打印自动剥离底图</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={printCfg.showGridlines}
                      onChange={(e) => {
                        const next = { ...printCfg, showGridlines: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>显示空白单元格辅助网格线</span>
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5 }}>
                    <input
                      type="checkbox"
                      checked={Boolean(printCfg.wordFormStyle)}
                      onChange={(e) => {
                        const next = { ...printCfg, wordFormStyle: e.target.checked };
                        setPrintCfg(next);
                        rebuildPreview(next);
                      }}
                    />
                    <span>类 Word 无边框公文/表单风格</span>
                  </label>
                </>
              )}

              {/* Big-Data Pagination Preview Toggle */}
              <div
                style={{
                  padding: '6px 8px',
                  background: '#FFFFFF',
                  border: '1px solid #E3E5EA',
                  borderRadius: 6,
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 5,
                }}
              >
                <label style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: 11.5, cursor: 'pointer' }}>
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5, fontWeight: 600, color: '#1B1C1F' }}>
                    <input
                      type="checkbox"
                      checked={paginationEnabled}
                      onChange={(e) => {
                        const enabled = e.target.checked;
                        setPaginationEnabled(enabled);
                        setPageIndex(1);
                        rebuildPreview(undefined, { enabled, page: 1, pageSize });
                      }}
                    />
                    大数据分页切片预览
                  </span>
                  <select
                    style={{
                      fontSize: 10.5,
                      padding: '1px 4px',
                      borderRadius: 4,
                      border: '1px solid #E3E5EA',
                      background: '#FFFFFF',
                      color: '#31363F',
                    }}
                    value={pageSize}
                    disabled={!paginationEnabled}
                    onChange={(e) => {
                      const nextSize = Number(e.target.value);
                      setPageSize(nextSize);
                      setPageIndex(1);
                      rebuildPreview(undefined, { enabled: paginationEnabled, page: 1, pageSize: nextSize });
                    }}
                  >
                    <option value={25}>25 行/页</option>
                    <option value={50}>50 行/页</option>
                    <option value={100}>100 行/页</option>
                    <option value={500}>500 行/页</option>
                  </select>
                </label>
                {paginationEnabled && (
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: 11 }}>
                    <button
                      type="button"
                      className="yudao-sheet-btn"
                      style={{ padding: '2px 6px', fontSize: 10.5 }}
                      disabled={pageIndex <= 1}
                      onClick={() => {
                        const prev = Math.max(1, pageIndex - 1);
                        setPageIndex(prev);
                        rebuildPreview(undefined, { enabled: true, page: prev, pageSize });
                      }}
                    >
                      上一页
                    </button>
                    <span style={{ color: '#4E5565' }}>
                      第 {pageIndex}/{pageSummary.totalPages} 页 · 共 {pageSummary.totalRows} 行
                    </span>
                    <button
                      type="button"
                      className="yudao-sheet-btn"
                      style={{ padding: '2px 6px', fontSize: 10.5 }}
                      disabled={pageIndex >= pageSummary.totalPages}
                      onClick={() => {
                        const next = Math.min(pageSummary.totalPages, pageIndex + 1);
                        setPageIndex(next);
                        rebuildPreview(undefined, { enabled: true, page: next, pageSize });
                      }}
                    >
                      下一页
                    </button>
                  </div>
                )}
              </div>

              <div
                style={{
                  marginTop: 'auto',
                  padding: '8px 10px',
                  background: '#FFFFFF',
                  border: '1px solid #E3E5EA',
                  borderRadius: 8,
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 6,
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
                  <span style={{ fontWeight: 600, color: '#1B1C1F' }}>
                    导入/导出处理方式（当前 .{activeIoFormat}）
                  </span>
                  <span style={{ fontSize: 10.5, color: '#7D8698' }}>快照 {snapSizeKb} KB</span>
                </div>
                <div className="yudao-sheet-segmented" style={{ gridTemplateColumns: '1fr 1fr' }}>
                  <button
                    type="button"
                    data-testid="yudao-io-target-browser"
                    className={`yudao-sheet-segmented-item ${ioTarget === 'browser' ? 'is-active' : ''}`}
                    onClick={() => {
                      userTouchedTargetRef.current = true;
                      setIoTarget('browser');
                    }}
                  >
                    <span>浏览器处理</span>
                    <span style={{ fontSize: 10, marginLeft: 3, opacity: 0.85 }}>
                      ({browserAvailabilityLabel})
                    </span>
                  </button>
                  <button
                    type="button"
                    data-testid="yudao-io-target-server"
                    className={`yudao-sheet-segmented-item ${ioTarget === 'server' ? 'is-active' : ''}`}
                    onClick={() => {
                      userTouchedTargetRef.current = true;
                      setIoTarget('server');
                    }}
                    title={
                      ioCaps.server.exportSheet || ioCaps.server.importSheet
                        ? `走服务端适配器 (${ioCaps.server.adapterName})`
                        : '当前未注册服务端导入/导出适配器'
                    }
                  >
                    <span>服务端处理</span>
                    <span style={{ fontSize: 10, marginLeft: 3, opacity: 0.85 }}>
                      ({serverAvailabilityLabel})
                    </span>
                  </button>
                </div>

                {ioTarget === 'browser' ? (
                  exportCapReport.warnings.length > 0 ? (
                    <div
                      style={{
                        fontSize: 10.5,
                        color: '#4E5565',
                        background: '#F9FAFB',
                        border: '1px solid #E3E5EA',
                        padding: '4px 6px',
                        borderRadius: 5,
                        lineHeight: 1.4,
                      }}
                    >
                      浏览器端提示：{exportCapReport.warnings.join('；')}（高保真建议选服务端）。
                    </div>
                  ) : (
                    <div style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.4 }}>
                      浏览器本地处理：零文件上传，支持图片/数据验证/条件格式与矢量 PDF。
                    </div>
                  )
                ) : (
                  <div style={{ fontSize: 10.5, color: '#4E5565', lineHeight: 1.4 }}>
                    服务端处理：走后端高保真读写接口（失败显式提示，绝不静默降级）。
                  </div>
                )}

                {features.datasetBinding && ioTarget === 'browser' && (
                  <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11, color: '#31363F', cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={skipDatasetOnExport}
                      onChange={(e) => setSkipDatasetOnExport(e.target.checked)}
                    />
                    <span>仅编码当前快照（不重复执行数据集填数）</span>
                  </label>
                )}
              </div>

              {ioError && (
                <div
                  data-testid="yudao-io-error-banner"
                  style={{
                    fontSize: 11,
                    color: '#B42318',
                    background: '#FEF3F2',
                    border: '1px solid #FECDCA',
                    padding: '8px 10px',
                    borderRadius: 6,
                    lineHeight: 1.45,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div>{ioError}</div>
                  <button
                    type="button"
                    data-testid="yudao-io-switch-retry"
                    className="yudao-sheet-btn"
                    style={{ alignSelf: 'flex-start', borderColor: '#FDA29B', color: '#B42318' }}
                    onClick={handleSwitchTargetAndRetry}
                  >
                    {ioTarget === 'server' ? '切换为「浏览器处理」重试' : '切换为「服务端处理」重试'}
                  </button>
                </div>
              )}

              {allowImportSection && (
                <div
                  style={{
                    padding: '8px 10px',
                    background: '#FFFFFF',
                    border: '1px solid #E3E5EA',
                    borderRadius: 8,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
                    <span style={{ fontWeight: 600, color: '#1B1C1F' }}>工作簿导入（预检暂存）</span>
                    {selectedImportFile && (
                      <span
                        style={{
                          fontSize: 10.5,
                          color: '#4E5565',
                          maxWidth: 155,
                          overflow: 'hidden',
                          textOverflow: 'ellipsis',
                          whiteSpace: 'nowrap',
                        }}
                        title={selectedImportFile.name}
                      >
                        {selectedImportFile.name}
                      </span>
                    )}
                  </div>
                  <input
                    ref={fileInputRef}
                    type="file"
                    data-testid="yudao-io-file-input"
                    accept=".xlsx,.xls,.xml,.csv,.json"
                    style={{ display: 'none' }}
                    onChange={handleFileInputChange}
                  />
                  <button
                    type="button"
                    data-testid="yudao-io-pick-file"
                    className={`yudao-sheet-btn ${tab === 'import' && !pendingImport ? 'is-primary' : ''}`}
                    onClick={() => fileInputRef.current?.click()}
                  >
                    选择文件导入
                  </button>

                  {pendingImport && stagedSheetSummary && (
                    <div
                      data-testid="yudao-io-staged-result"
                      style={{
                        fontSize: 11,
                        color: '#31363F',
                        background: '#F9FAFB',
                        border: '1px solid #D2DAFA',
                        padding: '8px',
                        borderRadius: 6,
                        display: 'flex',
                        flexDirection: 'column',
                        gap: 5,
                        lineHeight: 1.45,
                      }}
                    >
                      <div style={{ fontWeight: 600, color: '#1B1C1F' }}>
                        待确认文件：{pendingImport.fileName}
                      </div>
                      <div>
                        解析通道：{pendingImport.executedBy === 'server' ? '服务端处理' : '浏览器处理'}
                      </div>
                      <div>
                        工作表概览：共 {stagedSheetSummary.count} 个工作表（
                        {stagedSheetSummary.names.join('、') || '-'}）
                      </div>
                      <div data-testid="yudao-io-warnings" style={{ color: '#4E5565' }}>
                        {pendingImport.warnings.length > 0 ? (
                          <ul style={{ margin: '2px 0 0', paddingLeft: 16 }}>
                            {pendingImport.warnings.map((w, idx) => (
                              <li key={`${w.code}-${idx}`}>{w.message}</li>
                            ))}
                          </ul>
                        ) : (
                          '无兼容性警告'
                        )}
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6, marginTop: 2 }}>
                        <button
                          type="button"
                          data-testid="yudao-io-confirm-import"
                          className="yudao-sheet-btn is-primary"
                          onClick={handleConfirmStagedImport}
                        >
                          确认应用到设计器
                        </button>
                        <button
                          type="button"
                          data-testid="yudao-io-cancel-import"
                          className="yudao-sheet-btn"
                          onClick={handleCancelStagedImport}
                        >
                          取消本次导入
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {allowExportSection && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <div style={{ display: 'grid', gridTemplateColumns: '112px 1fr', gap: 6 }}>
                    <select
                      data-testid="yudao-io-export-format"
                      style={{
                        height: 30,
                        padding: '0 6px',
                        fontSize: 11.5,
                        borderRadius: 6,
                        border: '1px solid #E3E5EA',
                        background: '#FFFFFF',
                        color: '#1B1C1F',
                      }}
                      value={exportFormat}
                      onChange={(e) => setExportFormat(e.target.value as SheetExportFormat)}
                    >
                      <option value="xlsx">Excel (.xlsx)</option>
                      <option value="xls">兼容 (.xls)</option>
                      <option value="pdf">矢量 (.pdf)</option>
                      <option value="docx">Word (.docx)</option>
                      <option value="csv">表格 (.csv)</option>
                      <option value="xml">报表 (.xml)</option>
                      <option value="html">网页 (.html)</option>
                      <option value="json">快照 (.json)</option>
                    </select>
                    <button
                      type="button"
                      data-testid="yudao-io-export-download"
                      className={`yudao-sheet-btn ${tab !== 'import' ? 'is-primary' : ''}`}
                      onClick={() => handleDownload(exportFormat)}
                    >
                      导出下载 (.{exportFormat === 'xml' ? 'report.xml' : exportFormat})
                    </button>
                  </div>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                    <button type="button" className="yudao-sheet-btn" onClick={handleExportReportPackage}>
                      导出报表迁移包 (.json)
                    </button>
                    <button type="button" className="yudao-sheet-btn" onClick={handleImportReportPackage}>
                      导入报表迁移包 (.json)
                    </button>
                  </div>
                  <button type="button" className="yudao-sheet-btn" onClick={handleBrowserPrint}>
                    {t('yudaoSheets.modal.triggerPrintBtn')}
                  </button>
                  {Boolean(ioAdapter.onSave) && (
                    <button type="button" className="yudao-sheet-btn" onClick={handleSaveToHost}>
                      保存模板至业务后端 (onSave)
                    </button>
                  )}
                </div>
              )}

              {statusTip && (
                <div
                  style={{
                    fontSize: 11,
                    color: '#31363F',
                    background: '#F3F5FF',
                    border: '1px solid #D2DAFA',
                    padding: '6px 8px',
                    borderRadius: 6,
                    lineHeight: 1.4,
                  }}
                >
                  {statusTip}
                </div>
              )}
            </div>

            <div style={{ flex: 1, display: 'flex', flexDirection: 'column', minWidth: 0, overflow: 'hidden' }}>
              {allowExportSection && (
                <div
                  className="yudao-sheet-quick-export-bar"
                  data-testid="yudao-io-quick-export-bar"
                  style={{
                    background: '#F9FAFB',
                    borderBottom: '1px solid #E3E5EA',
                    padding: '6px 16px',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 8,
                    flexWrap: 'wrap',
                  }}
                >
                  <div style={{ display: 'inline-flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                    <span style={{ fontSize: 11.5, fontWeight: 600, color: '#31363F' }}>
                      {t('yudaoSheets.modal.quickExportLabel')}
                    </span>
                    {(
                      [
                        ['xlsx', t('yudaoSheets.modal.quickExportXlsx')],
                        ['pdf', t('yudaoSheets.modal.quickExportPdf')],
                        ['docx', t('yudaoSheets.modal.quickExportDocx')],
                        ['csv', t('yudaoSheets.modal.quickExportCsv')],
                        ['html', t('yudaoSheets.modal.quickExportHtml')],
                      ] as const
                    ).map(([fmt, label]) => (
                      <button
                        key={fmt}
                        type="button"
                        className={`yudao-sheet-btn ${fmt === 'xlsx' ? 'is-primary' : ''}`}
                        style={{ height: 24, padding: '0 9px', fontSize: 11 }}
                        onClick={() => handleDownload(fmt)}
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                  <button
                    type="button"
                    className="yudao-sheet-btn"
                    style={{ height: 24, padding: '0 10px', fontSize: 11 }}
                    onClick={handleBrowserPrint}
                  >
                    {t('yudaoSheets.modal.triggerPrintBtn')}
                  </button>
                </div>
              )}
              {queryParamFields.length > 0 && (
                <div
                  className="yudao-sheet-query-bar"
                  style={{
                    background: '#FFFFFF',
                    borderBottom: '1px solid #E3E5EA',
                    padding: '10px 16px',
                    display: 'flex',
                    flexWrap: 'wrap',
                    alignItems: 'center',
                    gap: 10,
                  }}
                >
                  {queryParamFields.map((field) => {
                    const rawVal = queryValues[field.name];
                    const dictOpts =
                      field.options ??
                      (field.dictCode
                        ? templateService.getTemplateMetadata(workbook.getUnitId()).dicts?.[
                            field.dictCode
                          ]
                        : undefined) ??
                      [];
                    return (
                      <div
                        key={field.name}
                        style={{
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: 6,
                          fontSize: 12,
                          color: '#31363F',
                        }}
                      >
                        <span style={{ fontWeight: 500, color: '#1B1C1F', whiteSpace: 'nowrap' }}>
                          {field.label || field.name}
                          {field.required ? ' *' : ''}:
                        </span>
                        {field.widget === 'select' || field.widget === 'cascader' ? (
                          <select
                            style={{
                              height: 28,
                              padding: '0 8px',
                              fontSize: 12,
                              borderRadius: 6,
                              border: '1px solid #E3E5EA',
                              background: '#FFFFFF',
                              color: '#1B1C1F',
                              minWidth: 110,
                            }}
                            value={rawVal == null ? '' : String(rawVal)}
                            onChange={(e) =>
                              setQueryValues((prev) => ({ ...prev, [field.name]: e.target.value }))
                            }
                          >
                            <option value="">{t('yudaoSheets.modal.allOption')}</option>
                            {dictOpts.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        ) : field.widget === 'multiSelect' ? (
                          <input
                            type="text"
                            placeholder="多值逗号分隔"
                            style={{
                              height: 28,
                              padding: '0 8px',
                              fontSize: 12,
                              borderRadius: 6,
                              border: '1px solid #E3E5EA',
                              background: '#FFFFFF',
                              color: '#1B1C1F',
                              width: 132,
                            }}
                            value={
                              Array.isArray(rawVal)
                                ? rawVal.join(',')
                                : rawVal == null
                                  ? ''
                                  : String(rawVal)
                            }
                            onChange={(e) =>
                              setQueryValues((prev) => ({
                                ...prev,
                                [field.name]: e.target.value
                                  .split(',')
                                  .map((s) => s.trim())
                                  .filter(Boolean),
                              }))
                            }
                          />
                        ) : field.widget === 'dateRange' ? (
                          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                            <input
                              type="date"
                              style={{
                                height: 28,
                                padding: '0 6px',
                                fontSize: 11.5,
                                borderRadius: 6,
                                border: '1px solid #E3E5EA',
                                background: '#FFFFFF',
                                color: '#1B1C1F',
                              }}
                              value={Array.isArray(rawVal) ? String(rawVal[0] ?? '') : ''}
                              onChange={(e) => {
                                const curArr = Array.isArray(rawVal) ? [...rawVal] : ['', ''];
                                curArr[0] = e.target.value;
                                setQueryValues((prev) => ({ ...prev, [field.name]: curArr }));
                              }}
                            />
                            <span style={{ color: '#7D8698' }}>-</span>
                            <input
                              type="date"
                              style={{
                                height: 28,
                                padding: '0 6px',
                                fontSize: 11.5,
                                borderRadius: 6,
                                border: '1px solid #E3E5EA',
                                background: '#FFFFFF',
                                color: '#1B1C1F',
                              }}
                              value={Array.isArray(rawVal) ? String(rawVal[1] ?? '') : ''}
                              onChange={(e) => {
                                const curArr = Array.isArray(rawVal) ? [...rawVal] : ['', ''];
                                curArr[1] = e.target.value;
                                setQueryValues((prev) => ({ ...prev, [field.name]: curArr }));
                              }}
                            />
                          </span>
                        ) : (
                          <input
                            type={
                              field.widget === 'number'
                                ? 'number'
                                : field.widget === 'date'
                                  ? 'date'
                                  : 'text'
                            }
                            placeholder={`输入${field.label || field.name}`}
                            style={{
                              height: 28,
                              padding: '0 8px',
                              fontSize: 12,
                              borderRadius: 6,
                              border: '1px solid #E3E5EA',
                              background: '#FFFFFF',
                              color: '#1B1C1F',
                              width: field.widget === 'number' ? 96 : 124,
                            }}
                            value={rawVal == null ? '' : String(rawVal)}
                            onChange={(e) =>
                              setQueryValues((prev) => ({
                                ...prev,
                                [field.name]:
                                  field.widget === 'number' && e.target.value !== ''
                                    ? Number(e.target.value)
                                    : e.target.value,
                              }))
                            }
                          />
                        )}
                      </div>
                    );
                  })}
                  <div style={{ display: 'inline-flex', alignItems: 'center', gap: 6, marginLeft: 'auto' }}>
                    <button
                      type="button"
                      className="yudao-sheet-btn is-primary"
                      style={{ height: 28, padding: '0 12px', fontSize: 12 }}
                      onClick={() => {
                        setPageIndex(1);
                        rebuildPreview(undefined, { enabled: paginationEnabled, page: 1, pageSize }, queryValues);
                        setStatusTip('已按查询条件过滤数据集并刷新预览');
                      }}
                    >
                      {t('yudaoSheets.modal.queryBtn')}
                    </button>
                    <button
                      type="button"
                      className="yudao-sheet-btn"
                      style={{ height: 28, padding: '0 12px', fontSize: 12 }}
                      onClick={() => {
                        const resetVals = buildInitialQueryValues(queryParamFields);
                        setQueryValues(resetVals);
                        setPageIndex(1);
                        rebuildPreview(undefined, { enabled: paginationEnabled, page: 1, pageSize }, resetVals);
                        setStatusTip('已重置查询条件');
                      }}
                    >
                      {t('yudaoSheets.modal.resetBtn')}
                    </button>
                  </div>
                </div>
              )}
              <div style={{ flex: 1, background: '#EEEFF1', padding: 16, overflow: 'hidden' }}>
                <iframe
                  ref={printIframeRef}
                  title="Sheet Print & Expansion Preview"
                  srcDoc={previewHtml}
                  style={{
                    width: '100%',
                    height: '100%',
                    border: '1px solid #E3E5EA',
                    borderRadius: 8,
                    background: '#FFFFFF',
                    boxShadow: '0 4px 16px rgba(27, 28, 31, 0.08)',
                  }}
                />
              </div>
            </div>
          </div>
        ) : (
          <div style={{ flex: 1, padding: 16, display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ fontSize: 12, color: '#4E5565' }}>
              当前工作簿遵循标准 Univer <code>IWorkbookData</code> JSON 规范（扩展属性存储在{' '}
              <code>cell.custom.yudaoMeta</code>，无私有外部依赖）：
            </div>
            <textarea className="yudao-sheet-code-area" readOnly value={jsonText} />
          </div>
        )}
      </div>
    </div>
  );
};
