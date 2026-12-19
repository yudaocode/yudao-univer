import {
  ICommandService,
  type IWorkbookData,
  LocaleType,
  mergeLocales,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { SheetsSelectionsService, UniverSheetsPlugin } from '@univerjs/sheets';
import SheetsEnUS from '@univerjs/sheets/locale/en-US';
import SheetsZhCN from '@univerjs/sheets/locale/zh-CN';
import { CalculationMode, UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsFormulaUIPlugin } from '@univerjs/sheets-formula-ui';
import SheetsFormulaUIEnUS from '@univerjs/sheets-formula-ui/locale/en-US';
import SheetsFormulaUIZhCN from '@univerjs/sheets-formula-ui/locale/zh-CN';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import { UniverSheetsNumfmtUIPlugin } from '@univerjs/sheets-numfmt-ui';
import SheetsNumfmtUIEnUS from '@univerjs/sheets-numfmt-ui/locale/en-US';
import SheetsNumfmtUIZhCN from '@univerjs/sheets-numfmt-ui/locale/zh-CN';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import SheetsUIEnUS from '@univerjs/sheets-ui/locale/en-US';
import SheetsUIZhCN from '@univerjs/sheets-ui/locale/zh-CN';
import { ISidebarService, UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import '@univerjs/ui/facade';
import '@univerjs/docs/facade';
import '@univerjs/docs-ui/facade';
import '@univerjs/engine-formula/facade';
import '@univerjs/sheets/facade';
import '@univerjs/sheets-ui/facade';
import '@univerjs/sheets-formula/facade';
import '@univerjs/sheets-formula-ui/facade';
import '@univerjs/sheets-numfmt/facade';
import {
  anchorCellToSheetPx,
  ApplyImportedWorkbookDataCommand,
  BindSheetCellDatasetCommand,
  compileWorkbookWithDataset,
  exportXlsxBytesWithReport,
  type ISheetAllWorksheetsPaginationResult,
  type ISheetCellYudaoMeta,
  type ISheetIoAdapter,
  type INormalizedWorkbookPrintConfig,
  ISheetIoService,
  ISheetTemplateService,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  type IXlsxSheetGeometry,
  normalizeWorkbookPrintConfig,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  PRINT_CONFIG_CONFLICT_WARNING_CODE,
  resolveWorksheetPrintConfig,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  type SheetCellMetaLayout,
  type SheetExportFormat,
  type SheetImplicitExpand,
  type SheetIoTarget,
  type SheetPlaceholderSyntax,
  sheetPxToAnchorCell,
  UniverSheetsExtPlugin,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
} from '@yudaocode/univer-sheets';
import '@yudaocode/univer-sheets/facade';
import {
  type ISheetIoModalConfig,
  type IUniverSheetsUIFeatures,
  openSheetInspectorSidebar,
  SHEET_INSPECTOR_SIDEBAR_ID,
  UniverSheetsExtUIPlugin,
} from '@yudaocode/univer-sheets-ui';
import YudaoSheetsUIEnUS from '@yudaocode/univer-sheets-ui/locale/en-US';
import YudaoSheetsUIZhCN from '@yudaocode/univer-sheets-ui/locale/zh-CN';
import { distinctUntilChanged, map, merge } from 'rxjs';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidWorkbookSnapshot,
  createEmptySnapshot,
  type IBrowserSheetsMountOptions,
  io,
  listCharts,
} from './sheets';
import {
  BROWSER_RUNTIME_VERSION,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  buildHiddenMenuConfig,
  cloneSnapshot,
  createCommandDirtyTracker,
  createIdempotentDispose,
  type HostDatasetInput,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
  normalizeHostDatasetsForSheets,
  registerExtraChineseFonts,
  syncSavedTemplateCharts,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@univerjs/docs-ui/lib/index.css';
import '@univerjs/drawing-ui/lib/index.css';
import '@univerjs/sheets-ui/lib/index.css';
import '@univerjs/sheets-drawing-ui/lib/index.css';
import '@univerjs/sheets-formula-ui/lib/index.css';
import '@univerjs/sheets-numfmt-ui/lib/index.css';
import '@univerjs/sheets-filter-ui/lib/index.css';
import '@univerjs/sheets-sort-ui/lib/index.css';
import '@univerjs/sheets-data-validation-ui/lib/index.css';
import '@univerjs/sheets-conditional-formatting-ui/lib/index.css';
import '@univerjs/sheets-hyper-link-ui/lib/index.css';
import '@univerjs/sheets-note-ui/lib/index.css';
import '@univerjs/sheets-table-ui/lib/index.css';
import '@univerjs/thread-comment-ui/lib/index.css';
import '@univerjs/sheets-thread-comment-ui/lib/index.css';
import '@univerjs/sheets-crosshair-highlight/lib/index.css';
import '@univerjs/find-replace/lib/index.css';
import '@yudaocode/univer-sheets-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 2,
  entry: 'sheets-workbench',
});

export {
  anchorCellToSheetPx,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  createEmptySnapshot,
  exportXlsxBytesWithReport,
  type IMarkSavedOptions,
  type INormalizedWorkbookPrintConfig,
  io,
  type ISheetAllWorksheetsPaginationResult,
  type ISnapshotWithSaveToken,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  type IXlsxSheetGeometry,
  listCharts,
  normalizeWorkbookPrintConfig,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  PRINT_CONFIG_CONFLICT_WARNING_CODE,
  resolveWorksheetPrintConfig,
  sheetPxToAnchorCell,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
};

const DEFAULT_CHART_COMPONENT_KEY = 'ExternalSheetChart';

export interface IBrowserSheetsWorkbenchOptions extends IBrowserSheetsMountOptions {
  datasets?: HostDatasetInput[];
  sampleData?: Record<string, unknown>;
  features?: IUniverSheetsUIFeatures;
  ioModal?: ISheetIoModalConfig;
  defaultOpenInspector?: boolean;
  ioAdapter?: ISheetIoAdapter;
  dragFieldMimeTypes?: string[];
  localeOverrides?: Record<string, any>;
}

function normalizeWorkbenchArgs(
  snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsWorkbenchOptions | null,
  maybeOptions?: IBrowserSheetsWorkbenchOptions
): { snapshot: Partial<IWorkbookData> | null; options: IBrowserSheetsWorkbenchOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('sheets' in snapshotOrOptions) &&
    !('sheetOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserSheetsWorkbenchOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IWorkbookData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbench(
  containerOrOptions: HTMLElement | (IBrowserSheetsWorkbenchOptions & { container: HTMLElement }),
  snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsWorkbenchOptions | null,
  maybeOptions?: IBrowserSheetsWorkbenchOptions
) {
  const isObjArg =
    containerOrOptions &&
    typeof containerOrOptions === 'object' &&
    !(containerOrOptions instanceof HTMLElement) &&
    'container' in containerOrOptions;
  const container: HTMLElement = isObjArg
    ? (containerOrOptions as { container: HTMLElement }).container
    : (containerOrOptions as HTMLElement);
  const { snapshot: rawSnapshot, options } = normalizeWorkbenchArgs(
    isObjArg ? (containerOrOptions as IBrowserSheetsWorkbenchOptions) : snapshotOrOptions,
    maybeOptions
  );
  const cellMetaLayout: SheetCellMetaLayout = options.cellMetaLayout ?? 'nested';
  const placeholderSyntax: SheetPlaceholderSyntax = options.placeholderSyntax ?? 'dollar';
  const implicitExpand: SheetImplicitExpand = options.implicitExpand ?? 'none';
  const chartKey = options.chartComponentKey || DEFAULT_CHART_COMPONENT_KEY;

  let data = cloneSnapshot((rawSnapshot as IWorkbookData) || createEmptySnapshot());
  if (options.prepareSnapshot) {
    data = options.prepareSnapshot(data, { mode: 'edit' });
  }

  const drawingMod = await import('./sheets-lazy-drawing');
  const featureMod = await import('./sheets-lazy-features');

  const zhLocale = mergeLocales(
    DesignZhCN,
    UIZhCN,
    DocsUIZhCN,
    SheetsZhCN,
    SheetsUIZhCN,
    SheetsFormulaUIZhCN,
    SheetsNumfmtUIZhCN,
    drawingMod.DrawingUIZhCN,
    drawingMod.SheetsDrawingUIZhCN,
    featureMod.SheetsCFUIZhCN,
    featureMod.SheetsDVUIZhCN,
    featureMod.SheetsFilterUIZhCN,
    featureMod.SheetsSortUIZhCN,
    featureMod.SheetsHyperLinkUIZhCN,
    featureMod.SheetsNoteUIZhCN,
    featureMod.SheetsCrosshairZhCN,
    featureMod.FindReplaceZhCN,
    featureMod.SheetsTableZhCN,
    featureMod.SheetsTableUIZhCN,
    featureMod.ThreadCommentUIZhCN,
    featureMod.SheetsThreadCommentZhCN,
    featureMod.SheetsThreadCommentUIZhCN,
    YudaoSheetsUIZhCN,
    ...(options.localeOverrides ? [options.localeOverrides] : [])
  );
  const enLocale = mergeLocales(
    DesignEnUS,
    UIEnUS,
    DocsUIEnUS,
    SheetsEnUS,
    SheetsUIEnUS,
    SheetsFormulaUIEnUS,
    SheetsNumfmtUIEnUS,
    drawingMod.DrawingUIEnUS,
    drawingMod.SheetsDrawingUIEnUS,
    featureMod.SheetsCFUIEnUS,
    featureMod.SheetsDVUIEnUS,
    featureMod.SheetsFilterUIEnUS,
    featureMod.SheetsSortUIEnUS,
    featureMod.SheetsHyperLinkUIEnUS,
    featureMod.SheetsNoteUIEnUS,
    featureMod.SheetsCrosshairEnUS,
    featureMod.FindReplaceEnUS,
    featureMod.SheetsTableEnUS,
    featureMod.SheetsTableUIEnUS,
    featureMod.ThreadCommentUIEnUS,
    featureMod.SheetsThreadCommentEnUS,
    featureMod.SheetsThreadCommentUIEnUS,
    YudaoSheetsUIEnUS
  );

  const univer = new Univer({
    theme: resolveUniverTheme((options as any).theme) ?? defaultTheme,
    locale: options.locale ? resolveUniverLocale(options.locale) : LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: zhLocale,
      [LocaleType.EN_US]: enLocale,
    },
  });

  try {
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverUIPlugin, {
      container,
      header: true,
      toolbar: true,
      contextMenu: true,
      footer: true,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsUIPlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsUIPlugin, { formulaBar: true } as any);
    univer.registerPlugin(UniverSheetsFormulaPlugin, {
      initialFormulaComputing: CalculationMode.WHEN_EMPTY,
    });
    univer.registerPlugin(UniverSheetsFormulaUIPlugin);
    univer.registerPlugin(UniverSheetsNumfmtPlugin);
    univer.registerPlugin(UniverSheetsNumfmtUIPlugin);
    univer.registerPlugin(drawingMod.UniverDrawingPlugin);
    univer.registerPlugin(drawingMod.UniverDrawingUIPlugin);
    univer.registerPlugin(drawingMod.UniverSheetsDrawingPlugin);
    univer.registerPlugin(drawingMod.UniverSheetsDrawingUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsConditionalFormattingPlugin);
    univer.registerPlugin(featureMod.UniverSheetsConditionalFormattingUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsDataValidationPlugin);
    univer.registerPlugin(featureMod.UniverSheetsDataValidationUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsFilterPlugin);
    univer.registerPlugin(featureMod.UniverSheetsFilterUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsSortPlugin);
    univer.registerPlugin(featureMod.UniverSheetsSortUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsHyperLinkPlugin);
    univer.registerPlugin(featureMod.UniverSheetsHyperLinkUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsNotePlugin);
    univer.registerPlugin(featureMod.UniverSheetsNoteUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsCrosshairHighlightPlugin);
    univer.registerPlugin(featureMod.UniverFindReplacePlugin);
    univer.registerPlugin(featureMod.UniverSheetsFindReplacePlugin);
    univer.registerPlugin(featureMod.UniverSheetsTablePlugin);
    univer.registerPlugin(featureMod.UniverSheetsTableUIPlugin);
    univer.registerPlugin(featureMod.UniverThreadCommentPlugin);
    univer.registerPlugin(featureMod.UniverThreadCommentUIPlugin);
    univer.registerPlugin(featureMod.UniverSheetsThreadCommentPlugin);
    univer.registerPlugin(featureMod.UniverSheetsThreadCommentUIPlugin);
    univer.registerPlugin(featureMod.UniverWatermarkPlugin);

    const resolvedIoAdapter: ISheetIoAdapter | undefined =
      options.ioAdapter ??
      (options.io || options.onSave
        ? {
            name: 'browser-host-sheet-io',
            defaultIoTarget: options.defaultIoTarget,
            browserFormats: options.io?.browserFormats,
            serverFormats: options.io?.serverFormats,
            importSheet: options.io?.importSheet,
            exportSheet: options.io?.exportSheet,
            onSave: options.onSave ? ({ snapshot }) => options.onSave!(snapshot) : undefined,
          }
        : undefined);

    univer.registerPlugin(UniverSheetsExtPlugin, {
      cellMetaLayout,
      placeholderSyntax,
      implicitExpand,
      defaultIoTarget: options.defaultIoTarget,
      datasetMarkers: options.datasetMarkers ?? true,
      ...(resolvedIoAdapter ? { io: resolvedIoAdapter } : {}),
    });
    univer.registerPlugin(UniverSheetsExtUIPlugin, {
      defaultOpenInspector: options.defaultOpenInspector ?? true,
      features: options.features ?? { datasetBinding: true, printTemplate: true },
      ...(options.ioModal ? { ioModal: options.ioModal } : {}),
    });

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    drawingMod.bindSheetDrawingImportRender(injector);
    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let workbook: any = null;
    let internalDepth = 0;

    const runInternal = <T>(fn: () => T): T => {
      internalDepth++;
      try {
        return fn();
      } finally {
        internalDepth--;
      }
    };

    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => workbook?.save(),
      isInternal: () => internalDepth > 0,
    });

    registerExtraChineseFonts(univerAPI);

    if (options.renderChart) {
      const { createElement, useEffect, useRef } = drawingMod;
      const ChartHost = function ExternalSheetChartHost(props: any) {
        const elementRef = useRef<HTMLDivElement | null>(null);
        const instanceRef = useRef<{ update?: (c: any) => void; dispose?: () => void } | null>(null);
        useEffect(() => {
          const chart = props.data || {};
          if (elementRef.current) {
            instanceRef.current =
              (options.renderChart!(elementRef.current, chart, {
                mode: 'edit',
                chartId: chart.chart_id || chart.id || '',
                sheetId: props.subUnitId || '',
              }) as any) || null;
          }
          return () => {
            instanceRef.current?.dispose?.();
            instanceRef.current = null;
          };
        }, []);
        const mountedRef = useRef(false);
        useEffect(() => {
          if (!mountedRef.current) {
            mountedRef.current = true;
            return;
          }
          instanceRef.current?.update?.(props.data || {});
        }, [props.data]);
        return createElement('div', {
          ref: elementRef,
          'data-sheet-chart': (props.data && (props.data.chart_id || props.data.id)) || '',
          style: {
            width: '100%',
            height: '100%',
            background: '#fff',
            overflow: 'hidden',
            border: '1px solid #c5c5c5',
            boxSizing: 'border-box',
          },
        });
      };
      univerAPI.registerComponent(chartKey, ChartHost);
    }

    workbook = univerAPI.createWorkbook(data);
    const unitId = workbook.getId();
    const dirtyTracker = createCommandDirtyTracker(univer, unitId);
    const disposables: Array<{ dispose?: () => void }> = [
      guard.disposable,
      { dispose: () => dirtyTracker.dispose() },
    ];

    const templateService = injector.get(ISheetTemplateService);
    // Charts restored by the XLSX codec (`__templateMetadata.charts`) render through the built-in overlay
    const embeddedCharts = (data as any)?.__templateMetadata?.charts;
    if (Array.isArray(embeddedCharts) && embeddedCharts.length > 0) {
      templateService.setCharts(unitId, cloneSnapshot(embeddedCharts));
    }
    const setDatasets = (datasets?: HostDatasetInput[]) => {
      dirtyTracker.runIgnored(() => {
        const current = templateService.getTemplateMetadata(unitId);
        templateService.setTemplateMetadata(unitId, {
          ...current,
          placeholderSyntax: current.placeholderSyntax ?? placeholderSyntax,
          datasets: normalizeHostDatasetsForSheets(datasets, { defaultIsList: true }),
          ...(options.sampleData !== undefined ? { sampleData: cloneSnapshot(options.sampleData) } : {}),
        });
      });
    };
    setDatasets(options.datasets ?? []);

    const buildCellInfo = (sheet: any, row: number, column: number) => {
      const range = sheet.getRange(row, column);
      const cell = range.getCellData() || {};
      const merged = (sheet.getMergeData() ?? []).some((item: any) => {
        const r = item.getRange ? item.getRange() : item;
        return row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn;
      });
      return {
        sheetId: sheet.getSheetId(),
        row,
        column,
        value: cell.v == null ? (cell.p ? range.getDisplayValue() : '') : cell.v,
        formula: cell.f || '',
        custom: cloneSnapshot(cell.custom) || {},
        merged,
      };
    };

    const getActiveCellPos = () => {
      const cell = workbook.getActiveCell();
      if (!cell) return null;
      const r = cell.getRange();
      return { row: r.startRow, column: r.startColumn };
    };

    const getActiveCell = () => {
      const sheet = workbook.getActiveSheet();
      const pos = sheet && getActiveCellPos();
      return pos ? buildCellInfo(sheet, pos.row, pos.column) : null;
    };

    if (options.onSelection) {
      const selections = injector.get(SheetsSelectionsService);
      const sub = merge(selections.selectionMoveEnd$, selections.selectionSet$)
        .pipe(
          map(() => {
            const sheet = workbook.getActiveSheet();
            const pos = sheet && getActiveCellPos();
            return pos ? `${sheet.getSheetId()}:${pos.row}:${pos.column}` : '';
          }),
          distinctUntilChanged()
        )
        .subscribe(() => {
          const cell = getActiveCell();
          if (cell) options.onSelection!(cell);
        });
      disposables.push({ dispose: () => sub.unsubscribe() });
    }

    const dragMimeTypes = options.dragFieldMimeTypes ?? ['application/x-yudao-sheet-field'];
    if (univerAPI.Event?.Drop) {
      disposables.push(
        univerAPI.addEvent(univerAPI.Event.Drop, (params: any) => {
          const sheetId = params.worksheet
            ? params.worksheet.getSheetId()
            : workbook.getActiveSheet().getSheetId();
          let fieldExpr = '';
          for (const mime of dragMimeTypes) {
            try {
              fieldExpr = params.dataTransfer?.getData(mime) || '';
              if (fieldExpr) break;
            } catch {
              fieldExpr = '';
            }
          }
          if (fieldExpr) {
            const sheet = workbook.getSheetBySheetId(sheetId);
            const mergedRange = sheet
              ? (sheet.getMergeData() ?? [])
                  .map((m: any) => (m.getRange ? m.getRange() : m))
                  .find(
                    (r: any) =>
                      params.row >= r.startRow &&
                      params.row <= r.endRow &&
                      params.column >= r.startColumn &&
                      params.column <= r.endColumn
                  )
              : null;
            runInternal(() =>
              commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
                unitId,
                subUnitId: sheetId,
                row: mergedRange ? mergedRange.startRow : params.row,
                col: mergedRange ? mergedRange.startColumn : params.column,
                expression: fieldExpr,
              })
            );
            return;
          }
          options.onDrop?.({
            row: params.row,
            column: params.column,
            sheetId,
            dataTransfer: params.dataTransfer,
          });
        })
      );
    }

    const findChartSheet = (id: string) => {
      for (const sh of workbook.getSheets()) {
        if (sh.getFloatDomById?.(id)) return sh;
      }
      return null;
    };

    const saveSnapshot = (): IWorkbookData => {
      let saved: IWorkbookData = cloneSnapshot(workbook.save());
      if (options.materializeSharedFormulas !== false) {
        for (const sheetId of Object.keys(saved.sheets ?? {})) {
          const cellData = (saved.sheets as any)[sheetId]?.cellData ?? {};
          const sh = workbook.getSheetBySheetId(sheetId);
          for (const r of Object.keys(cellData)) {
            for (const c of Object.keys(cellData[r] ?? {})) {
              const cell = cellData[r][c];
              if (cell?.si && !cell.f && sh) {
                const formula = sh.getRange(Number(r), Number(c)).getFormula();
                if (formula) cell.f = formula;
              }
            }
          }
        }
      }
      // Current charts (codec mount, import dialog, edits/removals) ride along; chart-free snapshots keep their shape
      syncSavedTemplateCharts(saved, templateService.getCharts(unitId));
      if (options.transformSavedSnapshot) {
        saved = options.transformSavedSnapshot(saved);
      }
      return saved;
    };

    const ioService = injector.get(ISheetIoService);
    const toSheetFile = (
      input: File | Blob | Uint8Array | ArrayBuffer,
      fallbackName = 'imported.xlsx'
    ): File => {
      if (typeof File !== 'undefined' && input instanceof File) return input;
      const u8 =
        input instanceof Uint8Array
          ? input
          : input instanceof ArrayBuffer
            ? new Uint8Array(input)
            : null;
      const blob = u8 ? new Blob([u8 as BlobPart]) : (input as Blob);
      if (typeof File !== 'undefined') {
        return new File([blob], (input as any)?.name || fallbackName);
      }
      return Object.assign(blob, { name: (input as any)?.name || fallbackName }) as File;
    };

    const loadSnapshot = async (nextSnap: Partial<IWorkbookData>) => {
      assertValidWorkbookSnapshot(nextSnap);
      const prevSnap = cloneSnapshot(workbook.save());
      const prevCharts = cloneSnapshot(templateService.getCharts(unitId));
      const prepared = cloneSnapshot(nextSnap as IWorkbookData);

      let ok = false;
      try {
        ok = await dirtyTracker.runIgnoredAsync(() =>
          runInternal(() =>
            commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
              unitId,
              workbookData: prepared,
            })
          )
        );
      } catch (err) {
        await dirtyTracker.runIgnoredAsync(() =>
          runInternal(() =>
            commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
              unitId,
              workbookData: prevSnap,
            })
          )
        );
        templateService.setCharts(unitId, prevCharts);
        throw new BrowserSnapshotLoadError(
          'LOAD_FAILED',
          `Excel 工作簿快照载入失败：${(err as Error)?.message || String(err)}`,
          err
        );
      }

      if (!ok) {
        await dirtyTracker.runIgnoredAsync(() =>
          runInternal(() =>
            commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
              unitId,
              workbookData: prevSnap,
            })
          )
        );
        templateService.setCharts(unitId, prevCharts);
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Excel 工作簿快照载入失败');
      }

      const nextCharts = (prepared as any)?.__templateMetadata?.charts;
      templateService.setCharts(unitId, Array.isArray(nextCharts) ? cloneSnapshot(nextCharts) : []);
      dirtyTracker.markDirty();
      return saveSnapshot();
    };

    const sidebarService = injector.get(ISidebarService);
    const isInspectorOpen = () =>
      Boolean(sidebarService.visible && sidebarService.options?.id === SHEET_INSPECTOR_SIDEBAR_ID);

    return {
      type: 'excel' as const,
      mode: 'workbench' as const,
      univerAPI,
      workbook,
      getActiveCell,
      isInspectorOpen,
      setInspectorOpen(open: boolean) {
        if (open === isInspectorOpen()) return;
        if (open) openSheetInspectorSidebar(sidebarService);
        else sidebarService.close(SHEET_INSPECTOR_SIDEBAR_ID);
      },
      getSnapshot: saveSnapshot,
      getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IWorkbookData> => ({
        snapshot: saveSnapshot(),
        saveToken: dirtyTracker.captureSaveToken(),
      }),
      captureSaveToken: () => dirtyTracker.captureSaveToken(),
      save: saveSnapshot,
      loadSnapshot,
      isDirty: () => dirtyTracker.isDirty(),
      markSaved: (token?: BrowserSaveToken, saveOptions?: IMarkSavedOptions) =>
        dirtyTracker.markSaved(token, saveOptions),
      onDirtyChange: (listener: (dirty: boolean) => void) => dirtyTracker.onDirtyChange(listener),
      getIoCapabilities: () => ioService.getIoCapabilities(),
      stageImport: async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        importOptions: { target?: SheetIoTarget; fileName?: string; signal?: AbortSignal } = {}
      ) => {
        throwIfBrowserAborted(importOptions.signal);
        return ioService.importSheetWithReport(toSheetFile(file, importOptions.fileName), {
          unitId,
          target: importOptions.target ?? options.defaultIoTarget ?? 'auto',
          signal: importOptions.signal,
        });
      },
      importFile: async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        importOptions: { target?: SheetIoTarget; fileName?: string; signal?: AbortSignal } = {}
      ) => {
        throwIfBrowserAborted(importOptions.signal);
        const res = await ioService.importSheetWithReport(
          toSheetFile(file, importOptions.fileName),
          {
            unitId,
            target: importOptions.target ?? options.defaultIoTarget ?? 'auto',
            signal: importOptions.signal,
          }
        );
        throwIfBrowserAborted(importOptions.signal);
        return loadSnapshot(res.snapshot);
      },
      setDatasets,
      getBlocked: guard.getBlocked,
      listBoundCells: () =>
        scanWorkbookBoundCells(
          workbook.save(),
          templateService.getTemplateMetadata(unitId).sampleData,
          {
            implicitExpand: templateService.getImplicitExpand(unitId),
            placeholderSyntax: options.features?.contextualCellBinding
              ? templateService.getPlaceholderSyntax(unitId)
              : 'any',
          }
        ),
      bindCellDataset(
        row: number,
        column: number,
        expression: string,
        syntax?: SheetPlaceholderSyntax
      ) {
        return runInternal(() =>
          commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
            unitId,
            subUnitId: workbook.getActiveSheet().getSheetId(),
            row,
            col: column,
            expression,
            ...(syntax ? { syntax } : {}),
          })
        );
      },
      setCellMeta(
        row: number,
        column: number,
        meta: Partial<ISheetCellYudaoMeta> | null
      ) {
        return runInternal(() =>
          commandService.syncExecuteCommand(SetSheetCellMetaCommand.id, {
            unitId,
            subUnitId: workbook.getActiveSheet().getSheetId(),
            row,
            col: column,
            meta,
          })
        );
      },
      async endEditing() {
        if (workbook.endEditingAsync) await workbook.endEditingAsync(true);
      },
      dispose: createIdempotentDispose(() => {
        for (const d of disposables) d?.dispose?.();
        univer.dispose();
      }),
      setCellValue(row: number, column: number, value: unknown) {
        return workbook.getActiveSheet().getRange(row, column).setValue(value);
      },
      setCellCustom(row: number, column: number, patch: Record<string, unknown>) {
        const range = workbook.getActiveSheet().getRange(row, column);
        const custom: Record<string, unknown> = { ...((range.getCellData() || {}).custom || {}) };
        for (const key of Object.keys(patch || {})) {
          if (patch[key] == null || patch[key] === '') delete custom[key];
          else custom[key] = patch[key];
        }
        range.setCustomMetaData(Object.keys(custom).length ? custom : null);
      },
      getSelectionRange() {
        const sheet = workbook.getActiveSheet();
        const range = sheet?.getActiveRange();
        if (!range) return null;
        const r = range.getRange();
        return { sheetId: sheet.getSheetId(), row: [r.startRow, r.endRow], column: [r.startColumn, r.endColumn] };
      },
      getRangeValues(sheetId: string, range: { row: [number, number]; column: [number, number] }) {
        const sheet = workbook.getSheetBySheetId(sheetId) || workbook.getActiveSheet();
        const target = sheet.getRange(
          range.row[0],
          range.column[0],
          range.row[1] - range.row[0] + 1,
          range.column[1] - range.column[0] + 1
        );
        const values = target.getValues();
        const displays = target.getDisplayValues();
        return values.map((line: unknown[], r: number) =>
          line.map((v: unknown, c: number) => ({ v: v == null ? null : v, m: displays[r][c] }))
        );
      },
      listCharts: () => listCharts(workbook.save(), chartKey),
      addChart(chart: any, box: { left: number; top: number; width: number; height: number }) {
        const sheet = workbook.getActiveSheet();
        const id = chart?.chart_id || chart?.id || `chart-${Date.now()}`;
        const offsetX = 46;
        const offsetY = 20;
        const added = sheet.addFloatDomToPosition(
          {
            componentKey: chartKey,
            allowTransform: true,
            initPosition: {
              startX: box.left + offsetX,
              startY: box.top + offsetY,
              endX: box.left + box.width + offsetX,
              endY: box.top + box.height + offsetY,
            },
            data: chart,
          },
          id
        );
        if (added) {
          dirtyTracker.markDirty();
        }
        return added ? id : null;
      },
      updateChart(id: string, chart: any) {
        const sheet = findChartSheet(id);
        if (!sheet) return false;
        sheet.updateFloatDom(id, { data: chart });
        dirtyTracker.markDirty();
        return true;
      },
      removeChart(id: string) {
        const sheet = findChartSheet(id);
        if (!sheet) return false;
        sheet.removeFloatDom(id);
        dirtyTracker.markDirty();
        return true;
      },
      async exportFile(
        exportOptions: {
          format?: SheetExportFormat;
          target?: SheetIoTarget;
          data?: Record<string, unknown>;
          signal?: AbortSignal;
        } = {}
      ) {
        throwIfBrowserAborted(exportOptions.signal);
        const rawSnap = saveSnapshot();
        const fmt = (exportOptions.format ?? 'xlsx') as SheetExportFormat;
        const target = exportOptions.target ?? options.defaultIoTarget ?? 'browser';
        if (!exportOptions.data) {
          (rawSnap as any).__templateMetadata = {
            ...((rawSnap as any).__templateMetadata ?? {}),
            charts: cloneSnapshot(templateService.getCharts(unitId)),
          };
        }
        if (target !== 'browser') {
          return ioService.exportSheet({
            unitId,
            snapshot: rawSnap,
            format: fmt,
            data: exportOptions.data,
            target,
            signal: exportOptions.signal,
          });
        }
        const snap = exportOptions.data
          ? compileWorkbookWithDataset(rawSnap, exportOptions.data, {
              metadata: templateService.getTemplateMetadata(unitId),
              implicitExpand: templateService.getImplicitExpand(unitId),
            })
          : rawSnap;
        let outBytes: Uint8Array;
        if (fmt === 'csv') outBytes = new TextEncoder().encode(io.encodeCsv(snap));
        else if (fmt === 'html') outBytes = new TextEncoder().encode(io.encodeHtml(snap));
        else if (fmt === 'pdf') outBytes = await io.encodePdf(snap);
        else if (fmt === 'docx') outBytes = await io.encodeDocx(snap);
        else if (fmt === 'xls') outBytes = await io.encodeXls(snap);
        else outBytes = await io.encodeXlsx(snap);
        throwIfBrowserAborted(exportOptions.signal);
        return outBytes;
      },
    };
  } catch (err) {
    univer.dispose();
    throw err;
  }
}

export { mountWorkbench as mountWorkbook };
