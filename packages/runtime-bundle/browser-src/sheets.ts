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
import { UniverUIPlugin } from '@univerjs/ui';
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
  decryptXlsxBytes,
  encryptXlsxBytes,
  exportOdsBytes,
  exportSheetPrintHtml,
  exportSheetToDocxBytes,
  exportWorkbookChartSvg,
  exportWorkbookToLegacyXlsBytes,
  exportWorkbookToPdfBytes,
  exportWorksheetCsv,
  exportXlsbBytes,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  importOdsBytes,
  importXlsbBytes,
  inspectWorkbookExportCapabilities,
  isEncryptedXlsxBytes,
  isXlsbBytes,
  type IOneVariableDataTableOptions,
  type ISheetAllWorksheetsPaginationResult,
  type ISheetCellYudaoMeta,
  type ISheetIoAdapter,
  type INormalizedWorkbookPrintConfig,
  ISheetIoService,
  ISheetTemplateService,
  type ITwoVariableDataTableOptions,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  type IXlsxImportOptions,
  type IXlsxSheetGeometry,
  evaluateOneVariableDataTable,
  evaluateTwoVariableDataTable,
  normalizeWorkbookPrintConfig,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  parseXlsxBytesWithReport,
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
import { distinctUntilChanged, map, merge } from 'rxjs';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidWorkbookSnapshot,
  BROWSER_RUNTIME_VERSION,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  buildHiddenMenuConfig,
  cloneSnapshot,
  createCommandDirtyTracker,
  createIdempotentDispose,
  type ICommandGuardOptions,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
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

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 3,
  entry: 'sheets',
});

export {
  anchorCellToSheetPx,
  assertValidWorkbookSnapshot,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  exportXlsxBytesWithReport,
  type IMarkSavedOptions,
  type INormalizedWorkbookPrintConfig,
  type ISheetAllWorksheetsPaginationResult,
  type ISnapshotWithSaveToken,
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
  sheetPxToAnchorCell,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
};

export const io = {
  encodeXlsx: (snapshot: IWorkbookData, options?: IXlsxExportOptions) =>
    exportXlsxBytes(snapshot, options),
  encodeXlsxWithReport: (snapshot: IWorkbookData, options?: IXlsxExportOptions) =>
    exportXlsxBytesWithReport(snapshot, options),
  decodeXlsx: async (
    bytes: Uint8Array | ArrayBuffer,
    nameOrOptions?: string | IXlsxImportOptions
  ) => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const name = typeof nameOrOptions === 'string' ? nameOrOptions : undefined;
    const opts =
      nameOrOptions && typeof nameOrOptions === 'object' ? nameOrOptions : undefined;
    const report = await parseXlsxBytesWithReport(u8, name, opts);
    return { snapshot: report.workbookData, warnings: report.warnings ?? [] };
  },
  encodeOds: (snapshot: IWorkbookData) => exportOdsBytes(snapshot),
  decodeOds: (bytes: Uint8Array | ArrayBuffer) => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    return importOdsBytes(u8);
  },
  encodeXlsb: (snapshot: IWorkbookData) => exportXlsbBytes(snapshot),
  decodeXlsb: (bytes: Uint8Array | ArrayBuffer, workbookName?: string) => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    return importXlsbBytes(u8, workbookName);
  },
  isXlsbBytes,
  evaluateOneVariableDataTable: (
    snapshot: IWorkbookData,
    options: IOneVariableDataTableOptions
  ) => evaluateOneVariableDataTable(snapshot, options),
  evaluateTwoVariableDataTable: (
    snapshot: IWorkbookData,
    options: ITwoVariableDataTableOptions
  ) => evaluateTwoVariableDataTable(snapshot, options),
  inspectXlsx: (snapshot: IWorkbookData) => inspectWorkbookExportCapabilities(snapshot),
  xlsxFidelity: XLSX_FIDELITY_DECLARATION,
  encodeCsv: (snapshot: IWorkbookData) => exportWorksheetCsv(snapshot),
  encodeHtml: (snapshot: IWorkbookData) => exportSheetPrintHtml(snapshot),
  encodePdf: (snapshot: IWorkbookData) => exportWorkbookToPdfBytes(snapshot),
  encodeDocx: (snapshot: IWorkbookData) => exportSheetToDocxBytes(snapshot),
  encodeXls: (snapshot: IWorkbookData) => exportWorkbookToLegacyXlsBytes(snapshot),
  compileWithDataset: compileWorkbookWithDataset,
  anchorCellToSheetPx,
  sheetPxToAnchorCell,
  paginateWorkbook: paginateWorkbookSnapshot,
  paginateAllWorksheets,
  normalizePrintConfig: normalizeWorkbookPrintConfig,
  resolveSheetPrintConfig: resolveWorksheetPrintConfig,
  encryptXlsxBytes,
  decryptXlsxBytes,
  isEncryptedXlsxBytes,
  exportWorkbookChartSvg,
};

const RESOURCE_DRAWING = 'SHEET_DRAWING_PLUGIN';
const DRAWING_TYPE_DOM = 8;
const DEFAULT_CHART_COMPONENT_KEY = 'ExternalSheetChart';
const FEATURE_RESOURCES = [
  'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
  'SHEET_DATA_VALIDATION_PLUGIN',
  'SHEET_FILTER_PLUGIN',
  'SHEET_HYPER_LINK_PLUGIN',
];
const CUSTOM_RANGE_HYPERLINK = 0;

export function createEmptySnapshot(overrides?: Partial<IWorkbookData>): IWorkbookData {
  return {
    id: overrides?.id || 'workbook-1',
    name: overrides?.name ?? '',
    appVersion: RUNTIME.univer,
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet-1'],
    sheets: {
      'sheet-1': {
        id: 'sheet-1',
        name: 'Sheet1',
        rowCount: 84,
        columnCount: 60,
        defaultRowHeight: 20,
        defaultColumnWidth: 74,
        defaultStyle: { vt: 2, ht: 1 },
        cellData: {},
      } as any,
    },
    resources: [],
    ...(overrides ?? {}),
  };
}

function readDrawingsResource(snapshot: Partial<IWorkbookData>): Record<string, any> {
  const res = (snapshot.resources ?? []).find((item) => item?.name === RESOURCE_DRAWING);
  if (!res?.data) return {};
  try {
    return JSON.parse(res.data) || {};
  } catch {
    return {};
  }
}

function writeDrawingsResource(snapshot: Partial<IWorkbookData>, drawings: Record<string, any>): void {
  const resources = (snapshot.resources ?? []).filter((item) => item?.name !== RESOURCE_DRAWING);
  resources.push({ name: RESOURCE_DRAWING, data: JSON.stringify(drawings) });
  snapshot.resources = resources;
}

export function listCharts(
  snapshot: Partial<IWorkbookData>,
  chartComponentKey = DEFAULT_CHART_COMPONENT_KEY
) {
  const charts: Array<{ id: string; sheetId: string; chart: any; box: any }> = [];
  const drawings = readDrawingsResource(snapshot);
  for (const sheetId of Object.keys(drawings)) {
    const items = drawings[sheetId]?.data ?? {};
    for (const id of Object.keys(items)) {
      const d = items[id];
      if (d?.drawingType === DRAWING_TYPE_DOM && d?.componentKey === chartComponentKey) {
        charts.push({ id, sheetId, chart: d.data || {}, box: { ...(d.transform || {}) } });
      }
    }
  }
  return charts;
}

function workbookUsesFeatures(snapshot: Partial<IWorkbookData>): boolean {
  const used = (snapshot.resources ?? []).some((item) => {
    if (!item || !FEATURE_RESOURCES.includes(item.name) || !item.data) return false;
    try {
      const parsed = JSON.parse(item.data);
      return Boolean(parsed) && Object.keys(parsed).some((sid) => parsed[sid] && Object.keys(parsed[sid]).length > 0);
    } catch {
      return false;
    }
  });
  if (used) return true;
  for (const sheet of Object.values(snapshot.sheets ?? {})) {
    const cellData = (sheet as any)?.cellData ?? {};
    for (const rowObj of Object.values(cellData)) {
      for (const cell of Object.values((rowObj as any) ?? {})) {
        const ranges = (cell as any)?.p?.body?.customRanges;
        if (Array.isArray(ranges) && ranges.some((r) => r?.rangeType === CUSTOM_RANGE_HYPERLINK)) {
          return true;
        }
      }
    }
  }
  return false;
}

function workbookUsesDrawings(snapshot: Partial<IWorkbookData>): boolean {
  const drawings = readDrawingsResource(snapshot);
  return Object.keys(drawings).some((sid) => Object.keys(drawings[sid]?.data ?? {}).length > 0);
}

export interface IBrowserSheetsHostIo {
  importSheet?: ISheetIoAdapter['importSheet'];
  exportSheet?: ISheetIoAdapter['exportSheet'];
  browserFormats?: ISheetIoAdapter['browserFormats'];
  serverFormats?: ISheetIoAdapter['serverFormats'];
}

function coerceBrowserSheetFile(
  input: File | Blob | Uint8Array | ArrayBuffer,
  fallbackName = 'imported.xlsx'
): File {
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
}

export interface IBrowserSheetsMountOptions extends ICommandGuardOptions {
  mode?: 'edit' | 'view';
  snapshot?: Partial<IWorkbookData> | null;
  locale?: 'zh-CN' | 'en-US';
  hideHeaders?: boolean;
  recalculateFormulasInView?: boolean;
  defaultIoTarget?: SheetIoTarget;
  io?: IBrowserSheetsHostIo;
  ioAdapter?: ISheetIoAdapter;
  onSave?: (snapshot: IWorkbookData) => void | Promise<void>;
  cellMetaLayout?: SheetCellMetaLayout;
  placeholderSyntax?: SheetPlaceholderSyntax;
  implicitExpand?: SheetImplicitExpand;
  datasetMarkers?: boolean;
  materializeSharedFormulas?: boolean;
  chartComponentKey?: string;
  renderChart?: (
    element: HTMLElement,
    chart: any,
    context: { mode: 'edit' | 'view'; chartId: string; sheetId: string }
  ) => { update?: (chart: any) => void; dispose?: () => void } | void;
  onSelection?: (cell: {
    sheetId: string;
    row: number;
    column: number;
    value: unknown;
    formula: string;
    custom: Record<string, unknown>;
    merged: boolean;
  }) => void;
  onDrop?: (payload: { row: number; column: number; sheetId: string; dataTransfer?: DataTransfer }) => void;
  prepareSnapshot?: (snapshot: IWorkbookData, context: { mode: 'edit' | 'view' }) => IWorkbookData;
  transformSavedSnapshot?: (snapshot: IWorkbookData) => IWorkbookData;
  hiddenMenus?: string[];
}

function normalizeSheetsArgs(
  snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsMountOptions | null,
  maybeOptions?: IBrowserSheetsMountOptions
): { snapshot: Partial<IWorkbookData> | null; options: IBrowserSheetsMountOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('sheets' in snapshotOrOptions) &&
    !('sheetOrder' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserSheetsMountOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IWorkbookData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbook(
  container: HTMLElement,
  snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsMountOptions | null,
  maybeOptions?: IBrowserSheetsMountOptions
) {
  const { snapshot: rawSnapshot, options } = normalizeSheetsArgs(snapshotOrOptions, maybeOptions);
  const mode: 'edit' | 'view' = options.mode === 'edit' ? 'edit' : 'view';
  const chartKey = options.chartComponentKey || DEFAULT_CHART_COMPONENT_KEY;

  let data = cloneSnapshot((rawSnapshot as IWorkbookData) || createEmptySnapshot());
  if (mode === 'view') {
    const drawings = readDrawingsResource(data);
    let changed = false;
    for (const sid of Object.keys(drawings)) {
      const items = drawings[sid]?.data ?? {};
      for (const id of Object.keys(items)) {
        if (items[id] && items[id].allowTransform !== false) {
          items[id].allowTransform = false;
          changed = true;
        }
      }
    }
    if (changed) writeDrawingsResource(data, drawings);
  }
  if (options.hideHeaders) {
    for (const sid of Object.keys(data.sheets ?? {})) {
      const sh = (data.sheets as any)[sid];
      sh.rowHeader = { width: 46, ...(sh.rowHeader ?? {}), hidden: 1 };
      sh.columnHeader = { height: 20, ...(sh.columnHeader ?? {}), hidden: 1 };
    }
  }
  if (options.prepareSnapshot) {
    data = options.prepareSnapshot(data, { mode });
  }

  void workbookUsesDrawings;
  void workbookUsesFeatures;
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
    featureMod.SheetsThreadCommentUIZhCN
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
    featureMod.SheetsThreadCommentUIEnUS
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
      header: mode === 'edit',
      toolbar: mode === 'edit',
      contextMenu: mode === 'edit',
      footer: mode === 'edit' ? true : true,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsUIPlugin);
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverSheetsUIPlugin, {
      formulaBar: mode === 'edit',
      footer:
        mode === 'edit'
          ? undefined
          : { sheetBar: true, statisticBar: false, menus: false, zoomSlider: false },
    } as any);
    univer.registerPlugin(UniverSheetsFormulaPlugin, {
      initialFormulaComputing:
        mode === 'edit' || options.recalculateFormulasInView
          ? CalculationMode.WHEN_EMPTY
          : CalculationMode.NO_CALCULATION,
    });
    univer.registerPlugin(UniverSheetsFormulaUIPlugin);
    univer.registerPlugin(UniverSheetsNumfmtPlugin);
    univer.registerPlugin(UniverSheetsNumfmtUIPlugin);

    if (drawingMod) {
      univer.registerPlugin(drawingMod.UniverDrawingPlugin);
      univer.registerPlugin(drawingMod.UniverDrawingUIPlugin);
      univer.registerPlugin(drawingMod.UniverSheetsDrawingPlugin);
      univer.registerPlugin(drawingMod.UniverSheetsDrawingUIPlugin);
    }
    if (featureMod) {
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
    }

    const cellMetaLayout: SheetCellMetaLayout = options.cellMetaLayout ?? 'nested';
    const placeholderSyntax: SheetPlaceholderSyntax = options.placeholderSyntax ?? 'dollar';
    const implicitExpand: SheetImplicitExpand = options.implicitExpand ?? 'none';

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
      datasetMarkers: options.datasetMarkers ?? mode === 'edit',
      ...(resolvedIoAdapter ? { io: resolvedIoAdapter } : {}),
    });

    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    drawingMod?.bindSheetDrawingImportRender(injector);
    const templateService = injector.get(ISheetTemplateService);
    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let workbook: any = null;

    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => workbook?.save(),
    });

    if (mode === 'edit') {
      registerExtraChineseFonts(univerAPI);
    }

    if (drawingMod && options.renderChart) {
      const { createElement, useEffect, useRef } = drawingMod;
      const ChartHost = function ExternalSheetChartHost(props: any) {
        const elementRef = useRef<HTMLDivElement | null>(null);
        const instanceRef = useRef<{ update?: (c: any) => void; dispose?: () => void } | null>(null);
        useEffect(() => {
          const chart = props.data || {};
          if (elementRef.current) {
            instanceRef.current =
              (options.renderChart!(elementRef.current, chart, {
                mode,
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
    const embeddedCharts = (data as any)?.__templateMetadata?.charts;
    if (Array.isArray(embeddedCharts) && embeddedCharts.length > 0) {
      templateService.setCharts(unitId, cloneSnapshot(embeddedCharts));
    }
    if (mode === 'view') {
      await workbook.getWorkbookPermission().setReadOnly();
    }

    const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: mode === 'view' });
    const disposables: Array<{ dispose?: () => void }> = [
      guard.disposable,
      { dispose: () => dirtyTracker.dispose() },
    ];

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
      const selections = univer.__getInjector().get(SheetsSelectionsService);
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

      if (univerAPI.Event?.SheetValueChanged) {
        disposables.push(
          univerAPI.addEvent(univerAPI.Event.SheetValueChanged, ({ effectedRanges }: any) => {
            const sheet = workbook.getActiveSheet();
            const pos = sheet && getActiveCellPos();
            if (!pos) return;
            const hit = (effectedRanges ?? []).some((item: any) => {
              const r = item.getRange();
              return (
                item.getUnitId() === workbook.getId() &&
                item.getSheetId() === sheet.getSheetId() &&
                pos.row >= r.startRow &&
                pos.row <= r.endRow &&
                pos.column >= r.startColumn &&
                pos.column <= r.endColumn
              );
            });
            if (hit) options.onSelection!(buildCellInfo(sheet, pos.row, pos.column));
          })
        );
      }
    }

    if (options.onDrop && univerAPI.Event?.Drop) {
      disposables.push(
        univerAPI.addEvent(univerAPI.Event.Drop, (params: any) => {
          const sheet = params.worksheet ?? workbook.getActiveSheet();
          options.onDrop!({
            row: params.row,
            column: params.column,
            sheetId: sheet ? sheet.getSheetId() : '',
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
      syncSavedTemplateCharts(saved, templateService.getCharts(workbook.getId()));
      if (options.transformSavedSnapshot) {
        saved = options.transformSavedSnapshot(saved);
      }
      return saved;
    };

    const ioService = injector.get(ISheetIoService);
    const loadSnapshot = async (nextSnap: Partial<IWorkbookData>) => {
      assertValidWorkbookSnapshot(nextSnap);
      const prevSnap = cloneSnapshot(workbook.save());
      const prevCharts = cloneSnapshot(templateService.getCharts(unitId));
      const prepared = cloneSnapshot(nextSnap as IWorkbookData);

      let ok = false;
      try {
        ok = await dirtyTracker.runIgnoredAsync(() =>
          commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
            unitId,
            workbookData: prepared,
          })
        );
      } catch (err) {
        await dirtyTracker.runIgnoredAsync(() =>
          commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
            unitId,
            workbookData: prevSnap,
          })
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
          commandService.executeCommand(ApplyImportedWorkbookDataCommand.id, {
            unitId,
            workbookData: prevSnap,
          })
        );
        templateService.setCharts(unitId, prevCharts);
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Excel 工作簿快照载入失败');
      }

      const nextCharts = (prepared as any)?.__templateMetadata?.charts;
      templateService.setCharts(unitId, Array.isArray(nextCharts) ? cloneSnapshot(nextCharts) : []);
      if (mode === 'edit') {
        dirtyTracker.markDirty();
      }
      return saveSnapshot();
    };

    return {
      type: 'excel' as const,
      mode,
      univerAPI,
      workbook,
      getActiveCell,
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
        return ioService.importSheetWithReport(coerceBrowserSheetFile(file, importOptions.fileName), {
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
          coerceBrowserSheetFile(file, importOptions.fileName),
          {
            unitId,
            target: importOptions.target ?? options.defaultIoTarget ?? 'auto',
            signal: importOptions.signal,
          }
        );
        throwIfBrowserAborted(importOptions.signal);
        return loadSnapshot(res.snapshot);
      },
      getBlocked: guard.getBlocked,
      listBoundCells: () =>
        scanWorkbookBoundCells(workbook.save(), undefined, {
          implicitExpand: templateService.getImplicitExpand(workbook.getId()),
        }),
      bindCellDataset(
        row: number,
        column: number,
        expression: string,
        syntax?: SheetPlaceholderSyntax
      ) {
        return commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
          unitId: workbook.getId(),
          subUnitId: workbook.getActiveSheet().getSheetId(),
          row,
          col: column,
          expression,
          ...(syntax ? { syntax } : {}),
        });
      },
      setCellMeta(
        row: number,
        column: number,
        meta: Partial<ISheetCellYudaoMeta> | null
      ) {
        return commandService.syncExecuteCommand(SetSheetCellMetaCommand.id, {
          unitId: workbook.getId(),
          subUnitId: workbook.getActiveSheet().getSheetId(),
          row,
          col: column,
          meta,
        });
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
            allowTransform: mode === 'edit',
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
        if (added && mode === 'edit') {
          dirtyTracker.markDirty();
        }
        return added ? id : null;
      },
      updateChart(id: string, chart: any) {
        const sheet = findChartSheet(id);
        if (!sheet) return false;
        sheet.updateFloatDom(id, { data: chart });
        if (mode === 'edit') {
          dirtyTracker.markDirty();
        }
        return true;
      },
      removeChart(id: string) {
        const sheet = findChartSheet(id);
        if (!sheet) return false;
        sheet.removeFloatDom(id);
        if (mode === 'edit') {
          dirtyTracker.markDirty();
        }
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
