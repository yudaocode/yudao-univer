import {
  IResourceLoaderService,
  IUniverInstanceService,
  LocaleType,
  mergeLocales,
  Univer,
  type IWorkbookData,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIEnUS from '@univerjs/drawing-ui/locale/en-US';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceEnUS from '@univerjs/find-replace/locale/en-US';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting';
import { UniverSheetsConditionalFormattingUIPlugin } from '@univerjs/sheets-conditional-formatting-ui';
import SheetsCFUIEnUS from '@univerjs/sheets-conditional-formatting-ui/locale/en-US';
import SheetsCFUIZhCN from '@univerjs/sheets-conditional-formatting-ui/locale/zh-CN';
import { UniverSheetsCrosshairHighlightPlugin } from '@univerjs/sheets-crosshair-highlight';
import SheetsCrosshairEnUS from '@univerjs/sheets-crosshair-highlight/locale/en-US';
import SheetsCrosshairZhCN from '@univerjs/sheets-crosshair-highlight/locale/zh-CN';
import { UniverSheetsDataValidationPlugin } from '@univerjs/sheets-data-validation';
import { UniverSheetsDataValidationUIPlugin } from '@univerjs/sheets-data-validation-ui';
import SheetsDVUIEnUS from '@univerjs/sheets-data-validation-ui/locale/en-US';
import SheetsDVUIZhCN from '@univerjs/sheets-data-validation-ui/locale/zh-CN';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { UniverSheetsDrawingUIPlugin } from '@univerjs/sheets-drawing-ui';
import SheetsDrawingUIEnUS from '@univerjs/sheets-drawing-ui/locale/en-US';
import SheetsDrawingUIZhCN from '@univerjs/sheets-drawing-ui/locale/zh-CN';
import { UniverSheetsFilterPlugin } from '@univerjs/sheets-filter';
import { UniverSheetsFilterUIPlugin } from '@univerjs/sheets-filter-ui';
import SheetsFilterUIEnUS from '@univerjs/sheets-filter-ui/locale/en-US';
import SheetsFilterUIZhCN from '@univerjs/sheets-filter-ui/locale/zh-CN';
import { UniverSheetsFindReplacePlugin } from '@univerjs/sheets-find-replace';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsFormulaUIPlugin } from '@univerjs/sheets-formula-ui';
import SheetsFormulaUIEnUS from '@univerjs/sheets-formula-ui/locale/en-US';
import SheetsFormulaUIZhCN from '@univerjs/sheets-formula-ui/locale/zh-CN';
import { UniverSheetsHyperLinkPlugin } from '@univerjs/sheets-hyper-link';
import { UniverSheetsHyperLinkUIPlugin } from '@univerjs/sheets-hyper-link-ui';
import SheetsHyperLinkUIEnUS from '@univerjs/sheets-hyper-link-ui/locale/en-US';
import SheetsHyperLinkUIZhCN from '@univerjs/sheets-hyper-link-ui/locale/zh-CN';
import { UniverSheetsNotePlugin } from '@univerjs/sheets-note';
import { UniverSheetsNoteUIPlugin } from '@univerjs/sheets-note-ui';
import SheetsNoteUIEnUS from '@univerjs/sheets-note-ui/locale/en-US';
import SheetsNoteUIZhCN from '@univerjs/sheets-note-ui/locale/zh-CN';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import { UniverSheetsNumfmtUIPlugin } from '@univerjs/sheets-numfmt-ui';
import SheetsNumfmtUIEnUS from '@univerjs/sheets-numfmt-ui/locale/en-US';
import SheetsNumfmtUIZhCN from '@univerjs/sheets-numfmt-ui/locale/zh-CN';
import { UniverSheetsSortPlugin } from '@univerjs/sheets-sort';
import { UniverSheetsSortUIPlugin } from '@univerjs/sheets-sort-ui';
import SheetsSortUIEnUS from '@univerjs/sheets-sort-ui/locale/en-US';
import SheetsSortUIZhCN from '@univerjs/sheets-sort-ui/locale/zh-CN';
import { UniverSheetsTablePlugin } from '@univerjs/sheets-table';
import SheetsTableEnUS from '@univerjs/sheets-table/locale/en-US';
import SheetsTableZhCN from '@univerjs/sheets-table/locale/zh-CN';
import { UniverSheetsTableUIPlugin } from '@univerjs/sheets-table-ui';
import SheetsTableUIEnUS from '@univerjs/sheets-table-ui/locale/en-US';
import SheetsTableUIZhCN from '@univerjs/sheets-table-ui/locale/zh-CN';
import { UniverSheetsThreadCommentPlugin } from '@univerjs/sheets-thread-comment';
import SheetsThreadCommentEnUS from '@univerjs/sheets-thread-comment/locale/en-US';
import SheetsThreadCommentZhCN from '@univerjs/sheets-thread-comment/locale/zh-CN';
import { UniverSheetsThreadCommentUIPlugin } from '@univerjs/sheets-thread-comment-ui';
import SheetsThreadCommentUIEnUS from '@univerjs/sheets-thread-comment-ui/locale/en-US';
import SheetsThreadCommentUIZhCN from '@univerjs/sheets-thread-comment-ui/locale/zh-CN';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import SheetsUIEnUS from '@univerjs/sheets-ui/locale/en-US';
import SheetsUIZhCN from '@univerjs/sheets-ui/locale/zh-CN';
import SheetsEnUS from '@univerjs/sheets/locale/en-US';
import SheetsZhCN from '@univerjs/sheets/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIEnUS from '@univerjs/thread-comment-ui/locale/en-US';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import '@univerjs/ui/facade';
import '@univerjs/docs/facade';
import '@univerjs/docs-ui/facade';
import '@univerjs/engine-formula/facade';
import '@univerjs/sheets/facade';
import '@univerjs/sheets-ui/facade';
import '@univerjs/sheets-formula/facade';
import '@univerjs/sheets-formula-ui/facade';
import '@univerjs/sheets-numfmt/facade';
import '@univerjs/sheets-filter/facade';
import '@univerjs/sheets-sort/facade';
import '@univerjs/sheets-data-validation/facade';
import '@univerjs/sheets-conditional-formatting/facade';
import '@univerjs/sheets-drawing/facade';
import '@univerjs/sheets-drawing-ui/facade';
import '@univerjs/sheets-find-replace/facade';
import '@univerjs/sheets-hyper-link/facade';
import '@univerjs/sheets-hyper-link-ui/facade';
import '@univerjs/sheets-note/facade';
import '@univerjs/sheets-table/facade';
import '@univerjs/thread-comment/facade';
import '@univerjs/sheets-thread-comment/facade';
import '@univerjs/sheets-crosshair-highlight/facade';
import '@univerjs/watermark/facade';
import {
  anchorCellToSheetPx,
  ApplyImportedWorkbookDataCommand,
  compileWorkbookWithDataset,
  exportSheetToDocxBytes,
  exportWorkbookToLegacyXlsBytes,
  exportWorkbookToPdfBytes,
  exportWorksheetCsv,
  exportXlsxBytes,
  exportXlsxBytesWithReport,
  inspectWorkbookExportCapabilities,
  type ISheetAllWorksheetsPaginationResult,
  type ISheetIoAdapter,
  ISheetIoService,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  type IXlsxSheetGeometry,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  parseXlsxBytesToWorkbookData,
  parseXlsxBytesWithReport,
  type SheetCellMetaLayout,
  type SheetImplicitExpand,
  type SheetIoTarget,
  SheetIoTargetError,
  type SheetPlaceholderSyntax,
  sheetPxToAnchorCell,
  UniverSheetsExtPlugin,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
} from '@yudaocode/univer-sheets';
import '@yudaocode/univer-sheets/facade';
import {
  UniverSheetsExtUIPlugin,
  UpdateSheetsUIFeaturesOperation,
} from '@yudaocode/univer-sheets-ui';
import YudaoSheetsUIEnUS from '@yudaocode/univer-sheets-ui/locale/en-US';
import YudaoSheetsUIZhCN from '@yudaocode/univer-sheets-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import {
  assertValidWorkbookSnapshot,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  createCommandDirtyTracker,
  createDirtyBaselineScope,
  createIdempotentDispose,
  type ICommandDirtyTracker,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
  throwIfBrowserAborted,
} from '../browser-src/shared-hooks';
import { attachEmbedFacade, getSharedEmbedRegistry } from './embed-manager';
import { deepCloneSnapshot } from './history-compare';
import { attachMountOverlays } from './mount-overlays';
import { installSharedRuntimeFacade } from './runtime-facade';
import { bindSheetDrawingImportRender } from './sheet-drawing-import-render';
import type {
  DesignerMode,
  IDesignerHandle,
  IHostDatasetDefinition,
  IMountWorkbookOptions,
} from './types';

installSharedRuntimeFacade();

export {
  defaultTheme,
  greenTheme,
  exportXlsxBytes as encodeXlsx,
  exportXlsxBytesWithReport as encodeXlsxWithReport,
  exportXlsxBytesWithReport,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
  anchorCellToSheetPx,
  sheetPxToAnchorCell,
  paginateWorkbookSnapshot,
  paginateAllWorksheets,
  exportWorkbookToLegacyXlsBytes as encodeXls,
  exportSheetToDocxBytes as encodeSheetDocx,
  parseXlsxBytesToWorkbookData as decodeXlsx,
  parseXlsxBytesWithReport as decodeXlsxWithReport,
  exportWorksheetCsv as encodeCsv,
  exportWorkbookToPdfBytes as encodeSheetPdf,
  inspectWorkbookExportCapabilities,
  type ISheetAllWorksheetsPaginationResult,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  type IXlsxSheetGeometry,
};

const TEMPLATE_METADATA_RESOURCE_KEYS = new Set([
  'YUDAO_UNIVER_SHEETS_EXT_PLUGIN',
  'YUDAO_SHEETS_TEMPLATE_RESOURCE',
  'SHEET_TEMPLATE_METADATA',
  'SHEET_TEMPLATE_METADATA_PLUGIN',
]);

function extractEmbeddedSheetTemplateMetadata(
  snapshot: Partial<IWorkbookData> | undefined
): ISheetTemplateMetadata | undefined {
  if (!snapshot) return undefined;
  const rec = snapshot as Record<string, unknown>;
  const direct = (rec.templateMetadata ?? rec.__templateMetadata) as
    | ISheetTemplateMetadata
    | undefined;
  if (direct && typeof direct === 'object') {
    return deepCloneSnapshot(direct);
  }
  for (const res of snapshot.resources ?? []) {
    if (TEMPLATE_METADATA_RESOURCE_KEYS.has(res.name) && typeof res.data === 'string' && res.data) {
      try {
        const parsed = JSON.parse(res.data);
        if (parsed && typeof parsed === 'object') {
          return parsed as ISheetTemplateMetadata;
        }
      } catch {
        // Ignore malformed custom resource JSON
      }
    }
  }
  return undefined;
}

function buildSheetIoAdapterFromOptions(options: IMountWorkbookOptions): ISheetIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  const dictMap = new Map(
    (options.dicts ?? []).map((d) => [d.dictType, d.options])
  );
  return {
    name: options.onExport || options.onImport ? 'host-bridge-sheet-io' : 'browser-default',
    defaultIoTarget: options.defaultIoTarget,
    browserFormats: options.browserFormats,
    serverFormats: options.serverFormats,
    renderChart: options.renderChart as ISheetIoAdapter['renderChart'],
    loadDictOptions: dictMap.size > 0 ? async (code) => dictMap.get(code) ?? [] : undefined,
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importSheet: options.onImport
      ? async (file, ctx) => {
          throwIfBrowserAborted(ctx?.signal);
          const res = await options.onImport!(file, 'server', { signal: ctx?.signal });
          throwIfBrowserAborted(ctx?.signal);
          return res as any;
        }
      : undefined,
    exportSheet: options.onExport
      ? async (ctx) => {
          throwIfBrowserAborted(ctx.signal);
          const res = await options.onExport!({
            format: ctx.format,
            snapshot: ctx.snapshot,
            target: 'server',
            signal: ctx.signal,
          });
          throwIfBrowserAborted(ctx.signal);
          if (res instanceof Uint8Array) return res;
          if (res instanceof ArrayBuffer) return new Uint8Array(res);
          if (typeof res === 'string') return new TextEncoder().encode(res);
          if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
          throw new SheetIoTargetError('服务端导出未返回有效字节流，请检查导出接口或切换为浏览器处理', {
            code: 'TARGET_EXECUTION_FAILED',
            target: 'server',
            suggestedFallback: 'browser',
          });
        }
      : undefined,
  };
}

export function mountWorkbook(
  container: HTMLElement,
  options: IMountWorkbookOptions = {}
): IDesignerHandle<Partial<IWorkbookData>> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const showWorkbench = mode === 'workbench' && !options.readOnly;
  let currentDatasets: IHostDatasetDefinition[] | undefined = options.datasets
    ? deepCloneSnapshot(options.datasets)
    : undefined;

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(
        DesignZhCN,
        UIZhCN,
        DocsUIZhCN,
        DrawingUIZhCN,
        SheetsZhCN,
        SheetsUIZhCN,
        SheetsDrawingUIZhCN,
        SheetsFormulaUIZhCN,
        SheetsNumfmtUIZhCN,
        SheetsFilterUIZhCN,
        SheetsSortUIZhCN,
        SheetsDVUIZhCN,
        SheetsCFUIZhCN,
        SheetsHyperLinkUIZhCN,
        SheetsNoteUIZhCN,
        SheetsCrosshairZhCN,
        FindReplaceZhCN,
        SheetsTableZhCN,
        SheetsTableUIZhCN,
        ThreadCommentUIZhCN,
        SheetsThreadCommentZhCN,
        SheetsThreadCommentUIZhCN,
        YudaoSheetsUIZhCN
      ),
      [LocaleType.EN_US]: mergeLocales(
        DesignEnUS,
        UIEnUS,
        DocsUIEnUS,
        DrawingUIEnUS,
        SheetsEnUS,
        SheetsUIEnUS,
        SheetsDrawingUIEnUS,
        SheetsFormulaUIEnUS,
        SheetsNumfmtUIEnUS,
        SheetsFilterUIEnUS,
        SheetsSortUIEnUS,
        SheetsDVUIEnUS,
        SheetsCFUIEnUS,
        SheetsHyperLinkUIEnUS,
        SheetsNoteUIEnUS,
        SheetsCrosshairEnUS,
        FindReplaceEnUS,
        SheetsTableEnUS,
        SheetsTableUIEnUS,
        ThreadCommentUIEnUS,
        SheetsThreadCommentEnUS,
        SheetsThreadCommentUIEnUS,
        YudaoSheetsUIEnUS
      ),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsUIPlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsUIPlugin);
  univer.registerPlugin(UniverDrawingPlugin);
  univer.registerPlugin(UniverDrawingUIPlugin);
  univer.registerPlugin(UniverSheetsDrawingPlugin);
  univer.registerPlugin(UniverSheetsDrawingUIPlugin);
  univer.registerPlugin(UniverSheetsFormulaPlugin);
  univer.registerPlugin(UniverSheetsFormulaUIPlugin);
  univer.registerPlugin(UniverSheetsNumfmtPlugin);
  univer.registerPlugin(UniverSheetsNumfmtUIPlugin);
  univer.registerPlugin(UniverSheetsFilterPlugin);
  univer.registerPlugin(UniverSheetsFilterUIPlugin);
  univer.registerPlugin(UniverSheetsSortPlugin);
  univer.registerPlugin(UniverSheetsSortUIPlugin);
  univer.registerPlugin(UniverSheetsDataValidationPlugin);
  univer.registerPlugin(UniverSheetsDataValidationUIPlugin);
  univer.registerPlugin(UniverSheetsConditionalFormattingPlugin);
  univer.registerPlugin(UniverSheetsConditionalFormattingUIPlugin);
  univer.registerPlugin(UniverSheetsHyperLinkPlugin);
  univer.registerPlugin(UniverSheetsHyperLinkUIPlugin);
  univer.registerPlugin(UniverSheetsNotePlugin);
  univer.registerPlugin(UniverSheetsNoteUIPlugin);
  univer.registerPlugin(UniverSheetsCrosshairHighlightPlugin);
  univer.registerPlugin(UniverFindReplacePlugin);
  univer.registerPlugin(UniverSheetsFindReplacePlugin);
  univer.registerPlugin(UniverSheetsTablePlugin);
  univer.registerPlugin(UniverSheetsTableUIPlugin);
  univer.registerPlugin(UniverThreadCommentPlugin);
  univer.registerPlugin(UniverThreadCommentUIPlugin);
  univer.registerPlugin(UniverSheetsThreadCommentPlugin);
  univer.registerPlugin(UniverSheetsThreadCommentUIPlugin);
  univer.registerPlugin(UniverWatermarkPlugin);

  const cellMetaLayout: SheetCellMetaLayout = options.cellMetaLayout ?? 'nested';
  const placeholderSyntax: SheetPlaceholderSyntax = options.placeholderSyntax ?? 'dollar';
  const implicitExpand: SheetImplicitExpand = options.implicitExpand ?? 'none';

  univer.registerPlugin(UniverSheetsExtPlugin, {
    io: buildSheetIoAdapterFromOptions(options),
    defaultIoTarget: options.defaultIoTarget,
    cellMetaLayout,
    placeholderSyntax,
    implicitExpand,
  });
  univer.registerPlugin(UniverSheetsExtUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { datasetBinding: true, printTemplate: true }
      : { datasetBinding: false, printTemplate: false },
    ...(options.ioModal ? { ioModal: options.ioModal } : {}),
  });
  bindSheetDrawingImportRender(univer.__getInjector());

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );
  const dictRecord = Object.fromEntries(
    (options.dicts ?? []).map((d) => [d.dictType, d.options])
  );

  const buildHostMetadata = (
    datasets: IHostDatasetDefinition[] | undefined
  ): ISheetTemplateMetadata | undefined => {
    const mappedDatasets = datasets?.map((ds) => ({
      id: ds.code,
      name: ds.name,
      isList: ds.isList ?? true,
      fields: ds.fields.map((f) => ({
        key: f.key.includes('.') || f.key.startsWith('#') ? f.key : `${ds.code}.${f.key}`,
        label: f.label,
        isListField: f.isListField ?? ds.isList,
        sampleValue: f.sampleValue,
      })),
    }));

    if (options.metadata) {
      return {
        ...deepCloneSnapshot(options.metadata),
        ...(options.placeholderSyntax && !options.metadata.placeholderSyntax
          ? { placeholderSyntax: options.placeholderSyntax }
          : {}),
        ...(mappedDatasets && !options.metadata.datasets ? { datasets: mappedDatasets } : {}),
      };
    }

    if (datasets || options.dicts) {
      return {
        placeholderSyntax,
        dicts: Object.keys(dictRecord).length > 0 ? dictRecord : undefined,
        datasets: mappedDatasets ?? [],
      };
    }

    return undefined;
  };

  const prepareWorkbookPayload = (rawSnapshot: Partial<IWorkbookData> | undefined) => {
    const cloned = deepCloneSnapshot(rawSnapshot ?? {});
    if (
      cloned.sheets &&
      Object.keys(cloned.sheets).length > 0 &&
      (!cloned.sheetOrder || cloned.sheetOrder.length === 0)
    ) {
      cloned.sheetOrder = Object.keys(cloned.sheets);
    }
    return cloned;
  };

  const initialSnapshot = prepareWorkbookPayload(options.snapshot);
  const initialEmbeddedMeta = extractEmbeddedSheetTemplateMetadata(initialSnapshot);
  const initialHostMeta = buildHostMetadata(currentDatasets);
  const initialMetadata =
    initialEmbeddedMeta || initialHostMeta
      ? {
          ...(initialHostMeta ?? {}),
          ...(initialEmbeddedMeta ?? {}),
          ...(initialHostMeta?.datasets && !initialEmbeddedMeta?.datasets
            ? { datasets: initialHostMeta.datasets }
            : {}),
        }
      : undefined;

  let currentWb = univerAPI.createEnterpriseWorkbook(initialSnapshot, initialMetadata);
  let currentUnitId = currentWb.getId();

  const isReadOnlyMode = Boolean(options.readOnly || mode === 'view');
  const baselineScope = createDirtyBaselineScope({
    readOnly: isReadOnlyMode,
  });
  let dirtyTracker: ICommandDirtyTracker = createCommandDirtyTracker(univer, currentUnitId, {
    readOnly: isReadOnlyMode,
    scope: baselineScope,
  });

  const rebindDirtyTracker = (unitId: string, opts?: { bumpEpoch?: boolean; preserveIdentity?: boolean }) => {
    dirtyTracker.dispose();
    if (opts?.bumpEpoch) {
      baselineScope.bumpEpoch();
    }
    dirtyTracker = createCommandDirtyTracker(univer, unitId, {
      readOnly: isReadOnlyMode,
      scope: baselineScope,
      preserveDetachedIdentity: opts?.preserveIdentity,
    });
  };

  const saveCompleteSnapshot = (): IWorkbookData => {
    const rawSaved = currentWb.save();
    try {
      const resourceLoader = currentWb.getInjector().get(IResourceLoaderService);
      const withPluginResources = resourceLoader.saveUnit<IWorkbookData>(currentUnitId);
      if (withPluginResources?.resources) {
        const mergedByName = new Map<string, { name: string; data: string }>();
        for (const r of rawSaved.resources ?? []) {
          mergedByName.set(r.name, r);
        }
        for (const r of withPluginResources.resources) {
          if (r.data && r.data !== '{}' && r.data !== '[]') {
            mergedByName.set(r.name, r);
          } else if (!mergedByName.has(r.name)) {
            mergedByName.set(r.name, r);
          }
        }
        rawSaved.resources = Array.from(mergedByName.values());
      }
    } catch {
      // Fallback to rawSaved when resource loader is unavailable
    }
    return rawSaved;
  };

  const handle: IDesignerHandle<Partial<IWorkbookData>> = {
    type: 'excel',
    univer,
    univerAPI,
    get unitId() {
      return currentUnitId;
    },
    getSnapshot: () => saveCompleteSnapshot(),
    getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IWorkbookData> => ({
      snapshot: saveCompleteSnapshot(),
      saveToken: baselineScope.captureSaveToken(),
    }),
    captureSaveToken: () => baselineScope.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      assertValidWorkbookSnapshot(nextSnapshot);
      const prevSnap = deepCloneSnapshot(saveCompleteSnapshot());
      const prevMeta = deepCloneSnapshot(currentWb.getTemplateMetadata());
      const templateService = univer.__getInjector().get(ISheetTemplateService);
      const prevCharts = deepCloneSnapshot(templateService.getCharts(currentUnitId));
      const clonedSnapshot = prepareWorkbookPayload(nextSnapshot);
      const embeddedMeta = extractEmbeddedSheetTemplateMetadata(clonedSnapshot);
      const hostMeta = buildHostMetadata(currentDatasets);
      const mergedMetadata =
        embeddedMeta || hostMeta || Object.keys(prevMeta).length > 0
          ? {
              ...prevMeta,
              ...(hostMeta ?? {}),
              ...(embeddedMeta ?? {}),
              ...(hostMeta?.datasets && !embeddedMeta?.datasets
                ? { datasets: hostMeta.datasets }
                : {}),
            }
          : undefined;

      dirtyTracker.dispose();
      const disposedViaApi = univerAPI.disposeUnit?.(currentUnitId);
      if (!disposedViaApi) {
        try {
          univer.__getInjector().get(IUniverInstanceService).disposeUnit(currentUnitId);
        } catch {
          // Unit already disposed
        }
      }

      try {
        currentWb = univerAPI.createEnterpriseWorkbook(clonedSnapshot, mergedMetadata);
        currentUnitId = currentWb.getId();
      } catch (err) {
        currentWb = univerAPI.createEnterpriseWorkbook(prevSnap, prevMeta);
        currentUnitId = currentWb.getId();
        templateService.setCharts(currentUnitId, prevCharts);
        rebindDirtyTracker(currentUnitId, { preserveIdentity: true });
        throw new BrowserSnapshotLoadError(
          'LOAD_FAILED',
          `Excel 工作簿快照载入失败：${(err as Error)?.message || String(err)}`,
          err
        );
      }

      const nextCharts = (clonedSnapshot as any)?.__templateMetadata?.charts ?? embeddedMeta?.charts;
      if (Array.isArray(nextCharts)) {
        templateService.setCharts(currentUnitId, deepCloneSnapshot(nextCharts));
      }
      rebindDirtyTracker(currentUnitId, { bumpEpoch: true });
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      assertValidWorkbookSnapshot(importedSnapshot);
      const clonedSnapshot = prepareWorkbookPayload(importedSnapshot);
      const embeddedMeta = extractEmbeddedSheetTemplateMetadata(clonedSnapshot);
      dirtyTracker.runIgnored(() => currentWb.importWorkbookData(clonedSnapshot, embeddedMeta));
      rebindDirtyTracker(currentUnitId, { bumpEpoch: true });
    },
    isDirty: () => baselineScope.isDirty(),
    markSaved: (token?: BrowserSaveToken, saveOptions?: IMarkSavedOptions) =>
      baselineScope.markSaved(token, saveOptions),
    onDirtyChange: (cb) => baselineScope.onDirtyChange(cb),
    getIoCapabilities: () => currentWb.getIoCapabilities(),
    stageImport: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as SheetIoTarget;
      const ioService = univer.__getInjector().get(ISheetIoService);
      const res = await ioService.importSheetWithReport(file, {
        unitId: currentUnitId,
        target,
        signal: impOpts?.signal,
      });
      return {
        snapshot: res.snapshot,
        warnings: res.warnings,
        executedBy: res.executedBy,
        fileName: res.fileName,
      };
    },
    setMode: async (nextMode) => {
      const wantWorkbench = nextMode === 'workbench' && !options.readOnly;
      dirtyTracker.runIgnored(() => {
        try {
          univerAPI.syncExecuteCommand(UpdateSheetsUIFeaturesOperation.id, {
            features: {
              datasetBinding: wantWorkbench,
              printTemplate: wantWorkbench,
            },
          });
        } catch {
          // Optional UI command guard
        }
      });
    },
    setDatasets: (datasets) => {
      currentDatasets = deepCloneSnapshot(datasets);
      dirtyTracker.runIgnored(() => {
        const prev = currentWb.getTemplateMetadata();
        const hostMeta = buildHostMetadata(currentDatasets);
        currentWb.setTemplateMetadata({
          ...prev,
          ...(hostMeta ?? {}),
        });
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const format = (expOpts?.format ?? 'xlsx').toLowerCase();
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as SheetIoTarget;
      const wbAny = currentWb as unknown as Record<string, unknown>;

      if (format === 'csv') return currentWb.exportCsv(expOpts?.data, { target, signal: expOpts?.signal } as any);
      if (format === 'html') return currentWb.exportPrintHtml(expOpts?.data, undefined, { target, signal: expOpts?.signal } as any);
      if (format === 'pdf') return currentWb.exportPdf(expOpts?.data, undefined, { target, signal: expOpts?.signal } as any);

      const compileIfNeeded = (snap: IWorkbookData): IWorkbookData => {
        if (!expOpts?.data) return snap;
        const tplMeta = currentWb.getTemplateMetadata();
        const effImplicit = currentWb
          .getInjector()
          .get(ISheetTemplateService)
          .getImplicitExpand(currentUnitId);
        return compileWorkbookWithDataset(snap, expOpts.data, {
          implicitExpand: effImplicit,
          loopBlocks: tplMeta.loopBlocks,
          conditionProperties: tplMeta.conditionProperties,
          drillLinks: tplMeta.drillLinks,
          customGroupBuckets: tplMeta.customGroupBuckets,
          queryParamFields: tplMeta.queryParamFields,
        });
      };

      if (format === 'xls') {
        if (typeof wbAny.exportXls === 'function') {
          return (wbAny.exportXls as (d?: Record<string, unknown>, o?: { target?: SheetIoTarget; signal?: AbortSignal }) => Promise<Uint8Array>)(
            expOpts?.data,
            { target, signal: expOpts?.signal }
          );
        }
        if (typeof currentWb.exportLegacyXls === 'function') {
          return currentWb.exportLegacyXls(expOpts?.data, { target, signal: expOpts?.signal } as any);
        }
        const compiled = compileIfNeeded(saveCompleteSnapshot());
        if (options.onExport && target === 'server') {
          const hostRes = await options.onExport({
            format: 'xls',
            snapshot: compiled,
            target: 'server',
            signal: expOpts?.signal,
          });
          throwIfBrowserAborted(expOpts?.signal);
          if (hostRes instanceof Uint8Array) return hostRes;
          if (hostRes instanceof Blob) return new Uint8Array(await hostRes.arrayBuffer());
        }
        return exportWorkbookToLegacyXlsBytes(compiled);
      }

      if (format === 'docx') {
        if (typeof wbAny.exportDocx === 'function') {
          return (wbAny.exportDocx as (d?: Record<string, unknown>, o?: { target?: SheetIoTarget; signal?: AbortSignal }) => Promise<Uint8Array>)(
            expOpts?.data,
            { target, signal: expOpts?.signal }
          );
        }
        const compiled = compileIfNeeded(saveCompleteSnapshot());
        if (options.onExport && target === 'server') {
          const hostRes = await options.onExport({
            format: 'docx',
            snapshot: compiled,
            target: 'server',
            signal: expOpts?.signal,
          });
          throwIfBrowserAborted(expOpts?.signal);
          if (hostRes instanceof Uint8Array) return hostRes;
          if (hostRes instanceof Blob) return new Uint8Array(await hostRes.arrayBuffer());
        }
        return exportSheetToDocxBytes(compiled);
      }

      return currentWb.exportXlsx(expOpts?.data, { target, signal: expOpts?.signal });
    },
    importFile: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as SheetIoTarget;
      const res = await currentWb.importFile(file, { target, signal: impOpts?.signal });
      dirtyTracker.markDirty();
      return res;
    },
    save: async () => {
      await currentWb.saveToHost();
    },
    dispose: createIdempotentDispose(() => {
      dirtyTracker.dispose();
      baselineScope.clearListeners();
      for (const emb of embedRegistry.listEmbeds(currentUnitId)) {
        embedRegistry.removeEmbed(emb.id);
      }
      univer.dispose();
    }),
  };

  return attachMountOverlays(container, handle, options);
}
