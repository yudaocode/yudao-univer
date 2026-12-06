import {
  ICommandService,
  LocaleType,
  mergeLocales,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { ISidebarService, UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/en-US';
import UIZhCNReal from '@univerjs/ui/locale/zh-CN';
import '@univerjs/ui/facade';
import {
  createDefaultPdfUnitData,
  ImportPdfSourceCommand,
  inspectPdfExportCapabilities,
  type IPdfIoAdapter,
  IPdfIoService,
  type IPdfjsAssetsConfig,
  IPdfSelectionService,
  type IPdfUnitData,
  ReplacePdfSnapshotCommand,
  UniverPdfsPlugin,
  UpdatePdfUnitPropsMutation,
} from '@yudaocode/univer-pdfs';
import '@yudaocode/univer-pdfs/facade';
import {
  configurePdfjsAssets,
  type IPdfIoModalConfig,
  type IUniverPdfsUIFeatures,
  openPdfInspectorSidebar,
  UniverPdfsUIPlugin,
} from '@yudaocode/univer-pdfs-ui';
import YudaoPdfsUIEnUS from '@yudaocode/univer-pdfs-ui/locale/en-US';
import YudaoPdfsUIZhCN from '@yudaocode/univer-pdfs-ui/locale/zh-CN';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidPdfSnapshot,
  browserPdfIo,
  BrowserPdfRuntimeError,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  decodePdfBaseOverlay,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  encodePdfFromSnapshot,
  ensureBundledPdfjs,
  ensurePdfBinary,
  type IBrowserPdfHostIo,
  type IEncodePdfFromSnapshotOptions,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  mergeBrowserRenderOptions,
  mountStrictPdfView,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  pdfSourceToBytes,
  type PdfSnapshotValidator,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
} from './pdf-strict-viewer';
import { getBrowserPdfjsAssetUrls } from './pdfjs-assets';
import {
  BROWSER_RUNTIME_VERSION,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  buildHiddenMenuConfig,
  cloneSnapshot,
  createCommandDirtyTracker,
  createDirtyBaselineScope,
  createIdempotentDispose,
  type HostDatasetInput,
  type ICommandGuardOptions,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
  normalizeHostDatasetsForPdf,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-pdfs-ui/styles.css';
import './pdf-strict-viewer.css';

installSharedRuntimeFacade();

void UIZhCN;

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'pdf-workbench',
});

export {
  browserPdfIo as io,
  BrowserPdfRuntimeError,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IEncodePdfFromSnapshotOptions,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
};

export function createEmptySnapshot(overrides?: Partial<IPdfUnitData>): IPdfUnitData {
  return {
    ...createDefaultPdfUnitData({ id: overrides?.id || 'pdf-1', name: overrides?.name ?? '' }),
    ...(overrides ?? {}),
  };
}

export interface IBrowserPdfWorkbenchOptions extends ICommandGuardOptions {
  mode?: 'workbench' | 'view';
  snapshot?: IPdfUnitData | null;
  pdf?: Uint8Array | ArrayBuffer | Blob | string;
  data?: Record<string, unknown>;
  cjkTextMode?: PdfCjkTextMode;
  render?: IPdfBrowserRenderOptions;
  datasets?: HostDatasetInput[];
  sampleData?: Record<string, unknown>;
  locale?: 'zh-CN' | 'en-US';
  defaultDisplayUnit?: 'mm' | 'pt';
  defaultOpenInspector?: boolean;
  features?: IUniverPdfsUIFeatures;
  ioModal?: IPdfIoModalConfig;
  io?: IBrowserPdfHostIo;
  ioAdapter?: IPdfIoAdapter;
  defaultIoTarget?: 'auto' | 'browser' | 'server';
  requireExplicitIoTarget?: boolean;
  stripTransientMetadataOnSave?: boolean;
  stripSampleDataWhenNoData?: boolean;
  disallowedInteractionModes?: Array<'ink' | 'form'>;
  validator?: PdfSnapshotValidator;
  browserValidator?: PdfSnapshotValidator;
  maxImportBytes?: number;
  rejectRotatedOrCroppedBasePdf?: boolean;
  flattenBasePdfAcroForm?: boolean;
  hiddenMenus?: string[];
  pdfjsAssets?: Partial<IPdfjsAssetsConfig>;
  onSave?: (snapshot: IPdfUnitData) => void | Promise<void>;
  onNotice?: (text: string) => void;
  prepareSnapshot?: (snapshot: IPdfUnitData) => IPdfUnitData;
  transformSavedSnapshot?: (snapshot: IPdfUnitData) => IPdfUnitData;
}

function buildServerHostAdapter(
  hostIo?: IBrowserPdfHostIo,
  defaultIoTarget?: 'auto' | 'browser' | 'server'
): IPdfIoAdapter {
  const adapter: IPdfIoAdapter = {
    name: 'browser-host-pdf-io',
    defaultIoTarget,
    browserFormats: hostIo?.browserFormats,
    serverFormats: hostIo?.serverFormats,
  };
  if (hostIo?.importPdf) {
    adapter.importPdf = async (file, ctx) => {
      throwIfBrowserAborted(ctx?.signal);
      const result: any = await hostIo.importPdf!(file, { signal: ctx?.signal });
      throwIfBrowserAborted(ctx?.signal);
      if (!result || typeof result !== 'object') {
        throw new BrowserPdfRuntimeError('SERVER_RESULT_INVALID', '服务端导入未返回有效结果');
      }
      if (result.mode === 'overlay' || result.mode === 'snapshot') {
        return result;
      }
      const warnings = Array.isArray(result.warnings) ? result.warnings : undefined;
      let snap = result.schema ? result : result.content !== undefined ? result.content : result.snapshot;
      if (typeof snap === 'string') {
        snap = JSON.parse(snap);
      }
      assertValidPdfSnapshot(snap, '服务端导入结果');
      if (!snap.sourceDocumentRef?.dataUri) {
        return { mode: 'snapshot', snapshot: snap, ...(warnings ? { warnings } : {}) };
      }
      const pageSizes = snap.document.pageOrder.map((pid: string) => {
        const pg = snap.document.pages[pid];
        const sz = pg.pageSize || snap.document.pageSize;
        return { width: sz.width, height: sz.height, preset: sz.preset || 'CUSTOM' };
      });
      return {
        mode: 'overlay',
        sourceDocumentRef: {
          ...cloneSnapshot(snap.sourceDocumentRef),
          fileName: snap.sourceDocumentRef.fileName || result.fileName || (file as any)?.name || 'imported.pdf',
          pageCount: pageSizes.length,
        },
        pageSizes,
        ...(warnings ? { warnings } : {}),
      } as any;
    };
  }
  if (hostIo?.exportPdf) {
    adapter.exportPdf = async (ctx) => {
      throwIfBrowserAborted(ctx.signal);
      const raw = await hostIo.exportPdf!({
        snapshot: ctx.snapshot,
        data: ctx.data,
        signal: ctx.signal,
      });
      throwIfBrowserAborted(ctx.signal);
      return ensurePdfBinary(raw);
    };
  }
  return adapter;
}

export type IBrowserPdfWorkbenchMountConfig = IBrowserPdfWorkbenchOptions & {
  container: HTMLElement;
};

function normalizePdfWorkbenchArgs(
  containerOrConfig: HTMLElement | IBrowserPdfWorkbenchMountConfig,
  maybeOptions?: IBrowserPdfWorkbenchOptions
): { container: HTMLElement; options: IBrowserPdfWorkbenchOptions } {
  if (
    containerOrConfig &&
    typeof containerOrConfig === 'object' &&
    !(containerOrConfig instanceof HTMLElement) &&
    'container' in containerOrConfig
  ) {
    const { container: extractedContainer, ...rest } = containerOrConfig;
    return {
      container: extractedContainer as HTMLElement,
      options: { ...rest, ...(maybeOptions ?? {}) },
    };
  }
  return {
    container: containerOrConfig as HTMLElement,
    options: maybeOptions ?? {},
  };
}

export async function mountPdf(
  containerOrConfig: HTMLElement | IBrowserPdfWorkbenchMountConfig,
  maybeOptions?: IBrowserPdfWorkbenchOptions
) {
  const { container, options } = normalizePdfWorkbenchArgs(containerOrConfig, maybeOptions);
  if (!(container instanceof HTMLElement)) {
    throw new BrowserPdfRuntimeError('INVALID_INPUT', 'mountPdf 需要传入有效的 HTMLElement 容器');
  }
  const initialMode = options.mode ?? 'workbench';
  if (initialMode !== 'workbench' && initialMode !== 'view') {
    throw new BrowserPdfRuntimeError(
      'MODE_NOT_IN_ENTRY',
      `pdf-workbench 入口支持 mode="workbench" 或 "view"，当前传入 "${initialMode}"`
    );
  }

  const resolvedAssets = {
    ...getBrowserPdfjsAssetUrls(),
    ...(options.pdfjsAssets ?? {}),
  };
  configurePdfjsAssets(resolvedAssets);

  const baselineScope = createDirtyBaselineScope();

  const shared = {
    datasets: options.datasets ?? [],
    lastImport: null as null | { target: string; fileName: string; pageCount: number; warnings: string[] },
  };

  const createWorkbenchSession = async (
    seedSnapshot?: IPdfUnitData | null,
    preserveDetachedIdentity = false
  ) => {
    await ensureBundledPdfjs(resolvedAssets);
    let data = cloneSnapshot(seedSnapshot || createEmptySnapshot());
    assertValidPdfSnapshot(data);
    if (options.prepareSnapshot) {
      data = options.prepareSnapshot(data);
    }
    const storedMeta = {
      datasets:
        data.metadata && Object.prototype.hasOwnProperty.call(data.metadata, 'datasets')
          ? cloneSnapshot(data.metadata.datasets)
          : undefined,
      sampleData:
        data.metadata && Object.prototype.hasOwnProperty.call(data.metadata, 'sampleData')
          ? cloneSnapshot(data.metadata.sampleData)
          : undefined,
    };

    const univer = new Univer({
      theme: resolveUniverTheme((options as any).theme) ?? defaultTheme,
      locale: options.locale ? resolveUniverLocale(options.locale) : LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCNReal, YudaoPdfsUIZhCN),
        [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, YudaoPdfsUIEnUS),
      },
    });

    try {
      univer.registerPlugin(UniverRenderEnginePlugin);
      univer.registerPlugin(UniverUIPlugin, {
        container,
        header: true,
        toolbar: true,
        footer: true,
        contextMenu: true,
        menu: buildHiddenMenuConfig(options.hiddenMenus),
      } as any);
      univer.registerPlugin(UniverPdfsPlugin, {
        defaultDisplayUnit: options.defaultDisplayUnit ?? 'mm',
        defaultIoTarget: options.defaultIoTarget,
        io: options.ioAdapter ?? buildServerHostAdapter(options.io, options.defaultIoTarget),
      });
      univer.registerPlugin(UniverPdfsUIPlugin, {
        defaultOpenInspector: false,
        features: options.features ?? {
          datasetBinding: true,
          reportWidgets: true,
          basePdfOverlay: true,
        },
        ...(options.ioModal ? { ioModal: options.ioModal } : {}),
      });

      const injector = univer.__getInjector();
      const commandService = injector.get(ICommandService);
      const ioService = injector.get(IPdfIoService);
      installSharedRuntimeFacade();
      const univerAPI = FUniver.newAPI(univer) as any;
      let pdfUnit: any = null;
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
        getSnapshot: () => pdfUnit?.save(),
        isInternal: () => internalDepth > 0,
      });

      pdfUnit = univerAPI.createPdf(data);
      const unitId = pdfUnit.getId();
      const disposables: Array<{ dispose?: () => void }> = [guard.disposable];

      if (options.defaultOpenInspector !== false) {
        const timer = setTimeout(() => {
          openPdfInspectorSidebar(injector.get(ISidebarService));
        }, 100);
        disposables.push({ dispose: () => clearTimeout(timer) });
      }

      if (options.disallowedInteractionModes?.length) {
        const disallowed = new Set(options.disallowedInteractionModes);
        const selService = injector.get(IPdfSelectionService);
        const sub = selService.interactionMode$.subscribe((m: any) => {
          if (!disallowed.has(m)) return;
          guard.recordBlocked(`pdfs.selection.interaction-mode:${m}`, `交互模式 ${m} 在当前宿主配置中未开放`);
          setTimeout(() => {
            if (selService.getInteractionMode() === m) {
              selService.setInteractionMode('select');
            }
          }, 0);
        });
        disposables.push({ dispose: () => sub.unsubscribe() });
      }

      const dirtyTracker = createCommandDirtyTracker(univer, unitId, {
        scope: baselineScope,
        preserveDetachedIdentity,
      });
      disposables.push({
        dispose: () => {
          dirtyTracker.dispose();
        },
      });

      const setDatasets = (datasets?: HostDatasetInput[]) => {
        shared.datasets = datasets ?? [];
        dirtyTracker.runIgnored(() =>
          runInternal(() =>
            commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
              unitId,
              patch: {
                metadata: {
                  datasets: normalizeHostDatasetsForPdf(shared.datasets),
                  ...(options.sampleData !== undefined ? { sampleData: cloneSnapshot(options.sampleData) } : {}),
                },
              },
            })
          )
        );
      };
      setDatasets(shared.datasets);

      const getSnapshot = (): IPdfUnitData => {
        let saved: IPdfUnitData = cloneSnapshot(pdfUnit.save());
        if (options.stripTransientMetadataOnSave) {
          saved.metadata = saved.metadata || {};
          for (const key of ['datasets', 'sampleData'] as const) {
            if (storedMeta[key] !== undefined) {
              (saved.metadata as any)[key] = cloneSnapshot(storedMeta[key]);
            } else {
              delete (saved.metadata as any)[key];
            }
          }
        }
        if (options.transformSavedSnapshot) {
          saved = options.transformSavedSnapshot(saved);
        }
        return saved;
      };

      const loadSnapshot = async (nextSnap: IPdfUnitData) => {
        assertValidPdfSnapshot(nextSnap);
        const prevUnitSnap = cloneSnapshot(pdfUnit.save());
        const prevStoredMeta = {
          datasets: cloneSnapshot(storedMeta.datasets),
          sampleData: cloneSnapshot(storedMeta.sampleData),
        };
        const next = cloneSnapshot(nextSnap);
        const incomingDatasets =
          next.metadata && Object.prototype.hasOwnProperty.call(next.metadata, 'datasets')
            ? cloneSnapshot(next.metadata.datasets)
            : undefined;
        const incomingSampleData =
          next.metadata && Object.prototype.hasOwnProperty.call(next.metadata, 'sampleData')
            ? cloneSnapshot(next.metadata.sampleData)
            : undefined;

        next.id = unitId;
        next.metadata = {
          ...(next.metadata ?? {}),
          datasets: normalizeHostDatasetsForPdf(shared.datasets),
        };

        let ok = false;
        try {
          ok = dirtyTracker.runIgnored(() =>
            runInternal(() =>
              commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                unitId,
                snapshot: next,
              })
            )
          );
        } catch (err) {
          dirtyTracker.runIgnored(() =>
            runInternal(() => {
              commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                unitId,
                snapshot: prevUnitSnap,
              });
            })
          );
          storedMeta.datasets = prevStoredMeta.datasets;
          storedMeta.sampleData = prevStoredMeta.sampleData;
          throw new BrowserPdfRuntimeError(
            'LOAD_FAILED',
            `PDF 模板快照载入失败：${(err as Error)?.message || String(err)}`,
            err
          );
        }

        if (!ok) {
          dirtyTracker.runIgnored(() =>
            runInternal(() => {
              commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                unitId,
                snapshot: prevUnitSnap,
              });
            })
          );
          storedMeta.datasets = prevStoredMeta.datasets;
          storedMeta.sampleData = prevStoredMeta.sampleData;
          throw new BrowserPdfRuntimeError('LOAD_FAILED', 'PDF 模板快照载入失败');
        }

        storedMeta.datasets = incomingDatasets;
        storedMeta.sampleData = incomingSampleData;
        dirtyTracker.markDirty();
        return getSnapshot();
      };

      const stageImport = async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        importOptions: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal } = {}
      ) => {
        throwIfBrowserAborted(importOptions.signal);
        if (!file) {
          throw new BrowserPdfRuntimeError('INVALID_INPUT', '未传入要导入的 PDF 文件');
        }
        const rawTarget =
          importOptions.target ??
          (options.requireExplicitIoTarget ? undefined : options.defaultIoTarget ?? 'browser');
        if (options.requireExplicitIoTarget && rawTarget !== 'browser' && rawTarget !== 'server') {
          throw new BrowserPdfRuntimeError('TARGET_REQUIRED', '导入 PDF 必须指定 target 为 browser 或 server');
        }
        const before = pdfUnit.save();
        return ioService.importPdfWithReport(file as File, {
          unitId,
          snapshot: before,
          target: rawTarget ?? 'auto',
          signal: importOptions.signal,
          defaultImport: async (input) => {
            throwIfBrowserAborted(importOptions.signal);
            const decoded = await decodePdfBaseOverlay(input, (input as any)?.name, {
              maxBytes: options.maxImportBytes,
              rejectRotatedOrCroppedPages: options.rejectRotatedOrCroppedBasePdf,
              flattenAcroForm: options.flattenBasePdfAcroForm,
            });
            throwIfBrowserAborted(importOptions.signal);
            return { ...decoded.outcome, warnings: decoded.warnings } as any;
          },
        });
      };

      const importFile = async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        importOptions: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal } = {}
      ) => {
        const report = await stageImport(file, importOptions);
        throwIfBrowserAborted(importOptions.signal);
        const outcome: any = report.outcome;
        if (outcome?.mode === 'snapshot' && outcome.snapshot) {
          return loadSnapshot(outcome.snapshot);
        }
        if (!outcome || outcome.mode !== 'overlay') {
          throw new BrowserPdfRuntimeError('IMPORT_RESULT_INVALID', '导入结果无效');
        }
        const ok = runInternal(() =>
          commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
            unitId,
            sourceDocumentRef: outcome.sourceDocumentRef,
            pageSizes: outcome.pageSizes,
          })
        );
        if (!ok) {
          throw new BrowserPdfRuntimeError('IMPORT_NOT_APPLIED', '底图未能应用到当前模板');
        }
        dirtyTracker.markDirty();
        const warningMsgs = (report.warnings ?? []).map((w: any) =>
          typeof w === 'string' ? w : w.message
        );
        shared.lastImport = {
          target: report.executedBy,
          fileName: outcome.sourceDocumentRef.fileName || (file as any)?.name || '',
          pageCount: outcome.pageSizes.length,
          warnings: warningMsgs,
        };
        for (const w of warningMsgs) options.onNotice?.(w);
        return getSnapshot();
      };

      const exportFile = async (
        exportOptions: {
          target?: 'auto' | 'browser' | 'server';
          data?: Record<string, unknown>;
          cjkTextMode?: PdfCjkTextMode;
          render?: IPdfBrowserRenderOptions;
          signal?: AbortSignal;
        } = {}
      ) => {
        throwIfBrowserAborted(exportOptions.signal);
        const rawTarget =
          exportOptions.target ??
          (options.requireExplicitIoTarget ? undefined : options.defaultIoTarget ?? 'browser');
        const target =
          rawTarget === 'auto'
            ? ioService.getIoCapabilities().formats.export.pdf?.defaultTarget ?? 'browser'
            : rawTarget;
        if (target !== 'browser' && target !== 'server') {
          throw new BrowserPdfRuntimeError('TARGET_REQUIRED', '导出 PDF 必须指定 target 为 browser 或 server');
        }
        const snapshot = getSnapshot();
        const effectiveData = exportOptions.data ?? options.data;
        const effectiveCjkMode = exportOptions.cjkTextMode ?? options.cjkTextMode;
        const effectiveRender = exportOptions.render ?? options.render;
        if (target === 'browser') {
          const bytes = await encodePdfFromSnapshot(snapshot, {
            data: effectiveData,
            validator: options.browserValidator ?? options.validator,
            stripSampleDataWhenNoData: options.stripSampleDataWhenNoData,
            cjkTextMode: effectiveCjkMode,
            render: effectiveRender,
            phase: 'export',
          });
          throwIfBrowserAborted(exportOptions.signal);
          return bytes;
        }
        const mergedRender = mergeBrowserRenderOptions(effectiveRender, effectiveCjkMode);
        return ioService.exportPdf({
          unitId,
          snapshot,
          data: effectiveData,
          options: mergedRender ? { render: mergedRender } : undefined,
          target: 'server',
          signal: exportOptions.signal,
        });
      };

      return {
        get univer() {
          return univer;
        },
        get univerAPI() {
          return univerAPI;
        },
        getSnapshot,
        loadSnapshot,
        getIoCapabilities: () => ioService.getIoCapabilities(),
        stageImport,
        importFile,
        exportFile,
        setDatasets,
        getBlocked: guard.getBlocked,
        isDirty: () => dirtyTracker.isDirty(),
        captureSaveToken: () => dirtyTracker.captureSaveToken(),
        markSaved: (token?: BrowserSaveToken, saveOptions?: IMarkSavedOptions) =>
          dirtyTracker.markSaved(token, saveOptions),
        async save() {
          const snap = getSnapshot();
          await options.onSave?.(cloneSnapshot(snap));
          return snap;
        },
        dispose: createIdempotentDispose(async () => {
          for (const d of disposables) d?.dispose?.();
          univer.dispose();
        }),
      };
    } catch (err) {
      univer.dispose();
      throw err;
    }
  };

  const viewOpts = {
    pdf: options.pdf,
    snapshot: options.snapshot ?? undefined,
    data: options.data,
    cjkTextMode: options.cjkTextMode,
    render: options.render,
    io: options.io,
    defaultIoTarget: options.defaultIoTarget,
    requireExplicitIoTarget: options.requireExplicitIoTarget,
    validator: options.browserValidator ?? options.validator,
    stripSampleDataWhenNoData: options.stripSampleDataWhenNoData,
    pdfjsAssets: resolvedAssets,
  };

  let mode: 'workbench' | 'view' = initialMode;
  let current: any =
    mode === 'workbench'
      ? await createWorkbenchSession(options.snapshot)
      : await mountStrictPdfView(container, viewOpts);
  let switching: Promise<void> | null = null;

  const setMode = async (
    nextMode: 'workbench' | 'view',
    modeOptions: {
      pdf?: Uint8Array | ArrayBuffer | Blob | string;
      data?: Record<string, unknown>;
      cjkTextMode?: PdfCjkTextMode;
      render?: IPdfBrowserRenderOptions;
    } = {}
  ) => {
    if (nextMode !== 'workbench' && nextMode !== 'view') {
      throw new BrowserPdfRuntimeError('INVALID_INPUT', `不支持的 PDF 模式：${nextMode}`);
    }
    if (switching) await switching;
    if (nextMode === mode) return;
    switching = (async () => {
      const snap = current.getSnapshot();
      if (nextMode === 'view') {
        const effectiveCjkMode = modeOptions.cjkTextMode ?? options.cjkTextMode;
        const effectiveRender = modeOptions.render ?? options.render;
        const prepared =
          modeOptions.pdf != null
            ? {
                snapshot: snap,
                bytes: await pdfSourceToBytes(modeOptions.pdf),
                source: 'pdf' as const,
                cjkTextMode: effectiveCjkMode,
                render: effectiveRender,
              }
            : {
                snapshot: snap,
                bytes: await encodePdfFromSnapshot(snap, {
                  data: modeOptions.data ?? options.data,
                  validator: options.browserValidator ?? options.validator,
                  stripSampleDataWhenNoData: options.stripSampleDataWhenNoData,
                  cjkTextMode: effectiveCjkMode,
                  render: effectiveRender,
                  phase: 'view',
                }),
                source: 'snapshot' as const,
                cjkTextMode: effectiveCjkMode,
                render: effectiveRender,
              };
        await current.dispose();
        current = await mountStrictPdfView(container, viewOpts, prepared);
        mode = 'view';
        return;
      }
      if (!snap) {
        throw new BrowserPdfRuntimeError('NO_SNAPSHOT', '当前仅加载了服务端 PDF 字节，无模板快照，无法切换到工作台');
      }
      const prevViewer = current;
      const prepared = prevViewer._prepared();
      await prevViewer.dispose();
      try {
        current = await createWorkbenchSession(snap, true);
        mode = 'workbench';
      } catch (err) {
        current = await mountStrictPdfView(container, viewOpts, prepared);
        throw err;
      }
    })();
    try {
      await switching;
    } finally {
      switching = null;
    }
  };

  return {
    type: 'pdf' as const,
    get mode() {
      return mode;
    },
    get univer() {
      return mode === 'workbench' ? (current.univer ?? null) : null;
    },
    get univerAPI() {
      return mode === 'workbench' ? (current.univerAPI ?? null) : null;
    },
    getSnapshot: () => current.getSnapshot(),
    getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IPdfUnitData | null> => ({
      snapshot: current.getSnapshot(),
      saveToken: baselineScope.captureSaveToken(),
    }),
    captureSaveToken: () => baselineScope.captureSaveToken(),
    loadSnapshot: (snapshot: IPdfUnitData) => current.loadSnapshot(snapshot),
    getIoCapabilities: () =>
      typeof current.getIoCapabilities === 'function' ? current.getIoCapabilities() : null,
    stageImport: (
      file: File | Blob | Uint8Array | ArrayBuffer,
      importOptions?: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal }
    ) => {
      if (mode !== 'workbench') throw new BrowserPdfRuntimeError('READONLY', '只读查看模式不允许导入底图');
      return current.stageImport(file, importOptions);
    },
    setMode,
    exportFile: (exportOptions?: {
      target?: 'auto' | 'browser' | 'server';
      data?: Record<string, unknown>;
      cjkTextMode?: PdfCjkTextMode;
      render?: IPdfBrowserRenderOptions;
      signal?: AbortSignal;
    }) => current.exportFile(exportOptions),
    importFile: (
      file: File | Blob | Uint8Array | ArrayBuffer,
      importOptions?: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal }
    ) => {
      if (mode !== 'workbench') throw new BrowserPdfRuntimeError('READONLY', '只读查看模式不允许导入底图');
      return current.importFile(file, importOptions);
    },
    save: async () => {
      if (mode !== 'workbench') throw new BrowserPdfRuntimeError('READONLY', '只读查看模式不允许保存');
      return current.save();
    },
    isDirty: () => baselineScope.isDirty(),
    markSaved: (token?: BrowserSaveToken, saveOptions?: IMarkSavedOptions) =>
      baselineScope.markSaved(token, saveOptions),
    onDirtyChange: (listener: (dirty: boolean) => void) => baselineScope.onDirtyChange(listener),
    setDatasets(datasets?: HostDatasetInput[]) {
      shared.datasets = datasets ?? [];
      if (mode === 'workbench') current.setDatasets(shared.datasets);
    },
    inspect() {
      const snap = current.getSnapshot();
      if (!snap) return null;
      const base = inspectPdfExportCapabilities(snap);
      const problems = options.validator ? options.validator(snap, { phase: 'inspect', target: 'server' }) : [];
      const browserProblems = options.browserValidator
        ? options.browserValidator(snap, { phase: 'inspect', target: 'browser' })
        : problems;
      return { ...base, problems, browserProblems };
    },
    getBlocked: () => (typeof current.getBlocked === 'function' ? current.getBlocked() : []),
    loadPdf: (pdf: Uint8Array | ArrayBuffer | Blob | string) => {
      if (mode !== 'view') {
        throw new BrowserPdfRuntimeError('INVALID_INPUT', '工作台模式下请使用 setMode("view", { pdf }) 预览 PDF');
      }
      return current.loadPdf(pdf, current.getSnapshot());
    },
    setZoom: (value: number) => {
      if (mode !== 'view') {
        throw new BrowserPdfRuntimeError('INVALID_INPUT', 'setZoom 仅用于只读查看模式');
      }
      return current.setZoom(value);
    },
    getLastImport: () => cloneSnapshot(shared.lastImport),
    dispose: createIdempotentDispose(async () => {
      baselineScope.clearListeners();
      if (switching) await switching.catch(() => {});
      await current.dispose();
    }),
  };
}

export { mountPdf as mountWorkbench };
