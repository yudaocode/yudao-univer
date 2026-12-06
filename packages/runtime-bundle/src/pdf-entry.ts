import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import '@univerjs/ui/facade';
import {
  buildOverlayImportCandidateSnapshot,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  exportBatchPdfBytes,
  exportPdfBytes,
  fromPdfmeTemplate,
  importPdfSource,
  inspectPdfExportCapabilities,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfCjkFontSourcesOptions,
  type IPdfDatasetField,
  type IPdfDatasetSchema,
  type IPdfIoAdapter,
  IPdfIoService,
  type IPdfUnitData,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfFontFailureKind,
  type PdfInteractionMode,
  type PdfIoTarget,
  PdfIoTargetError,
  PdfRenderError,
  ReplacePdfSnapshotCommand,
  toPdfmeTemplate,
  UNIVER_PDF_SCHEMA,
  UniverPdfsPlugin,
  wrapMixedCjkAndLatinLines,
} from '@yudaocode/univer-pdfs';
import '@yudaocode/univer-pdfs/facade';
import {
  type IUniverPdfsUIConfig,
  SetPdfInteractionModeOperation,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import PdfsUIEnUS from '@yudaocode/univer-pdfs-ui/locale/en-US';
import PdfsUIZhCN from '@yudaocode/univer-pdfs-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import { attachEmbedFacade, getSharedEmbedRegistry } from './embed-manager';
import {
  BrowserSnapshotLoadError,
  createCommandDirtyTracker,
  createIdempotentDispose,
  throwIfBrowserAborted,
} from '../browser-src/shared-hooks';
import { deepCloneSnapshot } from './history-compare';
import { attachMountOverlays } from './mount-overlays';
import { installSharedRuntimeFacade } from './runtime-facade';
import type {
  DesignerMode,
  IDesignerHandle,
  IHostDatasetDefinition,
  IMountPdfOptions,
} from './types';

installSharedRuntimeFacade();

export {
  defaultTheme,
  greenTheme,
  exportPdfBytes as encodePdf,
  exportBatchPdfBytes as encodeBatchPdf,
  importPdfSource as decodePdf,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfCjkFontSourcesOptions,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfFontFailureKind,
  buildOverlayImportCandidateSnapshot,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  PdfRenderError,
  wrapMixedCjkAndLatinLines,
  toPdfmeTemplate,
  fromPdfmeTemplate,
  inspectPdfExportCapabilities,
};

export interface IMappedPdfDatasetSchema extends IPdfDatasetSchema {
  isList?: boolean;
  sampleRecord?: Record<string, unknown>;
}

export function mapHostDatasetsToPdfSchemas(
  datasets: IHostDatasetDefinition[] | undefined
): IMappedPdfDatasetSchema[] {
  if (!datasets || datasets.length === 0) {
    return [];
  }
  return datasets.map((ds) => {
    const sampleRecord = ds.sampleRecord ?? ds.sampleRows?.[0];
    const fields: IPdfDatasetField[] = (ds.fields ?? []).map((f) => {
      const resolvedSample =
        f.sampleValue !== undefined
          ? f.sampleValue
          : sampleRecord && f.key in sampleRecord
            ? sampleRecord[f.key]
            : undefined;
      const resolvedType: IPdfDatasetField['type'] =
        f.type ??
        (f.columns && f.columns.length > 0
          ? 'table'
          : typeof resolvedSample === 'number'
            ? 'number'
            : 'text');
      return {
        key: f.key,
        label: f.label,
        type: resolvedType,
        ...(resolvedSample !== undefined ? { sampleValue: resolvedSample } : {}),
        ...(f.columns ? { columns: deepCloneSnapshot(f.columns) } : {}),
      };
    });

    return {
      code: ds.code,
      name: ds.name,
      fields,
      ...(ds.isList !== undefined ? { isList: ds.isList } : {}),
      ...(sampleRecord !== undefined ? { sampleRecord: deepCloneSnapshot(sampleRecord) } : {}),
    };
  });
}

function mapDesignerModeToPdfInteractionMode(
  mode: DesignerMode,
  readOnly?: boolean
): PdfInteractionMode {
  if (readOnly || mode === 'view') {
    return 'pan';
  }
  if (mode === 'form' || mode === 'fill') {
    return 'form';
  }
  return 'select';
}

function buildPdfIoAdapterFromOptions(options: IMountPdfOptions): IPdfIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-pdf-io' : 'browser-default',
    defaultIoTarget: options.defaultIoTarget,
    browserFormats: options.browserFormats,
    serverFormats: options.serverFormats,
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importPdf: options.onImport
      ? async (file, ctx) => {
          throwIfBrowserAborted(ctx?.signal);
          const res: any = await options.onImport!(file, 'server', { signal: ctx?.signal });
          throwIfBrowserAborted(ctx?.signal);
          if (res && typeof res === 'object' && ('mode' in res || 'snapshot' in res)) {
            return res;
          }
          return { mode: 'snapshot', snapshot: res };
        }
      : undefined,
    exportPdf: options.onExport
      ? async (ctx) => {
          throwIfBrowserAborted(ctx.signal);
          const res = await options.onExport!({
            format: 'pdf',
            snapshot: ctx.snapshot,
            data: ctx.data,
            target: 'server',
            signal: ctx.signal,
          });
          throwIfBrowserAborted(ctx.signal);
          if (res instanceof Uint8Array) return res;
          if (res instanceof ArrayBuffer) return new Uint8Array(res);
          if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
          throw new PdfIoTargetError('服务端导出未返回有效 PDF 字节流，请检查导出接口或切换为浏览器处理');
        }
      : undefined,
  };
}

export function mountPdf(
  container: HTMLElement,
  options: IMountPdfOptions = {}
): IDesignerHandle<IPdfUnitData> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const isReadOnly = mode === 'view' || options.readOnly === true;
  const showWorkbench = mode === 'workbench' && !isReadOnly;
  let currentDatasets: IHostDatasetDefinition[] | undefined = options.datasets
    ? deepCloneSnapshot(options.datasets)
    : undefined;

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, PdfsUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, PdfsUIEnUS),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverPdfsPlugin, {
    defaultDisplayUnit: 'mm',
    defaultIoTarget: options.defaultIoTarget,
    io: buildPdfIoAdapterFromOptions(options),
  });

  const pdfsUiConfig = {
    defaultOpenInspector: showWorkbench,
    readOnly: isReadOnly,
    editor: { enabled: !isReadOnly },
    features: showWorkbench
      ? { datasetBinding: true, reportWidgets: true, basePdfOverlay: true }
      : { datasetBinding: false, reportWidgets: false, basePdfOverlay: false },
    ...(options.ioModal ? { ioModal: options.ioModal } : {}),
  };
  univer.registerPlugin(UniverPdfsUIPlugin, pdfsUiConfig as Partial<IUniverPdfsUIConfig>);

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );
  const initialInteractionMode = mapDesignerModeToPdfInteractionMode(mode, options.readOnly);
  const initialData: Partial<IPdfUnitData> = deepCloneSnapshot(options.snapshot ?? {});

  if (
    (!initialData.metadata?.datasets || initialData.metadata.datasets.length === 0) &&
    currentDatasets &&
    currentDatasets.length > 0
  ) {
    initialData.metadata = {
      ...(initialData.metadata ?? {}),
      datasets: mapHostDatasetsToPdfSchemas(currentDatasets),
    };
  }

  if (initialInteractionMode !== 'select') {
    initialData.editState = {
      elementsByPage: {},
      elementOrderByPage: {},
      ...(initialData.editState ?? {}),
      interactionMode: initialInteractionMode,
    } as IPdfUnitData['editState'];
  }

  const pdf = univerAPI.createPdf(initialData);
  pdf.setInteractionMode(initialInteractionMode);

  const unitId = pdf.getId();
  const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });

  const validateAndLoadPdfSnapshot = (nextSnapshot: IPdfUnitData, preserveHostDatasets: boolean) => {
    if (
      !nextSnapshot ||
      typeof nextSnapshot !== 'object' ||
      nextSnapshot.schema !== UNIVER_PDF_SCHEMA ||
      !Array.isArray(nextSnapshot.document?.pageOrder) ||
      nextSnapshot.document.pageOrder.length === 0 ||
      !nextSnapshot.document?.pages ||
      typeof nextSnapshot.document.pages !== 'object'
    ) {
      throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'PDF 快照结构无效：缺少合法的 schema、pages 或 pageOrder');
    }
    const prev = deepCloneSnapshot(pdf.save());
    const cloned = deepCloneSnapshot(nextSnapshot);
    cloned.id = unitId;
    if (
      preserveHostDatasets &&
      (!cloned.metadata?.datasets || cloned.metadata.datasets.length === 0) &&
      currentDatasets &&
      currentDatasets.length > 0
    ) {
      cloned.metadata = {
        ...(cloned.metadata ?? {}),
        datasets: mapHostDatasetsToPdfSchemas(currentDatasets),
      };
    }
    const ok = dirtyTracker.runIgnored(() =>
      univerAPI.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
        unitId,
        snapshot: cloned,
      })
    );
    if (!ok) {
      dirtyTracker.runIgnored(() => {
        pdf.loadSnapshot(prev);
      });
      throw new BrowserSnapshotLoadError('LOAD_FAILED', 'PDF 模板快照载入失败');
    }
    dirtyTracker.markDirty();
  };

  const handle: IDesignerHandle<IPdfUnitData> = {
    type: 'pdf',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => pdf.save(),
    getSnapshotWithSaveToken: () => ({
      snapshot: pdf.save(),
      saveToken: dirtyTracker.captureSaveToken(),
    }),
    captureSaveToken: () => dirtyTracker.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      validateAndLoadPdfSnapshot(nextSnapshot, true);
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      validateAndLoadPdfSnapshot(importedSnapshot, false);
    },
    isDirty: () => dirtyTracker.isDirty(),
    markSaved: (token, saveOpts) => dirtyTracker.markSaved(token, saveOpts),
    onDirtyChange: (cb) => dirtyTracker.onDirtyChange(cb),
    getIoCapabilities: () => univer.__getInjector().get(IPdfIoService).getIoCapabilities(),
    stageImport: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as PdfIoTarget;
      const ioService = univer.__getInjector().get(IPdfIoService);
      const res = await ioService.importPdfWithReport(file, {
        unitId,
        snapshot: pdf.save(),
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
      const nextReadOnly = nextMode === 'view' || options.readOnly === true;
      const wantWorkbench = nextMode === 'workbench' && !nextReadOnly;
      const targetInteractionMode = mapDesignerModeToPdfInteractionMode(nextMode, options.readOnly);

      dirtyTracker.runIgnored(() => {
        try {
          univerAPI.syncExecuteCommand(UpdatePdfUIFeaturesOperation.id, {
            features: {
              datasetBinding: wantWorkbench,
              reportWidgets: wantWorkbench,
              basePdfOverlay: wantWorkbench,
            },
          });
        } catch {
          // Optional UI command guard
        }

        try {
          univerAPI.syncExecuteCommand(SetPdfInteractionModeOperation.id, {
            mode: targetInteractionMode,
          });
        } catch {
          // Optional UI command guard
        }

        // Ensure deterministic final interaction mode even if toggle-style UI operation flipped it
        pdf.setInteractionMode(targetInteractionMode);
      });
    },
    setDatasets: (datasets) => {
      currentDatasets = deepCloneSnapshot(datasets);
      dirtyTracker.runIgnored(() => {
        const snap = pdf.save();
        snap.metadata = {
          ...(snap.metadata ?? {}),
          datasets: mapHostDatasetsToPdfSchemas(currentDatasets),
        };
        pdf.loadSnapshot(snap);
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as PdfIoTarget;
      const mergedRender = expOpts?.render ?? options.render;
      return pdf.exportPdf(expOpts?.data ?? options.data, {
        target,
        signal: expOpts?.signal,
        ...(mergedRender ? { render: mergedRender } : {}),
      });
    },
    importFile: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as PdfIoTarget;
      await pdf.importPdfFile(file, { target, signal: impOpts?.signal });
      dirtyTracker.markDirty();
      return pdf.save();
    },
    save: async () => {
      await pdf.saveToHost();
    },
    dispose: createIdempotentDispose(() => {
      dirtyTracker.dispose();
      for (const emb of embedRegistry.listEmbeds(unitId)) {
        embedRegistry.removeEmbed(emb.id);
      }
      univer.dispose();
    }),
  };

  return attachMountOverlays(container, handle, options);
}
