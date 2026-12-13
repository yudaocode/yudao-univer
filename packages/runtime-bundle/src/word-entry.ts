import {
  type DocumentDataModel,
  ICommandService,
  type IDocumentData,
  IUniverInstanceService,
  LocaleType,
  mergeLocales,
  type Plugin,
  type PluginCtor,
  type UnitModel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsDrawingPlugin } from '@univerjs/docs-drawing';
import { UniverDocsDrawingUIPlugin } from '@univerjs/docs-drawing-ui';
import DocsDrawingUIEnUS from '@univerjs/docs-drawing-ui/locale/en-US';
import DocsDrawingUIZhCN from '@univerjs/docs-drawing-ui/locale/zh-CN';
import { UniverDocsHyperLinkUIPlugin } from '@univerjs/docs-hyper-link-ui';
import DocsHyperLinkUIEnUS from '@univerjs/docs-hyper-link-ui/locale/en-US';
import DocsHyperLinkUIZhCN from '@univerjs/docs-hyper-link-ui/locale/zh-CN';
import { UniverDocsThreadCommentPlugin } from '@univerjs/docs-thread-comment';
import { UniverDocsThreadCommentUIPlugin } from '@univerjs/docs-thread-comment-ui';
import DocsThreadCommentUIEnUS from '@univerjs/docs-thread-comment-ui/locale/en-US';
import DocsThreadCommentUIZhCN from '@univerjs/docs-thread-comment-ui/locale/zh-CN';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIEnUS from '@univerjs/drawing-ui/locale/en-US';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceEnUS from '@univerjs/find-replace/locale/en-US';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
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
import '@univerjs/docs-drawing/facade';
import '@univerjs/thread-comment/facade';
import '@univerjs/docs-thread-comment/facade';
import '@univerjs/watermark/facade';
import {
  type DocInlinePlaceholderSyntax,
  type DocIoTarget,
  DocIoTargetError,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  type DocWorkMode,
  exportDocHtmlString,
  exportDocToMarkdown,
  exportDocToOdtBytes,
  exportDocToPdfBytes,
  exportDocToRtf,
  exportDocxBytes,
  extractDocInlinePlaceholders,
  fillDatasetIntoDocSnapshot,
  type IDocInlinePlaceholderMatch,
  type IDocIoAdapter,
  IDocIoService,
  type IDocParsedBindingKey,
  IDocSdtService,
  type IDocTableRowLoop,
  type IDocTemplateBindingEntry,
  type IDocTemplateMetadata,
  type IDocTemplateSummary,
  INLINE_VALUE_TOKEN_RE,
  inspectDocxExportCapabilities,
  listDocSdtControls,
  normalizeDocDrawingsAndPluginResource,
  parseDocBindingKey,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  ReplaceDocUnitSnapshotCommand,
  SetDocModeCommand,
  stripDocEditorChromeForView,
  summarizeDocTemplate,
  UniverDocsExtPlugin,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import '@yudaocode/univer-docs/facade';
import {
  UniverDocsExtUIPlugin,
  UpdateDocsUIFeaturesOperation,
} from '@yudaocode/univer-docs-ui';
import YudaoDocsExtEnUS from '@yudaocode/univer-docs-ui/locale/en-US';
import YudaoDocsExtZhCN from '@yudaocode/univer-docs-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import { bindDocDrawingImportRender } from './doc-drawing-import-render';
import { ensureDocsFindReplaceProviderRegistered } from './docs-find-replace-provider';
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
  IMountDocOptions,
} from './types';

installSharedRuntimeFacade();

export {
  defaultTheme,
  greenTheme,
  exportDocxBytes as encodeDocx,
  exportDocToOdtBytes as encodeDocOdt,
  exportDocToRtf as encodeDocRtf,
  exportDocToMarkdown as encodeDocMarkdown,
  parseDocxBytesToDocData as decodeDocx,
  parseDocxBytesWithReport as decodeDocxWithReport,
  exportDocHtmlString as encodeDocHtml,
  exportDocToPdfBytes as encodeDocPdf,
  fillDatasetIntoDocSnapshot as fillDocTemplate,
  fillDatasetIntoDocSnapshot,
  stripDocEditorChromeForView,
  inspectDocxExportCapabilities,
  INLINE_VALUE_TOKEN_RE,
  extractDocInlinePlaceholders,
  parseDocBindingKey,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  summarizeDocTemplate,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  type DocInlinePlaceholderSyntax,
  type IDocParsedBindingKey,
  type IDocInlinePlaceholderMatch,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  type IDocTableRowLoop,
};

/**
 * Resolves the official `UniverDocsHyperLinkPlugin` (`@univerjs/docs-hyper-link@1.6.2`)
 * attached to `UniverDocsHyperLinkUIPlugin`'s `@DependentOn` metadata so it can be
 * explicitly registered before `UniverDocsHyperLinkUIPlugin`.
 */
function resolveDocsHyperLinkCorePlugin(): PluginCtor<Plugin> | undefined {
  for (const sym of Object.getOwnPropertySymbols(UniverDocsHyperLinkUIPlugin)) {
    if (sym.description === 'DependentOn') {
      const deps = (UniverDocsHyperLinkUIPlugin as unknown as Record<symbol, unknown>)[sym];
      if (Array.isArray(deps)) {
        const matched = deps.find(
          (dep): dep is PluginCtor<Plugin> =>
            typeof dep === 'function' &&
            (dep as { pluginName?: string }).pluginName === 'DOC_HYPER_LINK_PLUGIN'
        );
        if (matched) return matched;
      }
    }
  }
  return undefined;
}

function serializeDocSnapshotToMarkdown(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): string {
  return exportDocToMarkdown(rawSnapshot, data);
}

function buildDocIoAdapterFromOptions(options: IMountDocOptions): IDocIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-doc-io' : 'browser-default',
    defaultIoTarget: options.defaultIoTarget,
    browserFormats: options.browserFormats,
    serverFormats: options.serverFormats,
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importDoc: options.onImport
      ? async (file, ctx) => {
          throwIfBrowserAborted(ctx?.signal);
          const res = await options.onImport!(file, 'server', { signal: ctx?.signal });
          throwIfBrowserAborted(ctx?.signal);
          return res as any;
        }
      : undefined,
    exportDoc: options.onExport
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
          throw new DocIoTargetError('服务端导出未返回有效字节流，请检查导出接口或切换为浏览器处理');
        }
      : undefined,
  };
}

function mapDesignerModeToDocWorkMode(mode: DesignerMode, readOnly?: boolean): DocWorkMode {
  if (readOnly || mode === 'view') return 'view';
  if (mode === 'form' || mode === 'fill') return 'form';
  return 'design';
}

export function mountDoc(
  container: HTMLElement,
  options: IMountDocOptions = {}
): IDesignerHandle<Partial<IDocumentData>> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const isReadOnly = mode === 'view' || options.readOnly === true;
  const showWorkbench = mode === 'workbench' && !isReadOnly;

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(
        DesignZhCN,
        UIZhCN,
        DrawingUIZhCN,
        DocsUIZhCN,
        DocsDrawingUIZhCN,
        DocsHyperLinkUIZhCN,
        FindReplaceZhCN,
        ThreadCommentUIZhCN,
        DocsThreadCommentUIZhCN,
        YudaoDocsExtZhCN
      ),
      [LocaleType.EN_US]: mergeLocales(
        DesignEnUS,
        UIEnUS,
        DrawingUIEnUS,
        DocsUIEnUS,
        DocsDrawingUIEnUS,
        DocsHyperLinkUIEnUS,
        FindReplaceEnUS,
        ThreadCommentUIEnUS,
        DocsThreadCommentUIEnUS,
        YudaoDocsExtEnUS
      ),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverDrawingPlugin);
  univer.registerPlugin(UniverDrawingUIPlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsUIPlugin);
  univer.registerPlugin(UniverDocsDrawingPlugin);
  univer.registerPlugin(UniverDocsDrawingUIPlugin);
  const DocsHyperLinkPlugin = resolveDocsHyperLinkCorePlugin();
  if (DocsHyperLinkPlugin) {
    univer.registerPlugin(DocsHyperLinkPlugin);
  }
  univer.registerPlugin(UniverDocsHyperLinkUIPlugin);
  univer.registerPlugin(UniverFindReplacePlugin);
  univer.registerPlugin(UniverThreadCommentPlugin);
  univer.registerPlugin(UniverThreadCommentUIPlugin);
  univer.registerPlugin(UniverDocsThreadCommentPlugin);
  univer.registerPlugin(UniverDocsThreadCommentUIPlugin);
  univer.registerPlugin(UniverWatermarkPlugin);
  univer.registerPlugin(UniverDocsExtPlugin, {
    io: buildDocIoAdapterFromOptions(options),
    defaultIoTarget: options.defaultIoTarget,
    mode: mapDesignerModeToDocWorkMode(mode, options.readOnly),
  });
  univer.registerPlugin(UniverDocsExtUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { sdtControls: true, datasetBinding: true }
      : { sdtControls: mode === 'form' || mode === 'fill', datasetBinding: false },
    ...(options.ioModal ? { ioModal: options.ioModal } : {}),
  });

  ensureDocsFindReplaceProviderRegistered(univer);
  const drawingSyncDisp = bindDocDrawingImportRender(univer.__getInjector());

  installSharedRuntimeFacade();
  const embedRegistry = options.embedRegistry ?? getSharedEmbedRegistry();
  const univerAPI = attachEmbedFacade(
    FUniver.newAPI(univer),
    embedRegistry,
    options.embedUnitLoader
  );
  const buildDocHostMetadata = (
    datasets: IHostDatasetDefinition[] | undefined
  ): IDocTemplateMetadata | undefined => {
    const mappedDatasets = datasets?.map((ds) => ({
      id: ds.code,
      name: ds.name,
      isList: ds.isList ?? true,
      fields: ds.fields.map((f) => ({
        key: f.key,
        label: f.label,
        isListField: f.isListField ?? ds.isList,
        sampleValue: f.sampleValue !== undefined ? String(f.sampleValue) : undefined,
      })),
    }));
    if (options.metadata) {
      return {
        ...deepCloneSnapshot(options.metadata),
        ...(mappedDatasets && !options.metadata.datasets ? { datasets: mappedDatasets } : {}),
      };
    }
    return mappedDatasets ? { datasets: mappedDatasets } : undefined;
  };

  const metadataFromHost = buildDocHostMetadata(options.datasets);
  let initialDocSnap = deepCloneSnapshot(options.snapshot ?? {});
  if (isReadOnly) {
    initialDocSnap = stripDocEditorChromeForView(initialDocSnap as IDocumentData);
    (initialDocSnap as any).disabled = true;
  }
  normalizeDocDrawingsAndPluginResource(initialDocSnap);
  const doc = univerAPI.createEnterpriseDoc(initialDocSnap, metadataFromHost);
  const unitId = doc.getId();
  const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: isReadOnly });

  const applyDocSnapshotAtomic = async (nextSnapshot: Partial<IDocumentData>) => {
    if (
      !nextSnapshot ||
      typeof nextSnapshot !== 'object' ||
      typeof nextSnapshot.body?.dataStream !== 'string' ||
      nextSnapshot.body.dataStream.length < 2 ||
      !nextSnapshot.body.dataStream.endsWith('\r\n')
    ) {
      throw new BrowserSnapshotLoadError(
        'INVALID_SNAPSHOT',
        'Word 文档快照结构无效：缺少以 \\r\\n 结尾的 body.dataStream'
      );
    }
    const prevSnap = deepCloneSnapshot(doc.save());
    const ok = await dirtyTracker.runIgnoredAsync(() =>
      univerAPI.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: nextSnapshot,
        allowInViewMode: true,
      })
    );
    if (!ok) {
      await dirtyTracker.runIgnoredAsync(() =>
        univerAPI.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
          unitId,
          snapshot: prevSnap,
          allowInViewMode: true,
        })
      );
      throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Word 文档快照载入失败');
    }
    dirtyTracker.markDirty();
  };

  const handle: IDesignerHandle<Partial<IDocumentData>> = {
    type: 'word',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => doc.save(),
    getSnapshotWithSaveToken: () => ({
      snapshot: doc.save(),
      saveToken: dirtyTracker.captureSaveToken(),
    }),
    captureSaveToken: () => dirtyTracker.captureSaveToken(),
    loadSnapshot: async (nextSnapshot) => {
      await applyDocSnapshotAtomic(nextSnapshot);
    },
    applyImportedSnapshot: async (importedSnapshot) => {
      await applyDocSnapshotAtomic(importedSnapshot);
    },
    isDirty: () => dirtyTracker.isDirty(),
    markSaved: (token, saveOpts) => dirtyTracker.markSaved(token, saveOpts),
    onDirtyChange: (cb) => dirtyTracker.onDirtyChange(cb),
    getIoCapabilities: () => univer.__getInjector().get(IDocIoService).getIoCapabilities(),
    stageImport: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      const ioService = univer.__getInjector().get(IDocIoService);
      const res = await ioService.importDocWithReport(file, {
        unitId,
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
      await dirtyTracker.runIgnoredAsync(() =>
        univerAPI.executeCommand(SetDocModeCommand.id, {
          unitId,
          mode: mapDesignerModeToDocWorkMode(nextMode, options.readOnly),
        })
      );
      dirtyTracker.runIgnored(() => {
        try {
          univerAPI.syncExecuteCommand(UpdateDocsUIFeaturesOperation.id, {
            features: {
              sdtControls: wantWorkbench || nextMode === 'form' || nextMode === 'fill',
              datasetBinding: wantWorkbench,
            },
          });
        } catch {
          // Optional UI command guard
        }
      });
    },
    setDatasets: (datasets) => {
      dirtyTracker.runIgnored(() => {
        try {
          const sdtService = univer.__getInjector().get(IDocSdtService);
          const prev = sdtService.getTemplateMetadata(unitId);
          const hostMeta = buildDocHostMetadata(datasets);
          sdtService.setTemplateMetadata(unitId, {
            ...prev,
            ...(hostMeta ?? {}),
          });
        } catch {
          // Guard when SDT service is unavailable
        }
      });
    },
    exportFile: async (expOpts) => {
      throwIfBrowserAborted(expOpts?.signal);
      const format = (expOpts?.format ?? 'docx').toLowerCase();
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      const docAny = doc as unknown as Record<string, unknown>;

      if (format === 'html') return doc.exportHtml(expOpts?.data, undefined, { target, ...(expOpts?.signal ? { signal: expOpts.signal } : {}) } as any);
      if (format === 'pdf') return doc.exportPdf(undefined, { target, data: expOpts?.data, signal: expOpts?.signal });

      if (format === 'md' || format === 'markdown') {
        if (typeof docAny.exportMarkdown === 'function') {
          return (docAny.exportMarkdown as (d?: Record<string, unknown>, o?: { target?: DocIoTarget; signal?: AbortSignal }) => Promise<string>)(
            expOpts?.data,
            { target, signal: expOpts?.signal }
          );
        }
        const snap = doc.save();
        if (options.onExport && target === 'server') {
          const hostRes = await options.onExport({
            format: 'md',
            snapshot: snap,
            target: 'server',
            signal: expOpts?.signal,
          });
          throwIfBrowserAborted(expOpts?.signal);
          if (typeof hostRes === 'string') return hostRes;
          if (hostRes instanceof Uint8Array) return new TextDecoder().decode(hostRes);
          if (hostRes instanceof Blob) return await hostRes.text();
        }
        return serializeDocSnapshotToMarkdown(snap, expOpts?.data);
      }

      if (format === 'rtf' || format === 'odt') {
        const ioService = univer.__getInjector().get(IDocIoService);
        const bytes = await ioService.exportDoc({
          unitId,
          snapshot: doc.save(),
          format: format as 'rtf' | 'odt',
          data: expOpts?.data,
          target,
          signal: expOpts?.signal,
        });
        return format === 'rtf' ? new TextDecoder().decode(bytes) : bytes;
      }

      return doc.exportDocx(expOpts?.data, { target, signal: expOpts?.signal });
    },
    importFile: async (file, impOpts) => {
      throwIfBrowserAborted(impOpts?.signal);
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      const res = await doc.importDocFile(file, { target, signal: impOpts?.signal });
      dirtyTracker.markDirty();
      return res;
    },
    save: async () => {
      await doc.saveToHost();
    },
    dispose: createIdempotentDispose(() => {
      dirtyTracker.dispose();
      drawingSyncDisp.dispose();
      for (const emb of embedRegistry.listEmbeds(unitId)) {
        embedRegistry.removeEmbed(emb.id);
      }
      univer.dispose();
    }),
  };

  return attachMountOverlays(container, handle, options);
}
