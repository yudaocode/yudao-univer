import {
  CustomCommandExecutionError,
  ICommandService,
  type IDocumentData,
  LocaleType,
  mergeLocales,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { DocSelectionManagerService, UniverDocsPlugin } from '@univerjs/docs';
import '@univerjs/docs/facade';
import '@univerjs/docs-drawing/facade';
import { UniverDocsHyperLinkPlugin } from '@univerjs/docs-hyper-link';
import { UniverDocsHyperLinkUIPlugin } from '@univerjs/docs-hyper-link-ui';
import DocsHyperLinkUIEnUS from '@univerjs/docs-hyper-link-ui/locale/en-US';
import DocsHyperLinkUIZhCN from '@univerjs/docs-hyper-link-ui/locale/zh-CN';
import { UniverDocsThreadCommentPlugin } from '@univerjs/docs-thread-comment';
import '@univerjs/docs-thread-comment/facade';
import { UniverDocsThreadCommentUIPlugin } from '@univerjs/docs-thread-comment-ui';
import DocsThreadCommentUIEnUS from '@univerjs/docs-thread-comment-ui/locale/en-US';
import DocsThreadCommentUIZhCN from '@univerjs/docs-thread-comment-ui/locale/zh-CN';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import '@univerjs/docs-ui/facade';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceEnUS from '@univerjs/find-replace/locale/en-US';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import '@univerjs/thread-comment/facade';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIEnUS from '@univerjs/thread-comment-ui/locale/en-US';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import '@univerjs/ui/facade';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import '@univerjs/watermark/facade';
import {
  type DocExportFormat,
  type DocInlinePlaceholderSyntax,
  type DocIoTarget,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  extractDocInlinePlaceholders,
  type IDocInlinePlaceholderMatch,
  type IDocIoAdapter,
  IDocIoService,
  type IDocParsedBindingKey,
  IDocSdtService,
  type IDocTableRowLoop,
  type IDocTableRowLoopConfig,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  INLINE_VALUE_TOKEN_RE,
  InsertDocSdtCommand,
  listDocSdtControls,
  normalizeDocDrawingsAndPluginResource,
  parseDocBindingKey,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  ReplaceDocUnitSnapshotCommand,
  SetDocTableRowLoopCommand,
  summarizeDocTemplate,
  UniverDocsExtPlugin,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import '@yudaocode/univer-docs/facade';
import {
  type IDocIoModalConfig,
  type IUniverDocsUIFeatures,
  UniverDocsExtUIPlugin,
  YUDAO_DOC_FIELD_DND_MIME,
} from '@yudaocode/univer-docs-ui';
import YudaoDocsUIEnUS from '@yudaocode/univer-docs-ui/locale/en-US';
import YudaoDocsUIZhCN from '@yudaocode/univer-docs-ui/locale/zh-CN';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { ensureDocsFindReplaceProviderRegistered } from '../src/docs-find-replace-provider';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
import {
  assertValidDocSnapshot,
  createEmptyDocument,
  extractReferencedDatasetCodes,
  type IBrowserDocsMountOptions,
  io,
} from './docs';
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
  normalizeHostDatasetsForDocs,
  throwIfBrowserAborted,
  UNIVER_BASE_VERSION,
} from './shared-hooks';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@univerjs/drawing-ui/lib/index.css';
import '@univerjs/docs-ui/lib/index.css';
import '@univerjs/docs-drawing-ui/lib/index.css';
import '@univerjs/docs-hyper-link-ui/lib/index.css';
import '@univerjs/thread-comment-ui/lib/index.css';
import '@univerjs/docs-thread-comment-ui/lib/index.css';
import '@univerjs/find-replace/lib/index.css';
import '@yudaocode/univer-docs-ui/styles.css';

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'docs-workbench',
});

export {
  BrowserSnapshotLoadError,
  createEmptyDocument,
  type DocInlinePlaceholderSyntax,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  extractDocInlinePlaceholders,
  type IDocInlinePlaceholderMatch,
  type IDocParsedBindingKey,
  type IDocTableRowLoop,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  INLINE_VALUE_TOKEN_RE,
  io,
  parseDocBindingKey,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  summarizeDocTemplate,
};

const DOCUMENT_FLAVOR_TRADITIONAL = 1;

export interface IBrowserDocsWorkbenchOptions extends IBrowserDocsMountOptions {
  datasets?: HostDatasetInput[];
  sampleData?: Record<string, unknown>;
  placeholderSyntax?: 'dollar' | 'hash';
  features?: IUniverDocsUIFeatures;
  ioModal?: IDocIoModalConfig;
  defaultOpenInspector?: boolean;
  ioAdapter?: IDocIoAdapter;
  stripTransientMetadataOnSave?: boolean;
  headerFooterDropMode?: 'sdt' | 'token';
  blockHeaderFooterSdtInsert?: boolean | string;
  onNotice?: (text: string) => void;
}

function normalizeDocsWorkbenchArgs(
  snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsWorkbenchOptions | null,
  maybeOptions?: IBrowserDocsWorkbenchOptions
): { snapshot: Partial<IDocumentData> | null; options: IBrowserDocsWorkbenchOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('body' in snapshotOrOptions) &&
    !('documentStyle' in snapshotOrOptions) &&
    maybeOptions === undefined
  ) {
    const opts = snapshotOrOptions as IBrowserDocsWorkbenchOptions;
    return { snapshot: opts.snapshot ?? null, options: opts };
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IDocumentData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountWorkbench(
  containerOrOptions: HTMLElement | (IBrowserDocsWorkbenchOptions & { container: HTMLElement }),
  snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsWorkbenchOptions | null,
  maybeOptions?: IBrowserDocsWorkbenchOptions
) {
  const isObjArg =
    containerOrOptions &&
    typeof containerOrOptions === 'object' &&
    !(containerOrOptions instanceof HTMLElement) &&
    'container' in containerOrOptions;
  const container: HTMLElement = isObjArg
    ? (containerOrOptions as { container: HTMLElement }).container
    : (containerOrOptions as HTMLElement);
  const { snapshot: rawSnapshot, options } = normalizeDocsWorkbenchArgs(
    isObjArg ? (containerOrOptions as IBrowserDocsWorkbenchOptions) : snapshotOrOptions,
    maybeOptions
  );
  const syntax: 'dollar' | 'hash' = options.placeholderSyntax ?? 'dollar';

  let data = cloneSnapshot((rawSnapshot as IDocumentData) || createEmptyDocument());
  data.documentStyle = data.documentStyle || {};
  if (!data.documentStyle.documentFlavor) {
    data.documentStyle.documentFlavor = DOCUMENT_FLAVOR_TRADITIONAL;
  }
  if (options.prepareSnapshot) {
    data = options.prepareSnapshot(data, { mode: 'edit' });
  }
  normalizeDocDrawingsAndPluginResource(data);
  const storedMetadata = cloneSnapshot(readDocTemplateMetadataFromSnapshot(data));

  const drawingMod = await import('./docs-lazy-drawing');

  const zhLocale = mergeLocales(
    DesignZhCN,
    UIZhCN,
    DocsUIZhCN,
    DocsHyperLinkUIZhCN,
    FindReplaceZhCN,
    ThreadCommentUIZhCN,
    DocsThreadCommentUIZhCN,
    drawingMod.DrawingUIZhCN,
    drawingMod.DocsDrawingUIZhCN,
    YudaoDocsUIZhCN
  );
  const enLocale = mergeLocales(
    DesignEnUS,
    UIEnUS,
    DocsUIEnUS,
    DocsHyperLinkUIEnUS,
    FindReplaceEnUS,
    ThreadCommentUIEnUS,
    DocsThreadCommentUIEnUS,
    drawingMod.DrawingUIEnUS,
    drawingMod.DocsDrawingUIEnUS,
    YudaoDocsUIEnUS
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
    univer.registerPlugin(UniverUIPlugin, {
      container,
      header: true,
      toolbar: true,
      contextMenu: true,
      footer: false,
      menu: buildHiddenMenuConfig(options.hiddenMenus),
    } as any);
    univer.registerPlugin(drawingMod.UniverDrawingPlugin);
    univer.registerPlugin(drawingMod.UniverDrawingUIPlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsUIPlugin, {
      container,
      layout: { docContainerConfig: { footer: false } },
    } as any);
    univer.registerPlugin(drawingMod.UniverDocsDrawingPlugin);
    univer.registerPlugin(drawingMod.UniverDocsDrawingUIPlugin);
    univer.registerPlugin(UniverDocsHyperLinkPlugin);
    univer.registerPlugin(UniverDocsHyperLinkUIPlugin);
    univer.registerPlugin(UniverFindReplacePlugin);
    univer.registerPlugin(UniverThreadCommentPlugin);
    univer.registerPlugin(UniverThreadCommentUIPlugin);
    univer.registerPlugin(UniverDocsThreadCommentPlugin);
    univer.registerPlugin(UniverDocsThreadCommentUIPlugin);
    univer.registerPlugin(UniverWatermarkPlugin);
    const resolvedIoAdapter: IDocIoAdapter | undefined =
      options.ioAdapter ??
      (options.io || options.onSave
        ? {
            name: 'browser-host-doc-io',
            defaultIoTarget: options.defaultIoTarget,
            browserFormats: options.io?.browserFormats,
            serverFormats: options.io?.serverFormats,
            importDoc: options.io?.importDoc,
            exportDoc: options.io?.exportDoc,
            onSave: options.onSave ? ({ snapshot }) => options.onSave!(snapshot) : undefined,
          }
        : undefined);
    univer.registerPlugin(UniverDocsExtPlugin, {
      mode: 'design',
      defaultIoTarget: options.defaultIoTarget,
      ...(resolvedIoAdapter ? { io: resolvedIoAdapter } : {}),
    });
    univer.registerPlugin(UniverDocsExtUIPlugin, {
      defaultOpenInspector: options.defaultOpenInspector ?? true,
      features: options.features ?? { sdtControls: true, datasetBinding: true },
      ...(options.ioModal ? { ioModal: options.ioModal } : {}),
    });

    ensureDocsFindReplaceProviderRegistered(univer);
    const injector = univer.__getInjector();
    const drawingSyncDisp = drawingMod.bindDocDrawingImportRender(injector);
    const commandService = injector.get(ICommandService);
    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let docHandle: any = null;
    let selections: DocSelectionManagerService | null = null;

    const getActiveRange = () => {
      const r = selections?.getActiveTextRange();
      return r ? { offset: r.startOffset, endOffset: r.endOffset, segmentId: r.segmentId || '' } : null;
    };

    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => docHandle?.save(),
      commandGuard: (info, ctx) => {
        const hostReason = options.commandGuard?.(info, ctx);
        if (hostReason) return hostReason;
        if (options.blockHeaderFooterSdtInsert && info.id === InsertDocSdtCommand.id) {
          const explicitSegmentId = (info.params as any)?.segmentId;
          const inHeaderOrFooter =
            Boolean(explicitSegmentId) ||
            (typeof (info.params as any)?.offset !== 'number' && Boolean(getActiveRange()?.segmentId));
          if (inHeaderOrFooter) {
            return typeof options.blockHeaderFooterSdtInsert === 'string'
              ? options.blockHeaderFooterSdtInsert
              : '结构化绑定控件仅允许插入正文；页眉/页脚请使用行内占位符';
          }
        }
        return null;
      },
    });

    docHandle = univerAPI.createDocument(data);
    const unitId = docHandle.getId();
    const sdtService = injector.get(IDocSdtService);
    selections = injector.get(DocSelectionManagerService);
    const dirtyTracker = createCommandDirtyTracker(univer, unitId);
    const disposables: Array<{ dispose?: () => void }> = [
      guard.disposable,
      drawingSyncDisp,
      { dispose: () => dirtyTracker.dispose() },
    ];

    const setDatasets = (datasets?: HostDatasetInput[]) => {
      dirtyTracker.runIgnored(() => {
        const current = sdtService.getTemplateMetadata(unitId);
        const nextDatasets =
          datasets !== undefined
            ? normalizeHostDatasetsForDocs(datasets)
            : current.datasets ?? storedMetadata.datasets ?? [];
        sdtService.setTemplateMetadata(unitId, {
          ...current,
          datasets: nextDatasets,
          ...(options.sampleData !== undefined ? { sampleData: cloneSnapshot(options.sampleData) } : {}),
        });
      });
    };
    setDatasets(options.datasets);

    const getBody = () => docHandle.getDocumentDataModel().getSnapshot().body || { dataStream: '' };
    const getRowLoops = () => cloneSnapshot(sdtService.getTemplateMetadata(unitId).tableRowLoops || {});

    const findRowAtOffset = (offset: number) => {
      const body = getBody();
      const table = (body.tables || []).find((t: any) => offset >= t.startIndex && offset < t.endIndex);
      if (!table) return null;
      const rows = parseTableRowsInStream(body.dataStream || '', table.startIndex, table.endIndex);
      const row = rows.find((r) => offset >= r.rowStart && offset <= r.rowEndInclusive);
      if (!row) return null;
      const text = row.cells.map((c) => c.rawText).join('\t');
      const loop = getRowLoops()[`${table.tableId}:${row.rowIndex}`] || null;
      const codes = extractReferencedDatasetCodes(text);
      for (const ctrl of listDocSdtControls({ body } as any)) {
        if (ctrl.startIndex < row.rowStart || ctrl.endIndex > row.rowEndInclusive) continue;
        const path = ctrl.bindingPath || ctrl.tag || '';
        const code = path.includes('.') ? path.split('.')[0] : '';
        if (code && !codes.includes(code)) codes.push(code);
      }
      return {
        tableId: table.tableId,
        rowIndex: row.rowIndex,
        rowCount: rows.length,
        text,
        setCodes: codes,
        loop,
      };
    };

    const getActiveRow = () => {
      const r = getActiveRange();
      return r && !r.segmentId ? findRowAtOffset(r.offset) : null;
    };

    if (options.onSelection) {
      const sub = selections.textSelection$.subscribe((param: any) => {
        if (param?.unitId && param.unitId !== unitId) return;
        const r = getActiveRange();
        if (!r) return;
        options.onSelection!({
          segmentId: r.segmentId,
          offset: r.offset,
          row: r.segmentId ? null : findRowAtOffset(r.offset),
        });
      });
      disposables.push({ dispose: () => sub.unsubscribe() });
    }

    const insertText = (text: string) => {
      if (!text) return false;
      const r = getActiveRange();
      if (r) {
        const inserted = docHandle.insertText(r.offset, text, r.segmentId || undefined);
        if (inserted && !r.segmentId && docHandle.setSelection) {
          const caret = r.offset + text.length;
          docHandle.setSelection(caret, caret);
        }
        return inserted;
      }
      const len = (getBody().dataStream || '').length;
      return docHandle.insertText(Math.max(0, len - 2), text);
    };

    if (options.headerFooterDropMode === 'token') {
      const onDropCapture = (ev: DragEvent) => {
        const raw = ev.dataTransfer?.getData(YUDAO_DOC_FIELD_DND_MIME);
        if (!raw) return;
        const r = getActiveRange();
        if (!r?.segmentId) return;
        ev.preventDefault();
        ev.stopPropagation();
        try {
          const parsed = JSON.parse(raw) as { key?: string };
          if (!parsed.key) return;
          const token = syntax === 'hash' ? `#{${parsed.key}}` : `\${${parsed.key}}`;
          if (!insertText(token)) {
            options.onNotice?.('插入字段失败，请先在页眉或页脚内点击放置光标');
          }
        } catch {
          // Ignore malformed payload
        }
      };
      container.addEventListener('drop', onDropCapture, true);
      disposables.push({ dispose: () => container.removeEventListener('drop', onDropCapture, true) });
    }

    const saveSnapshot = (): IDocumentData => {
      let saved: IDocumentData = cloneSnapshot(docHandle.save());
      const metadata = cloneSnapshot(sdtService.getTemplateMetadata(unitId));
      if (options.stripTransientMetadataOnSave) {
        for (const key of ['datasets', 'sampleData'] as const) {
          if ((storedMetadata as any)[key] !== undefined) {
            (metadata as any)[key] = cloneSnapshot((storedMetadata as any)[key]);
          } else {
            delete (metadata as any)[key];
          }
        }
      }
      writeDocTemplateMetadataToSnapshot(saved, metadata);
      if (options.transformSavedSnapshot) {
        saved = options.transformSavedSnapshot(saved);
      }
      return saved;
    };

    const ioService = injector.get(IDocIoService);
    const toDocFile = (
      input: File | Blob | Uint8Array | ArrayBuffer,
      fallbackName = 'imported.docx'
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

    const loadSnapshot = async (nextSnap: Partial<IDocumentData>) => {
      assertValidDocSnapshot(nextSnap);
      const prevSnap = cloneSnapshot(docHandle.save());
      const prevSdtMeta = cloneSnapshot(sdtService.getTemplateMetadata(unitId));
      const prevStoredMeta = cloneSnapshot(storedMetadata);

      const prepared = cloneSnapshot(nextSnap as IDocumentData);
      normalizeDocDrawingsAndPluginResource(prepared);
      const incomingMeta = readDocTemplateMetadataFromSnapshot(prepared);

      let ok = false;
      try {
        ok = await dirtyTracker.runIgnoredAsync(() =>
          commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
            unitId,
            snapshot: prepared,
            allowInViewMode: true,
          })
        );
      } catch (err) {
        await dirtyTracker.runIgnoredAsync(() =>
          commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
            unitId,
            snapshot: prevSnap,
            allowInViewMode: true,
          })
        );
        sdtService.setTemplateMetadata(unitId, prevSdtMeta);
        for (const k of Object.keys(storedMetadata)) delete (storedMetadata as any)[k];
        Object.assign(storedMetadata, prevStoredMeta);
        throw new BrowserSnapshotLoadError(
          'LOAD_FAILED',
          `Word 文档快照载入失败：${(err as Error)?.message || String(err)}`,
          err
        );
      }

      if (!ok) {
        await dirtyTracker.runIgnoredAsync(() =>
          commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
            unitId,
            snapshot: prevSnap,
            allowInViewMode: true,
          })
        );
        sdtService.setTemplateMetadata(unitId, prevSdtMeta);
        for (const k of Object.keys(storedMetadata)) delete (storedMetadata as any)[k];
        Object.assign(storedMetadata, prevStoredMeta);
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Word 文档快照载入失败');
      }

      if (Object.prototype.hasOwnProperty.call(incomingMeta, 'datasets')) {
        (storedMetadata as any).datasets = cloneSnapshot(incomingMeta.datasets);
      } else {
        delete (storedMetadata as any).datasets;
      }
      if (Object.prototype.hasOwnProperty.call(incomingMeta, 'sampleData')) {
        (storedMetadata as any).sampleData = cloneSnapshot(incomingMeta.sampleData);
      } else {
        delete (storedMetadata as any).sampleData;
      }
      if (options.datasets !== undefined && (!incomingMeta.datasets || incomingMeta.datasets.length === 0)) {
        setDatasets(options.datasets);
      }
      dirtyTracker.markDirty();
      return saveSnapshot();
    };

    return {
      type: 'word' as const,
      mode: 'workbench' as const,
      univerAPI,
      document: docHandle,
      getSnapshot: saveSnapshot,
      getSnapshotWithSaveToken: (): ISnapshotWithSaveToken<IDocumentData> => ({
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
        importOptions: { target?: DocIoTarget; fileName?: string; signal?: AbortSignal } = {}
      ) => {
        throwIfBrowserAborted(importOptions.signal);
        return ioService.importDocWithReport(toDocFile(file, importOptions.fileName), {
          unitId,
          target: importOptions.target ?? options.defaultIoTarget ?? 'auto',
          signal: importOptions.signal,
        });
      },
      importFile: async (
        file: File | Blob | Uint8Array | ArrayBuffer,
        importOptions: { target?: DocIoTarget; fileName?: string; signal?: AbortSignal } = {}
      ) => {
        throwIfBrowserAborted(importOptions.signal);
        const res = await ioService.importDocWithReport(
          toDocFile(file, importOptions.fileName),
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
      getActiveRow,
      getRowLoops,
      getBlocked: guard.getBlocked,
      setRowLoop(tableId: string, rowIndex: number, config: IDocTableRowLoopConfig | null) {
        return commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
          unitId,
          tableId,
          rowIndex,
          config: config || null,
        });
      },
      insertText,
      dispose: createIdempotentDispose(() => {
        for (const d of disposables) d?.dispose?.();
        univer.dispose();
      }),
      async exportFile(
        exportOptions: {
          format?: DocExportFormat;
          target?: DocIoTarget;
          data?: Record<string, unknown>;
          signal?: AbortSignal;
        } = {}
      ) {
        throwIfBrowserAborted(exportOptions.signal);
        const snap = saveSnapshot();
        const fmt = (exportOptions.format ?? 'docx') as DocExportFormat;
        const target = exportOptions.target ?? options.defaultIoTarget ?? 'browser';
        return ioService.exportDoc({
          unitId,
          snapshot: snap,
          format: fmt,
          data: exportOptions.data,
          target,
          signal: exportOptions.signal,
        });
      },
    };
  } catch (err) {
    univer.dispose();
    throw err;
  }
}

export { mountWorkbench as mountDocument, CustomCommandExecutionError };
export {
  compileDocMarkdown,
  compileDocMarkdownRead,
  compileDocMarkdownUpdate,
  DocMarkdownCompileError,
  exportSnapshotToDocMarkdownReadResult,
  parseDocMarkdownReadResult,
  parseDocMarkdownSourceMap,
  readDocMarkdown,
  resolveDocMarkdownReadAssets,
} from '@yudaocode/univer-docs';
