import {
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
  combineReviewedDocuments,
  combineReviewedDocxBytes,
  decryptDocxBytes,
  type DocInlinePlaceholderSyntax,
  type DocIoTarget,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  encryptDocxBytes,
  evaluateLiveDocFormula,
  exportDocHtmlString,
  exportDocToMarkdown,
  exportDocToOdtBytes,
  exportDocToPdfBytes,
  exportDocxBytes,
  extractDocInlinePlaceholders,
  fillDatasetIntoDocSnapshot,
  type IDocInlinePlaceholderMatch,
  type IDocIoAdapter,
  IDocIoService,
  type IDocParsedBindingKey,
  IDocSdtService,
  type IDocTableRowLoop,
  type IDocTableRowLoopConfig,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  importOdtBytes,
  INLINE_VALUE_TOKEN_RE,
  inspectDocxExportCapabilities,
  isEncryptedDocxBytes,
  normalizeDocDrawingsAndPluginResource,
  parseDocBindingKey,
  parseDocxBytesWithReport,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  ReplaceDocUnitSnapshotCommand,
  SetDocTableRowLoopCommand,
  signDocSnapshotWithDigest,
  stripDocEditorChromeForView,
  summarizeDocTemplate,
  UniverDocsExtPlugin,
  verifyDocSnapshotSignature,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import '@yudaocode/univer-docs/facade';
import { defaultTheme, resolveUniverLocale, resolveUniverTheme } from '../src/collab-and-automation';
import { ensureDocsFindReplaceProviderRegistered } from '../src/docs-find-replace-provider';
import { installSharedRuntimeFacade } from '../src/runtime-facade';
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
  type ICommandGuardOptions,
  type IMarkSavedOptions,
  installCommandGuard,
  type ISnapshotWithSaveToken,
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

installSharedRuntimeFacade();

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'docs',
});

const DOCUMENT_FLAVOR_TRADITIONAL = 1;
const TOKEN_RE = /[$#]\{#?([\p{L}\p{N}_.[\]-]+)\}/gu;

export function createEmptyDocument(overrides?: Partial<IDocumentData>): IDocumentData {
  return {
    id: overrides?.id || 'doc-1',
    title: overrides?.title ?? '',
    body: {
      dataStream: '\r\n',
      paragraphs: [{ startIndex: 0 }],
      sectionBreaks: [{ startIndex: 1 }],
      textRuns: [],
      customBlocks: [],
      tables: [],
      customRanges: [],
    },
    documentStyle: {
      pageSize: { width: 595.28, height: 841.89 },
      marginTop: 56,
      marginBottom: 56,
      marginLeft: 64,
      marginRight: 64,
      documentFlavor: DOCUMENT_FLAVOR_TRADITIONAL,
    },
    tableSource: {},
    drawings: {},
    drawingsOrder: [],
    headers: {},
    footers: {},
    resources: [],
    ...(overrides ?? {}),
  } as IDocumentData;
}

export {
  BrowserSnapshotLoadError,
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
  parseDocBindingKey,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  summarizeDocTemplate,
};

export function assertValidDocSnapshot(snapshot: unknown): asserts snapshot is IDocumentData {
  if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
    throw new BrowserSnapshotLoadError('INVALID_SNAPSHOT', 'Word 文档快照无效：必须是非空对象');
  }
  const body = (snapshot as Partial<IDocumentData>).body;
  if (
    !body ||
    typeof body !== 'object' ||
    typeof body.dataStream !== 'string' ||
    body.dataStream.length < 2 ||
    !body.dataStream.endsWith('\r\n')
  ) {
    throw new BrowserSnapshotLoadError(
      'INVALID_SNAPSHOT',
      'Word 文档快照结构无效：缺少以 \\r\\n 结尾的 body.dataStream'
    );
  }
}

export const io = {
  encodeDocx: (snapshot: IDocumentData, data?: Record<string, unknown>) =>
    exportDocxBytes(snapshot, data),
  decodeDocx: async (bytes: Uint8Array | ArrayBuffer, name?: string) => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const report = await parseDocxBytesWithReport(u8, name);
    return { snapshot: report.documentData, warnings: report.warnings ?? [] };
  },
  inspectDocx: (snapshot: IDocumentData) => inspectDocxExportCapabilities(snapshot),
  fillTemplate: fillDatasetIntoDocSnapshot,
  stripEditorChrome: stripDocEditorChromeForView,
  encodeMarkdown: (snapshot: IDocumentData, data?: Record<string, unknown>) =>
    exportDocToMarkdown(snapshot, data),
  encodeHtml: (snapshot: IDocumentData, data?: Record<string, unknown>) =>
    exportDocHtmlString(snapshot, data),
  encodePdf: (snapshot: IDocumentData) => exportDocToPdfBytes(snapshot),
  combineReviewedDocuments,
  combineReviewedDocxBytes,
  INLINE_VALUE_TOKEN_RE,
  extractInlinePlaceholders: extractDocInlinePlaceholders,
  parseBindingKey: parseDocBindingKey,
  parseSdtRange: parseSdtRangeToResolved,
  readTemplateMetadata: readDocTemplateMetadataFromSnapshot,
  summarizeTemplate: summarizeDocTemplate,
  encryptDocxBytes,
  decryptDocxBytes,
  isEncryptedDocxBytes,
  encodeOdt: (snapshot: IDocumentData) => exportDocToOdtBytes(snapshot),
  decodeOdt: (bytes: Uint8Array | ArrayBuffer, docId?: string) => {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    return importOdtBytes(u8, docId);
  },
  signDocSnapshotWithDigest,
  verifyDocSnapshotSignature,
  evaluateDocLiveFormula: evaluateLiveDocFormula,
  evaluateLiveDocFormula,
};

function coerceBrowserDocFile(
  input: File | Blob | Uint8Array | ArrayBuffer,
  fallbackName = 'imported.docx'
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

export interface IBrowserDocsHostIo {
  importDoc?: IDocIoAdapter['importDoc'];
  exportDoc?: IDocIoAdapter['exportDoc'];
  browserFormats?: IDocIoAdapter['browserFormats'];
  serverFormats?: IDocIoAdapter['serverFormats'];
}

export function extractReferencedDatasetCodes(text: string): string[] {
  const codes: string[] = [];
  for (const match of String(text || '').matchAll(TOKEN_RE)) {
    const code = match[1].split('.')[0];
    if (code && !codes.includes(code)) codes.push(code);
  }
  return codes;
}

export interface IBrowserDocsMountOptions extends ICommandGuardOptions {
  mode?: 'edit' | 'view';
  snapshot?: Partial<IDocumentData> | null;
  locale?: 'zh-CN' | 'en-US';
  defaultIoTarget?: DocIoTarget;
  io?: IBrowserDocsHostIo;
  ioAdapter?: IDocIoAdapter;
  onSave?: (snapshot: IDocumentData) => void | Promise<void>;
  onSelection?: (info: {
    segmentId: string;
    offset: number;
    row: {
      tableId: string;
      rowIndex: number;
      rowCount: number;
      text: string;
      setCodes: string[];
      loop: IDocTableRowLoopConfig | null;
    } | null;
  }) => void;
  prepareSnapshot?: (snapshot: IDocumentData, context: { mode: 'edit' | 'view' }) => IDocumentData;
  transformSavedSnapshot?: (snapshot: IDocumentData) => IDocumentData;
  hiddenMenus?: string[];
}

function normalizeDocsArgs(
  snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsMountOptions | null,
  maybeOptions?: IBrowserDocsMountOptions
): { snapshot: Partial<IDocumentData> | null; options: IBrowserDocsMountOptions } {
  if (
    snapshotOrOptions &&
    typeof snapshotOrOptions === 'object' &&
    !('body' in snapshotOrOptions) &&
    !('documentStyle' in snapshotOrOptions)
  ) {
    if (maybeOptions === undefined) {
      const opts = snapshotOrOptions as IBrowserDocsMountOptions;
      return { snapshot: opts.snapshot ?? null, options: opts };
    }
    if ('snapshot' in snapshotOrOptions && (snapshotOrOptions as any).snapshot) {
      return { snapshot: (snapshotOrOptions as any).snapshot, options: maybeOptions };
    }
  }
  return {
    snapshot: (snapshotOrOptions as Partial<IDocumentData> | null) ?? maybeOptions?.snapshot ?? null,
    options: maybeOptions ?? {},
  };
}

export async function mountDocument(
  container: HTMLElement,
  snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsMountOptions | null,
  maybeOptions?: IBrowserDocsMountOptions
) {
  const { snapshot: rawSnapshot, options } = normalizeDocsArgs(snapshotOrOptions, maybeOptions);
  const mode: 'edit' | 'view' = options.mode === 'edit' ? 'edit' : 'view';

  let data = cloneSnapshot((rawSnapshot as IDocumentData) || createEmptyDocument());
  data.documentStyle = data.documentStyle || {};
  if (!data.documentStyle.documentFlavor) {
    data.documentStyle.documentFlavor = DOCUMENT_FLAVOR_TRADITIONAL;
  }
  if (mode === 'view') {
    data = stripDocEditorChromeForView(data);
    (data as any).disabled = true;
  }
  if (options.prepareSnapshot) {
    data = options.prepareSnapshot(data, { mode });
  }
  normalizeDocDrawingsAndPluginResource(data);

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
    drawingMod.DocsDrawingUIZhCN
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
    drawingMod.DocsDrawingUIEnUS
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
      header: mode === 'edit',
      toolbar: mode === 'edit',
      contextMenu: mode === 'edit',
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
      mode: mode === 'view' ? 'view' : 'design',
      defaultIoTarget: options.defaultIoTarget,
      ...(resolvedIoAdapter ? { io: resolvedIoAdapter } : {}),
    });

    ensureDocsFindReplaceProviderRegistered(univer);
    const injector = univer.__getInjector();
    const drawingSyncDisp = drawingMod.bindDocDrawingImportRender(injector);
    installSharedRuntimeFacade();
    const univerAPI = FUniver.newAPI(univer) as any;
    let docHandle: any = null;

    const guard = installCommandGuard(univer, {
      ...options,
      getSnapshot: () => docHandle?.save(),
    });

    docHandle = univerAPI.createDocument(data);
    const unitId = docHandle.getId();
    const sdtService = injector.get(IDocSdtService);
    const selections = injector.get(DocSelectionManagerService);
    const commandService = injector.get(ICommandService);
    const dirtyTracker = createCommandDirtyTracker(univer, unitId, { readOnly: mode === 'view' });
    const disposables: Array<{ dispose?: () => void }> = [
      guard.disposable,
      drawingSyncDisp,
      { dispose: () => dirtyTracker.dispose() },
    ];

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
      return {
        tableId: table.tableId,
        rowIndex: row.rowIndex,
        rowCount: rows.length,
        text,
        setCodes: extractReferencedDatasetCodes(text),
        loop,
      };
    };

    const getActiveRange = () => {
      const r = selections.getActiveTextRange();
      return r ? { offset: r.startOffset, endOffset: r.endOffset, segmentId: r.segmentId || '' } : null;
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

    const saveSnapshot = (): IDocumentData => {
      let saved: IDocumentData = cloneSnapshot(docHandle.save());
      writeDocTemplateMetadataToSnapshot(saved, sdtService.getTemplateMetadata(unitId));
      if (options.transformSavedSnapshot) {
        saved = options.transformSavedSnapshot(saved);
      }
      return saved;
    };

    const ioService = injector.get(IDocIoService);
    const loadSnapshot = async (nextSnap: Partial<IDocumentData>) => {
      assertValidDocSnapshot(nextSnap);
      const prevSnap = cloneSnapshot(docHandle.save());
      const prevMeta = cloneSnapshot(sdtService.getTemplateMetadata(unitId));
      let prepared = cloneSnapshot(nextSnap as IDocumentData);
      if (mode === 'view') {
        prepared = stripDocEditorChromeForView(prepared);
        (prepared as any).disabled = true;
      }
      normalizeDocDrawingsAndPluginResource(prepared);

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
        sdtService.setTemplateMetadata(unitId, prevMeta);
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
        sdtService.setTemplateMetadata(unitId, prevMeta);
        throw new BrowserSnapshotLoadError('LOAD_FAILED', 'Word 文档快照载入失败');
      }

      if (mode === 'edit') {
        dirtyTracker.markDirty();
      }
      return saveSnapshot();
    };

    return {
      type: 'word' as const,
      mode,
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
        return ioService.importDocWithReport(coerceBrowserDocFile(file, importOptions.fileName), {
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
          coerceBrowserDocFile(file, importOptions.fileName),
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
      dispose: createIdempotentDispose(() => {
        for (const d of disposables) d?.dispose?.();
        univer.dispose();
      }),
      insertText(text: string) {
        if (mode !== 'edit' || !text) return false;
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
      },
      getActiveRow,
      setRowLoop(tableId: string, rowIndex: number, config: IDocTableRowLoopConfig | null) {
        if (mode !== 'edit') return false;
        return injector.get(ICommandService).syncExecuteCommand(SetDocTableRowLoopCommand.id, {
          unitId,
          tableId,
          rowIndex,
          config: config || null,
        });
      },
      getRowLoops,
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
