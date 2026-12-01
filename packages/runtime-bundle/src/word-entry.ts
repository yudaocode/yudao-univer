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
import { SetTextSelectionsOperation, UniverDocsPlugin } from '@univerjs/docs';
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
import {
  FindModel,
  type IFindMatch,
  type IFindMoveParams,
  type IFindQuery,
  type IFindReplaceProvider,
  IFindReplaceService,
  type IReplaceAllResult,
  UniverFindReplacePlugin,
} from '@univerjs/find-replace';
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
import {
  type DocIoTarget,
  type DocWorkMode,
  exportDocHtmlString,
  exportDocToOdtBytes,
  exportDocToPdfBytes,
  exportDocToRtf,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  findAndReplaceDocTextInSnapshot,
  FindAndReplaceDocTextCommand,
  type IDocIoAdapter,
  IDocSdtService,
  type IDocTemplateMetadata,
  inspectDocxExportCapabilities,
  listDocTables,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  ReplaceDocUnitSnapshotCommand,
  SetDocModeCommand,
  spliceDocumentBodySpan,
  UniverDocsExtPlugin,
} from '@yudao/univer-docs';
import '@yudao/univer-docs/facade';
import {
  UniverDocsExtUIPlugin,
  UpdateDocsUIFeaturesOperation,
} from '@yudao/univer-docs-ui';
import YudaoDocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import YudaoDocsExtEnUS from '@yudao/univer-docs-ui/locale/en-US';
import YudaoDocsExtZhCN from '@yudao/univer-docs-ui/locale/zh-CN';
import { BehaviorSubject, Subject } from 'rxjs';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import { deepCloneSnapshot, extractDocParagraphs } from './history-compare';
import type {
  DesignerMode,
  IDesignerHandle,
  IHostDatasetDefinition,
  IMountDocOptions,
} from './types';

export {
  defaultTheme,
  greenTheme,
  exportDocxBytes as encodeDocx,
  exportDocToOdtBytes as encodeDocOdt,
  exportDocToRtf as encodeDocRtf,
  parseDocxBytesToDocData as decodeDocx,
  parseDocxBytesWithReport as decodeDocxWithReport,
  exportDocHtmlString as encodeDocHtml,
  exportDocToPdfBytes as encodeDocPdf,
  inspectDocxExportCapabilities,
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

interface IDocTextMatchRange {
  startOffset: number;
  endOffset: number;
}

function escapeRegExpLiteral(raw: string): string {
  return raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function computeDocStreamMatches(
  dataStream: string,
  query: IFindQuery,
  unitId: string
): Array<IFindMatch<IDocTextMatchRange>> {
  const needle = query.findString ?? '';
  if (!needle) return [];
  const searchableEnd = dataStream.endsWith('\r\n')
    ? dataStream.length - 2
    : dataStream.length;
  const text = dataStream.slice(0, searchableEnd);
  const patternBody = query.matchesTheWholeWord
    ? `\\b${escapeRegExpLiteral(needle)}\\b`
    : escapeRegExpLiteral(needle);
  const flags = query.caseSensitive ? 'g' : 'gi';
  const regex = new RegExp(patternBody, flags);
  const out: Array<IFindMatch<IDocTextMatchRange>> = [];
  let match: RegExpExecArray | null;
  while ((match = regex.exec(text)) !== null) {
    const startOffset = match.index;
    const endOffset = startOffset + match[0].length;
    out.push({
      provider: 'docs-find-replace',
      unitId,
      replaceable: true,
      range: { startOffset, endOffset },
    });
    if (match[0].length === 0) {
      regex.lastIndex += 1;
    }
  }
  return out;
}

class RuntimeDocsFindModel extends FindModel {
  readonly unitId: string;
  private readonly _matchesUpdate$: BehaviorSubject<IFindMatch[]>;
  private readonly _activelyChangingMatch$ = new Subject<IFindMatch>();
  readonly matchesUpdate$;
  readonly activelyChangingMatch$ = this._activelyChangingMatch$.asObservable();
  private _currentIndex = 0;

  constructor(
    private readonly _docModel: DocumentDataModel,
    private readonly _query: IFindQuery,
    private readonly _commandService: ICommandService
  ) {
    super();
    this.unitId = _docModel.getUnitId();
    const initial = computeDocStreamMatches(
      _docModel.getSnapshot().body?.dataStream ?? '',
      _query,
      this.unitId
    );
    this._matchesUpdate$ = new BehaviorSubject<IFindMatch[]>(initial);
    this.matchesUpdate$ = this._matchesUpdate$.asObservable();
    this.disposeWithMe({
      dispose: () => {
        this._matchesUpdate$.complete();
        this._activelyChangingMatch$.complete();
      },
    });
  }

  private _refreshMatches(): Array<IFindMatch<IDocTextMatchRange>> {
    const next = computeDocStreamMatches(
      this._docModel.getSnapshot().body?.dataStream ?? '',
      this._query,
      this.unitId
    );
    this._matchesUpdate$.next(next);
    if (this._currentIndex >= next.length) {
      this._currentIndex = Math.max(0, next.length - 1);
    }
    return next;
  }

  getMatches(): IFindMatch[] {
    return this._matchesUpdate$.getValue();
  }

  moveToNextMatch(params?: IFindMoveParams): IFindMatch | null {
    const matches = this.getMatches() as Array<IFindMatch<IDocTextMatchRange>>;
    if (matches.length === 0) return null;
    if (!params?.stayIfOnMatch) {
      const nextIdx = this._currentIndex + 1;
      this._currentIndex =
        nextIdx < matches.length ? nextIdx : params?.loop !== false ? 0 : matches.length - 1;
    }
    const target = matches[this._currentIndex] ?? null;
    if (target) {
      this._activelyChangingMatch$.next(target);
      if (!params?.noFocus) {
        this.focusSelection();
      }
    }
    return target;
  }

  moveToPreviousMatch(params?: IFindMoveParams): IFindMatch | null {
    const matches = this.getMatches() as Array<IFindMatch<IDocTextMatchRange>>;
    if (matches.length === 0) return null;
    if (!params?.stayIfOnMatch) {
      const prevIdx = this._currentIndex - 1;
      this._currentIndex =
        prevIdx >= 0 ? prevIdx : params?.loop !== false ? matches.length - 1 : 0;
    }
    const target = matches[this._currentIndex] ?? null;
    if (target) {
      this._activelyChangingMatch$.next(target);
      if (!params?.noFocus) {
        this.focusSelection();
      }
    }
    return target;
  }

  async replace(replaceString: string): Promise<boolean> {
    const matches = this._refreshMatches();
    const current = matches[this._currentIndex];
    if (!current) return false;
    const snap = deepCloneSnapshot(this._docModel.getSnapshot());
    if (!snap.body) return false;
    snap.body = spliceDocumentBodySpan(
      snap.body,
      current.range.startOffset,
      current.range.endOffset - 1,
      replaceString
    );
    await this._commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this.unitId,
      snapshot: snap,
    });
    this._refreshMatches();
    return true;
  }

  async replaceAll(replaceString: string): Promise<IReplaceAllResult> {
    const matches = this._refreshMatches();
    if (matches.length === 0) {
      return { success: 0, failure: 0 };
    }
    let count = 0;
    const executed = await this._commandService.executeCommand(FindAndReplaceDocTextCommand.id, {
      unitId: this.unitId,
      query: this._query.findString,
      replacement: replaceString,
      matchCase: this._query.caseSensitive,
      wholeWord: this._query.matchesTheWholeWord,
      onResult: (n: number) => {
        count = n;
      },
    });
    if (!executed) {
      const snap = deepCloneSnapshot(this._docModel.getSnapshot());
      const res = findAndReplaceDocTextInSnapshot(snap, this._query.findString, replaceString, {
        matchCase: this._query.caseSensitive,
        wholeWord: this._query.matchesTheWholeWord,
      });
      count = res.count;
      await this._commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: this.unitId,
        snapshot: res.snapshot,
      });
    }
    this._refreshMatches();
    return { success: count || matches.length, failure: 0 };
  }

  focusSelection(): void {
    const matches = this.getMatches() as Array<IFindMatch<IDocTextMatchRange>>;
    const current = matches[this._currentIndex];
    if (!current) return;
    try {
      this._commandService.syncExecuteCommand(SetTextSelectionsOperation.id, {
        unitId: this.unitId,
        subUnitId: this.unitId,
        ranges: [
          {
            startOffset: current.range.startOffset,
            endOffset: current.range.endOffset,
            collapsed: false,
          },
        ],
      });
    } catch {
      // Headless environment without active text selection render unit
    }
  }
}

function ensureDocsFindReplaceProviderRegistered(univer: Univer): void {
  try {
    const injector = univer.__getInjector();
    const findReplaceService = injector.get(IFindReplaceService);
    const instanceService = injector.get(IUniverInstanceService);
    const commandService = injector.get(ICommandService);
    const dummyProbe = { type: UniverInstanceType.UNIVER_DOC } as unknown as UnitModel;
    const alreadyHasDocProvider = Array.from(findReplaceService.getProviders()).some((p) => {
      try {
        return p.isSupported(dummyProbe);
      } catch {
        return false;
      }
    });
    if (alreadyHasDocProvider) return;

    const activeModels: RuntimeDocsFindModel[] = [];
    const provider: IFindReplaceProvider = {
      capabilities: {
        caseSensitive: true,
        matchesTheWholeWord: true,
        matchesTheWholeCell: false,
        findDirection: false,
        findScope: false,
        findBy: false,
      },
      isSupported(unit: UnitModel): boolean {
        return unit.type === UniverInstanceType.UNIVER_DOC;
      },
      async find(query: IFindQuery): Promise<FindModel[]> {
        for (const m of activeModels) m.dispose();
        activeModels.length = 0;
        const currentDoc = instanceService.getCurrentUnitOfType<DocumentDataModel>(
          UniverInstanceType.UNIVER_DOC
        );
        if (!currentDoc) return [];
        const model = new RuntimeDocsFindModel(currentDoc, query, commandService);
        activeModels.push(model);
        return [model];
      },
      terminate(): void {
        for (const m of activeModels) m.dispose();
        activeModels.length = 0;
      },
    };
    findReplaceService.registerFindReplaceProvider(provider);
  } catch {
    // Guard when find-replace service is absent
  }
}

function serializeDocSnapshotToMarkdown(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): string {
  const filled = data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot;
  const lines: string[] = [];
  if (filled.title && filled.title.trim()) {
    lines.push(`# ${filled.title.trim()}`, '');
  }
  const paragraphs = extractDocParagraphs(filled);
  for (const p of paragraphs) {
    const cleaned = p.replace(/[\u001A-\u001F]/g, '').trimEnd();
    if (cleaned.length > 0) {
      lines.push(cleaned, '');
    }
  }
  const tables = listDocTables(filled);
  for (const table of tables) {
    if (table.rows.length === 0) continue;
    const headerCells = table.rows[0].cellTexts.map((c) => c.replace(/\|/g, '\\|').trim());
    lines.push(`| ${headerCells.join(' | ')} |`);
    lines.push(`| ${headerCells.map(() => '---').join(' | ')} |`);
    for (let i = 1; i < table.rows.length; i++) {
      const rowCells = table.rows[i].cellTexts.map((c) => c.replace(/\|/g, '\\|').trim());
      lines.push(`| ${rowCells.join(' | ')} |`);
    }
    lines.push('');
  }
  return `${lines.join('\n').trimEnd()}\n`;
}

function buildDocIoAdapterFromOptions(options: IMountDocOptions): IDocIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-doc-io' : 'browser-default',
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importDoc: options.onImport
      ? async (file) => (await options.onImport!(file, 'server')) as IDocumentData
      : undefined,
    exportDoc: options.onExport
      ? async (ctx) => {
          const res = await options.onExport!({
            format: ctx.format,
            snapshot: ctx.snapshot,
            target: 'server',
          });
          if (res instanceof Uint8Array) return res;
          if (typeof res === 'string') return new TextEncoder().encode(res);
          if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
          return ctx.defaultExport();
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
        YudaoDocsUIZhCN,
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
    mode: mapDesignerModeToDocWorkMode(mode, options.readOnly),
  });
  univer.registerPlugin(UniverDocsExtUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { sdtControls: true, datasetBinding: true }
      : { sdtControls: mode === 'form' || mode === 'fill', datasetBinding: false },
  });

  ensureDocsFindReplaceProviderRegistered(univer);

  const univerAPI = FUniver.newAPI(univer);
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
  const doc = univerAPI.createEnterpriseDoc(options.snapshot ?? {}, metadataFromHost);
  const unitId = doc.getId();

  return {
    type: 'word',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => doc.save(),
    loadSnapshot: async (nextSnapshot) => {
      await univerAPI.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: nextSnapshot,
      });
    },
    setMode: async (nextMode) => {
      const nextReadOnly = nextMode === 'view' || options.readOnly === true;
      const wantWorkbench = nextMode === 'workbench' && !nextReadOnly;
      await univerAPI.executeCommand(SetDocModeCommand.id, {
        unitId,
        mode: mapDesignerModeToDocWorkMode(nextMode, options.readOnly),
      });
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
    },
    setDatasets: (datasets) => {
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
    },
    exportFile: async (expOpts) => {
      const format = (expOpts?.format ?? 'docx').toLowerCase();
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      const docAny = doc as unknown as Record<string, unknown>;

      if (format === 'html') return doc.exportHtml(expOpts?.data, undefined, { target });
      if (format === 'pdf') return doc.exportPdf(undefined, { target, data: expOpts?.data });

      if (format === 'md' || format === 'markdown') {
        if (typeof docAny.exportMarkdown === 'function') {
          return (docAny.exportMarkdown as (d?: Record<string, unknown>, o?: { target?: DocIoTarget }) => Promise<string>)(
            expOpts?.data,
            { target }
          );
        }
        const snap = doc.save();
        if (options.onExport && target === 'server') {
          const hostRes = await options.onExport({ format: 'md', snapshot: snap, target: 'server' });
          if (typeof hostRes === 'string') return hostRes;
          if (hostRes instanceof Uint8Array) return new TextDecoder().decode(hostRes);
          if (hostRes instanceof Blob) return await hostRes.text();
        }
        return serializeDocSnapshotToMarkdown(snap, expOpts?.data);
      }

      if (format === 'rtf') {
        return exportDocToRtf(doc.save(), expOpts?.data);
      }
      if (format === 'odt') {
        return exportDocToOdtBytes(doc.save(), expOpts?.data);
      }

      return doc.exportDocx(expOpts?.data, { target });
    },
    importFile: async (file, impOpts) => {
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      return doc.importDocFile(file, { target });
    },
    save: async () => {
      await doc.saveToHost();
    },
    dispose: () => {
      univer.dispose();
    },
  };
}
