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
import '@univerjs/ui/facade';
import '@univerjs/docs/facade';
import '@univerjs/docs-ui/facade';
import '@univerjs/docs-drawing/facade';
import '@univerjs/thread-comment/facade';
import '@univerjs/docs-thread-comment/facade';
import '@univerjs/watermark/facade';
import {
  canRoleEditSdtControl,
  type DocInlinePlaceholderSyntax,
  type DocIoTarget,
  DocIoTargetError,
  type DocSdtService,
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
  findAndReplaceDocTextInSnapshot,
  FindAndReplaceDocTextCommand,
  type IDocFindReplaceOptions,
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
  isOffsetInLockedTableCell,
  isOffsetLockedByGroupSdt,
  isOffsetReadonlyByArea,
  listDocSdtControls,
  normalizeDocDrawingsAndPluginResource,
  parseDocBindingKey,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  recordDocTrackRevisionOnSnapshot,
  ReplaceDocUnitSnapshotCommand,
  SetDocModeCommand,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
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
import { BehaviorSubject, Subject } from 'rxjs';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import { attachEmbedFacade, getSharedEmbedRegistry } from './embed-manager';
import { bindDocDrawingImportRender } from './doc-drawing-import-render';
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

interface IDocTextMatchRange {
  startOffset: number;
  endOffset: number;
}

function escapeRegExpLiteral(raw: string): string {
  return raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function isDocSpanLockedForReplace(
  snapshot: IDocumentData,
  meta: IDocTemplateMetadata,
  startOffset: number,
  endOffsetExclusive: number,
  docMode?: DocWorkMode
): boolean {
  if (docMode === 'view') {
    return true;
  }
  const endInclusive = Math.max(startOffset, endOffsetExclusive - 1);
  const effectiveMode: DocWorkMode = docMode ?? 'design';
  const controls = listDocSdtControls(snapshot);
  for (const ctrl of controls) {
    if (startOffset <= ctrl.endIndex && endInclusive >= ctrl.startIndex) {
      if (ctrl.lock === 'contentLocked' || ctrl.lock === 'sdtContentLocked') {
        return true;
      }
      if (
        meta.activeRole &&
        ctrl.editableRoles &&
        ctrl.editableRoles.length > 0 &&
        !canRoleEditSdtControl(ctrl, effectiveMode, meta.activeRole)
      ) {
        return true;
      }
    }
  }
  if (isOffsetLockedByGroupSdt(snapshot, startOffset, endInclusive)) {
    return true;
  }
  if (
    isOffsetInLockedTableCell(snapshot, startOffset) ||
    isOffsetInLockedTableCell(snapshot, endInclusive)
  ) {
    return true;
  }
  if (
    isOffsetReadonlyByArea(snapshot, startOffset, effectiveMode) ||
    isOffsetReadonlyByArea(snapshot, endInclusive, effectiveMode)
  ) {
    return true;
  }
  return false;
}

function computeDocStreamMatches(
  snapshot: IDocumentData,
  meta: IDocTemplateMetadata,
  docMode: DocWorkMode | undefined,
  query: IFindQuery,
  unitId: string
): Array<IFindMatch<IDocTextMatchRange>> {
  const needle = query.findString ?? '';
  const dataStream = snapshot.body?.dataStream ?? '';
  if (!needle || !dataStream) return [];

  const searchableEnd = dataStream.endsWith('\r\n')
    ? dataStream.length - 2
    : dataStream.length;
  const text = dataStream.slice(0, searchableEnd);
  const patternBody = query.matchesTheWholeWord
    ? `(?<![a-zA-Z0-9_])(?:${escapeRegExpLiteral(needle)})(?![a-zA-Z0-9_])`
    : escapeRegExpLiteral(needle);
  const flags = query.caseSensitive ? 'g' : 'gi';
  const controlBoundaryRe = /[^\r\n\u0000-\u001F]+/g;
  const regex = new RegExp(patternBody, flags);
  const pendingDeletes = (meta.revisions ?? []).filter(
    (r) => r.type === 'delete' && r.status === 'pending'
  );

  const out: Array<IFindMatch<IDocTextMatchRange>> = [];
  let segMatch: RegExpExecArray | null;
  while ((segMatch = controlBoundaryRe.exec(text)) !== null) {
    const segText = segMatch[0];
    const segOffset = segMatch.index;
    regex.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = regex.exec(segText)) !== null) {
      if (match[0].length === 0) {
        regex.lastIndex += 1;
        continue;
      }
      const startOffset = segOffset + match.index;
      const endOffset = startOffset + match[0].length;
      const insidePendingDelete = pendingDeletes.some(
        (r) => startOffset < r.endIndex && endOffset > r.startIndex
      );
      if (insidePendingDelete) {
        continue;
      }
      const locked = isDocSpanLockedForReplace(snapshot, meta, startOffset, endOffset, docMode);
      out.push({
        provider: 'docs-find-replace',
        unitId,
        replaceable: !locked,
        range: { startOffset, endOffset },
      });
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
    private readonly _commandService: ICommandService,
    private readonly _sdtService?: DocSdtService
  ) {
    super();
    this.unitId = _docModel.getUnitId();
    const snap = this._buildSyncedSnapshot();
    const meta = this._getLiveMetadata(snap);
    const docMode = this._sdtService?.getDocMode(this.unitId);
    const initial = computeDocStreamMatches(snap, meta, docMode, _query, this.unitId);
    this._matchesUpdate$ = new BehaviorSubject<IFindMatch[]>(initial);
    this.matchesUpdate$ = this._matchesUpdate$.asObservable();
    this.disposeWithMe({
      dispose: () => {
        this._matchesUpdate$.complete();
        this._activelyChangingMatch$.complete();
      },
    });
  }

  private _getLiveMetadata(snap: IDocumentData): IDocTemplateMetadata {
    if (this._sdtService) {
      return deepCloneSnapshot(this._sdtService.getTemplateMetadata(this.unitId));
    }
    return readDocTemplateMetadataFromSnapshot(snap);
  }

  private _buildSyncedSnapshot(): IDocumentData {
    const snap = deepCloneSnapshot(this._docModel.getSnapshot());
    const meta = this._getLiveMetadata(snap);
    writeDocTemplateMetadataToSnapshot(snap, meta);
    return snap;
  }

  private _refreshMatches(): Array<IFindMatch<IDocTextMatchRange>> {
    const snap = this._buildSyncedSnapshot();
    const meta = readDocTemplateMetadataFromSnapshot(snap);
    const docMode = this._sdtService?.getDocMode(this.unitId);
    const next = computeDocStreamMatches(snap, meta, docMode, this._query, this.unitId);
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

    const snap = this._buildSyncedSnapshot();
    if (!snap.body) return false;
    const liveMeta = readDocTemplateMetadataFromSnapshot(snap);
    const docMode = this._sdtService?.getDocMode(this.unitId);

    // Enforce locked SDT / group / table cell / readonly area / view mode protection
    if (
      !current.replaceable ||
      isDocSpanLockedForReplace(
        snap,
        liveMeta,
        current.range.startOffset,
        current.range.endOffset,
        docMode
      )
    ) {
      return false;
    }

    const cleanReplacement = (replaceString ?? '').replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, ' ');
    let nextSnapshot: IDocumentData | undefined;

    // Delegate first to findAndReplaceDocTextInSnapshot (forwarding replaceIndex when supported)
    const candidate = findAndReplaceDocTextInSnapshot(
      snap,
      this._query.findString,
      cleanReplacement,
      {
        matchCase: this._query.caseSensitive,
        wholeWord: this._query.matchesTheWholeWord,
        replaceIndex: this._currentIndex,
      } as IDocFindReplaceOptions & { replaceIndex?: number }
    );
    const candidateMeta = readDocTemplateMetadataFromSnapshot(candidate.snapshot);
    const prevRevCount = liveMeta.revisions?.length ?? 0;
    const nextRevCount = candidateMeta.revisions?.length ?? 0;
    const allMatchesUnlocked = matches.every((m) => m.replaceable);

    if (
      candidate.count === 1 &&
      allMatchesUnlocked &&
      (!liveMeta.trackChangesEnabled || nextRevCount > prevRevCount)
    ) {
      nextSnapshot = candidate.snapshot;
    } else if (liveMeta.trackChangesEnabled) {
      // Safe single-span track-changes replacement (`delete` old span + `insert` replacement)
      const delStep = recordDocTrackRevisionOnSnapshot(
        snap,
        {
          type: 'delete',
          index: current.range.startOffset,
          endIndex: current.range.endOffset,
          author: liveMeta.trackAuthor,
        },
        liveMeta
      );
      const finalStep = cleanReplacement
        ? recordDocTrackRevisionOnSnapshot(
            delStep.snapshot,
            {
              type: 'insert',
              index: current.range.endOffset,
              text: cleanReplacement,
              author: liveMeta.trackAuthor,
            },
            delStep.metadata
          )
        : delStep;
      nextSnapshot = finalStep.snapshot;
    } else {
      // Safe single-span splice preserving track-revision offset shifts
      const oldLen = current.range.endOffset - current.range.startOffset;
      snap.body = spliceDocumentBodySpan(
        snap.body,
        current.range.startOffset,
        current.range.endOffset - 1,
        cleanReplacement
      );
      if (liveMeta.revisions?.length) {
        liveMeta.revisions = shiftTrackRevisions(
          liveMeta.revisions,
          current.range.startOffset,
          oldLen,
          cleanReplacement.length
        );
      }
      writeDocTemplateMetadataToSnapshot(snap, liveMeta);
      nextSnapshot = snap;
    }

    const updatedMeta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    this._sdtService?.setTemplateMetadata(this.unitId, updatedMeta);
    await this._commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this.unitId,
      snapshot: nextSnapshot,
    });
    this._refreshMatches();
    return true;
  }

  async replaceAll(replaceString: string): Promise<IReplaceAllResult> {
    const matches = this._refreshMatches();
    if (matches.length === 0) {
      return { success: 0, failure: 0 };
    }
    const replaceableMatches = matches.filter((m) => m.replaceable);
    const lockedCount = matches.length - replaceableMatches.length;
    if (replaceableMatches.length === 0) {
      return { success: 0, failure: lockedCount };
    }

    const snap = this._buildSyncedSnapshot();
    const liveMeta = readDocTemplateMetadataFromSnapshot(snap);
    const cleanReplacement = (replaceString ?? '').replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, ' ');

    if (!liveMeta.trackChangesEnabled && lockedCount === 0) {
      let count = 0;
      const executed = await this._commandService.executeCommand(FindAndReplaceDocTextCommand.id, {
        unitId: this.unitId,
        query: this._query.findString,
        replacement: cleanReplacement,
        options: {
          matchCase: this._query.caseSensitive,
          wholeWord: this._query.matchesTheWholeWord,
        },
        onResult: (n: number) => {
          count = n;
        },
      });
      if (!executed) {
        const res = findAndReplaceDocTextInSnapshot(
          snap,
          this._query.findString,
          cleanReplacement,
          {
            matchCase: this._query.caseSensitive,
            wholeWord: this._query.matchesTheWholeWord,
          }
        );
        count = res.count;
        this._sdtService?.setTemplateMetadata(
          this.unitId,
          readDocTemplateMetadataFromSnapshot(res.snapshot)
        );
        await this._commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
          unitId: this.unitId,
          snapshot: res.snapshot,
        });
      }
      this._refreshMatches();
      return { success: count || replaceableMatches.length, failure: 0 };
    }

    // Track-changes or partial-lock safe right-to-left span replacement
    let workingSnap = snap;
    let workingMeta = liveMeta;

    for (let i = replaceableMatches.length - 1; i >= 0; i--) {
      const hit = replaceableMatches[i];
      if (workingMeta.trackChangesEnabled) {
        const delStep = recordDocTrackRevisionOnSnapshot(
          workingSnap,
          {
            type: 'delete',
            index: hit.range.startOffset,
            endIndex: hit.range.endOffset,
            author: workingMeta.trackAuthor,
          },
          workingMeta
        );
        const insStep = cleanReplacement
          ? recordDocTrackRevisionOnSnapshot(
              delStep.snapshot,
              {
                type: 'insert',
                index: hit.range.endOffset,
                text: cleanReplacement,
                author: workingMeta.trackAuthor,
              },
              delStep.metadata
            )
          : delStep;
        workingSnap = insStep.snapshot;
        workingMeta = insStep.metadata;
      } else if (workingSnap.body) {
        const oldLen = hit.range.endOffset - hit.range.startOffset;
        workingSnap.body = spliceDocumentBodySpan(
          workingSnap.body,
          hit.range.startOffset,
          hit.range.endOffset - 1,
          cleanReplacement
        );
        if (workingMeta.revisions?.length) {
          workingMeta = {
            ...workingMeta,
            revisions: shiftTrackRevisions(
              workingMeta.revisions,
              hit.range.startOffset,
              oldLen,
              cleanReplacement.length
            ),
          };
        }
      }
    }

    writeDocTemplateMetadataToSnapshot(workingSnap, workingMeta);
    this._sdtService?.setTemplateMetadata(this.unitId, workingMeta);
    await this._commandService.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this.unitId,
      snapshot: workingSnap,
    });
    this._refreshMatches();
    return { success: replaceableMatches.length, failure: lockedCount };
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
    const sdtService = injector.has(IDocSdtService)
      ? (injector.get(IDocSdtService) as DocSdtService)
      : undefined;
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
        const model = new RuntimeDocsFindModel(currentDoc, query, commandService, sdtService);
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
