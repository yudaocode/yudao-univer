import {
  type DocumentDataModel,
  ICommandService,
  type IDocumentData,
  IUniverInstanceService,
  type UnitModel,
  type Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { SetTextSelectionsOperation } from '@univerjs/docs';
import {
  FindModel,
  FindReplaceController,
  type IFindMatch,
  type IFindMoveParams,
  type IFindQuery,
  type IFindReplaceProvider,
  IFindReplaceService,
  type IReplaceAllResult,
} from '@univerjs/find-replace';
import {
  canRoleEditSdtControl,
  type DocSdtService,
  type DocWorkMode,
  findAndReplaceDocTextInSnapshot,
  FindAndReplaceDocTextCommand,
  type IDocFindReplaceOptions,
  IDocSdtService,
  type IDocTemplateMetadata,
  isOffsetInLockedTableCell,
  isOffsetLockedByGroupSdt,
  isOffsetReadonlyByArea,
  listDocSdtControls,
  readDocTemplateMetadataFromSnapshot,
  recordDocTrackRevisionOnSnapshot,
  ReplaceDocUnitSnapshotCommand,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import { BehaviorSubject, Subject } from 'rxjs';
import { deepCloneSnapshot } from './history-compare';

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

export class RuntimeDocsFindModel extends FindModel {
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

export function ensureDocsFindReplaceProviderRegistered(univer: Univer): void {
  try {
    const injector = univer.__getInjector();
    if (injector.has(FindReplaceController)) {
      try {
        injector.get(FindReplaceController);
      } catch {
        // Headless environment without UI services
      }
    }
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
        const sdtService = injector.has(IDocSdtService)
          ? (injector.get(IDocSdtService) as DocSdtService)
          : undefined;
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
