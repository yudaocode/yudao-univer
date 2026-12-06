import {
  CanceledError,
  type Dependency,
  type DocumentDataModel,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  Plugin,
  RedoCommand,
  UndoCommand,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService, RichTextEditingMutation } from '@univerjs/docs';
import { ALL_DOC_CANONICAL_PRO_COMMANDS } from './commands/doc-canonical-pro.command';
import {
  ALL_DOC_BATCH3_COMMANDS,
  ALL_DOC_PRO_COMMANDS,
  ALL_DOC_ROUND1_COMMANDS,
  ALL_DOC_ROUND3_COMMANDS,
  ALL_DOC_WAVE2_COMMANDS,
  ConvertTextToDocTableCommand,
  DeleteDocSdtCommand,
  EvaluateDocTableFormulasCommand,
  FillDocDatasetCommand,
  InsertDocBookmarkCommand,
  InsertDocCalloutCommand,
  InsertDocChartCommand,
  InsertDocCodeBlockCommand,
  InsertDocInlineFormulaCommand,
  InsertDocLatexFormulaCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocQrOrBarcodeBlockCommand,
  InsertDocQuoteCommand,
  InsertDocRepeatingSectionCommand,
  InsertDocSdtCommand,
  InsertDocShapeCommand,
  InsertDocTableOfContentsCommand,
  JumpDocSdtControlCommand,
  RecalculateDocInlineFormulasCommand,
  RecordDocRevisionCommand,
  RefreshDocTableOfContentsCommand,
  RemoveDocBookmarkCommand,
  RemoveDocCalloutCommand,
  RemoveDocChartCommand,
  RemoveDocLatexFormulaCommand,
  RemoveDocQuoteCommand,
  RemoveDocShapeCommand,
  ReplaceDocUnitSnapshotCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  SaveDocVersionCommand,
  SetDocActiveRoleCommand,
  SetDocModeCommand,
  SetDocTableRepeatHeaderCommand,
  SetDocTableRowLoopCommand,
  SetDocTrackChangesCommand,
  SortDocTableCommand,
  SyncDocAuxStateMutation,
  UpdateDocCalloutCommand,
  UpdateDocChartCommand,
  UpdateDocLatexFormulaCommand,
  UpdateDocQuoteCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
  UpdateDocShapeCommand,
} from './commands/doc-sdt.command';
import { DocAiCopilotService, IDocAiCopilotService } from './services/doc-ai-copilot.service';
import {
  DocExtensionRegistryService,
  IDocExtensionRegistryService,
} from './services/doc-extension-registry.service';
import {
  DocIoService,
  type DocIoTarget,
  type IDocIoAdapter,
  IDocIoService,
} from './services/doc-io.service';
import { DocSdtService, IDocSdtService } from './services/doc-sdt.service';
import type { DocWorkMode, IDocAiCopilotAdapter } from './types/doc-sdt';
import { isOffsetReadonlyByArea } from './utils/doc-areas-and-badges';
import {
  DocActionMacroService,
  IDocActionMacroService,
  isOffsetInLockedTableCell,
} from './utils/doc-bidi-and-editing';
import { renumberDocNotesInPlace } from './utils/doc-notes-and-lists';
import { isEditBlockedByTitleLock } from './utils/doc-round3-enhancements';
import { isOffsetLockedByGroupSdt } from './utils/doc-sdt-utils';
import { reconcileTemplateMetadataWithLiveSnapshot } from './utils/doc-v204-enhancements';

export interface IUniverDocsExtConfig {
  /** Optional pluggable frontend/backend DOCX, HTML, PDF & JSON IO adapter */
  io?: IDocIoAdapter;
  /** Default IO execution target (`'auto'` | `'browser'` | `'server'`) */
  defaultIoTarget?: DocIoTarget;
  /** Optional pluggable AI Contract Risk Audit & Clause Drafting copilot adapter */
  aiCopilot?: IDocAiCopilotAdapter;
  /** Initial document mode (`'design'` | `'form'` | `'view'`). `'view'` enforces strict read-only */
  mode?: DocWorkMode;
  /**
   * Whether to forcibly focus every newly created/switched doc unit.
   * Defaults to `false` so multi-instance pages never steal focus from another active editor;
   * when no unit is focused at all, the first doc unit still receives initial focus for undo/redo.
   */
  autoFocus?: boolean;
}

const VIEW_MODE_BLOCKED_PREFIXES = [
  'doc.command.',
  'doc.operation.cut',
  'doc.operation.paste',
];

const VIEW_MODE_BLOCKED_IDS = new Set<string>([
  UndoCommand.id,
  RedoCommand.id,
  InsertDocSdtCommand.id,
  UpdateDocSdtValueCommand.id,
  UpdateDocSdtPropertiesCommand.id,
  DeleteDocSdtCommand.id,
  FillDocDatasetCommand.id,
  SetDocTableRowLoopCommand.id,
  EvaluateDocTableFormulasCommand.id,
  RestoreDocVersionCommand.id,
  SetDocTrackChangesCommand.id,
  RecordDocRevisionCommand.id,
  ResolveDocRevisionCommand.id,
  InsertDocMedicalFormulaCommand.id,
  InsertDocCodeBlockCommand.id,
  InsertDocQrOrBarcodeBlockCommand.id,
  InsertDocCalloutCommand.id,
  UpdateDocCalloutCommand.id,
  RemoveDocCalloutCommand.id,
  InsertDocQuoteCommand.id,
  UpdateDocQuoteCommand.id,
  RemoveDocQuoteCommand.id,
  InsertDocLatexFormulaCommand.id,
  UpdateDocLatexFormulaCommand.id,
  RemoveDocLatexFormulaCommand.id,
  InsertDocInlineFormulaCommand.id,
  RecalculateDocInlineFormulasCommand.id,
  InsertDocChartCommand.id,
  UpdateDocChartCommand.id,
  RemoveDocChartCommand.id,
  InsertDocShapeCommand.id,
  UpdateDocShapeCommand.id,
  RemoveDocShapeCommand.id,
  SortDocTableCommand.id,
  SetDocTableRepeatHeaderCommand.id,
  ConvertTextToDocTableCommand.id,
  InsertDocRepeatingSectionCommand.id,
  InsertDocBookmarkCommand.id,
  RemoveDocBookmarkCommand.id,
  InsertDocTableOfContentsCommand.id,
  RefreshDocTableOfContentsCommand.id,
  ...ALL_DOC_WAVE2_COMMANDS.map((cmd) => cmd.id),
  ...ALL_DOC_BATCH3_COMMANDS.map((cmd) => cmd.id),
  ...ALL_DOC_ROUND1_COMMANDS.filter((cmd) => cmd.id !== JumpDocSdtControlCommand.id).map(
    (cmd) => cmd.id
  ),
  ...ALL_DOC_ROUND3_COMMANDS.map((cmd) => cmd.id),
  ...ALL_DOC_PRO_COMMANDS.map((cmd) => cmd.id),
  ...ALL_DOC_CANONICAL_PRO_COMMANDS.map((cmd) => cmd.id),
]);

export const UNIVER_DOCS_EXT_PLUGIN_NAME = 'YUDAO_UNIVER_DOCS_EXT_PLUGIN';

const BOOTSTRAPPED_INJECTORS_KEY = Symbol.for('yudao.docs.bootstrapped.injectors');
const BOOTSTRAPPED_DOC_INJECTORS: WeakSet<Injector> =
  ((globalThis as Record<symbol, unknown>)[BOOTSTRAPPED_INJECTORS_KEY] as WeakSet<Injector>) ??
  (((globalThis as Record<symbol, unknown>)[BOOTSTRAPPED_INJECTORS_KEY] = new WeakSet<Injector>()) as WeakSet<Injector>);

export function ensureDocsExtCoreBootstrapped(
  injector: Injector,
  config?: Partial<IUniverDocsExtConfig>
): void;
export function ensureDocsExtCoreBootstrapped(
  owner: Plugin,
  injector: Injector,
  univerInstanceService: IUniverInstanceService,
  commandService: ICommandService,
  config?: Partial<IUniverDocsExtConfig>
): void;
export function ensureDocsExtCoreBootstrapped(
  ownerOrInjector: Plugin | Injector,
  injectorOrConfig?: Injector | Partial<IUniverDocsExtConfig>,
  maybeUniverInstanceService?: IUniverInstanceService,
  maybeCommandService?: ICommandService,
  maybeConfig: Partial<IUniverDocsExtConfig> = {}
): void {
  const isDirectInjector = ownerOrInjector instanceof Injector;
  const owner = isDirectInjector ? undefined : ownerOrInjector;
  const injector = isDirectInjector ? ownerOrInjector : (injectorOrConfig as Injector);
  const config: Partial<IUniverDocsExtConfig> = isDirectInjector
    ? ((injectorOrConfig as Partial<IUniverDocsExtConfig> | undefined) ?? {})
    : maybeConfig;
  const univerInstanceService =
    maybeUniverInstanceService ?? injector.get(IUniverInstanceService);
  const commandService = maybeCommandService ?? injector.get(ICommandService);
  const trackDisposable = (disposable: { dispose(): void }) => {
    owner?.disposeWithMe(disposable);
  };
  if (BOOTSTRAPPED_DOC_INJECTORS.has(injector)) {
    const ioService = injector.get(IDocIoService);
    if (config.io) ioService.setAdapter(config.io);
    if (config.defaultIoTarget) ioService.setDefaultIoTarget(config.defaultIoTarget);
    if (config.aiCopilot) injector.get(IDocAiCopilotService).setAdapter(config.aiCopilot);
    if (config.mode) {
      const sdtSrv = injector.get(IDocSdtService);
      sdtSrv.setDefaultMode(config.mode);
      if (config.mode === 'view') {
        const currentDoc = univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(
          UniverInstanceType.UNIVER_DOC
        );
        if (currentDoc) {
          currentDoc.getSnapshot().disabled = true;
        }
      }
    }
    return;
  }
  BOOTSTRAPPED_DOC_INJECTORS.add(injector);

  const dependencies: Dependency[] = [
    [IDocIoService, { useClass: DocIoService }],
    [IDocSdtService, { useClass: DocSdtService }],
    [IDocAiCopilotService, { useClass: DocAiCopilotService }],
    [IDocActionMacroService, { useClass: DocActionMacroService }],
    [IDocExtensionRegistryService, { useClass: DocExtensionRegistryService }],
  ];
  for (const dep of dependencies) {
    if (!injector.has(dep[0] as any)) {
      injector.add(dep);
    }
  }
  injector.get(IDocActionMacroService);

  const ioService = injector.get(IDocIoService);
  if (config.io) {
    ioService.setAdapter(config.io);
  }
  if (config.defaultIoTarget) {
    ioService.setDefaultIoTarget(config.defaultIoTarget);
  }
  if (config.aiCopilot) {
    injector.get(IDocAiCopilotService).setAdapter(config.aiCopilot);
  }

  const sdtService = injector.get(IDocSdtService);
  const initialMode: DocWorkMode = config.mode ?? 'design';
  sdtService.setDefaultMode(initialMode);

  const unitSub = univerInstanceService
    .getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC)
    .subscribe((unit) => {
      if (!unit) return;
      const unitId = unit.getUnitId();
      if (sdtService.getDocMode(unitId) === 'view') {
        unit.getSnapshot().disabled = true;
      }
      const currentFocused = univerInstanceService.getFocusedUnit();
      if (config.autoFocus === true || currentFocused == null) {
        if (currentFocused?.getUnitId() !== unitId) {
          univerInstanceService.focusUnit(unitId);
        }
      }
    });
  trackDisposable({ dispose: () => unitSub.unsubscribe() });

  trackDisposable(
    commandService.beforeCommandExecuted((commandInfo) => {
      const params = (commandInfo.params ?? {}) as { unitId?: string; allowInViewMode?: boolean };
      if (commandInfo.id === SetDocModeCommand.id) return;
      if (commandInfo.id === ReplaceDocUnitSnapshotCommand.id) {
        if (params.allowInViewMode) return;
        const targetUnit =
          params.unitId ||
          univerInstanceService
            .getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC)
            ?.getUnitId();
        if (targetUnit && sdtService.getDocMode(targetUnit) === 'view') {
          throw new CanceledError();
        }
        return;
      }

      const isBlockedCmd =
        VIEW_MODE_BLOCKED_IDS.has(commandInfo.id) ||
        VIEW_MODE_BLOCKED_PREFIXES.some((prefix) => commandInfo.id.startsWith(prefix));
      if (!isBlockedCmd) return;

      const targetUnitId =
        params.unitId ||
        univerInstanceService
          .getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC)
          ?.getUnitId();
      if (targetUnitId && sdtService.getDocMode(targetUnitId) === 'view') {
        throw new CanceledError();
      }

      if (targetUnitId && commandInfo.id.startsWith('doc.command.')) {
        try {
          const docUnit = univerInstanceService.getUnit<DocumentDataModel>(
            targetUnitId,
            UniverInstanceType.UNIVER_DOC
          );
          const selService = injector.get(DocSelectionManagerService);
          const activeRange =
            selService.getActiveTextRange() ??
            selService.getTextRanges({ unitId: targetUnitId, subUnitId: targetUnitId })?.[0];
          if (docUnit && activeRange && typeof activeRange.startOffset === 'number') {
            const snap = docUnit.getSnapshot();
            const globalMode = sdtService.getDocMode(targetUnitId);
            const endOffset =
              typeof activeRange.endOffset === 'number'
                ? activeRange.endOffset
                : activeRange.startOffset;
            const isDeleteCmd =
              commandInfo.id.includes('delete') ||
              commandInfo.id.includes('cut') ||
              endOffset > activeRange.startOffset;
            const effEditStart =
              commandInfo.id.includes('delete-left') && endOffset === activeRange.startOffset
                ? Math.max(0, activeRange.startOffset - 1)
                : activeRange.startOffset;
            const effEditEnd =
              commandInfo.id.includes('delete-right') && endOffset === activeRange.startOffset
                ? activeRange.startOffset + 1
                : commandInfo.id.includes('delete-left') && endOffset === activeRange.startOffset
                  ? activeRange.startOffset
                  : endOffset;
            if (
              isOffsetReadonlyByArea(snap, activeRange.startOffset, globalMode) ||
              isOffsetInLockedTableCell(snap, activeRange.startOffset) ||
              isOffsetLockedByGroupSdt(snap, activeRange.startOffset, endOffset) ||
              isEditBlockedByTitleLock(snap, effEditStart, effEditEnd, isDeleteCmd)
            ) {
              throw new CanceledError();
            }
          }
        } catch (err) {
          if (err instanceof CanceledError) throw err;
        }
      }
    })
  );

  const commands = [
    InsertDocSdtCommand,
    UpdateDocSdtValueCommand,
    UpdateDocSdtPropertiesCommand,
    DeleteDocSdtCommand,
    FillDocDatasetCommand,
    ReplaceDocUnitSnapshotCommand,
    SetDocModeCommand,
    SetDocActiveRoleCommand,
    SetDocTableRowLoopCommand,
    EvaluateDocTableFormulasCommand,
    SaveDocVersionCommand,
    RestoreDocVersionCommand,
    SetDocTrackChangesCommand,
    RecordDocRevisionCommand,
    ResolveDocRevisionCommand,
    InsertDocMedicalFormulaCommand,
    InsertDocCodeBlockCommand,
    InsertDocQrOrBarcodeBlockCommand,
    SyncDocAuxStateMutation,
    InsertDocCalloutCommand,
    UpdateDocCalloutCommand,
    RemoveDocCalloutCommand,
    InsertDocQuoteCommand,
    UpdateDocQuoteCommand,
    RemoveDocQuoteCommand,
    InsertDocLatexFormulaCommand,
    UpdateDocLatexFormulaCommand,
    RemoveDocLatexFormulaCommand,
    InsertDocInlineFormulaCommand,
    RecalculateDocInlineFormulasCommand,
    InsertDocChartCommand,
    UpdateDocChartCommand,
    RemoveDocChartCommand,
    InsertDocShapeCommand,
    UpdateDocShapeCommand,
    RemoveDocShapeCommand,
    SortDocTableCommand,
    SetDocTableRepeatHeaderCommand,
    ConvertTextToDocTableCommand,
    InsertDocRepeatingSectionCommand,
    InsertDocBookmarkCommand,
    RemoveDocBookmarkCommand,
    InsertDocTableOfContentsCommand,
    RefreshDocTableOfContentsCommand,
    ...ALL_DOC_WAVE2_COMMANDS,
    ...ALL_DOC_BATCH3_COMMANDS,
    ...ALL_DOC_ROUND1_COMMANDS,
    ...ALL_DOC_ROUND3_COMMANDS,
    ...ALL_DOC_PRO_COMMANDS,
    ...ALL_DOC_CANONICAL_PRO_COMMANDS,
  ];
  for (const cmd of commands) {
    if (!commandService.hasCommand(cmd.id)) {
      trackDisposable(commandService.registerCommand(cmd));
    }
  }

  trackDisposable(
    commandService.onCommandExecuted((commandInfo) => {
      if (
        commandInfo.id === RichTextEditingMutation.id ||
        commandInfo.id === ReplaceDocUnitSnapshotCommand.id ||
        commandInfo.id === SyncDocAuxStateMutation.id
      ) {
        const mutUnitId = (commandInfo.params as { unitId?: string } | undefined)?.unitId;
        sdtService.emitContentChange(mutUnitId);
        return;
      }
      if (commandInfo.id !== UndoCommand.id && commandInfo.id !== RedoCommand.id) return;
      const unit = univerInstanceService.getCurrentUnitOfType<DocumentDataModel>(
        UniverInstanceType.UNIVER_DOC
      );
      if (!unit) return;
      const unitId = unit.getUnitId();
      const liveSnap = unit.getSnapshot();
      renumberDocNotesInPlace(liveSnap);
      const prevMeta = sdtService.getTemplateMetadata(unitId);
      const reconciled = reconcileTemplateMetadataWithLiveSnapshot(liveSnap, prevMeta);
      sdtService.setTemplateMetadata(unitId, reconciled);
    })
  );
}

export class UniverDocsExtPlugin extends Plugin {
  static override pluginName = UNIVER_DOCS_EXT_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-docs';

  constructor(
    private readonly _config: Partial<IUniverDocsExtConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    ensureDocsExtCoreBootstrapped(
      this,
      this._injector,
      this._univerInstanceService,
      this._commandService,
      this._config
    );
  }
}
