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
import {
  DeleteDocSdtCommand,
  EvaluateDocTableFormulasCommand,
  FillDocDatasetCommand,
  InsertDocCodeBlockCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocQrOrBarcodeBlockCommand,
  InsertDocSdtCommand,
  RecordDocRevisionCommand,
  ReplaceDocUnitSnapshotCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  SaveDocVersionCommand,
  SetDocActiveRoleCommand,
  SetDocModeCommand,
  SetDocTableRowLoopCommand,
  SetDocTrackChangesCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
} from './commands/doc-sdt.command';
import { DocAiCopilotService, IDocAiCopilotService } from './services/doc-ai-copilot.service';
import { DocIoService, type IDocIoAdapter, IDocIoService } from './services/doc-io.service';
import { DocSdtService, IDocSdtService } from './services/doc-sdt.service';
import type { DocWorkMode, IDocAiCopilotAdapter } from './types/doc-sdt';

export interface IUniverDocsExtConfig {
  /** Optional pluggable frontend/backend DOCX, HTML, PDF & JSON IO adapter */
  io?: IDocIoAdapter;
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
]);

export const UNIVER_DOCS_EXT_PLUGIN_NAME = 'YUDAO_UNIVER_DOCS_EXT_PLUGIN';

export class UniverDocsExtPlugin extends Plugin {
  static override pluginName = UNIVER_DOCS_EXT_PLUGIN_NAME;
  static override packageName = '@yudao/univer-docs';

  constructor(
    private readonly _config: Partial<IUniverDocsExtConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    const dependencies: Dependency[] = [
      [IDocIoService, { useClass: DocIoService }],
      [IDocSdtService, { useClass: DocSdtService }],
      [IDocAiCopilotService, { useClass: DocAiCopilotService }],
    ];
    dependencies.forEach((dep) => this._injector.add(dep));

    if (this._config.io) {
      this._injector.get(IDocIoService).setAdapter(this._config.io);
    }
    if (this._config.aiCopilot) {
      this._injector.get(IDocAiCopilotService).setAdapter(this._config.aiCopilot);
    }

    const sdtService = this._injector.get(IDocSdtService);
    const initialMode: DocWorkMode = this._config.mode ?? 'design';
    sdtService.setDefaultMode(initialMode);

    // Apply initial mode & non-intrusive initial focus when doc units appear
    const unitSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC)
      .subscribe((unit) => {
        if (!unit) return;
        const unitId = unit.getUnitId();
        if (sdtService.getDocMode(unitId) === 'view') {
          unit.getSnapshot().disabled = true;
        }
        const currentFocused = this._univerInstanceService.getFocusedUnit();
        if (this._config.autoFocus === true || currentFocused == null) {
          if (currentFocused?.getUnitId() !== unitId) {
            this._univerInstanceService.focusUnit(unitId);
          }
        }
      });
    this.disposeWithMe({ dispose: () => unitSub.unsubscribe() });

    // Strict view-mode command guard (blocks keyboard typing, paste, cut, delete, undo/redo, and SDT edits)
    this.disposeWithMe(
      this._commandService.beforeCommandExecuted((commandInfo) => {
        const params = (commandInfo.params ?? {}) as { unitId?: string; allowInViewMode?: boolean };
        if (commandInfo.id === SetDocModeCommand.id) return;
        if (commandInfo.id === ReplaceDocUnitSnapshotCommand.id) {
          if (params.allowInViewMode) return;
          const targetUnit =
            params.unitId ||
            this._univerInstanceService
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
          this._univerInstanceService
            .getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC)
            ?.getUnitId();
        if (targetUnitId && sdtService.getDocMode(targetUnitId) === 'view') {
          throw new CanceledError();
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
    ];
    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }
  }
}
