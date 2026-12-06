import {
  type Dependency,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import {
  AddBaseDashboardWidgetCommand,
  AddBaseFieldCommand,
  AddBaseRecordCommand,
  AddBaseRecordCommentCommand,
  AddBaseTableCommand,
  AddBaseViewCommand,
  AddGanttPredecessorCommand,
  BatchInsertBaseRecordsCommand,
  CreateBaseDashboardCommand,
  DeleteBaseAutomationRuleCommand,
  DeleteBaseDashboardCommand,
  DeleteBaseDashboardWidgetCommand,
  DeleteBaseFieldCommand,
  DeleteBaseRecordCommentCommand,
  DeleteBaseRecordsCommand,
  DeleteBaseTableCommand,
  DeleteBaseViewCommand,
  RemoveGanttPredecessorCommand,
  ReorderBaseFieldsCommand,
  ReorderBaseViewsCommand,
  ReplaceBaseSnapshotCommand,
  ReplyBaseRecordCommentCommand,
  ResolveBaseRecordCommentCommand,
  SaveBaseAutomationRuleCommand,
  SetActiveBaseTableCommand,
  SetActiveBaseViewCommand,
  SetBaseAccessRulesCommand,
  SetBaseHierarchyFieldCommand,
  SetBaseNameCommand,
  SetBasePermissionCommand,
  SetBaseRecordOrderKeyCommand,
  SetBaseRecordParentCommand,
  SetBaseWorkspaceModeCommand,
  SubmitBaseFormResponseCommand,
  ToggleBaseAutomationRuleCommand,
  TriggerBaseAutomationCommand,
  UpdateBaseDashboardCommand,
  UpdateBaseDashboardWidgetCommand,
  UpdateBaseDetailLayoutCommand,
  UpdateBaseFieldCommand,
  UpdateBaseRecordCommand,
  UpdateBaseTableCommand,
  UpdateBaseViewCommand,
} from './commands/commands/base.command';
import {
  ApplyBaseDashboardsStateMutation,
  ApplyBaseTablesStateMutation,
  ReplaceBaseSnapshotMutation,
  SetBaseActiveNavigationMutation,
} from './commands/mutations/base.mutation';
import {
  BaseAutomationService,
  type BaseWebhookExecutor,
  IBaseAutomationService,
} from './engine/base-automation-engine';
import { setExternalBaseUnitResolver } from './engine/base-formula-engine';
import { BaseUnitModel } from './models/base-unit-model';
import { BaseIoService, type IBaseIoAdapter, IBaseIoService } from './services/base-io.service';
import { BaseSelectionService, IBaseSelectionService } from './services/base-selection.service';

export interface IUniverBasesConfig {
  /** Optional pluggable Import / Export / Save IO adapter */
  io?: IBaseIoAdapter;
  /** Optional pluggable HTTP Webhook executor for automation workflows */
  webhookExecutor?: BaseWebhookExecutor;
}

export const UNIVER_BASES_PLUGIN_NAME = 'UNIVER_BASES_PLUGIN';

export class UniverBasesPlugin extends Plugin {
  static override pluginName = UNIVER_BASES_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-bases';

  constructor(
    private readonly _config: Partial<IUniverBasesConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    this.disposeWithMe(
      this._univerInstanceService.registerCtorForType(
        UniverInstanceType.UNIVER_BASE,
        BaseUnitModel
      )
    );

    setExternalBaseUnitResolver((sourceUnitId) => {
      const targetUnit = this._univerInstanceService.getUnit<BaseUnitModel>(
        sourceUnitId,
        UniverInstanceType.UNIVER_BASE
      );
      return targetUnit?.getSnapshot();
    });

    // Automatically focus active UNIVER_BASE unit so IUndoRedoService binds immediately
    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<BaseUnitModel>(UniverInstanceType.UNIVER_BASE)
      .subscribe((unit) => {
        if (unit && this._univerInstanceService.getFocusedUnit()?.getUnitId() !== unit.getUnitId()) {
          this._univerInstanceService.focusUnit(unit.getUnitId());
        }
      });
    this.disposeWithMe({ dispose: () => focusSub.unsubscribe() });

    const dependencies: Dependency[] = [
      [IBaseSelectionService, { useClass: BaseSelectionService }],
      [IBaseIoService, { useClass: BaseIoService }],
      [IBaseAutomationService, { useClass: BaseAutomationService }],
    ];
    dependencies.forEach((dep) => this._injector.add(dep));

    if (this._config.io) {
      this._injector.get(IBaseIoService).setAdapter(this._config.io);
    }
    if (this._config.webhookExecutor) {
      this._injector.get(IBaseAutomationService).setWebhookExecutor(this._config.webhookExecutor);
    }

    const commands = [
      // Mutations
      ApplyBaseTablesStateMutation,
      SetBaseActiveNavigationMutation,
      ApplyBaseDashboardsStateMutation,
      ReplaceBaseSnapshotMutation,
      // Commands
      AddBaseTableCommand,
      UpdateBaseTableCommand,
      DeleteBaseTableCommand,
      SetActiveBaseTableCommand,
      SetBaseWorkspaceModeCommand,
      AddBaseFieldCommand,
      UpdateBaseFieldCommand,
      DeleteBaseFieldCommand,
      ReorderBaseFieldsCommand,
      AddBaseRecordCommand,
      UpdateBaseRecordCommand,
      DeleteBaseRecordsCommand,
      BatchInsertBaseRecordsCommand,
      SubmitBaseFormResponseCommand,
      AddBaseViewCommand,
      UpdateBaseViewCommand,
      DeleteBaseViewCommand,
      SetActiveBaseViewCommand,
      AddBaseDashboardWidgetCommand,
      UpdateBaseDashboardWidgetCommand,
      DeleteBaseDashboardWidgetCommand,
      ReplaceBaseSnapshotCommand,
      UpdateBaseDetailLayoutCommand,
      SaveBaseAutomationRuleCommand,
      DeleteBaseAutomationRuleCommand,
      ToggleBaseAutomationRuleCommand,
      TriggerBaseAutomationCommand,
      AddBaseRecordCommentCommand,
      ReplyBaseRecordCommentCommand,
      ResolveBaseRecordCommentCommand,
      DeleteBaseRecordCommentCommand,
      CreateBaseDashboardCommand,
      UpdateBaseDashboardCommand,
      DeleteBaseDashboardCommand,
      SetBaseAccessRulesCommand,
      SetBaseNameCommand,
      ReorderBaseViewsCommand,
      SetBaseRecordOrderKeyCommand,
      SetBaseHierarchyFieldCommand,
      SetBaseRecordParentCommand,
      AddGanttPredecessorCommand,
      RemoveGanttPredecessorCommand,
      SetBasePermissionCommand,
    ];

    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }
  }
}
