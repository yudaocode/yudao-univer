import {
  type Dependency,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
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
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';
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

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function buildMissingLocalePatch(
  defaults: Record<string, unknown>,
  existing: Record<string, unknown> | undefined
): Record<string, unknown> {
  if (!existing) {
    return defaults;
  }
  const patch: Record<string, unknown> = {};
  for (const [key, defaultVal] of Object.entries(defaults)) {
    const curVal = existing[key];
    if (curVal === undefined) {
      patch[key] = defaultVal;
    } else if (isPlainRecord(defaultVal) && isPlainRecord(curVal)) {
      const childPatch = buildMissingLocalePatch(defaultVal, curVal);
      if (Object.keys(childPatch).length > 0) {
        patch[key] = childPatch;
      }
    }
  }
  return patch;
}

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
    if (this._injector.has(LocaleService)) {
      const localeService = this._injector.get(LocaleService);
      const internalLocales = (
        localeService as unknown as {
          _locales?: Record<string, Record<string, unknown>> | null;
          getCurrentLocale?: () => LocaleType;
          getLocales?: () => Record<string, unknown> | undefined;
        }
      )._locales;
      const currentLocale = (
        localeService as unknown as { getCurrentLocale?: () => LocaleType }
      ).getCurrentLocale?.();
      const activePack = (
        localeService as unknown as { getLocales?: () => Record<string, unknown> | undefined }
      ).getLocales?.();

      const existingZh =
        internalLocales?.[LocaleType.ZH_CN] ??
        (currentLocale === LocaleType.ZH_CN ? activePack : undefined);
      const existingEn =
        internalLocales?.[LocaleType.EN_US] ??
        (currentLocale === LocaleType.EN_US ? activePack : undefined);

      const zhPatch = buildMissingLocalePatch(
        zhCN as unknown as Record<string, unknown>,
        existingZh
      );
      const enPatch = buildMissingLocalePatch(
        enUS as unknown as Record<string, unknown>,
        existingEn
      );

      const loadPayload: Partial<Record<LocaleType, Record<string, unknown>>> = {};
      if (Object.keys(zhPatch).length > 0) {
        loadPayload[LocaleType.ZH_CN] = zhPatch;
      }
      if (Object.keys(enPatch).length > 0) {
        loadPayload[LocaleType.EN_US] = enPatch;
      }
      if (Object.keys(loadPayload).length > 0) {
        localeService.load(loadPayload as never);
      }
    }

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
