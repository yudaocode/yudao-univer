import {
  type Dependency,
  DependentOn,
  ICommandService,
  type ILanguagePack,
  Inject,
  Injector,
  IUniverInstanceService,
  LocaleService,
  LocaleType,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import {
  AddSlideCommentCommand,
  AddSlideElementCommand,
  AddSlidePageCommand,
  AddSlideSectionCommand,
  AlignSlideElementsCommand,
  DeleteSlideCommentCommand,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DeleteSlideSectionCommand,
  DuplicateSlidePageCommand,
  FindAndReplaceSlideTextCommand,
  GroupSlideElementsCommand,
  MergeSlideShapesCommand,
  ReorderSlideElementLayerCommand,
  ReorderSlidePagesCommand,
  ReorderSlideReadingOrderCommand,
  ReplaceSlideSnapshotCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  SetActiveSlidePageCommand,
  SetSlideAnimationsCommand,
  SetSlidePermissionsCommand,
  SetSlideSizeCommand,
  UngroupSlideElementsCommand,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideSectionCommand,
  UpdateSlideShowSettingsCommand,
  UpdateSlideThemeCommand,
} from './commands/commands/slide.command';
import {
  ApplySlideSnapshotMutation,
  SetActiveSlideMutation,
} from './commands/mutations/slide.mutation';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';
import { SlideUnitModel } from './models/slide-unit-model';
import {
  type ISlideIoAdapter,
  ISlideIoService,
  SlideIoService,
} from './services/slide-io.service';
import {
  ISlideSelectionService,
  SlideSelectionService,
} from './services/slide-selection.service';

export interface IUniverSlidesConfig {
  /** Optional pluggable PPTX / PDF Import-Export-Save IO adapter */
  io?: ISlideIoAdapter;
  /** Default stage zoom scale (`0.25..2.5`, default `0.85`) */
  defaultZoom?: number;
}

export const UNIVER_SLIDES_PLUGIN_NAME = 'UNIVER_SLIDES_PLUGIN';

function buildNonClobberingLocalePatch(
  defaults: Record<string, unknown>,
  existing: Record<string, unknown> | undefined
): Record<string, unknown> {
  if (!existing || typeof existing !== 'object') {
    return { ...defaults };
  }
  const merged: Record<string, unknown> = {};
  for (const [key, defVal] of Object.entries(defaults)) {
    const curVal = existing[key];
    if (
      defVal &&
      typeof defVal === 'object' &&
      !Array.isArray(defVal)
    ) {
      merged[key] = buildNonClobberingLocalePatch(
        defVal as Record<string, unknown>,
        curVal && typeof curVal === 'object' && !Array.isArray(curVal)
          ? (curVal as Record<string, unknown>)
          : undefined
      );
    } else if (curVal === undefined) {
      merged[key] = defVal;
    } else {
      merged[key] = curVal;
    }
  }
  return merged;
}

function findExistingLocalePack(
  localeService: LocaleService,
  locale: LocaleType
): Record<string, unknown> | undefined {
  for (const val of Object.values(localeService as unknown as Record<string, unknown>)) {
    if (val && typeof val === 'object' && !Array.isArray(val)) {
      const candidate = (val as Record<string, unknown>)[locale];
      if (candidate && typeof candidate === 'object' && !Array.isArray(candidate)) {
        return candidate as Record<string, unknown>;
      }
    }
  }
  return undefined;
}

export class UniverSlidesPlugin extends Plugin {
  static override pluginName = UNIVER_SLIDES_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-slides';

  constructor(
    private readonly _config: Partial<IUniverSlidesConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    if (this._injector.has(LocaleService)) {
      const localeService = this._injector.get(LocaleService);
      const existingZh = findExistingLocalePack(localeService, LocaleType.ZH_CN);
      const existingEn = findExistingLocalePack(localeService, LocaleType.EN_US);
      localeService.load({
        [LocaleType.ZH_CN]: buildNonClobberingLocalePatch(
          zhCN as unknown as Record<string, unknown>,
          existingZh
        ) as ILanguagePack,
        [LocaleType.EN_US]: buildNonClobberingLocalePatch(
          enUS as unknown as Record<string, unknown>,
          existingEn
        ) as ILanguagePack,
      });
    }

    this.disposeWithMe(
      this._univerInstanceService.registerCtorForType(
        UniverInstanceType.UNIVER_SLIDE,
        SlideUnitModel
      )
    );

    const dependencies: Dependency[] = [
      [ISlideSelectionService, { useClass: SlideSelectionService }],
      [ISlideIoService, { useClass: SlideIoService }],
    ];
    dependencies.forEach((dep) => this._injector.add(dep));

    if (this._config.defaultZoom) {
      this._injector.get(ISlideSelectionService).setZoom(this._config.defaultZoom);
    }
    if (this._config.io) {
      this._injector.get(ISlideIoService).setAdapter(this._config.io);
    }

    // Automatically focus active UNIVER_SLIDE unit & synchronize ISlideSelectionService
    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE)
      .subscribe((unit) => {
        if (unit) {
          if (this._univerInstanceService.getFocusedUnit()?.getUnitId() !== unit.getUnitId()) {
            this._univerInstanceService.focusUnit(unit.getUnitId());
          }
          const sel = this._injector.get(ISlideSelectionService);
          if (sel.getState().unitId !== unit.getUnitId() || !sel.getActiveSlideId()) {
            sel.setActiveSlide(unit.getUnitId(), unit.getActiveSlideId());
          }
        }
      });
    this.disposeWithMe({ dispose: () => focusSub.unsubscribe() });

    const commands = [
      // Mutations
      ApplySlideSnapshotMutation,
      SetActiveSlideMutation,
      // Commands
      AddSlidePageCommand,
      DuplicateSlidePageCommand,
      DeleteSlidePageCommand,
      ReorderSlidePagesCommand,
      UpdateSlidePagePropsCommand,
      SetActiveSlidePageCommand,
      AddSlideSectionCommand,
      UpdateSlideSectionCommand,
      DeleteSlideSectionCommand,
      AddSlideElementCommand,
      UpdateSlideElementsCommand,
      DeleteSlideElementsCommand,
      AlignSlideElementsCommand,
      ReorderSlideElementLayerCommand,
      SetSlideAnimationsCommand,
      UpdateSlideThemeCommand,
      SetSlideSizeCommand,
      FindAndReplaceSlideTextCommand,
      ReplaceSlideSnapshotCommand,
      UpdateSlideMasterCommand,
      UpdateSlideLayoutCommand,
      UpdateSlideShowSettingsCommand,
      GroupSlideElementsCommand,
      UngroupSlideElementsCommand,
      MergeSlideShapesCommand,
      AddSlideCommentCommand,
      ReplySlideCommentCommand,
      ResolveSlideCommentCommand,
      DeleteSlideCommentCommand,
      ReorderSlideReadingOrderCommand,
      SetSlidePermissionsCommand,
    ];

    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }
  }
}

@DependentOn(UniverSlidesPlugin)
export class UniverSlidesTablePlugin extends Plugin {
  static override pluginName = 'UNIVER_SLIDES_TABLE_PLUGIN';
  static override packageName = '@yudaocode/univer-slides';
  static override type = UniverInstanceType.UNIVER_SLIDE;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSlidesPlugin)
export class UniverSlidesChartPlugin extends Plugin {
  static override pluginName = 'UNIVER_SLIDES_CHART_PLUGIN';
  static override packageName = '@yudaocode/univer-slides';
  static override type = UniverInstanceType.UNIVER_SLIDE;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSlidesPlugin)
export class UniverSlidesPrintPlugin extends Plugin {
  static override pluginName = 'UNIVER_SLIDES_PRINT_PLUGIN';
  static override packageName = '@yudaocode/univer-slides';
  static override type = UniverInstanceType.UNIVER_SLIDE;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSlidesPlugin)
export class UniverSlidesThreadCommentPlugin extends Plugin {
  static override pluginName = 'UNIVER_SLIDES_THREAD_COMMENT_PLUGIN';
  static override packageName = '@yudaocode/univer-slides';
  static override type = UniverInstanceType.UNIVER_SLIDE;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}
