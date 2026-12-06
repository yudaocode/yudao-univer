import {
  type Dependency,
  DependentOn,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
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
