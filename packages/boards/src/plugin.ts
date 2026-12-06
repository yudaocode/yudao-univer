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
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  AlignBoardElementsCommand,
  ApplyBoardTemplateCommand,
  AssignBoardBreakoutFrameCommand,
  CastBoardSessionVoteCommand,
  DeleteBoardElementsCommand,
  EndBoardVotingSessionCommand,
  GroupBoardElementsInFrameCommand,
  ImportDocumentPagesToBoardCommand,
  ImportMermaidToBoardCommand,
  InsertBoardResourceCommand,
  LayoutBoardMindmapCommand,
  ReplaceBoardSnapshotCommand,
  RevealPrivateBrainstormCommand,
  SetBoardFrameConcealedCommand,
  SetBoardFramePresenterNotesCommand,
  SetBoardPermissionCommand,
  SetBoardViewportCommand,
  StartBoardVotingSessionCommand,
  StartPrivateBrainstormCommand,
  StopPrivateBrainstormCommand,
  UpdateBoardElementsCommand,
  UpdateBoardPropsCommand,
  VoteBoardStickyCommand,
} from './commands/commands/board.command';
import {
  ApplyBoardSnapshotMutation,
  SetBoardViewportMutation,
} from './commands/mutations/board.mutation';
import { BoardUnitModel } from './models/board-unit-model';
import {
  BoardIoService,
  type IBoardIoAdapter,
  IBoardIoService,
} from './services/board-io.service';
import {
  BoardSelectionService,
  IBoardSelectionService,
} from './services/board-selection.service';

export interface IUniverBoardsConfig {
  io?: IBoardIoAdapter;
}

export const UNIVER_BOARDS_PLUGIN_NAME = 'UNIVER_BOARDS_PLUGIN';

export class UniverBoardsPlugin extends Plugin {
  static override pluginName = UNIVER_BOARDS_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-boards';

  constructor(
    private readonly _config: Partial<IUniverBoardsConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    this.disposeWithMe(
      this._univerInstanceService.registerCtorForType(
        UniverInstanceType.UNIVER_BOARD,
        BoardUnitModel
      )
    );

    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD)
      .subscribe((unit) => {
        if (
          unit &&
          this._univerInstanceService.getFocusedUnit()?.getUnitId() !== unit.getUnitId()
        ) {
          this._univerInstanceService.focusUnit(unit.getUnitId());
        }
      });
    this.disposeWithMe({ dispose: () => focusSub.unsubscribe() });

    const dependencies: Dependency[] = [
      [IBoardSelectionService, { useClass: BoardSelectionService }],
      [IBoardIoService, { useClass: BoardIoService }],
    ];
    for (const dep of dependencies) {
      this._injector.add(dep);
    }

    if (this._config.io) {
      this._injector.get(IBoardIoService).setAdapter(this._config.io);
    }

    const commands = [
      ApplyBoardSnapshotMutation,
      SetBoardViewportMutation,
      AddBoardElementsCommand,
      UpdateBoardElementsCommand,
      DeleteBoardElementsCommand,
      AlignBoardElementsCommand,
      GroupBoardElementsInFrameCommand,
      AddMindmapChildCommand,
      AddMindmapSiblingCommand,
      LayoutBoardMindmapCommand,
      VoteBoardStickyCommand,
      ImportMermaidToBoardCommand,
      SetBoardViewportCommand,
      AddBoardCommentCommand,
      ReplaceBoardSnapshotCommand,
      UpdateBoardPropsCommand,
      StartPrivateBrainstormCommand,
      RevealPrivateBrainstormCommand,
      StopPrivateBrainstormCommand,
      StartBoardVotingSessionCommand,
      CastBoardSessionVoteCommand,
      EndBoardVotingSessionCommand,
      ImportDocumentPagesToBoardCommand,
      AssignBoardBreakoutFrameCommand,
      SetBoardPermissionCommand,
      InsertBoardResourceCommand,
      ApplyBoardTemplateCommand,
      SetBoardFrameConcealedCommand,
      SetBoardFramePresenterNotesCommand,
    ];

    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }
  }
}

export const UNIVER_BOARDS_LATEX_UI_PLUGIN_NAME = 'UNIVER_BOARDS_LATEX_UI_PLUGIN';

/**
 * Companion plugin alias for LaTeX formula rendering & editing in Boards.
 * Built-in vector math engine is already active inside `UniverBoardsPlugin` / `UniverBoardsUIPlugin`;
 * registering `UniverBoardsLatexUIPlugin` satisfies multi-plugin initialization setups cleanly.
 */
export class UniverBoardsLatexUIPlugin extends Plugin {
  static override pluginName = UNIVER_BOARDS_LATEX_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-boards';

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

export class UniverBoardsExchangeClientPlugin extends Plugin {
  static override pluginName = 'UNIVER_BOARDS_EXCHANGE_CLIENT_PLUGIN';
  static override packageName = '@yudaocode/univer-boards';

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

export class UniverBoardsTablePlugin extends Plugin {
  static override pluginName = 'UNIVER_BOARDS_TABLE_PLUGIN';
  static override packageName = '@yudaocode/univer-boards';

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

export class UniverBoardsMindPlugin extends Plugin {
  static override pluginName = 'UNIVER_BOARDS_MIND_PLUGIN';
  static override packageName = '@yudaocode/univer-boards';

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}
