import {
  DependentOn,
  Inject,
  Injector,
  LocaleService,
  LocaleType,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverBoardsPlugin } from '@yudaocode/univer-boards';
import {
  BoardsUIController,
  type IUniverBoardsUIConfig,
} from './controllers/boards-ui.controller';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';
import {
  BoardUIRuntimeRegistry,
  IBoardUIRuntimeRegistry,
} from './services/board-ui-runtime.service';

export const UNIVER_BOARDS_UI_PLUGIN_NAME = 'UNIVER_BOARDS_UI_PLUGIN';

@DependentOn(UniverRenderEnginePlugin, UniverBoardsPlugin)
export class UniverBoardsUIPlugin extends Plugin {
  static override pluginName = UNIVER_BOARDS_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-boards-ui';
  static override type = UniverInstanceType.UNIVER_BOARD;

  constructor(
    private readonly _config: Partial<IUniverBoardsUIConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    if (this._injector.has(LocaleService)) {
      this._injector.get(LocaleService).load({
        [LocaleType.ZH_CN]: zhCN,
        [LocaleType.EN_US]: enUS,
      });
    }

    if (!this._injector.has(IBoardUIRuntimeRegistry)) {
      this._injector.add([IBoardUIRuntimeRegistry, { useClass: BoardUIRuntimeRegistry }]);
    }

    this._injector.add([
      BoardsUIController,
      {
        useFactory: () => this._injector.createInstance(BoardsUIController, this._config),
      },
    ]);
    this._injector.get(BoardsUIController);
  }
}
