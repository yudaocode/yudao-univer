import {
  DependentOn,
  Inject,
  Injector,
  LocaleService,
  LocaleType,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverBasesPlugin } from '@yudaocode/univer-bases';
import {
  BasesUIController,
  type IUniverBasesUIConfig,
} from './controllers/bases-ui.controller';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';

export const UNIVER_BASES_UI_PLUGIN_NAME = 'UNIVER_BASES_UI_PLUGIN';

@DependentOn(UniverBasesPlugin)
export class UniverBasesUIPlugin extends Plugin {
  static override pluginName = UNIVER_BASES_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-bases-ui';
  static override type = UniverInstanceType.UNIVER_BASE;

  constructor(
    private readonly _config: Partial<IUniverBasesUIConfig> = {},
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

    this._injector.add([
      BasesUIController,
      {
        useFactory: () => this._injector.createInstance(BasesUIController, this._config),
      },
    ]);
    this._injector.get(BasesUIController);
  }
}
