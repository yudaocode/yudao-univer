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
import { UniverSlidesPlugin } from '@yudaocode/univer-slides';
import {
  type IUniverSlidesUIConfig,
  SlidesUIController,
} from './controllers/slides-ui.controller';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';

export const UNIVER_SLIDES_UI_PLUGIN_NAME = 'UNIVER_SLIDES_UI_PLUGIN';

@DependentOn(UniverRenderEnginePlugin, UniverSlidesPlugin)
export class UniverSlidesUIPlugin extends Plugin {
  static override pluginName = UNIVER_SLIDES_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-slides-ui';
  static override type = UniverInstanceType.UNIVER_SLIDE;

  constructor(
    private readonly _config: Partial<IUniverSlidesUIConfig> = {},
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
      SlidesUIController,
      {
        useFactory: () => this._injector.createInstance(SlidesUIController, this._config),
      },
    ]);
    this._injector.get(SlidesUIController);
  }
}
