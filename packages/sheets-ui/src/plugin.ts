import {
  DependentOn,
  Inject,
  Injector,
  LocaleService,
  LocaleType,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import { UniverSheetsExtPlugin } from '@yudaocode/univer-sheets';
import { type IUniverSheetsExtUIConfig, SheetsExtUIController } from './controllers/sheets-ui.controller';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';
import {
  ISheetsUIFeatureService,
  type IUniverSheetsUIFeatures,
  resolveSheetsUIFeatures,
  SheetsUIFeatureService,
} from './services/sheets-ui-feature.service';

export const UNIVER_SHEETS_EXT_UI_PLUGIN_NAME = 'YUDAO_UNIVER_SHEETS_EXT_UI_PLUGIN';

@DependentOn(UniverSheetsPlugin, UniverSheetsUIPlugin, UniverSheetsExtPlugin)
export class UniverSheetsExtUIPlugin extends Plugin {
  static override pluginName = UNIVER_SHEETS_EXT_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-sheets-ui';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    private readonly _config: Partial<IUniverSheetsExtUIConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    try {
      this._injector.get(LocaleService).load({
        [LocaleType.ZH_CN]: zhCN,
        [LocaleType.EN_US]: enUS,
      });
    } catch {
      // LocaleService may not be registered in minimal headless tests
    }
    this._injector.add([
      ISheetsUIFeatureService,
      {
        useFactory: () => new SheetsUIFeatureService(this._config.features, this._config.ioModal),
      },
    ]);
    this._injector.add([
      SheetsExtUIController,
      {
        useFactory: () => this._injector.createInstance(SheetsExtUIController, this._config),
      },
    ]);
    this._injector.get(SheetsExtUIController);
  }

  getResolvedFeatures(): Required<IUniverSheetsUIFeatures> {
    return resolveSheetsUIFeatures(this._config.features);
  }
}
