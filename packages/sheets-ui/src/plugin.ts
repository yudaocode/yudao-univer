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

export interface IUniverSheetsSubUIPluginConfig {
  menu?: Record<string, unknown>;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsChartUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_CHART_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsOutlineUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_OUTLINE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPivotTableUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_TABLE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPivotChartUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_CHART_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPrintUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_PRINT_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsShapeUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_SHAPE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsSlicerUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEETS_SLICER_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetSparklineUIPlugin extends Plugin {
  static override pluginName = 'UNIVER_SHEET_SPARKLINE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

class SheetsSubUIPluginBase extends Plugin {
  constructor(
    public readonly config: IUniverSheetsSubUIPluginConfig = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverChartUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_CHART_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverShapeEditorUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHAPE_EDITOR_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverExchangeClientUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_EXCHANGE_CLIENT_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsExchangeClientUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_EXCHANGE_CLIENT_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsHistoryUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_HISTORY_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsChartMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_CHART_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsOutlineMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_OUTLINE_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPivotTableMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_TABLE_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPivotChartMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_PIVOT_CHART_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsPrintMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_PRINT_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsShapeMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_SHAPE_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsSlicerMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_SLICER_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetSparklineMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEET_SPARKLINE_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverChartMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_CHART_MOBILE_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverShapeEditorMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHAPE_EDITOR_MOBILE_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverExchangeClientMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_EXCHANGE_CLIENT_MOBILE_UI_PLUGIN';
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsExchangeClientMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_EXCHANGE_CLIENT_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}

@DependentOn(UniverSheetsExtUIPlugin)
export class UniverSheetsHistoryMobileUIPlugin extends SheetsSubUIPluginBase {
  static override pluginName = 'UNIVER_SHEETS_HISTORY_MOBILE_UI_PLUGIN';
  static override type = UniverInstanceType.UNIVER_SHEET;
}
