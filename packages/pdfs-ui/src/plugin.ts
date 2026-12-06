import { DependentOn, Inject, Injector, LocaleService, LocaleType, Plugin, UniverInstanceType } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { IPdfIoService, UniverPdfsPlugin } from '@yudaocode/univer-pdfs';
import { type IUniverPdfsUIConfig, PdfsUIController } from './controllers/pdfs-ui.controller';
import enUS from './locale/en-US';
import zhCN from './locale/zh-CN';
import { IPdfsUIFeatureService, PdfsUIFeatureService } from './services/pdfs-ui-feature.service';
import { configurePdfjsAssets } from './views/canvas/pdf-bg-renderer';

export const UNIVER_PDFS_UI_PLUGIN_NAME = 'UNIVER_PDFS_UI_PLUGIN';

@DependentOn(UniverRenderEnginePlugin, UniverPdfsPlugin)
export class UniverPdfsUIPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs-ui';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    private readonly _config: Partial<IUniverPdfsUIConfig> = {},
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
    const coreAssets = this._injector.has(IPdfIoService)
      ? this._injector.get(IPdfIoService).getPdfjsAssets()
      : undefined;
    const mergedAssets = this._config.pdfjsAssets ?? coreAssets;
    if (mergedAssets) {
      configurePdfjsAssets(mergedAssets);
    }

    const editorEnabled = this._config.editor?.enabled !== false;
    this._injector.add([
      IPdfsUIFeatureService,
      {
        useFactory: () =>
          new PdfsUIFeatureService(this._config.features, editorEnabled, this._config.ioModal),
      },
    ]);
    this._injector.add([
      PdfsUIController,
      {
        useFactory: () => this._injector.createInstance(PdfsUIController, this._config),
      },
    ]);
    this._injector.get(PdfsUIController);
  }
}

export const PDF_MOBILE_VIEWER_MENU_POSITION = 'pdf.mobile.viewer.menu' as const;
export const PDF_MOBILE_EDITOR_MENU_POSITION = 'pdf.mobile.editor.menu' as const;

export const UNIVER_PDFS_MOBILE_UI_PLUGIN_NAME = 'UNIVER_PDFS_MOBILE_UI_PLUGIN';

@DependentOn(UniverRenderEnginePlugin, UniverPdfsPlugin)
export class UniverPdfsMobileUIPlugin extends UniverPdfsUIPlugin {
  static override pluginName = UNIVER_PDFS_MOBILE_UI_PLUGIN_NAME;
}

export const UNIVER_PDFS_PRINT_PLUGIN_NAME = 'UNIVER_PDFS_PRINT_PLUGIN';

export class UniverPdfsPrintPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_PRINT_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs-ui';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

export const UNIVER_PDFS_MOBILE_PRINT_PLUGIN_NAME = 'UNIVER_PDFS_MOBILE_PRINT_PLUGIN';

export class UniverPdfsMobilePrintPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_MOBILE_PRINT_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs-ui';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}
