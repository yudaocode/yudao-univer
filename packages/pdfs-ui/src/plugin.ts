import { DependentOn, Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { IPdfIoService, UniverPdfsPlugin } from '@yudao/univer-pdfs';
import { type IUniverPdfsUIConfig, PdfsUIController } from './controllers/pdfs-ui.controller';
import { IPdfsUIFeatureService, PdfsUIFeatureService } from './services/pdfs-ui-feature.service';
import { configurePdfjsAssets } from './views/canvas/pdf-bg-renderer';

export const UNIVER_PDFS_UI_PLUGIN_NAME = 'UNIVER_PDFS_UI_PLUGIN';

@DependentOn(UniverRenderEnginePlugin, UniverPdfsPlugin)
export class UniverPdfsUIPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_UI_PLUGIN_NAME;
  static override packageName = '@yudao/univer-pdfs-ui';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    private readonly _config: Partial<IUniverPdfsUIConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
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
        useFactory: () => new PdfsUIFeatureService(this._config.features, editorEnabled),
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
