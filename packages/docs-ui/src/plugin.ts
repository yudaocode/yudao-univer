import { DependentOn, Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import { UniverDocsExtPlugin } from '@yudaocode/univer-docs';
import { DocsExtUIController, type IUniverDocsExtUIConfig } from './controllers/docs-ui.controller';
import {
  DocsUIFeatureService,
  IDocsUIFeatureService,
  type IResolvedDocsUIFeatures,
  resolveDocsUIFeatures,
} from './services/docs-ui-feature.service';

export const UNIVER_DOCS_EXT_UI_PLUGIN_NAME = 'YUDAO_UNIVER_DOCS_EXT_UI_PLUGIN';

const bootstrappedDocsExtUIInjectors = new WeakSet<Injector>();

export function ensureDocsExtUIBootstrapped(
  injector: Injector,
  config: Partial<IUniverDocsExtUIConfig> = {}
): void {
  if (bootstrappedDocsExtUIInjectors.has(injector)) {
    return;
  }
  bootstrappedDocsExtUIInjectors.add(injector);

  if (!injector.has(IDocsUIFeatureService)) {
    injector.add([
      IDocsUIFeatureService,
      {
        useFactory: () => new DocsUIFeatureService(config.features, config.ioModal),
      },
    ]);
  }
  if (!injector.has(DocsExtUIController)) {
    injector.add([
      DocsExtUIController,
      {
        useFactory: () => injector.createInstance(DocsExtUIController, config),
      },
    ]);
  }
  injector.get(DocsExtUIController);
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin, UniverDocsExtPlugin)
export class UniverDocsExtUIPlugin extends Plugin {
  static override pluginName = UNIVER_DOCS_EXT_UI_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-docs-ui';
  static override type = UniverInstanceType.UNIVER_DOC;

  constructor(
    private readonly _config: Partial<IUniverDocsExtUIConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    ensureDocsExtUIBootstrapped(this._injector, this._config);
  }

  getResolvedFeatures(): IResolvedDocsUIFeatures {
    return resolveDocsUIFeatures(this._config.features);
  }
}
