import {
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import { ensureDocsExtCoreBootstrapped, type IUniverDocsExtConfig } from './plugin';

export class DocsProFeaturePluginBase extends Plugin {
  static override packageName = '@yudaocode/univer-docs';
  static override type = UniverInstanceType.UNIVER_DOC;

  private readonly _proConfig: Record<string, unknown>;

  constructor(
    config: Record<string, unknown> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
    this._proConfig = config;
  }

  override onStarting(): void {
    ensureDocsExtCoreBootstrapped(
      this,
      this._injector,
      this._injector.get(IUniverInstanceService),
      this._injector.get(ICommandService),
      this._proConfig as Partial<IUniverDocsExtConfig>
    );
  }
}

export class UniverDocsCalloutPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CALLOUT_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsCodePlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CODE_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsColumnPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_COLUMN_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsFormulaPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_FORMULA_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsLatexPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LATEX_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsListPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LIST_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsQuotePlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_QUOTE_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsReferencePlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_REFERENCE_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsSdtPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_SDT_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsShapePlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_SHAPE_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsTablePlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_TABLE_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsTocPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_TOC_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsChartPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CHART_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

export class UniverDocsExchangeClientPlugin extends DocsProFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_EXCHANGE_CLIENT_PLUGIN';
  constructor(config: Record<string, unknown> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}
