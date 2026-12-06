import { DependentOn, Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import { ensureDocsExtCoreBootstrapped } from '@yudaocode/univer-docs';
import type { IUniverDocsExtUIConfig } from './controllers/docs-ui.controller';
import { ensureDocsExtUIBootstrapped } from './plugin';

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class DocsProUIFeaturePluginBase extends Plugin {
  static override packageName = '@yudaocode/univer-docs-ui';
  static override type = UniverInstanceType.UNIVER_DOC;

  private readonly _proUIConfig: Partial<IUniverDocsExtUIConfig>;

  constructor(
    config: Partial<IUniverDocsExtUIConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
    this._proUIConfig = config;
  }

  override onStarting(): void {
    ensureDocsExtCoreBootstrapped(this._injector);
    ensureDocsExtUIBootstrapped(this._injector, this._proUIConfig);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsCalloutUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CALLOUT_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsCalloutMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CALLOUT_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsChartUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CHART_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsChartMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CHART_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsCodeUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CODE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsCodeMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_CODE_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsColumnUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_COLUMN_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsColumnMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_COLUMN_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsFormulaUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_FORMULA_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsFormulaMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_FORMULA_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsLatexUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LATEX_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsLatexMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LATEX_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsListUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LIST_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsListMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_LIST_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsQuoteUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_QUOTE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsQuoteMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_QUOTE_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsReferenceUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_REFERENCE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsSdtUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_SDT_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsShapeUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_SHAPE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsShapeMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_SHAPE_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsTableUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_TABLE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsTableMobileUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_TABLE_MOBILE_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}

@DependentOn(UniverDocsPlugin, UniverDocsUIPlugin)
export class UniverDocsTocUIPlugin extends DocsProUIFeaturePluginBase {
  static override pluginName = 'UNIVER_DOCS_TOC_UI_PLUGIN';
  constructor(config: Partial<IUniverDocsExtUIConfig> = {}, @Inject(Injector) injector: Injector) {
    super(config, injector);
  }
}
