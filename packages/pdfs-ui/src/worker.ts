import { Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';

export const UNIVER_PDFS_UI_WORKER_PLUGIN_NAME = 'UNIVER_PDFS_UI_WORKER_PLUGIN';

export class UniverPdfsUIWorkerPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_UI_WORKER_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs-ui';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}
