import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { type IPdfIoAdapter, UniverPdfsPlugin } from '@yudaocode/univer-pdfs';
import {
  type IUniverPdfsUIFeatures,
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudaocode/univer-pdfs-ui';
import PdfsUIZhCN from '@yudaocode/univer-pdfs-ui/locale/zh-CN';

import '@yudaocode/univer-pdfs/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@yudaocode/univer-pdfs-ui/lib/index.css';

import { PURE_DOCUMENT_PDF_UNIT, SAMPLE_ORDER_PDF_UNIT } from '../sample-invoice';

function createMockSpringBootIoAdapter(): IPdfIoAdapter {
  return {
    name: 'yudao-spring-boot-api',
    importPdf: async (file, ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[后端导入钩子] POST /admin-api/infra/pdf/import -> ${file.name} (${Math.round(file.size / 1024)} KB)`,
        },
        '*'
      );
      // In demo playground, delegate actual byte inspection to built-in helper after logging backend hook
      return ctx.defaultImport(file);
    },
    exportPdf: async (ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[后端导出钩子] POST /admin-api/infra/pdf/export -> unit=${ctx.unitId} (${Object.keys(ctx.data ?? {}).length} 个业务主键)`,
        },
        '*'
      );
      return ctx.defaultExport();
    },
    onSave: async ({ unitId, snapshot }) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[后端保存钩子] PUT /admin-api/infra/pdf/template/${unitId} -> "${snapshot.name}" 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapOurs(container: HTMLElement, compact = false): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  const isPureDefault = preset === 'pure';
  const ioMode = params.get('io') === 'backend' ? 'backend' : 'frontend';

  const datasetBinding = isPureDefault
    ? false
    : params.has('datasetBinding')
      ? params.get('datasetBinding') === '1'
      : preset === 'report';

  const reportWidgets = isPureDefault
    ? false
    : params.has('reportWidgets')
      ? params.get('reportWidgets') === '1'
      : preset === 'report';

  const basePdfOverlay = isPureDefault
    ? false
    : params.has('basePdfOverlay')
      ? params.get('basePdfOverlay') === '1'
      : preset === 'report';

  const initialFeatures: IUniverPdfsUIFeatures | undefined = isPureDefault
    ? undefined
    : {
        datasetBinding,
        reportWidgets,
        basePdfOverlay,
      };

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, PdfsUIZhCN),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, {
    container,
  });
  univer.registerPlugin(UniverPdfsPlugin, {
    defaultDisplayUnit: 'mm',
    io: ioMode === 'backend' ? createMockSpringBootIoAdapter() : undefined,
  });
  univer.registerPlugin(UniverPdfsUIPlugin, {
    defaultOpenInspector: !compact,
    features: initialFeatures,
  });

  const univerAPI = FUniver.newAPI(univer);
  const useReportTemplate = datasetBinding || reportWidgets;
  const pdf = univerAPI.createPdf(useReportTemplate ? SAMPLE_ORDER_PDF_UNIT : PURE_DOCUMENT_PDF_UNIT);

  if (compact) {
    setTimeout(() => {
      univerAPI.syncExecuteCommand('pdfs-ui.operation.adjust-zoom', { zoom: 0.62 });
    }, 150);
  }

  // Listen to live feature & IO adapter toggle messages from parent Playground shell
  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_PDF_SET_FEATURES') {
      const nextFeatures: IUniverPdfsUIFeatures = data.features ?? {};
      univerAPI.syncExecuteCommand(UpdatePdfUIFeaturesOperation.id, { features: nextFeatures });
      if (data.switchTemplate) {
        const wantReport = Boolean(nextFeatures.datasetBinding || nextFeatures.reportWidgets);
        pdf.loadSnapshot(wantReport ? SAMPLE_ORDER_PDF_UNIT : PURE_DOCUMENT_PDF_UNIT);
      }
    } else if (data.type === 'UNIVER_PDF_SET_IO_MODE') {
      if (data.ioMode === 'backend') {
        univerAPI.setPdfIoAdapter(createMockSpringBootIoAdapter());
      } else {
        univerAPI.setPdfIoAdapter({ name: 'frontend-default' });
      }
    }
  });

  Object.assign(window, { univer, univerAPI, pdf });
}
