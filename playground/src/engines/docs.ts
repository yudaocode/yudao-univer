import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsDrawingPlugin } from '@univerjs/docs-drawing';
import { UniverDocsDrawingUIPlugin } from '@univerjs/docs-drawing-ui';
import DocsDrawingUIZhCN from '@univerjs/docs-drawing-ui/locale/zh-CN';
import { UniverDocsHyperLinkUIPlugin } from '@univerjs/docs-hyper-link-ui';
import DocsHyperLinkUIZhCN from '@univerjs/docs-hyper-link-ui/locale/zh-CN';
import { UniverDocsThreadCommentPlugin } from '@univerjs/docs-thread-comment';
import { UniverDocsThreadCommentUIPlugin } from '@univerjs/docs-thread-comment-ui';
import DocsThreadCommentUIZhCN from '@univerjs/docs-thread-comment-ui/locale/zh-CN';
import { SetDocZoomRatioCommand, UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import { type IDocIoAdapter, UniverDocsExtPlugin } from '@yudaocode/univer-docs';
import {
  type IUniverDocsUIFeatures,
  UniverDocsExtUIPlugin,
  UpdateDocsUIFeaturesOperation,
} from '@yudaocode/univer-docs-ui';
import YudaoDocsUIZhCN from '@yudaocode/univer-docs-ui/locale/zh-CN';

import '@yudaocode/univer-docs/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@univerjs/drawing-ui/lib/index.css';
import '@univerjs/docs-ui/lib/index.css';
import '@univerjs/docs-drawing-ui/lib/index.css';
import '@univerjs/docs-hyper-link-ui/lib/index.css';
import '@univerjs/find-replace/lib/index.css';
import '@univerjs/thread-comment-ui/lib/index.css';
import '@univerjs/docs-thread-comment-ui/lib/index.css';
import '@yudaocode/univer-docs-ui/lib/index.css';

import {
  PURE_DOC_UNIT,
  SAMPLE_CONTRACT_METADATA,
  STRUCTURED_CONTRACT_DOC_UNIT,
} from '../sample-contract';

function createMockSpringBootDocIoAdapter(): IDocIoAdapter {
  return {
    name: 'yudao-spring-boot-docx',
    importDoc: async (file, ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Docs 后端导入钩子] POST /admin-api/infra/doc/import -> ${file.name} (${Math.round(file.size / 1024)} KB)`,
        },
        '*'
      );
      return ctx.defaultImport(file);
    },
    exportDoc: async (ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Docs 后端导出钩子] POST /admin-api/infra/doc/export?format=${ctx.format} -> unit=${ctx.unitId}`,
        },
        '*'
      );
      return ctx.defaultExport();
    },
    onSave: async ({ unitId, snapshot }) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Docs 后端保存钩子] PUT /admin-api/infra/doc/template/${unitId} -> "${snapshot.title}" 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapDocs(container: HTMLElement): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  const isPure = preset === 'pure';
  const ioMode = params.get('io') === 'backend' ? 'backend' : 'frontend';

  const sdtControls = isPure
    ? false
    : params.has('sdtControls')
      ? params.get('sdtControls') === '1'
      : true;
  const datasetBinding = isPure
    ? false
    : params.has('datasetBinding')
      ? params.get('datasetBinding') === '1'
      : true;

  const initialFeatures: IUniverDocsUIFeatures | undefined = isPure
    ? undefined
    : {
        sdtControls,
        datasetBinding,
      };

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(
        DesignZhCN,
        UIZhCN,
        DrawingUIZhCN,
        DocsUIZhCN,
        DocsDrawingUIZhCN,
        DocsHyperLinkUIZhCN,
        FindReplaceZhCN,
        ThreadCommentUIZhCN,
        DocsThreadCommentUIZhCN,
        YudaoDocsUIZhCN
      ),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverDrawingPlugin);
  univer.registerPlugin(UniverDrawingUIPlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsUIPlugin);
  univer.registerPlugin(UniverDocsDrawingPlugin);
  univer.registerPlugin(UniverDocsDrawingUIPlugin);
  univer.registerPlugin(UniverDocsHyperLinkUIPlugin);
  univer.registerPlugin(UniverFindReplacePlugin);
  univer.registerPlugin(UniverThreadCommentPlugin);
  univer.registerPlugin(UniverThreadCommentUIPlugin);
  univer.registerPlugin(UniverDocsThreadCommentPlugin);
  univer.registerPlugin(UniverDocsThreadCommentUIPlugin);
  univer.registerPlugin(UniverWatermarkPlugin);
  univer.registerPlugin(UniverDocsExtPlugin, {
    io: ioMode === 'backend' ? createMockSpringBootDocIoAdapter() : undefined,
  });
  univer.registerPlugin(UniverDocsExtUIPlugin, {
    defaultOpenInspector: !isPure,
    features: initialFeatures,
  });

  const univerAPI = FUniver.newAPI(univer);
  const useStructuredContract = sdtControls || datasetBinding;
  const doc = univerAPI.createEnterpriseDoc(
    useStructuredContract ? STRUCTURED_CONTRACT_DOC_UNIT : PURE_DOC_UNIT,
    SAMPLE_CONTRACT_METADATA
  );

  if (useStructuredContract && window.innerWidth <= 1520) {
    setTimeout(() => {
      void univerAPI.executeCommand(SetDocZoomRatioCommand.id, {
        unitId: doc.getId(),
        zoomRatio: 0.86,
      });
    }, 180);
  }

  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_DOC_SET_FEATURES') {
      const nextFeatures: IUniverDocsUIFeatures = data.features ?? {};
      univerAPI.syncExecuteCommand(UpdateDocsUIFeaturesOperation.id, { features: nextFeatures });
    } else if (data.type === 'UNIVER_DOC_SET_IO_MODE') {
      if (data.ioMode === 'backend') {
        univerAPI.setDocIoAdapter(createMockSpringBootDocIoAdapter());
      } else {
        univerAPI.setDocIoAdapter({ name: 'frontend-default' });
      }
    }
  });

  Object.assign(window, { univer, univerAPI, doc });
}
