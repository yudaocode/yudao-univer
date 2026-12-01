import { LocaleType, mergeLocales, Univer, type IDocumentData } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsDrawingPlugin } from '@univerjs/docs-drawing';
import { UniverDocsDrawingUIPlugin } from '@univerjs/docs-drawing-ui';
import DocsDrawingUIEnUS from '@univerjs/docs-drawing-ui/locale/en-US';
import DocsDrawingUIZhCN from '@univerjs/docs-drawing-ui/locale/zh-CN';
import { UniverDocsHyperLinkUIPlugin } from '@univerjs/docs-hyper-link-ui';
import DocsHyperLinkUIEnUS from '@univerjs/docs-hyper-link-ui/locale/en-US';
import DocsHyperLinkUIZhCN from '@univerjs/docs-hyper-link-ui/locale/zh-CN';
import { UniverDocsThreadCommentPlugin } from '@univerjs/docs-thread-comment';
import { UniverDocsThreadCommentUIPlugin } from '@univerjs/docs-thread-comment-ui';
import DocsThreadCommentUIEnUS from '@univerjs/docs-thread-comment-ui/locale/en-US';
import DocsThreadCommentUIZhCN from '@univerjs/docs-thread-comment-ui/locale/zh-CN';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIEnUS from '@univerjs/drawing-ui/locale/en-US';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceEnUS from '@univerjs/find-replace/locale/en-US';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIEnUS from '@univerjs/thread-comment-ui/locale/en-US';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import {
  type DocExportFormat,
  type DocIoTarget,
  type DocWorkMode,
  exportDocHtmlString,
  exportDocToPdfBytes,
  exportDocxBytes,
  type IDocIoAdapter,
  inspectDocxExportCapabilities,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  ReplaceDocUnitSnapshotCommand,
  SetDocModeCommand,
  UniverDocsExtPlugin,
} from '@yudao/univer-docs';
import '@yudao/univer-docs/facade';
import {
  UniverDocsExtUIPlugin,
  UpdateDocsUIFeaturesOperation,
} from '@yudao/univer-docs-ui';
import YudaoDocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import YudaoDocsExtEnUS from '@yudao/univer-docs-ui/locale/en-US';
import YudaoDocsExtZhCN from '@yudao/univer-docs-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import type { DesignerMode, IDesignerHandle, IMountDocOptions } from './types';

export {
  defaultTheme,
  greenTheme,
  exportDocxBytes as encodeDocx,
  parseDocxBytesToDocData as decodeDocx,
  parseDocxBytesWithReport as decodeDocxWithReport,
  exportDocHtmlString as encodeDocHtml,
  exportDocToPdfBytes as encodeDocPdf,
  inspectDocxExportCapabilities,
};

function buildDocIoAdapterFromOptions(options: IMountDocOptions): IDocIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-doc-io' : 'browser-default',
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importDoc: options.onImport
      ? async (file) => (await options.onImport!(file, 'server')) as IDocumentData
      : undefined,
    exportDoc: options.onExport
      ? async (ctx) => {
          const res = await options.onExport!({
            format: ctx.format,
            snapshot: ctx.snapshot,
            target: 'server',
          });
          if (res instanceof Uint8Array) return res;
          if (typeof res === 'string') return new TextEncoder().encode(res);
          if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
          return ctx.defaultExport();
        }
      : undefined,
  };
}

function mapDesignerModeToDocWorkMode(mode: DesignerMode): DocWorkMode {
  if (mode === 'view') return 'view';
  if (mode === 'form') return 'form';
  return 'design';
}

export function mountDoc(
  container: HTMLElement,
  options: IMountDocOptions = {}
): IDesignerHandle<Partial<IDocumentData>> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const showWorkbench = mode === 'workbench';

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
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
        YudaoDocsUIZhCN,
        YudaoDocsExtZhCN
      ),
      [LocaleType.EN_US]: mergeLocales(
        DesignEnUS,
        UIEnUS,
        DrawingUIEnUS,
        DocsUIEnUS,
        DocsDrawingUIEnUS,
        DocsHyperLinkUIEnUS,
        FindReplaceEnUS,
        ThreadCommentUIEnUS,
        DocsThreadCommentUIEnUS,
        YudaoDocsExtEnUS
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
    io: buildDocIoAdapterFromOptions(options),
    mode: mapDesignerModeToDocWorkMode(mode),
  });
  univer.registerPlugin(UniverDocsExtUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { sdtControls: true, datasetBinding: true }
      : { sdtControls: mode === 'form', datasetBinding: false },
  });

  const univerAPI = FUniver.newAPI(univer);
  const metadataFromHost =
    options.metadata ??
    (options.datasets
      ? {
          datasets: options.datasets.map((ds) => ({
            id: ds.code,
            name: ds.name,
            isList: ds.isList ?? true,
            fields: ds.fields.map((f) => ({
              key: f.key,
              label: f.label,
              isListField: f.isListField ?? ds.isList,
              sampleValue: f.sampleValue !== undefined ? String(f.sampleValue) : undefined,
            })),
          })),
        }
      : undefined);

  const doc = univerAPI.createEnterpriseDoc(options.snapshot ?? {}, metadataFromHost);
  const unitId = doc.getId();

  return {
    type: 'word',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => doc.save(),
    loadSnapshot: async (nextSnapshot) => {
      await univerAPI.executeCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId,
        snapshot: nextSnapshot,
      });
    },
    setMode: async (nextMode) => {
      const wantWorkbench = nextMode === 'workbench';
      await univerAPI.executeCommand(SetDocModeCommand.id, {
        unitId,
        mode: mapDesignerModeToDocWorkMode(nextMode),
      });
      univerAPI.syncExecuteCommand(UpdateDocsUIFeaturesOperation.id, {
        features: {
          sdtControls: wantWorkbench || nextMode === 'form',
          datasetBinding: wantWorkbench,
        },
      });
    },
    exportFile: async (expOpts) => {
      const format = (expOpts?.format ?? 'docx') as DocExportFormat;
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      if (format === 'html') return doc.exportHtml(expOpts?.data, undefined, { target });
      if (format === 'pdf') return doc.exportPdf(undefined, { target, data: expOpts?.data });
      return doc.exportDocx(expOpts?.data, { target });
    },
    importFile: async (file, impOpts) => {
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as DocIoTarget;
      return doc.importDocFile(file, { target });
    },
    save: async () => {
      await doc.saveToHost();
    },
    dispose: () => {
      univer.dispose();
    },
  };
}
