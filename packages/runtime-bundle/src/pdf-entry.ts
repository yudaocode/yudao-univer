import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import {
  exportBatchPdfBytes,
  exportPdfBytes,
  fromPdfmeTemplate,
  inspectPdfExportCapabilities,
  type IPdfIoAdapter,
  type IPdfUnitData,
  type PdfIoTarget,
  toPdfmeTemplate,
  UniverPdfsPlugin,
  UpdatePdfUnitPropsMutation,
} from '@yudao/univer-pdfs';
import '@yudao/univer-pdfs/facade';
import {
  UniverPdfsUIPlugin,
  UpdatePdfUIFeaturesOperation,
} from '@yudao/univer-pdfs-ui';
import PdfsUIEnUS from '@yudao/univer-pdfs-ui/locale/en-US';
import PdfsUIZhCN from '@yudao/univer-pdfs-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import type { DesignerMode, IDesignerHandle, IMountPdfOptions } from './types';

export {
  defaultTheme,
  greenTheme,
  exportPdfBytes as encodePdf,
  exportBatchPdfBytes as encodeBatchPdf,
  toPdfmeTemplate,
  fromPdfmeTemplate,
  inspectPdfExportCapabilities,
};

function buildPdfIoAdapterFromOptions(options: IMountPdfOptions): IPdfIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  return {
    name: options.onExport || options.onImport ? 'host-bridge-pdf-io' : 'browser-default',
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importPdf: options.onImport
      ? async (file) => ({
          mode: 'snapshot',
          snapshot: await options.onImport!(file, 'server'),
        })
      : undefined,
    exportPdf: options.onExport
      ? async (ctx) => {
          const res = await options.onExport!({
            format: 'pdf',
            snapshot: ctx.snapshot,
            target: 'server',
          });
          if (res instanceof Uint8Array) return res;
          if (res instanceof Blob) return new Uint8Array(await res.arrayBuffer());
          return ctx.defaultExport();
        }
      : undefined,
  };
}

export function mountPdf(
  container: HTMLElement,
  options: IMountPdfOptions = {}
): IDesignerHandle<IPdfUnitData> {
  const mode: DesignerMode = options.mode ?? 'workbench';
  const showWorkbench = mode === 'workbench';

  const univer = new Univer({
    theme: resolveUniverTheme(options.theme),
    darkMode: Boolean(options.darkMode),
    locale: resolveUniverLocale(options.locale),
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, PdfsUIZhCN),
      [LocaleType.EN_US]: mergeLocales(DesignEnUS, UIEnUS, PdfsUIEnUS),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverPdfsPlugin, {
    defaultDisplayUnit: 'mm',
    io: buildPdfIoAdapterFromOptions(options),
  });
  univer.registerPlugin(UniverPdfsUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { datasetBinding: true, reportWidgets: true, basePdfOverlay: true }
      : { datasetBinding: false, reportWidgets: false, basePdfOverlay: false },
  });

  const univerAPI = FUniver.newAPI(univer);
  const initialData: Partial<IPdfUnitData> = {
    ...(options.snapshot ?? {}),
    ...(mode === 'form'
      ? { editState: { ...(options.snapshot?.editState ?? {}), interactionMode: 'form' } as any }
      : {}),
  };
  const pdf = univerAPI.createPdf(initialData);
  if (mode === 'form') pdf.setInteractionMode('form');
  else if (mode === 'view') pdf.setInteractionMode('pan');

  const unitId = pdf.getId();

  return {
    type: 'pdf',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => pdf.save(),
    loadSnapshot: async (nextSnapshot) => {
      pdf.loadSnapshot(nextSnapshot);
    },
    setMode: async (nextMode) => {
      const wantWorkbench = nextMode === 'workbench';
      univerAPI.syncExecuteCommand(UpdatePdfUIFeaturesOperation.id, {
        features: {
          datasetBinding: wantWorkbench,
          reportWidgets: wantWorkbench,
          basePdfOverlay: wantWorkbench,
        },
      });
      pdf.setInteractionMode(
        nextMode === 'form' ? 'form' : nextMode === 'view' ? 'pan' : 'select'
      );
      univerAPI.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
        unitId,
        props: {},
      });
    },
    exportFile: async (expOpts) => {
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as PdfIoTarget;
      return pdf.exportPdf(expOpts?.data, { target });
    },
    importFile: async (file, impOpts) => {
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as PdfIoTarget;
      await pdf.importPdfFile(file, { target });
      return pdf.save();
    },
    save: async () => {
      await pdf.saveToHost();
    },
    dispose: () => {
      univer.dispose();
    },
  };
}
