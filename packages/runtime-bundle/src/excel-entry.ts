import { LocaleType, mergeLocales, Univer, type IWorkbookData } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignEnUS from '@univerjs/design/locale/en-US';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIEnUS from '@univerjs/docs-ui/locale/en-US';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIEnUS from '@univerjs/drawing-ui/locale/en-US';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceEnUS from '@univerjs/find-replace/locale/en-US';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting';
import { UniverSheetsConditionalFormattingUIPlugin } from '@univerjs/sheets-conditional-formatting-ui';
import SheetsCFUIEnUS from '@univerjs/sheets-conditional-formatting-ui/locale/en-US';
import SheetsCFUIZhCN from '@univerjs/sheets-conditional-formatting-ui/locale/zh-CN';
import { UniverSheetsCrosshairHighlightPlugin } from '@univerjs/sheets-crosshair-highlight';
import SheetsCrosshairEnUS from '@univerjs/sheets-crosshair-highlight/locale/en-US';
import SheetsCrosshairZhCN from '@univerjs/sheets-crosshair-highlight/locale/zh-CN';
import { UniverSheetsDataValidationPlugin } from '@univerjs/sheets-data-validation';
import { UniverSheetsDataValidationUIPlugin } from '@univerjs/sheets-data-validation-ui';
import SheetsDVUIEnUS from '@univerjs/sheets-data-validation-ui/locale/en-US';
import SheetsDVUIZhCN from '@univerjs/sheets-data-validation-ui/locale/zh-CN';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { UniverSheetsDrawingUIPlugin } from '@univerjs/sheets-drawing-ui';
import SheetsDrawingUIEnUS from '@univerjs/sheets-drawing-ui/locale/en-US';
import SheetsDrawingUIZhCN from '@univerjs/sheets-drawing-ui/locale/zh-CN';
import { UniverSheetsFilterPlugin } from '@univerjs/sheets-filter';
import { UniverSheetsFilterUIPlugin } from '@univerjs/sheets-filter-ui';
import SheetsFilterUIEnUS from '@univerjs/sheets-filter-ui/locale/en-US';
import SheetsFilterUIZhCN from '@univerjs/sheets-filter-ui/locale/zh-CN';
import { UniverSheetsFindReplacePlugin } from '@univerjs/sheets-find-replace';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsFormulaUIPlugin } from '@univerjs/sheets-formula-ui';
import SheetsFormulaUIEnUS from '@univerjs/sheets-formula-ui/locale/en-US';
import SheetsFormulaUIZhCN from '@univerjs/sheets-formula-ui/locale/zh-CN';
import { UniverSheetsHyperLinkPlugin } from '@univerjs/sheets-hyper-link';
import { UniverSheetsHyperLinkUIPlugin } from '@univerjs/sheets-hyper-link-ui';
import SheetsHyperLinkUIEnUS from '@univerjs/sheets-hyper-link-ui/locale/en-US';
import SheetsHyperLinkUIZhCN from '@univerjs/sheets-hyper-link-ui/locale/zh-CN';
import { UniverSheetsNotePlugin } from '@univerjs/sheets-note';
import { UniverSheetsNoteUIPlugin } from '@univerjs/sheets-note-ui';
import SheetsNoteUIEnUS from '@univerjs/sheets-note-ui/locale/en-US';
import SheetsNoteUIZhCN from '@univerjs/sheets-note-ui/locale/zh-CN';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import { UniverSheetsNumfmtUIPlugin } from '@univerjs/sheets-numfmt-ui';
import SheetsNumfmtUIEnUS from '@univerjs/sheets-numfmt-ui/locale/en-US';
import SheetsNumfmtUIZhCN from '@univerjs/sheets-numfmt-ui/locale/zh-CN';
import { UniverSheetsSortPlugin } from '@univerjs/sheets-sort';
import { UniverSheetsSortUIPlugin } from '@univerjs/sheets-sort-ui';
import SheetsSortUIEnUS from '@univerjs/sheets-sort-ui/locale/en-US';
import SheetsSortUIZhCN from '@univerjs/sheets-sort-ui/locale/zh-CN';
import { UniverSheetsTablePlugin } from '@univerjs/sheets-table';
import SheetsTableEnUS from '@univerjs/sheets-table/locale/en-US';
import SheetsTableZhCN from '@univerjs/sheets-table/locale/zh-CN';
import { UniverSheetsTableUIPlugin } from '@univerjs/sheets-table-ui';
import SheetsTableUIEnUS from '@univerjs/sheets-table-ui/locale/en-US';
import SheetsTableUIZhCN from '@univerjs/sheets-table-ui/locale/zh-CN';
import { UniverSheetsThreadCommentPlugin } from '@univerjs/sheets-thread-comment';
import SheetsThreadCommentEnUS from '@univerjs/sheets-thread-comment/locale/en-US';
import SheetsThreadCommentZhCN from '@univerjs/sheets-thread-comment/locale/zh-CN';
import { UniverSheetsThreadCommentUIPlugin } from '@univerjs/sheets-thread-comment-ui';
import SheetsThreadCommentUIEnUS from '@univerjs/sheets-thread-comment-ui/locale/en-US';
import SheetsThreadCommentUIZhCN from '@univerjs/sheets-thread-comment-ui/locale/zh-CN';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import SheetsUIEnUS from '@univerjs/sheets-ui/locale/en-US';
import SheetsUIZhCN from '@univerjs/sheets-ui/locale/zh-CN';
import SheetsEnUS from '@univerjs/sheets/locale/en-US';
import SheetsZhCN from '@univerjs/sheets/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIEnUS from '@univerjs/thread-comment-ui/locale/en-US';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIEnUS from '@univerjs/ui/locale/en-US';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import {
  ApplyImportedSheetDataCommand,
  exportWorkbookToPdfBytes,
  exportWorksheetCsv,
  exportXlsxBytes,
  inspectWorkbookExportCapabilities,
  parseXlsxBytesToWorkbookData,
  parseXlsxBytesWithReport,
  type ISheetIoAdapter,
  type SheetExportFormat,
  type SheetIoTarget,
  UniverSheetsExtPlugin,
} from '@yudao/univer-sheets';
import '@yudao/univer-sheets/facade';
import {
  UniverSheetsExtUIPlugin,
  UpdateSheetsUIFeaturesOperation,
} from '@yudao/univer-sheets-ui';
import YudaoSheetsUIEnUS from '@yudao/univer-sheets-ui/locale/en-US';
import YudaoSheetsUIZhCN from '@yudao/univer-sheets-ui/locale/zh-CN';
import {
  defaultTheme,
  greenTheme,
  resolveUniverLocale,
  resolveUniverTheme,
} from './collab-and-automation';
import type { IDesignerHandle, DesignerMode, IMountWorkbookOptions } from './types';

export {
  defaultTheme,
  greenTheme,
  exportXlsxBytes as encodeXlsx,
  parseXlsxBytesToWorkbookData as decodeXlsx,
  parseXlsxBytesWithReport as decodeXlsxWithReport,
  exportWorksheetCsv as encodeCsv,
  exportWorkbookToPdfBytes as encodeSheetPdf,
  inspectWorkbookExportCapabilities,
};

function buildSheetIoAdapterFromOptions(options: IMountWorkbookOptions): ISheetIoAdapter {
  if (options.ioAdapter) return options.ioAdapter;
  const dictMap = new Map(
    (options.dicts ?? []).map((d) => [d.dictType, d.options])
  );
  return {
    name: options.onExport || options.onImport ? 'host-bridge-sheet-io' : 'browser-default',
    renderChart: options.renderChart as ISheetIoAdapter['renderChart'],
    loadDictOptions: dictMap.size > 0 ? async (code) => dictMap.get(code) ?? [] : undefined,
    onSave: options.onSave
      ? async ({ snapshot }) => {
          await options.onSave!(snapshot);
        }
      : undefined,
    importSheet: options.onImport
      ? async (file) => options.onImport!(file, 'server')
      : undefined,
    exportSheet: options.onExport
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

export function mountWorkbook(
  container: HTMLElement,
  options: IMountWorkbookOptions = {}
): IDesignerHandle<Partial<IWorkbookData>> {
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
        DocsUIZhCN,
        DrawingUIZhCN,
        SheetsZhCN,
        SheetsUIZhCN,
        SheetsDrawingUIZhCN,
        SheetsFormulaUIZhCN,
        SheetsNumfmtUIZhCN,
        SheetsFilterUIZhCN,
        SheetsSortUIZhCN,
        SheetsDVUIZhCN,
        SheetsCFUIZhCN,
        SheetsHyperLinkUIZhCN,
        SheetsNoteUIZhCN,
        SheetsCrosshairZhCN,
        FindReplaceZhCN,
        SheetsTableZhCN,
        SheetsTableUIZhCN,
        ThreadCommentUIZhCN,
        SheetsThreadCommentZhCN,
        SheetsThreadCommentUIZhCN,
        YudaoSheetsUIZhCN
      ),
      [LocaleType.EN_US]: mergeLocales(
        DesignEnUS,
        UIEnUS,
        DocsUIEnUS,
        DrawingUIEnUS,
        SheetsEnUS,
        SheetsUIEnUS,
        SheetsDrawingUIEnUS,
        SheetsFormulaUIEnUS,
        SheetsNumfmtUIEnUS,
        SheetsFilterUIEnUS,
        SheetsSortUIEnUS,
        SheetsDVUIEnUS,
        SheetsCFUIEnUS,
        SheetsHyperLinkUIEnUS,
        SheetsNoteUIEnUS,
        SheetsCrosshairEnUS,
        FindReplaceEnUS,
        SheetsTableEnUS,
        SheetsTableUIEnUS,
        ThreadCommentUIEnUS,
        SheetsThreadCommentEnUS,
        SheetsThreadCommentUIEnUS,
        YudaoSheetsUIEnUS
      ),
    },
  });

  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsUIPlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsUIPlugin);
  univer.registerPlugin(UniverDrawingPlugin);
  univer.registerPlugin(UniverDrawingUIPlugin);
  univer.registerPlugin(UniverSheetsDrawingPlugin);
  univer.registerPlugin(UniverSheetsDrawingUIPlugin);
  univer.registerPlugin(UniverSheetsFormulaPlugin);
  univer.registerPlugin(UniverSheetsFormulaUIPlugin);
  univer.registerPlugin(UniverSheetsNumfmtPlugin);
  univer.registerPlugin(UniverSheetsNumfmtUIPlugin);
  univer.registerPlugin(UniverSheetsFilterPlugin);
  univer.registerPlugin(UniverSheetsFilterUIPlugin);
  univer.registerPlugin(UniverSheetsSortPlugin);
  univer.registerPlugin(UniverSheetsSortUIPlugin);
  univer.registerPlugin(UniverSheetsDataValidationPlugin);
  univer.registerPlugin(UniverSheetsDataValidationUIPlugin);
  univer.registerPlugin(UniverSheetsConditionalFormattingPlugin);
  univer.registerPlugin(UniverSheetsConditionalFormattingUIPlugin);
  univer.registerPlugin(UniverSheetsHyperLinkPlugin);
  univer.registerPlugin(UniverSheetsHyperLinkUIPlugin);
  univer.registerPlugin(UniverSheetsNotePlugin);
  univer.registerPlugin(UniverSheetsNoteUIPlugin);
  univer.registerPlugin(UniverSheetsCrosshairHighlightPlugin);
  univer.registerPlugin(UniverFindReplacePlugin);
  univer.registerPlugin(UniverSheetsFindReplacePlugin);
  univer.registerPlugin(UniverSheetsTablePlugin);
  univer.registerPlugin(UniverSheetsTableUIPlugin);
  univer.registerPlugin(UniverThreadCommentPlugin);
  univer.registerPlugin(UniverThreadCommentUIPlugin);
  univer.registerPlugin(UniverSheetsThreadCommentPlugin);
  univer.registerPlugin(UniverSheetsThreadCommentUIPlugin);
  univer.registerPlugin(UniverWatermarkPlugin);

  univer.registerPlugin(UniverSheetsExtPlugin, {
    io: buildSheetIoAdapterFromOptions(options),
    snapshotContract: options.placeholderSyntax === 'hash' ? 'aj' : 'default',
  });
  univer.registerPlugin(UniverSheetsExtUIPlugin, {
    defaultOpenInspector: showWorkbench,
    features: showWorkbench
      ? { datasetBinding: true, printTemplate: true }
      : { datasetBinding: false, printTemplate: false },
  });

  const univerAPI = FUniver.newAPI(univer);
  const dictRecord = Object.fromEntries(
    (options.dicts ?? []).map((d) => [d.dictType, d.options])
  );
  const metadataFromHost =
    options.metadata ??
    (options.datasets || options.dicts
      ? {
          placeholderSyntax: options.placeholderSyntax ?? 'dollar',
          dicts: Object.keys(dictRecord).length > 0 ? dictRecord : undefined,
          datasets: (options.datasets ?? []).map((ds) => ({
            id: ds.code,
            name: ds.name,
            isList: ds.isList ?? true,
            fields: ds.fields.map((f) => ({
              key: f.key,
              label: f.label,
              isListField: f.isListField ?? ds.isList,
              sampleValue: f.sampleValue,
            })),
          })),
        }
      : undefined);

  const wb = univerAPI.createEnterpriseWorkbook(options.snapshot ?? {}, metadataFromHost);
  const unitId = wb.getId();

  return {
    type: 'excel',
    univer,
    univerAPI,
    unitId,
    getSnapshot: () => wb.save(),
    loadSnapshot: async (nextSnapshot) => {
      const firstId = nextSnapshot.sheetOrder?.[0] ?? Object.keys(nextSnapshot.sheets ?? {})[0];
      const firstSheet = firstId ? nextSnapshot.sheets?.[firstId] : undefined;
      if (firstSheet) {
        await univerAPI.executeCommand(ApplyImportedSheetDataCommand.id, {
          unitId,
          worksheetData: firstSheet,
          styles: nextSnapshot.styles,
        });
      }
    },
    setMode: async (nextMode) => {
      const wantWorkbench = nextMode === 'workbench';
      univerAPI.syncExecuteCommand(UpdateSheetsUIFeaturesOperation.id, {
        features: {
          datasetBinding: wantWorkbench,
          printTemplate: wantWorkbench,
        },
      });
    },
    exportFile: async (expOpts) => {
      const format = (expOpts?.format ?? 'xlsx') as SheetExportFormat;
      const target = (expOpts?.target ?? options.defaultIoTarget ?? 'auto') as SheetIoTarget;
      if (format === 'csv') return wb.exportCsv(expOpts?.data, { target });
      if (format === 'html') return wb.exportPrintHtml(expOpts?.data, undefined, { target });
      if (format === 'pdf') return wb.exportPdf(expOpts?.data, undefined, { target });
      return wb.exportXlsx(expOpts?.data, { target });
    },
    importFile: async (file, impOpts) => {
      const target = (impOpts?.target ?? options.defaultIoTarget ?? 'auto') as SheetIoTarget;
      return wb.importFile(file, { target });
    },
    save: async () => {
      await wb.saveToHost();
    },
    dispose: () => {
      univer.dispose();
    },
  };
}
