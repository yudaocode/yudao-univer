import { LocaleType, mergeLocales, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import DocsUIZhCN from '@univerjs/docs-ui/locale/zh-CN';
import { UniverDrawingPlugin } from '@univerjs/drawing';
import { UniverDrawingUIPlugin } from '@univerjs/drawing-ui';
import DrawingUIZhCN from '@univerjs/drawing-ui/locale/zh-CN';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFindReplacePlugin } from '@univerjs/find-replace';
import FindReplaceZhCN from '@univerjs/find-replace/locale/zh-CN';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting';
import { UniverSheetsConditionalFormattingUIPlugin } from '@univerjs/sheets-conditional-formatting-ui';
import SheetsCFUIZhCN from '@univerjs/sheets-conditional-formatting-ui/locale/zh-CN';
import { UniverSheetsCrosshairHighlightPlugin } from '@univerjs/sheets-crosshair-highlight';
import SheetsCrosshairZhCN from '@univerjs/sheets-crosshair-highlight/locale/zh-CN';
import { UniverSheetsDataValidationPlugin } from '@univerjs/sheets-data-validation';
import { UniverSheetsDataValidationUIPlugin } from '@univerjs/sheets-data-validation-ui';
import SheetsDVUIZhCN from '@univerjs/sheets-data-validation-ui/locale/zh-CN';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { UniverSheetsDrawingUIPlugin } from '@univerjs/sheets-drawing-ui';
import SheetsDrawingUIZhCN from '@univerjs/sheets-drawing-ui/locale/zh-CN';
import { UniverSheetsFilterPlugin } from '@univerjs/sheets-filter';
import { UniverSheetsFilterUIPlugin } from '@univerjs/sheets-filter-ui';
import SheetsFilterUIZhCN from '@univerjs/sheets-filter-ui/locale/zh-CN';
import { UniverSheetsFindReplacePlugin } from '@univerjs/sheets-find-replace';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsFormulaUIPlugin } from '@univerjs/sheets-formula-ui';
import SheetsFormulaUIZhCN from '@univerjs/sheets-formula-ui/locale/zh-CN';
import { UniverSheetsHyperLinkPlugin } from '@univerjs/sheets-hyper-link';
import { UniverSheetsHyperLinkUIPlugin } from '@univerjs/sheets-hyper-link-ui';
import SheetsHyperLinkUIZhCN from '@univerjs/sheets-hyper-link-ui/locale/zh-CN';
import { UniverSheetsNotePlugin } from '@univerjs/sheets-note';
import { UniverSheetsNoteUIPlugin } from '@univerjs/sheets-note-ui';
import SheetsNoteUIZhCN from '@univerjs/sheets-note-ui/locale/zh-CN';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import { UniverSheetsNumfmtUIPlugin } from '@univerjs/sheets-numfmt-ui';
import SheetsNumfmtUIZhCN from '@univerjs/sheets-numfmt-ui/locale/zh-CN';
import { UniverSheetsSortPlugin } from '@univerjs/sheets-sort';
import { UniverSheetsSortUIPlugin } from '@univerjs/sheets-sort-ui';
import SheetsSortUIZhCN from '@univerjs/sheets-sort-ui/locale/zh-CN';
import { UniverSheetsTablePlugin } from '@univerjs/sheets-table';
import SheetsTableZhCN from '@univerjs/sheets-table/locale/zh-CN';
import { UniverSheetsTableUIPlugin } from '@univerjs/sheets-table-ui';
import SheetsTableUIZhCN from '@univerjs/sheets-table-ui/locale/zh-CN';
import { UniverSheetsThreadCommentPlugin } from '@univerjs/sheets-thread-comment';
import SheetsThreadCommentZhCN from '@univerjs/sheets-thread-comment/locale/zh-CN';
import { UniverSheetsThreadCommentUIPlugin } from '@univerjs/sheets-thread-comment-ui';
import SheetsThreadCommentUIZhCN from '@univerjs/sheets-thread-comment-ui/locale/zh-CN';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import SheetsUIZhCN from '@univerjs/sheets-ui/locale/zh-CN';
import SheetsZhCN from '@univerjs/sheets/locale/zh-CN';
import { UniverThreadCommentPlugin } from '@univerjs/thread-comment';
import { UniverThreadCommentUIPlugin } from '@univerjs/thread-comment-ui';
import ThreadCommentUIZhCN from '@univerjs/thread-comment-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import { UniverWatermarkPlugin } from '@univerjs/watermark';
import { type ISheetIoAdapter, UniverSheetsExtPlugin } from '@yudaocode/univer-sheets';
import {
  type IUniverSheetsUIFeatures,
  UniverSheetsExtUIPlugin,
  UpdateSheetsUIFeaturesOperation,
} from '@yudaocode/univer-sheets-ui';
import YudaoSheetsUIZhCN from '@yudaocode/univer-sheets-ui/locale/zh-CN';

import '@yudaocode/univer-sheets/facade';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@univerjs/docs-ui/lib/index.css';
import '@univerjs/drawing-ui/lib/index.css';
import '@univerjs/sheets-ui/lib/index.css';
import '@univerjs/sheets-drawing-ui/lib/index.css';
import '@univerjs/sheets-formula-ui/lib/index.css';
import '@univerjs/sheets-numfmt-ui/lib/index.css';
import '@univerjs/sheets-filter-ui/lib/index.css';
import '@univerjs/sheets-sort-ui/lib/index.css';
import '@univerjs/sheets-data-validation-ui/lib/index.css';
import '@univerjs/sheets-conditional-formatting-ui/lib/index.css';
import '@univerjs/sheets-hyper-link-ui/lib/index.css';
import '@univerjs/sheets-note-ui/lib/index.css';
import '@univerjs/sheets-crosshair-highlight/lib/index.css';
import '@univerjs/find-replace/lib/index.css';
import '@univerjs/sheets-table-ui/lib/index.css';
import '@univerjs/thread-comment-ui/lib/index.css';
import '@univerjs/sheets-thread-comment-ui/lib/index.css';
import '@yudaocode/univer-sheets-ui/lib/index.css';

import {
  PURE_WORKBOOK_UNIT,
  REPORT_TEMPLATE_WORKBOOK_UNIT,
  SAMPLE_WORKBOOK_METADATA,
} from '../sample-workbook';

function createSheetHostIoAdapter(mode: 'frontend' | 'backend'): ISheetIoAdapter {
  const baseHooks: Pick<ISheetIoAdapter, 'onDrillDown' | 'onSubmitFill' | 'onAfterPrint'> = {
    onDrillDown: (ev) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[报表钻取联动] 单元格 ${ev.cellRef} (${String(ev.cellValue)}) -> ${ev.config.mode}:${ev.config.target}`,
        },
        '*'
      );
    },
    onSubmitFill: async (payload) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[在线数据填报入库] POST /admin-api/report/fill/submit -> 单值 ${Object.keys(payload.fields).length} 项, 明细 ${payload.rows.length} 行`,
        },
        '*'
      );
    },
    onAfterPrint: (unitId) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[打印完成回调] POST /admin-api/report/print-callback -> unit=${unitId} 已标记为已打印`,
        },
        '*'
      );
    },
  };

  if (mode === 'frontend') {
    return {
      name: 'frontend-default',
      ...baseHooks,
    };
  }

  return {
    name: 'yudao-spring-boot-fastexcel',
    ...baseHooks,
    importSheet: async (file, ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Sheets 后端导入钩子] POST /admin-api/infra/excel/import -> ${file.name} (${Math.round(file.size / 1024)} KB)`,
        },
        '*'
      );
      return ctx.defaultImport(file);
    },
    exportSheet: async (ctx) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Sheets 后端导出钩子] POST /admin-api/infra/excel/export?format=${ctx.format} -> unit=${ctx.unitId}`,
        },
        '*'
      );
      return ctx.defaultExport();
    },
    onSave: async ({ unitId, snapshot }) => {
      window.parent?.postMessage(
        {
          type: 'YUDAO_IO_LOG',
          message: `[Sheets 后端保存钩子] PUT /admin-api/infra/excel/template/${unitId} -> "${snapshot.name}" 已持久化`,
        },
        '*'
      );
    },
  };
}

export function bootstrapSheets(container: HTMLElement): void {
  const params = new URLSearchParams(window.location.search);
  const preset = params.get('preset');
  const isPure = preset === 'pure';
  const ioMode = params.get('io') === 'backend' ? 'backend' : 'frontend';

  const datasetBinding = isPure
    ? false
    : params.has('datasetBinding')
      ? params.get('datasetBinding') === '1'
      : true;
  const printTemplate = isPure
    ? false
    : params.has('printTemplate')
      ? params.get('printTemplate') === '1'
      : true;

  const initialFeatures: IUniverSheetsUIFeatures | undefined = isPure
    ? undefined
    : {
        datasetBinding,
        printTemplate,
      };

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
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
    },
  });

  // Core & Rendering
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverUIPlugin, { container });
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsUIPlugin);

  // Sheets Core + Tier 0 Official Open-Source Plugins (Apache-2.0)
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

  // Yudao Enterprise Sheets Extensions (Tier 1 + Tier 2 + Pro Parity)
  univer.registerPlugin(UniverSheetsExtPlugin, {
    io: createSheetHostIoAdapter(ioMode),
  });
  univer.registerPlugin(UniverSheetsExtUIPlugin, {
    defaultOpenInspector: !isPure,
    features: initialFeatures,
  });

  const univerAPI = FUniver.newAPI(univer);
  const useReportTemplate = datasetBinding || printTemplate;
  const workbook = univerAPI.createEnterpriseWorkbook(
    useReportTemplate ? REPORT_TEMPLATE_WORKBOOK_UNIT : PURE_WORKBOOK_UNIT,
    SAMPLE_WORKBOOK_METADATA
  );

  window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') return;
    if (data.type === 'UNIVER_SHEET_SET_FEATURES') {
      const nextFeatures: IUniverSheetsUIFeatures = data.features ?? {};
      univerAPI.syncExecuteCommand(UpdateSheetsUIFeaturesOperation.id, { features: nextFeatures });
    } else if (data.type === 'UNIVER_SHEET_SET_IO_MODE') {
      univerAPI.setSheetIoAdapter(
        createSheetHostIoAdapter(data.ioMode === 'backend' ? 'backend' : 'frontend')
      );
    }
  });

  Object.assign(window, { univer, univerAPI, workbook });
}
