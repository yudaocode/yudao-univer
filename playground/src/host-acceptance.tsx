import {
  ICommandService,
  type IDocumentData,
  type IWorkbookData,
  LocaleType,
  mergeLocales,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import DesignZhCN from '@univerjs/design/locale/zh-CN';
import { UniverDocsPlugin } from '@univerjs/docs';
import '@univerjs/docs/facade';
import { UniverDocsDrawingPlugin } from '@univerjs/docs-drawing';
import { UniverDocsDrawingUIPlugin } from '@univerjs/docs-drawing-ui';
import DocsDrawingUIZhCN from '@univerjs/docs-drawing-ui/locale/zh-CN';
import { UniverDocsHyperLinkUIPlugin } from '@univerjs/docs-hyper-link-ui';
import DocsHyperLinkUIZhCN from '@univerjs/docs-hyper-link-ui/locale/zh-CN';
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
import SheetsZhCN from '@univerjs/sheets/locale/zh-CN';
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing';
import { UniverSheetsDrawingUIPlugin } from '@univerjs/sheets-drawing-ui';
import SheetsDrawingUIZhCN from '@univerjs/sheets-drawing-ui/locale/zh-CN';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsFormulaUIPlugin } from '@univerjs/sheets-formula-ui';
import SheetsFormulaUIZhCN from '@univerjs/sheets-formula-ui/locale/zh-CN';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import { UniverSheetsNumfmtUIPlugin } from '@univerjs/sheets-numfmt-ui';
import SheetsNumfmtUIZhCN from '@univerjs/sheets-numfmt-ui/locale/zh-CN';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import SheetsUIZhCN from '@univerjs/sheets-ui/locale/zh-CN';
import { UniverUIPlugin } from '@univerjs/ui';
import UIZhCN from '@univerjs/ui/locale/zh-CN';
import {
  buildStructuredDocData,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  type IDocIoAdapter,
  listDocTables,
  normalizeDocDrawingsAndPluginResource,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  SetDocTableRowLoopCommand,
  stripDocEditorChromeForView,
  UniverDocsExtPlugin,
  writeDocTemplateMetadataToSnapshot,
} from '@yudaocode/univer-docs';
import '@yudaocode/univer-docs/facade';
import {
  ImportDocFileOperation,
  UniverDocsExtUIPlugin,
} from '@yudaocode/univer-docs-ui';
import YudaoDocsUIZhCN from '@yudaocode/univer-docs-ui/locale/zh-CN';
import {
  createDefaultPdfUnitData,
  exportPdfBytes,
  type IPdfIoAdapter,
  type IPdfUnitData,
  UniverPdfsPlugin,
} from '@yudaocode/univer-pdfs';
import '@yudaocode/univer-pdfs/facade';
import {
  UniverPdfsUIPlugin,
  UploadBasePdfOperation,
} from '@yudaocode/univer-pdfs-ui';
import YudaoPdfsUIZhCN from '@yudaocode/univer-pdfs-ui/locale/zh-CN';
import {
  exportXlsxBytes,
  type ISheetIoAdapter,
  parseXlsxBytesWithReport,
  UniverSheetsExtPlugin,
} from '@yudaocode/univer-sheets';
import '@yudaocode/univer-sheets/facade';
import {
  ImportSheetFileOperation,
  UniverSheetsExtUIPlugin,
} from '@yudaocode/univer-sheets-ui';
import YudaoSheetsUIZhCN from '@yudaocode/univer-sheets-ui/locale/zh-CN';
import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';

import '@univerjs/design/lib/index.css';
import '@univerjs/ui/lib/index.css';
import '@univerjs/drawing-ui/lib/index.css';
import '@univerjs/docs-ui/lib/index.css';
import '@univerjs/docs-drawing-ui/lib/index.css';
import '@univerjs/docs-hyper-link-ui/lib/index.css';
import '@univerjs/sheets-ui/lib/index.css';
import '@univerjs/sheets-drawing-ui/lib/index.css';
import '@univerjs/sheets-formula-ui/lib/index.css';
import '@univerjs/sheets-numfmt-ui/lib/index.css';
import '@univerjs/find-replace/lib/index.css';
import '@yudaocode/univer-docs-ui/lib/index.css';
import '@yudaocode/univer-sheets-ui/lib/index.css';
import '@yudaocode/univer-pdfs-ui/lib/index.css';

type HostKey = 'vue3' | 'vben';
type DocKind = 'excel' | 'word' | 'pdf';

function cloneData<T>(v: T): T {
  return JSON.parse(JSON.stringify(v));
}

function createInitialExcelTemplate(): IWorkbookData {
  return {
    id: 'wb-shared-template',
    name: '采购订单汇总模板',
    appVersion: '1.6.2',
    locale: LocaleType.ZH_CN,
    styles: {
      hdr: { bl: 1, fs: 11, bg: { rgb: '#EEF2FF' }, ht: 2, vt: 2 },
    },
    sheetOrder: ['sheet-main'],
    sheets: {
      'sheet-main': {
        id: 'sheet-main',
        name: '订单报表',
        rowCount: 30,
        columnCount: 12,
        cellData: {
          0: {
            0: { v: '初始模板标题', s: 'hdr' },
            1: { v: '金额', s: 'hdr' },
          },
          1: {
            0: { v: '${items.name}' },
            1: { v: 1200 },
          },
        },
      } as any,
    },
    resources: [],
  };
}

function createInitialWordTemplate(): IDocumentData {
  const built = buildStructuredDocData({
    id: 'doc-shared-contract',
    title: '采购供货合同模板',
    blocks: [
      {
        kind: 'paragraph',
        segments: [{ text: '采购供货合同', style: { bl: 1, fs: 16 } }],
      },
      {
        kind: 'paragraph',
        segments: [
          { text: '合同编号：${order.no}　客户：' },
          {
            sdt: {
              kind: 'text',
              alias: '客户名称',
              tag: 'order_customer',
              bindingPath: 'order.customer',
              placeholder: '【请输入客户名称】',
              lock: 'sdtLocked',
            },
          },
        ],
      },
      {
        kind: 'table',
        tableId: 'tbl-items',
        repeatHeaderRow: true,
        rowLoop: {
          rowIndex: 1,
          listKey: 'items',
          repeatHeaderRow: true,
          emptyStrategy: 'placeholder',
          emptyPlaceholderText: '暂无签约明细',
        },
        rows: [
          [
            { text: '序号', style: { bl: 1 } },
            { text: '商品名称', style: { bl: 1 } },
            { text: '数量', style: { bl: 1 } },
            { text: '含税金额', style: { bl: 1 } },
          ],
          [
            { text: '${items._index}' },
            { text: '${items.name}' },
            { text: '${items.qty}' },
            { text: '#{items.amount}' },
          ],
        ],
      },
    ],
  });
  const meta = readDocTemplateMetadataFromSnapshot(built);
  writeDocTemplateMetadataToSnapshot(built, {
    ...meta,
    datasets: [
      {
        id: 'order',
        name: '合同主表',
        fields: [
          { key: 'order.no', label: '合同编号', sampleValue: 'HT-2026-001' },
          { key: 'order.customer', label: '客户名称', sampleValue: '华东智造集团' },
        ],
      },
      {
        id: 'items',
        name: '签约明细',
        fields: [
          { key: 'items.name', label: '商品名称', sampleValue: '工业网关' },
          { key: 'items.qty', label: '数量', sampleValue: '10' },
          { key: 'items.amount', label: '含税金额', sampleValue: '25000.00' },
        ],
      },
    ],
  });
  return built;
}

function createInitialPdfTemplate(): IPdfUnitData {
  return createDefaultPdfUnitData({ id: 'pdf-shared-ticket', name: '出库套打单模板' });
}

const SAMPLE_FILL_RECORDS: Record<0 | 1 | 3, Record<string, unknown>> = {
  0: {
    order: { no: 'HT-2026-ZERO', customer: '零明细测试客户' },
    items: [],
  },
  1: {
    order: { no: 'HT-2026-ONE', customer: '单行测试客户' },
    items: [{ name: '边缘计算盒子', qty: 2, amount: '6800.00' }],
  },
  3: {
    order: { no: 'HT-2026-MULTI', customer: '多行验收客户' },
    items: [
      { name: '工业交换机', qty: 4, amount: '12000.00' },
      { name: '温湿度传感器', qty: 20, amount: '4000.00' },
      { name: '边缘网关主机', qty: 2, amount: '9600.00' },
    ],
  },
};

const HostAcceptanceApp: React.FC = () => {
  const [hostKey, setHostKey] = useState<HostKey>('vue3');
  const [docKind, setDocKind] = useState<DocKind>('excel');
  const [simulateServerError, setSimulateServerError] = useState<boolean>(false);
  const [saveCount, setSaveCount] = useState<number>(0);
  const [lastSavedInfo, setLastSavedInfo] = useState<string>('尚未执行宿主保存');
  const [wordPreviewState, setWordPreviewState] = useState<{
    rowCountMode: 0 | 1 | 3;
    filledSnapshot: IDocumentData;
    docxSummary: string;
  } | null>(null);

  const repoRef = useRef<{
    excel: IWorkbookData;
    word: IDocumentData;
    pdf: IPdfUnitData;
  }>({
    excel: createInitialExcelTemplate(),
    word: createInitialWordTemplate(),
    pdf: createInitialPdfTemplate(),
  });

  const simulateErrorRef = useRef<boolean>(simulateServerError);
  simulateErrorRef.current = simulateServerError;

  const canvasRef = useRef<HTMLDivElement | null>(null);
  const wordViewerRef = useRef<HTMLDivElement | null>(null);
  const activeSessionRef = useRef<{
    univer: Univer;
    commandService: ICommandService;
    getSnapshot: () => any;
    setWordRowLoop?: (listKey: string, emptyStrategy: 'keep-blank' | 'remove' | 'placeholder') => void;
  } | null>(null);

  // Mount active workbench whenever hostKey or docKind switches
  useEffect(() => {
    const el = canvasRef.current;
    if (!el) return;
    const mountNode = document.createElement('div');
    mountNode.style.cssText = 'width:100%;height:100%;';
    el.appendChild(mountNode);

    const defaultIoTarget: 'server' | 'browser' = hostKey === 'vue3' ? 'server' : 'browser';

    if (docKind === 'excel') {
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
            FindReplaceZhCN,
            YudaoSheetsUIZhCN
          ),
        },
      });

      const sheetIoAdapter: ISheetIoAdapter = {
        name: `${hostKey}-sheet-server-adapter`,
        defaultIoTarget,
        serverFormats: { import: ['xlsx', 'xls', 'csv'], export: ['xlsx', 'pdf'] },
        importSheet: async (file) => {
          if (simulateErrorRef.current) {
            throw new Error(`[${hostKey}] 模拟服务端 POI 导入接口 503 不可用`);
          }
          const bytes = new Uint8Array(await file.arrayBuffer());
          const parsed = await parseXlsxBytesWithReport(bytes, file.name);
          return {
            snapshot: parsed.workbookData,
            warnings: [
              ...parsed.warnings,
              {
                code: 'SERVER_POI_NOTE',
                message: '服务端 POI 解析提示：原生动态透视缓存已转为静态结果格',
              },
            ],
          };
        },
        exportSheet: async (ctx) => {
          if (simulateErrorRef.current) {
            throw new Error(`[${hostKey}] 模拟服务端 POI 导出接口 503 不可用`);
          }
          return ctx.defaultExport();
        },
      };

      univer.registerPlugin(UniverRenderEnginePlugin);
      univer.registerPlugin(UniverFormulaEnginePlugin);
      univer.registerPlugin(UniverUIPlugin, { container: mountNode });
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
      univer.registerPlugin(UniverFindReplacePlugin);
      univer.registerPlugin(UniverSheetsExtPlugin, {
        defaultIoTarget,
        io: sheetIoAdapter,
      });
      univer.registerPlugin(UniverSheetsExtUIPlugin, {
        defaultOpenInspector: true,
        features: { datasetBinding: true, printTemplate: true },
      });

      const univerAPI = FUniver.newAPI(univer) as any;
      const wb = univerAPI.createEnterpriseWorkbook(cloneData(repoRef.current.excel));
      const commandService = univer.__getInjector().get(ICommandService);

      activeSessionRef.current = {
        univer,
        commandService,
        getSnapshot: () => cloneData(wb.save()),
      };

      return () => {
        activeSessionRef.current = null;
        univer.dispose();
        setTimeout(() => mountNode.remove(), 30);
      };
    }

    if (docKind === 'word') {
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
            YudaoDocsUIZhCN
          ),
        },
      });

      const docIoAdapter: IDocIoAdapter = {
        name: `${hostKey}-word-server-adapter`,
        defaultIoTarget,
        serverFormats: { import: ['docx', 'doc'], export: ['docx', 'pdf'] },
        importDoc: async (file) => {
          if (simulateErrorRef.current) {
            throw new Error(`[${hostKey}] 模拟服务端 Word 导入接口 503 不可用`);
          }
          const bytes = new Uint8Array(await file.arrayBuffer());
          const parsed = await parseDocxBytesWithReport(bytes, file.name);
          return {
            snapshot: parsed.documentData,
            warnings: [
              ...parsed.warnings,
              '服务端转换提示：复杂 SmartArt 图示已按标准段落降级保留文本',
            ],
          };
        },
        exportDoc: async (ctx) => {
          if (simulateErrorRef.current) {
            throw new Error(`[${hostKey}] 模拟服务端 Word 导出接口 503 不可用`);
          }
          return ctx.defaultExport();
        },
      };

      univer.registerPlugin(UniverRenderEnginePlugin);
      univer.registerPlugin(UniverUIPlugin, { container: mountNode });
      univer.registerPlugin(UniverDrawingPlugin);
      univer.registerPlugin(UniverDrawingUIPlugin);
      univer.registerPlugin(UniverDocsPlugin);
      univer.registerPlugin(UniverDocsUIPlugin);
      univer.registerPlugin(UniverDocsDrawingPlugin);
      univer.registerPlugin(UniverDocsDrawingUIPlugin);
      univer.registerPlugin(UniverDocsHyperLinkUIPlugin);
      univer.registerPlugin(UniverFindReplacePlugin);
      univer.registerPlugin(UniverDocsExtPlugin, {
        mode: 'design',
        defaultIoTarget,
        io: docIoAdapter,
      });
      univer.registerPlugin(UniverDocsExtUIPlugin, {
        defaultOpenInspector: true,
        features: { sdtControls: true, datasetBinding: true },
      });

      const univerAPI = FUniver.newAPI(univer) as any;
      const seedWord = cloneData(repoRef.current.word);
      normalizeDocDrawingsAndPluginResource(seedWord);
      const doc = univerAPI.createEnterpriseDoc(seedWord, readDocTemplateMetadataFromSnapshot(seedWord));
      const commandService = univer.__getInjector().get(ICommandService);

      activeSessionRef.current = {
        univer,
        commandService,
        getSnapshot: () => {
          const saved = cloneData(doc.save());
          writeDocTemplateMetadataToSnapshot(saved, doc.getTemplateMetadata());
          return saved;
        },
        setWordRowLoop: (listKey, emptyStrategy) => {
          commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
            unitId: doc.getId(),
            tableId: 'tbl-items',
            rowIndex: 1,
            config: {
              listKey,
              repeatHeaderRow: true,
              emptyStrategy,
              emptyPlaceholderText: '暂无签约明细',
            },
          });
        },
      };

      return () => {
        activeSessionRef.current = null;
        univer.dispose();
        setTimeout(() => mountNode.remove(), 30);
      };
    }

    // PDF Workbench
    const univer = new Univer({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(DesignZhCN, UIZhCN, YudaoPdfsUIZhCN),
      },
    });

    const pdfIoAdapter: IPdfIoAdapter = {
      name: `${hostKey}-pdf-server-adapter`,
      defaultIoTarget,
      serverFormats: { import: ['pdf'], export: ['pdf'] },
      importPdf: async (file, ctx) => {
        if (simulateErrorRef.current) {
          throw new Error(`[${hostKey}] 模拟服务端 PDF 导入接口 503 不可用`);
        }
        const res = await ctx.defaultImport(file);
        return {
          ...res,
          warnings: [
            ...(res.warnings ?? []),
            { code: 'SERVER_PDF_CHECK', message: '服务端 PDF 预检通过：已标准化页面框' },
          ],
        };
      },
      exportPdf: async (ctx) => {
        if (simulateErrorRef.current) {
          throw new Error(`[${hostKey}] 模拟服务端 PDF 导出接口 503 不可用`);
        }
        return ctx.defaultExport();
      },
    };

    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverUIPlugin, { container: mountNode });
    univer.registerPlugin(UniverPdfsPlugin, {
      defaultDisplayUnit: 'mm',
      defaultIoTarget,
      io: pdfIoAdapter,
    });
    univer.registerPlugin(UniverPdfsUIPlugin, {
      defaultOpenInspector: true,
      features: { datasetBinding: true, reportWidgets: true, basePdfOverlay: true },
    });

    const univerAPI = FUniver.newAPI(univer) as any;
    const pdf = univerAPI.createPdf(cloneData(repoRef.current.pdf));
    const commandService = univer.__getInjector().get(ICommandService);

    activeSessionRef.current = {
      univer,
      commandService,
      getSnapshot: () => cloneData(pdf.save()),
    };

    return () => {
      activeSessionRef.current = null;
      univer.dispose();
      setTimeout(() => mountNode.remove(), 30);
    };
  }, [hostKey, docKind]);

  // Mount Read-Only Word Viewer when wordPreviewState is active
  useEffect(() => {
    const viewerEl = wordViewerRef.current;
    if (!viewerEl || !wordPreviewState) return;
    const viewerMountNode = document.createElement('div');
    viewerMountNode.style.cssText = 'width:100%;height:100%;';
    viewerEl.appendChild(viewerMountNode);

    const cleanFilled = stripDocEditorChromeForView(cloneData(wordPreviewState.filledSnapshot));
    cleanFilled.id = 'doc-filled-preview-unit';
    normalizeDocDrawingsAndPluginResource(cleanFilled);
    (cleanFilled as any).disabled = true;

    const viewerUniver = new Univer({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(
          DesignZhCN,
          UIZhCN,
          DrawingUIZhCN,
          DocsUIZhCN,
          DocsDrawingUIZhCN,
          YudaoDocsUIZhCN
        ),
      },
    });
    viewerUniver.registerPlugin(UniverRenderEnginePlugin);
    viewerUniver.registerPlugin(UniverUIPlugin, {
      container: viewerMountNode,
      header: false,
      toolbar: false,
      contextMenu: false,
      footer: false,
    } as any);
    viewerUniver.registerPlugin(UniverDrawingPlugin);
    viewerUniver.registerPlugin(UniverDrawingUIPlugin);
    viewerUniver.registerPlugin(UniverDocsPlugin);
    viewerUniver.registerPlugin(UniverDocsUIPlugin, {
      container: viewerMountNode,
      layout: { docContainerConfig: { footer: false } },
    } as any);
    viewerUniver.registerPlugin(UniverDocsDrawingPlugin);
    viewerUniver.registerPlugin(UniverDocsDrawingUIPlugin);
    viewerUniver.registerPlugin(UniverDocsExtPlugin, { mode: 'view' });

    const api = FUniver.newAPI(viewerUniver) as any;
    api.createEnterpriseDoc(cleanFilled);

    return () => {
      viewerUniver.dispose();
      setTimeout(() => viewerMountNode.remove(), 30);
    };
  }, [wordPreviewState]);

  // Expose deterministic test helpers for Playwright E2E acceptance
  useEffect(() => {
    (window as any).__hostAcceptance = {
      getActiveSnapshot: () => activeSessionRef.current?.getSnapshot() ?? null,
      getSharedRepoSnapshot: (kind: DocKind) => cloneData(repoRef.current[kind]),
      setWordRowLoopInActiveDesigner: (
        listKey: string,
        emptyStrategy: 'keep-blank' | 'remove' | 'placeholder'
      ) => activeSessionRef.current?.setWordRowLoop?.(listKey, emptyStrategy),
      buildSampleImportXlsxBytes: async () => {
        const sampleBook: IWorkbookData = {
          id: 'wb-imported-candidate',
          name: '导入候选工作簿',
          appVersion: '1.6.2',
          locale: LocaleType.ZH_CN,
          styles: { boldCell: { bl: 1, bg: { rgb: '#DCFCE7' } } },
          sheetOrder: ['sheet-imp-1', 'sheet-imp-2'],
          sheets: {
            'sheet-imp-1': {
              id: 'sheet-imp-1',
              name: '导入汇总表',
              rowCount: 20,
              columnCount: 10,
              cellData: {
                0: { 0: { v: '已确认导入的新标题', s: 'boldCell' }, 1: { v: 2500 } },
                1: { 0: { v: '合计公式' }, 1: { f: '=SUM(B1:B1)', v: 2500 } },
              },
            } as any,
            'sheet-imp-2': {
              id: 'sheet-imp-2',
              name: '导入附表',
              rowCount: 15,
              columnCount: 8,
              cellData: {
                0: { 0: { v: '第二工作表内容' } },
              },
            } as any,
          },
          resources: [],
        };
        return Array.from(await exportXlsxBytes(sampleBook));
      },
      buildSampleImportDocxBytes: async () => {
        const sampleDoc = buildStructuredDocData({
          id: 'doc-imported-candidate',
          title: '导入候选合同',
          blocks: [
            {
              kind: 'paragraph',
              segments: [{ text: '导入后的新合同正文段落', style: { bl: 1 } }],
            },
          ],
        });
        return Array.from(await exportDocxBytes(sampleDoc));
      },
      buildSampleImportPdfBytes: async () => {
        const samplePdf = createDefaultPdfUnitData({ id: 'pdf-sample', name: '导入底图样本' });
        return Array.from(await exportPdfBytes(samplePdf));
      },
    };
  }, []);

  const handleHostSave = () => {
    const snap = activeSessionRef.current?.getSnapshot();
    if (!snap) return;
    (repoRef.current as any)[docKind] = cloneData(snap);
    setSaveCount((c) => {
      const next = c + 1;
      setLastSavedInfo(`第 ${next} 次落库 · 由 ${hostKey === 'vue3' ? '宿主A(Vue3)' : '宿主B(Vben5)'} 保存 ${docKind.toUpperCase()}`);
      return next;
    });
  };

  const handleOpenWorkbenchImportModal = () => {
    const cmd = activeSessionRef.current?.commandService;
    if (!cmd) return;
    if (docKind === 'excel') cmd.executeCommand(ImportSheetFileOperation.id);
    else if (docKind === 'word') cmd.executeCommand(ImportDocFileOperation.id);
    else cmd.executeCommand(UploadBasePdfOperation.id);
  };

  const handleRunWordFillPreview = async (rowCountMode: 0 | 1 | 3) => {
    const currentWordTemplate =
      docKind === 'word' && activeSessionRef.current
        ? (activeSessionRef.current.getSnapshot() as IDocumentData)
        : cloneData(repoRef.current.word);
    const filled = fillDatasetIntoDocSnapshot(currentWordTemplate, SAMPLE_FILL_RECORDS[rowCountMode]);
    const tables = listDocTables(filled);
    const rowSummary = tables[0]
      ? `表行数=${tables[0].rows.length} | 首行跨页表头=${
          filled.tableSource?.[tables[0].tableId]?.tableRows?.[0]?.repeatHeaderRow === 1 ? '是' : '否'
        } | 明细文本=${tables[0].rows
          .slice(1)
          .map((r) => r.cellTexts.map((t) => t.trim()).join('/'))
          .join(' ; ')}`
      : '无表格';
    setWordPreviewState({
      rowCountMode,
      filledSnapshot: filled,
      docxSummary: `只读预览已就绪（${rowSummary}）`,
    });
  };

  const handleExportFilledWordDocx = async () => {
    if (!wordPreviewState) return;
    // Encode the ALREADY-FILLED snapshot directly without passing dataset again!
    const bytes = await exportDocxBytes(wordPreviewState.filledSnapshot);
    const decoded = await parseDocxBytesWithReport(bytes, 'filled-output.docx');
    const decodedTables = listDocTables(decoded.documentData);
    setWordPreviewState((prev) =>
      prev
        ? {
            ...prev,
            docxSummary: `浏览器直出 DOCX 成功：${bytes.byteLength} 字节 | 解码复核表行数=${
              decodedTables[0]?.rows.length ?? 0
            }`,
          }
        : null
    );
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', width: '100%', height: '100%', background: '#f8fafc' }}>
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 10,
          padding: '6px 12px',
          background: '#ffffff',
          borderBottom: '1px solid #e2e8f0',
          fontSize: 12,
          flexWrap: 'wrap',
          position: 'relative',
          zIndex: 20000,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <strong style={{ color: '#0f172a' }}>双宿主统一导入导出 & Word 协议验收台</strong>
          <div style={{ display: 'inline-flex', border: '1px solid #cbd5e1', borderRadius: 6, overflow: 'hidden' }}>
            <button
              type="button"
              data-testid="switch-host-vue3"
              onClick={() => setHostKey('vue3')}
              style={{
                padding: '4px 10px',
                border: 'none',
                cursor: 'pointer',
                background: hostKey === 'vue3' ? '#2563eb' : '#f8fafc',
                color: hostKey === 'vue3' ? '#fff' : '#334155',
                fontWeight: 600,
              }}
            >
              宿主A：Vue3 (默认服务端)
            </button>
            <button
              type="button"
              data-testid="switch-host-vben"
              onClick={() => setHostKey('vben')}
              style={{
                padding: '4px 10px',
                border: 'none',
                borderLeft: '1px solid #cbd5e1',
                cursor: 'pointer',
                background: hostKey === 'vben' ? '#059669' : '#f8fafc',
                color: hostKey === 'vben' ? '#fff' : '#334155',
                fontWeight: 600,
              }}
            >
              宿主B：Vben5 (默认浏览器)
            </button>
          </div>

          <div style={{ display: 'inline-flex', border: '1px solid #cbd5e1', borderRadius: 6, overflow: 'hidden' }}>
            {(['excel', 'word', 'pdf'] as DocKind[]).map((kind) => (
              <button
                key={kind}
                type="button"
                data-testid={`switch-doc-${kind}`}
                onClick={() => setDocKind(kind)}
                style={{
                  padding: '4px 10px',
                  border: 'none',
                  borderLeft: kind === 'excel' ? 'none' : '1px solid #cbd5e1',
                  cursor: 'pointer',
                  background: docKind === kind ? '#1e293b' : '#ffffff',
                  color: docKind === kind ? '#ffffff' : '#334155',
                }}
              >
                {kind.toUpperCase()} 工作台
              </button>
            ))}
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <label style={{ display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer', color: '#b91c1c' }}>
            <input
              type="checkbox"
              data-testid="host-simulate-server-error"
              checked={simulateServerError}
              onChange={(e) => setSimulateServerError(e.target.checked)}
            />
            <span>模拟服务端接口故障</span>
          </label>

          <button
            type="button"
            data-testid="host-open-import-modal"
            onClick={handleOpenWorkbenchImportModal}
            style={{
              padding: '4px 10px',
              borderRadius: 5,
              border: '1px solid #94a3b8',
              background: '#f1f5f9',
              cursor: 'pointer',
            }}
          >
            打开工作台导入/导出
          </button>

          <button
            type="button"
            data-testid="host-save-btn"
            onClick={handleHostSave}
            style={{
              padding: '4px 10px',
              borderRadius: 5,
              border: '1px solid #1d4ed8',
              background: '#2563eb',
              color: '#ffffff',
              cursor: 'pointer',
              fontWeight: 600,
            }}
          >
            宿主保存模板
          </button>

          <span
            data-testid="host-save-count"
            style={{
              padding: '2px 8px',
              borderRadius: 4,
              background: '#eef2ff',
              color: '#1e40af',
              fontWeight: 600,
            }}
          >
            落库次数: {saveCount}
          </span>
          <span data-testid="host-last-saved-by" style={{ color: '#64748b' }}>
            {lastSavedInfo}
          </span>
        </div>
      </div>

      {docKind === 'word' && (
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 8,
            padding: '5px 12px',
            background: '#f0fdf4',
            borderBottom: '1px solid #bbf7d0',
            fontSize: 12,
            flexWrap: 'wrap',
          }}
        >
          <span style={{ fontWeight: 600, color: '#166534' }}>Word 模板填充只读预览与直出 DOCX：</span>
          <button type="button" data-testid="word-fill-preview-0" onClick={() => handleRunWordFillPreview(0)}>
            填充 0 行明细预览
          </button>
          <button type="button" data-testid="word-fill-preview-1" onClick={() => handleRunWordFillPreview(1)}>
            填充 1 行明细预览
          </button>
          <button type="button" data-testid="word-fill-preview-3" onClick={() => handleRunWordFillPreview(3)}>
            填充 3 行明细预览
          </button>
          {wordPreviewState && (
            <>
              <button
                type="button"
                data-testid="word-export-filled-docx"
                onClick={handleExportFilledWordDocx}
                style={{ fontWeight: 600, color: '#1d4ed8' }}
              >
                用同一份已填充快照导出 DOCX
              </button>
              <button type="button" data-testid="word-close-preview" onClick={() => setWordPreviewState(null)}>
                关闭只读预览
              </button>
              <span data-testid="word-exported-docx-summary" style={{ color: '#15803d' }}>
                {wordPreviewState.docxSummary}
              </span>
            </>
          )}
        </div>
      )}

      <div style={{ display: 'flex', flex: 1, minHeight: 0, width: '100%' }}>
        <div
          ref={canvasRef}
          data-testid="host-workbench-canvas"
          style={{ flex: 1, height: '100%', minWidth: 0, position: 'relative', background: '#ffffff' }}
        />
        {docKind === 'word' && wordPreviewState && (
          <div
            data-testid="word-readonly-viewer-panel"
            style={{
              width: '42%',
              height: '100%',
              borderLeft: '2px solid #cbd5e1',
              display: 'flex',
              flexDirection: 'column',
              background: '#ffffff',
            }}
          >
            <div style={{ padding: '6px 10px', background: '#f8fafc', borderBottom: '1px solid #e2e8f0', fontSize: 12 }}>
              <strong>只读查看器（渲染后端已填充快照 · mode="view"）</strong>
            </div>
            <div ref={wordViewerRef} style={{ flex: 1, minHeight: 0, position: 'relative' }} />
          </div>
        )}
      </div>
    </div>
  );
};

export function bootstrapHostAcceptanceDemo(container: HTMLElement): void {
  createRoot(container).render(<HostAcceptanceApp />);
}
