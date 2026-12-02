import {
  BorderStyleTypes,
  CellValueType,
  type IWorkbookData,
  LocaleType,
} from '@univerjs/core';
import type { ISheetTemplateMetadata } from '@yudaocode/univer-sheets';

const THIN_BORDER = {
  s: BorderStyleTypes.THIN,
  cl: { rgb: '#e3e5ea' },
};

const ALL_BORDERS = {
  t: THIN_BORDER,
  b: THIN_BORDER,
  l: THIN_BORDER,
  r: THIN_BORDER,
};

export const PURE_WORKBOOK_UNIT: Partial<IWorkbookData> = {
  id: 'wb-pure-budget',
  name: '年度研发预算汇总表',
  appVersion: '0.2.0',
  locale: LocaleType.ZH_CN,
  styles: {
    sTitle: { fs: 15, bl: 1, ht: 2, cl: { rgb: '#1b1c1f' } },
    sHead: { fs: 10.5, bl: 1, ht: 2, bg: { rgb: '#f9fafb' }, cl: { rgb: '#1b1c1f' }, bd: ALL_BORDERS },
    sCell: { fs: 10.5, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sNum: { fs: 10.5, ht: 3, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sTotal: { fs: 10.5, bl: 1, bg: { rgb: '#f3f5ff' }, cl: { rgb: '#2c53f1' }, bd: ALL_BORDERS },
  },
  sheetOrder: ['sheet-budget'],
  sheets: {
    'sheet-budget': {
      id: 'sheet-budget',
      name: '预算明细',
      rowCount: 40,
      columnCount: 15,
      columnData: {
        0: { w: 140 },
        1: { w: 180 },
        2: { w: 120 },
        3: { w: 120 },
        4: { w: 135 },
      },
      rowData: {
        0: { h: 38 },
        2: { h: 30 },
      },
      mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 4 }],
      cellData: {
        0: {
          0: { v: '2026 年度产研中心预算汇总表（含官方数据验证 · 条件格式 · 筛选排序）', s: 'sTitle' },
        },
        2: {
          0: { v: '部门模块', s: 'sHead' },
          1: { v: '重点投入方向', s: 'sHead' },
          2: { v: '上半年预算(万)', s: 'sHead' },
          3: { v: '下半年预算(万)', s: 'sHead' },
          4: { v: '全年合计(万)', s: 'sHead' },
        },
        3: {
          0: { v: '基础架构组', s: 'sCell' },
          1: { v: '微服务治理与云原生底座', s: 'sCell' },
          2: { v: 120, t: CellValueType.NUMBER, s: 'sNum' },
          3: { v: 135, t: CellValueType.NUMBER, s: 'sNum' },
          4: { f: '=C4+D4', v: 255, t: CellValueType.NUMBER, s: 'sNum' },
        },
        4: {
          0: { v: '智能文档组', s: 'sCell' },
          1: { v: 'PDF / Word / Excel 套件自研', s: 'sCell' },
          2: { v: 95, t: CellValueType.NUMBER, s: 'sNum' },
          3: { v: 110, t: CellValueType.NUMBER, s: 'sNum' },
          4: { f: '=C5+D5', v: 205, t: CellValueType.NUMBER, s: 'sNum' },
        },
        5: {
          0: { v: '数据平台组', s: 'sCell' },
          1: { v: '实时数仓与经营分析报表', s: 'sCell' },
          2: { v: 80, t: CellValueType.NUMBER, s: 'sNum' },
          3: { v: 90, t: CellValueType.NUMBER, s: 'sNum' },
          4: { f: '=C6+D6', v: 170, t: CellValueType.NUMBER, s: 'sNum' },
        },
        6: {
          0: { v: '预算总计', s: 'sTotal' },
          1: { v: '', s: 'sTotal' },
          2: { f: '=SUM(C4:C6)', v: 295, t: CellValueType.NUMBER, s: 'sTotal' },
          3: { f: '=SUM(D4:D6)', v: 335, t: CellValueType.NUMBER, s: 'sTotal' },
          4: { f: '=SUM(E4:E6)', v: 630, t: CellValueType.NUMBER, s: 'sTotal' },
        },
      },
    },
  },
};

export const REPORT_TEMPLATE_WORKBOOK_UNIT: Partial<IWorkbookData> = {
  id: 'wb-inbound-report',
  name: '采购入库与财务结算报表',
  appVersion: '0.2.0',
  locale: LocaleType.ZH_CN,
  styles: {
    sTitle: { fs: 15.5, bl: 1, ht: 2, cl: { rgb: '#1b1c1f' } },
    sMetaLabel: { fs: 10, bl: 1, cl: { rgb: '#4e5565' } },
    sMetaVal: { fs: 10, cl: { rgb: '#1b1c1f' } },
    sDiag: {
      fs: 10,
      bl: 1,
      bg: { rgb: '#f9fafb' },
      cl: { rgb: '#1b1c1f' },
      bd: ALL_BORDERS,
    },
    sHead: {
      fs: 10.5,
      bl: 1,
      ht: 2,
      bg: { rgb: '#f9fafb' },
      cl: { rgb: '#1b1c1f' },
      bd: ALL_BORDERS,
    },
    sListText: { fs: 10, bg: { rgb: '#ffffff' }, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sListCenter: { fs: 10, ht: 2, bg: { rgb: '#ffffff' }, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sListNum: { fs: 10, ht: 3, bg: { rgb: '#ffffff' }, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sSumLabel: { fs: 10.5, bl: 1, ht: 3, bg: { rgb: '#f9fafb' }, cl: { rgb: '#31363f' }, bd: ALL_BORDERS },
    sSumVal: { fs: 11, bl: 1, ht: 3, bg: { rgb: '#f3f5ff' }, cl: { rgb: '#2c53f1' }, bd: ALL_BORDERS },
    sFillVal: { fs: 10, bg: { rgb: '#f3f5ff' }, cl: { rgb: '#2c53f1' }, bd: ALL_BORDERS },
    sFoot: { fs: 10, cl: { rgb: '#4e5565' } },
  },
  sheetOrder: ['sheet-inbound'],
  sheets: {
    'sheet-inbound': {
      id: 'sheet-inbound',
      name: '采购入库结算单',
      rowCount: 45,
      columnCount: 14,
      columnData: {
        0: { w: 86 },
        1: { w: 106 },
        2: { w: 184 },
        3: { w: 72 },
        4: { w: 92 },
        5: { w: 108 },
        6: { w: 94 },
      },
      rowData: {
        0: { h: 38 },
        1: { h: 42 },
        2: { h: 26 },
        4: { h: 36 },
        5: { h: 30 },
        6: { h: 30 },
        7: { h: 28 },
        9: { h: 28 },
      },
      mergeData: [
        { startRow: 0, endRow: 0, startColumn: 0, endColumn: 6 },
        { startRow: 1, endRow: 1, startColumn: 1, endColumn: 2 },
        { startRow: 2, endRow: 2, startColumn: 1, endColumn: 2 },
        { startRow: 6, endRow: 6, startColumn: 0, endColumn: 4 },
        { startRow: 7, endRow: 7, startColumn: 0, endColumn: 4 },
        { startRow: 7, endRow: 7, startColumn: 5, endColumn: 6 },
      ],
      cellData: {
        0: {
          0: { v: '企业采购入库与财务结算单（斜线表头 · 分组合并 · 迷你图 · 图表联动 · 在线填报）', s: 'sTitle' },
        },
        1: {
          0: { v: '入库单号：', s: 'sMetaLabel' },
          1: { v: '${order.no}', s: 'sMetaVal' },
          3: { v: '入库日期：', s: 'sMetaLabel' },
          4: { v: '${order.date}', s: 'sMetaVal' },
          5: { v: '单据二维码：', s: 'sMetaLabel' },
          6: {
            v: '${order.no}',
            s: 'sListCenter',
            custom: { yudaoMeta: { renderType: 'qrcode' } },
          },
        },
        2: {
          0: { v: '供应商：', s: 'sMetaLabel' },
          1: { v: '${supplier.name}', s: 'sMetaVal' },
          3: { v: '收货仓库：', s: 'sMetaLabel' },
          4: { v: '${order.warehouse}', s: 'sMetaVal' },
        },
        4: {
          0: {
            v: '',
            s: 'sDiag',
            custom: {
              yudaoMeta: {
                diagonal: { type: 'single', text: '品类|采购指标' },
              },
            },
          },
          1: { v: '物料编码', s: 'sHead' },
          2: { v: '物料名称与规格', s: 'sHead' },
          3: { v: '数量', s: 'sHead' },
          4: { v: '含税单价', s: 'sHead' },
          5: { v: '行小计(公式)', s: 'sHead' },
          6: { v: '价格走势迷你图', s: 'sHead' },
        },
        5: {
          0: {
            v: '${#items.category}',
            s: 'sListCenter',
            custom: {
              group: true,
              yudaoMeta: { expand: 'v', group: true },
            },
          },
          1: {
            v: '${#items.sku}',
            s: 'sListText',
            custom: {
              yudaoMeta: {
                drillDown: { mode: 'chart', target: 'chart-inbound' },
              },
            },
          },
          2: { v: '${#items.name}', s: 'sListText' },
          3: { v: '${#items.qty}', s: 'sListNum' },
          4: { v: '${#items.price}', s: 'sListNum' },
          5: { f: '=D6*E6', v: 0, t: CellValueType.NUMBER, s: 'sListNum' },
          6: {
            v: '',
            s: 'sListCenter',
            custom: {
              yudaoMeta: {
                sparkline: { type: 'bar', dataRange: 'D6:F6', color: '#466af7' },
              },
            },
          },
        },
        6: {
          0: { v: '入库含税总金额（展开后 SUM 区间自动重写）：', s: 'sSumLabel' },
          1: { s: 'sSumLabel' },
          2: { s: 'sSumLabel' },
          3: { s: 'sSumLabel' },
          4: { s: 'sSumLabel' },
          5: { f: '=SUM(F6:F6)', v: 0, t: CellValueType.NUMBER, s: 'sSumVal' },
          6: { v: '', s: 'sSumVal' },
        },
        7: {
          0: { v: '人民币财务大写金额（=CNMONEY 自动转换）：', s: 'sSumLabel' },
          1: { s: 'sSumLabel' },
          2: { s: 'sSumLabel' },
          3: { s: 'sSumLabel' },
          4: { s: 'sSumLabel' },
          5: { f: '=CNMONEY(F7)', v: '零元整', t: CellValueType.STRING, s: 'sSumVal' },
          6: { s: 'sSumVal' },
        },
        9: {
          0: { v: '制单人：', s: 'sFoot' },
          1: { v: '${order.operator}', s: 'sMetaVal' },
          3: { v: '验收填报意见：', s: 'sFoot' },
          4: {
            v: '外观完好，准予入库',
            s: 'sFillVal',
            custom: {
              yudaoMeta: {
                fillConfig: {
                  editable: true,
                  fieldKey: 'auditRemark',
                  widget: 'text',
                  required: true,
                },
              },
            },
          },
        },
      },
    },
  },
};

export const SAMPLE_WORKBOOK_METADATA: ISheetTemplateMetadata = {
  printConfig: {
    paperOrientation: 'A4_LANDSCAPE',
    repeatHeaderRow: 5,
    showGridlines: false,
    headerTitle: '芋道 ERP · 采购入库财务联',
    showPageFooter: true,
    watermarkText: '芋道企业报表 · 严禁外传',
  },
  charts: [
    {
      id: 'chart-inbound',
      sheetId: 'sheet-inbound',
      title: '物料采购金额对比（随列表展开联动）',
      chartType: 'bar',
      categoryRange: 'B6:B6',
      valueRange: 'F6:F6',
      left: 24,
      top: 356,
      width: 340,
      height: 172,
    },
  ],
  datasets: [
    {
      id: 'ds-order',
      name: '单据表头信息 (order / supplier)',
      fields: [
        { key: 'order.no', label: '入库单号' },
        { key: 'order.date', label: '入库日期' },
        { key: 'order.warehouse', label: '收货仓库' },
        { key: 'supplier.name', label: '供应商名称' },
        { key: 'order.operator', label: '制单人' },
        { key: 'order.auditor', label: '财务复核人' },
      ],
    },
    {
      id: 'ds-items',
      name: '入库物料明细 (#items 列表下推)',
      isList: true,
      fields: [
        { key: '#items._index', label: '自动行序号', isListField: true },
        { key: '#items.category', label: '物料大类(分组合并)', isListField: true },
        { key: '#items.sku', label: '物料编码(点击钻取)', isListField: true },
        { key: '#items.name', label: '物料名称与规格', isListField: true },
        { key: '#items.qty', label: '入库数量', isListField: true },
        { key: '#items.price', label: '含税单价', isListField: true },
      ],
    },
  ],
  sampleData: {
    order: {
      no: 'RK-20261130-056',
      date: '2026-11-30',
      warehouse: '上海张江智能中心仓',
      operator: '陈晓峰',
      auditor: '林会计',
    },
    supplier: {
      name: '苏州精密智造科技股份有限公司',
    },
    items: [
      { category: '算力硬件', sku: 'HW-SRV-801', name: '信创双路服务器 (64C/256G)', qty: 4, price: 28500 },
      { category: '算力硬件', sku: 'HW-GPU-409', name: '推理加速卡模组 (64GB)', qty: 2, price: 19800 },
      { category: '网络安防', sku: 'NET-SW-48G', name: '万兆核心光纤交换机', qty: 2, price: 12600 },
      { category: '网络安防', sku: 'SEC-FW-200', name: '企业级应用防火墙', qty: 1, price: 36800 },
    ],
  },
};
