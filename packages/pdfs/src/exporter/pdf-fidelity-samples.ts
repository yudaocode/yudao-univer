import { Tools } from '@univerjs/core';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfPageElement,
  type IPdfShapeElement,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfUnitData,
  PDF_PAGE_PRESETS,
  PdfElementType,
} from '../types/pdf-data';

export interface IPdfBrowserFidelitySampleSet {
  /** S1: CJK short text, Western labels, fullwidth punctuation, mixed CJK/Latin */
  s1ShortCjk: IPdfUnitData;
  /** S2: Long CJK + Western word text boxes across left/center/right & top/middle/bottom + shrink */
  s2LongTextBox: IPdfUnitData;
  /** S3: Single-page 5-column (1:2:1:1:1) table with number/currency/percent, zebra stripes, custom header/body styles */
  s3SinglePageTable: IPdfUnitData;
  /** S4: Narrow-column cell overflow (long CJK, overlong English word, multi-line text) for T4/T5 clipping & T6 shrink */
  s4CellOverflow: IPdfUnitData;
  /** S5: Multi-page table (2.5x single-page row capacity = 35 rows) with elements above & below */
  s5MultiPageTable: IPdfUnitData;
  /** S6: Missing glyphs ('龘' U+9F98 & '🚀' U+1F680) for F3-F5 error/warning diagnostics */
  s6MissingGlyphs: IPdfUnitData;
  /** S7: Same content as S1 rendered with no font supplied (preserves default 'raster-hd') */
  s7DefaultNoFont: IPdfUnitData;
}

function buildA4Snapshot(
  id: string,
  name: string,
  elements: IPdfPageElement[],
  margins: [number, number, number, number] = [40, 40, 40, 40]
): IPdfUnitData {
  const base = createDefaultPdfUnitData({ id, name });
  const pageId = 'page-1';
  const map: Record<string, IPdfPageElement> = {};
  const order: string[] = [];
  for (const el of elements) {
    map[el.id] = el;
    order.push(el.id);
  }
  return {
    ...base,
    id,
    name,
    document: {
      pageSize: { ...PDF_PAGE_PRESETS.A4 },
      margins,
      pages: {
        [pageId]: {
          id: pageId,
          title: 'Page 1',
          pageSize: { ...PDF_PAGE_PRESETS.A4 },
          backgroundColor: '#ffffff',
        },
      },
      pageOrder: [pageId],
    },
    editState: {
      ...base.editState,
      elementsByPage: { [pageId]: map },
      elementOrderByPage: { [pageId]: order },
    },
  };
}

/**
 * Creates the 7 canonical host-neutral filled `IPdfUnitData` samples (`S1`–`S7`)
 * for verifying browser PDF preview & export fidelity without external dataset binding.
 */
export function createPdfBrowserFidelitySamples(): IPdfBrowserFidelitySampleSet {
  // S1: CJK short text + fullwidth punctuation + mixed CJK/Latin + bold title
  const s1Elements: IPdfPageElement[] = [
    {
      id: 's1-banner',
      type: PdfElementType.SHAPE,
      shapeType: 'rect',
      fillColor: '#1e293b',
      strokeWidth: 0,
      transform: { left: 40, top: 40, width: 515.28, height: 42 },
    } as IPdfShapeElement,
    {
      id: 's1-title',
      type: PdfElementType.TEXT,
      content: 'Monthly Report · 月度经营简报（2026）',
      transform: { left: 52, top: 47, width: 490, height: 28 },
      style: {
        fontSize: 15,
        fontWeight: 'bold',
        color: '#ffffff',
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
    {
      id: 's1-subtitle',
      type: PdfElementType.TEXT,
      content: 'Vector Subset Font & ToUnicode Verification Sample',
      transform: { left: 40, top: 92, width: 515.28, height: 22 },
      style: { fontSize: 10.5, italic: true, color: '#475569' },
    } as IPdfTextElement,
    {
      id: 's1-lbl-period',
      type: PdfElementType.TEXT,
      content: 'Report Period:',
      transform: { left: 40, top: 130, width: 130, height: 26 },
      style: { fontSize: 11, fontWeight: 'bold', color: '#334155', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's1-val-period',
      type: PdfElementType.TEXT,
      content: '一月（2026Q1）',
      transform: { left: 178, top: 130, width: 377.28, height: 26 },
      style: {
        fontSize: 11,
        color: '#0f172a',
        backgroundColor: '#f8fafc',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        padding: 5,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
    {
      id: 's1-lbl-region',
      type: PdfElementType.TEXT,
      content: 'Service Region:',
      transform: { left: 40, top: 168, width: 130, height: 26 },
      style: { fontSize: 11, fontWeight: 'bold', color: '#334155', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's1-val-region',
      type: PdfElementType.TEXT,
      content: '华东·上海浦东张江高科技园区',
      transform: { left: 178, top: 168, width: 377.28, height: 26 },
      style: {
        fontSize: 11,
        color: '#0f172a',
        backgroundColor: '#f8fafc',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        padding: 5,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
    {
      id: 's1-lbl-status',
      type: PdfElementType.TEXT,
      content: 'Audit Status:',
      transform: { left: 40, top: 206, width: 130, height: 26 },
      style: { fontSize: 11, fontWeight: 'bold', color: '#334155', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's1-val-status',
      type: PdfElementType.TEXT,
      content: '已核验：专票通过！【批次 A-108】',
      transform: { left: 178, top: 206, width: 377.28, height: 26 },
      style: {
        fontSize: 11,
        fontWeight: 'bold',
        color: '#0f766e',
        backgroundColor: '#f0fdfa',
        borderColor: '#99f6e4',
        borderWidth: 1,
        padding: 5,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
    {
      id: 's1-lbl-summary',
      type: PdfElementType.TEXT,
      content: 'Summary Note:',
      transform: { left: 40, top: 244, width: 130, height: 26 },
      style: { fontSize: 11, fontWeight: 'bold', color: '#334155', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's1-val-summary',
      type: PdfElementType.TEXT,
      content: '核心模块 Controller-V2 完成度 98.5％；次日达正常，“零差错”交付。',
      transform: { left: 178, top: 244, width: 377.28, height: 26 },
      style: {
        fontSize: 11,
        color: '#0f172a',
        backgroundColor: '#f8fafc',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        padding: 5,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
  ];
  const s1ShortCjk = buildA4Snapshot('s1-cjk-short', 'S1 中文短文本与中西混排', s1Elements);

  // S2: Long text boxes covering multi-paragraph CJK + long English words, 3x3 alignments, clipping & autoFit shrink
  const s2LongTextBox = buildA4Snapshot('s2-cjk-long-textbox', 'S2 中文长文本框对齐与裁切', [
    {
      id: 's2-title',
      type: PdfElementType.TEXT,
      content: 'S2 多段混排长文本框（左/中/右 × 上/中/下对齐、超长西文断行与溢出裁切）',
      transform: { left: 40, top: 40, width: 515.28, height: 28 },
      style: { fontSize: 13, fontWeight: 'bold', color: '#0f172a', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's2-left-top-clip',
      type: PdfElementType.TEXT,
      content:
        '左对齐·顶部示例：上海浦东张江高科技园区工业传感器模块已完成年度核验。\nEnglish words wrap cleanly while SupercalifragilisticexpialidociousControllerModule2026 breaks by character.\n第三段：超出固定高度的第四行与第五行将在框内严格裁切，绝不向下方元素溢出。\n第四段：本行位于框底裁切边界之外。',
      overflow: 'clip',
      transform: { left: 40, top: 82, width: 515.28, height: 74 },
      style: {
        fontSize: 10.5,
        lineHeight: 1.45,
        textAlign: 'left',
        verticalAlign: 'top',
        color: '#0f172a',
        backgroundColor: '#f8fafc',
        borderColor: '#94a3b8',
        borderWidth: 1,
        padding: 6,
      },
    } as IPdfTextElement,
    {
      id: 's2-center-middle',
      type: PdfElementType.TEXT,
      content: '居中·垂直居中示例（Center / Middle）\n华东华南华北三区合计通过率 99.2％，单据状态正常。',
      transform: { left: 40, top: 174, width: 250, height: 86 },
      style: {
        fontSize: 10.5,
        lineHeight: 1.45,
        textAlign: 'center',
        verticalAlign: 'middle',
        color: '#1e293b',
        backgroundColor: '#eff6ff',
        borderColor: '#93c5fd',
        borderWidth: 1,
        padding: 6,
      },
    } as IPdfTextElement,
    {
      id: 's2-right-bottom',
      type: PdfElementType.TEXT,
      content: '右对齐·底部示例（Right / Bottom）\n财务专用章 ｜ 仓库签章\n2026-01-31',
      transform: { left: 305.28, top: 174, width: 250, height: 86 },
      style: {
        fontSize: 10.5,
        lineHeight: 1.4,
        textAlign: 'right',
        verticalAlign: 'bottom',
        color: '#0f766e',
        backgroundColor: '#f0fdfa',
        borderColor: '#5eead4',
        borderWidth: 1,
        padding: 6,
      },
    } as IPdfTextElement,
    {
      id: 's2-autofit-shrink',
      type: PdfElementType.TEXT,
      content:
        '缩小字号自适应示例（autoFitFontSize）：当长文本超出紧凑高度时自动缩小字号至不低于最小字号，完整保留华东张江园区精密控制器组件验收说明与 Batch-2026-Q1 编号。',
      overflow: 'shrink',
      autoFitFontSize: true,
      minFontSize: 7,
      transform: { left: 40, top: 278, width: 515.28, height: 42 },
      style: {
        fontSize: 12,
        lineHeight: 1.35,
        textAlign: 'left',
        verticalAlign: 'middle',
        color: '#334155',
        backgroundColor: '#fefce8',
        borderColor: '#fde047',
        borderWidth: 1,
        padding: 5,
      },
    } as IPdfTextElement,
  ]);

  // S3: Single-page 5-column (1:2:1:1:1) table with number, currency, percent, zebra stripes, custom header/body styles
  const s3SinglePageTable = buildA4Snapshot('s3-single-page-table', 'S3 单页五列比例与格式表格', [
    {
      id: 's3-title',
      type: PdfElementType.TEXT,
      content: 'S3 采购出库核验单页明细表（列宽比例 1:2:1:1:1 · 数值/货币/百分比）',
      transform: { left: 40, top: 40, width: 515.28, height: 28 },
      style: { fontSize: 13.5, fontWeight: 'bold', color: '#0f172a', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's3-table',
      type: PdfElementType.TABLE,
      transform: { left: 40, top: 82, width: 515.28, height: 196 },
      headerHeight: 28,
      rowHeight: 24,
      borderColor: '#cbd5e1',
      borderWidth: 0.8,
      zebraStripeColor: '#f1f5f9',
      headerStyle: {
        fontSize: 10,
        fontWeight: 'bold',
        color: '#ffffff',
        backgroundColor: '#1e293b',
        padding: 5,
      },
      bodyStyle: {
        fontSize: 9.5,
        color: '#0f172a',
        padding: 5,
      },
      columns: [
        { id: 'c1', header: '序号', field: 'seq', widthRatio: 1, align: 'center', format: 'text' },
        { id: 'c2', header: '商品规格说明', field: 'spec', widthRatio: 2, align: 'left', format: 'text' },
        { id: 'c3', header: '数量', field: 'qty', widthRatio: 1, align: 'right', format: 'number', decimals: 0 },
        {
          id: 'c4',
          header: '单价',
          field: 'price',
          widthRatio: 1,
          align: 'right',
          format: 'currency',
          currencySymbol: '¥',
          decimals: 2,
        },
        { id: 'c5', header: '完成度', field: 'rate', widthRatio: 1, align: 'right', format: 'percent', decimals: 1 },
      ],
      rows: [
        ['A-01', '工业传感器模块（华东标准版）', '1200', '358.5', '0.985'],
        ['A-02', '精密控制器组件 Controller-V2', '450', '1280', '1'],
        ['A-03', '张江园区次日达保价运输包', '3200', '45.25', '0.962'],
        ['A-04', '华南深圳陆运专票核验批次', '860', '512.8', '0.894'],
        ['A-05', '华北北京仓库签章追溯码套装', '1540', '96', '0.998'],
        ['A-06', '年度合计备品模块（内部资料）', '300', '2150.4', '0.95'],
      ],
    } as IPdfTableElement,
  ]);

  // S4: Narrow-column cell overflow (T4 wrapping + T5 strict cell clipping + optional T6 autoFitFontSize)
  const overflowRows: string[][] = [
    [
      '上海浦东张江高科技园区工业传感器精密控制器组件核验通过明细超出裁切不外溢',
      'SupercalifragilisticexpialidociousControllerModule2026OverflowCheck',
      '第一行：已核验\n第二行：待审说明\n第三行：超出裁切不外溢',
      '正常邻格 A1',
    ],
    [
      '北京深圳杭州三地仓库签章与顺丰电子面单三联采购出库套打模板长文本核验',
      'ElectroencephalographicallyCalibratedSensorBatch99887766',
      '首行正常显示\n次行超出固定行高裁切',
      '正常邻格 A2',
    ],
  ];

  const s4CellOverflow = buildA4Snapshot('s4-cell-overflow', 'S4 窄列单元格断行裁切与自适应字号', [
    {
      id: 's4-title-clip',
      type: PdfElementType.TEXT,
      content: 'S4-A 默认固定行高（24pt）窄列溢出严格裁切（T4 断行 + T5 单元格内裁切，不侵入邻格）',
      transform: { left: 40, top: 40, width: 515.28, height: 24 },
      style: { fontSize: 11.5, fontWeight: 'bold', color: '#0f172a', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's4-table-clip',
      type: PdfElementType.TABLE,
      transform: { left: 40, top: 72, width: 515.28, height: 84 },
      headerHeight: 26,
      rowHeight: 24,
      borderColor: '#94a3b8',
      borderWidth: 0.8,
      zebraStripeColor: '#f8fafc',
      headerStyle: {
        fontSize: 9.5,
        fontWeight: 'bold',
        color: '#ffffff',
        backgroundColor: '#334155',
        padding: 4,
      },
      bodyStyle: {
        fontSize: 9.5,
        color: '#0f172a',
        padding: 4,
      },
      columns: [
        { id: 'o1', header: '窄列长中文', field: 'cjk', widthRatio: 1, align: 'left' },
        { id: 'o2', header: '窄列超长西文', field: 'latin', widthRatio: 1, align: 'left' },
        { id: 'o3', header: '窄列多行文本', field: 'multi', widthRatio: 1, align: 'left' },
        { id: 'o4', header: '对照邻格', field: 'neighbor', widthRatio: 1, align: 'center' },
      ],
      rows: overflowRows,
    } as IPdfTableElement,
    {
      id: 's4-title-autofit',
      type: PdfElementType.TEXT,
      content: 'S4-B 开启表格单元格缩小字号（T6 autoFitFontSize: true, minFontSize: 6.5）',
      transform: { left: 40, top: 180, width: 515.28, height: 24 },
      style: { fontSize: 11.5, fontWeight: 'bold', color: '#0f766e', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's4-table-autofit',
      type: PdfElementType.TABLE,
      transform: { left: 40, top: 212, width: 515.28, height: 84 },
      headerHeight: 26,
      rowHeight: 24,
      autoFitFontSize: true,
      minFontSize: 6.5,
      borderColor: '#94a3b8',
      borderWidth: 0.8,
      zebraStripeColor: '#f0fdfa',
      headerStyle: {
        fontSize: 9.5,
        fontWeight: 'bold',
        color: '#ffffff',
        backgroundColor: '#0f766e',
        padding: 4,
      },
      bodyStyle: {
        fontSize: 9.5,
        color: '#0f172a',
        padding: 4,
      },
      columns: [
        { id: 'a1', header: '窄列长中文', field: 'cjk', widthRatio: 1, align: 'left' },
        { id: 'a2', header: '窄列超长西文', field: 'latin', widthRatio: 1, align: 'left' },
        { id: 'a3', header: '窄列多行文本', field: 'multi', widthRatio: 1, align: 'left' },
        { id: 'a4', header: '对照邻格', field: 'neighbor', widthRatio: 1, align: 'center' },
      ],
      rows: overflowRows,
    } as IPdfTableElement,
  ]);

  // S5: Multi-page table (single-page capacity = floor((362 - 26) / 24) = 14 rows; 2.5x = 35 rows)
  // Includes elements ABOVE the table and trailing sign-off elements BELOW the table.
  const s5Rows: string[][] = Array.from({ length: 35 }, (_, idx) => {
    const seq = String(idx + 1).padStart(2, '0');
    const region = idx % 3 === 0 ? '华东上海园区' : idx % 3 === 1 ? '华南深圳园区' : '华北北京园区';
    const item = idx % 2 === 0 ? '工业传感器模块' : '精密控制器组件';
    const qty = String((idx + 1) * 10);
    const amount = ((idx + 1) * 125.5).toFixed(2);
    return [`R-${seq}`, `${region}·${item}`, qty, amount, idx % 2 === 0 ? '已核验' : '通过'];
  });

  const s5MultiPageTable = buildA4Snapshot('s5-multipage-table', 'S5 多页表格与上下元素流转', [
    {
      id: 's5-above-title',
      type: PdfElementType.TEXT,
      content: 'S5 多页出入库核验明细表（单页容量 14 行 × 2.5 倍 = 35 行）',
      transform: { left: 40, top: 42, width: 515.28, height: 26 },
      style: { fontSize: 13.5, fontWeight: 'bold', color: '#0f172a', verticalAlign: 'middle' },
    } as IPdfTextElement,
    {
      id: 's5-above-meta',
      type: PdfElementType.TEXT,
      content: '单据状态：已核验 ｜ 园区：华东张江高科技园区 ｜ 日期：2026-01-31',
      transform: { left: 40, top: 72, width: 515.28, height: 22 },
      style: {
        fontSize: 10,
        color: '#334155',
        backgroundColor: '#f8fafc',
        borderColor: '#cbd5e1',
        borderWidth: 0.8,
        padding: 4,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
    {
      id: 's5-table',
      type: PdfElementType.TABLE,
      transform: { left: 40, top: 106, width: 515.28, height: 362 },
      headerHeight: 26,
      rowHeight: 24,
      repeatHeader: true,
      zebraParity: 'continuous',
      zebraStripeColor: '#f1f5f9',
      borderColor: '#cbd5e1',
      borderWidth: 0.8,
      headerStyle: {
        fontSize: 10,
        fontWeight: 'bold',
        color: '#ffffff',
        backgroundColor: '#1e293b',
        padding: 5,
      },
      bodyStyle: {
        fontSize: 9.5,
        color: '#0f172a',
        padding: 5,
      },
      columns: [
        { id: 'm1', header: '订单编号', field: 'no', widthRatio: 1, align: 'center', format: 'text' },
        { id: 'm2', header: '商品规格', field: 'spec', widthRatio: 2, align: 'left', format: 'text' },
        { id: 'm3', header: '数量', field: 'qty', widthRatio: 1, align: 'right', format: 'number', decimals: 0 },
        {
          id: 'm4',
          header: '金额',
          field: 'amt',
          widthRatio: 1,
          align: 'right',
          format: 'currency',
          currencySymbol: '¥',
          decimals: 2,
        },
        { id: 'm5', header: '状态', field: 'status', widthRatio: 1, align: 'center', format: 'text' },
      ],
      rows: s5Rows,
    } as IPdfTableElement,
    {
      id: 's5-below-footer',
      type: PdfElementType.TEXT,
      content: '表后签收栏：审批人 张工 ｜ 财务专用章 ｜ 仓库签章（仅在末页表尾出现，不与表格重叠）',
      transform: { left: 40, top: 486, width: 515.28, height: 32 },
      style: {
        fontSize: 10.5,
        fontWeight: 'bold',
        color: '#0f766e',
        backgroundColor: '#f0fdfa',
        borderColor: '#5eead4',
        borderWidth: 1,
        padding: 6,
        verticalAlign: 'middle',
      },
    } as IPdfTextElement,
  ]);

  // S6: Missing glyphs ('龘' U+9F98 & '🚀' U+1F680) for F3-F5 error/warning diagnostics
  const s6MissingGlyphs = Tools.deepClone(s1ShortCjk);
  s6MissingGlyphs.id = 's6-missing-glyphs';
  s6MissingGlyphs.name = 'S6 缺字与字体异常诊断';
  s6MissingGlyphs.editState.elementsByPage['page-1']['s6-missing-note'] = {
    id: 's6-missing-note',
    type: PdfElementType.TEXT,
    content: '缺字诊断备注：生僻字龘与图标🚀核验',
    transform: { left: 40, top: 286, width: 515.28, height: 28 },
    style: {
      fontSize: 11,
      color: '#b91c1c',
      backgroundColor: '#fef2f2',
      borderColor: '#fecaca',
      borderWidth: 1,
      padding: 5,
      verticalAlign: 'middle',
    },
  } as IPdfTextElement;
  s6MissingGlyphs.editState.elementOrderByPage['page-1'].push('s6-missing-note');

  // S7: Identical content to S1, intended to be rendered without supplying any font (default 'raster-hd')
  const s7DefaultNoFont = Tools.deepClone(s1ShortCjk);
  s7DefaultNoFont.id = 's7-default-no-font';
  s7DefaultNoFont.name = 'S7 默认未传字体光栅兼容模式';

  return {
    s1ShortCjk,
    s2LongTextBox,
    s3SinglePageTable,
    s4CellOverflow,
    s5MultiPageTable,
    s6MissingGlyphs,
    s7DefaultNoFont,
  };
}

export type PdfBrowserFidelitySampleKey = keyof IPdfBrowserFidelitySampleSet;

export interface IPdfBrowserFidelityRenderScenario {
  cjkTextMode: 'subset-ttf' | 'raster-hd' | 'cid-vector';
  suppliesSubsetFont: boolean;
  omitsRenderOptions: boolean;
  missingGlyph?: 'error' | 'warn';
  description: string;
}

export interface IPdfBrowserFidelityStrictErrorExpectation {
  code: 'MISSING_GLYPH';
  pageId?: string;
  elementId?: string;
  missingCodePoints: string[];
}

export interface IPdfBrowserFidelityExpectedOutcome {
  pageCount: number;
  tableRowsPerPage: number[];
  extractableTextSnippetsByPage: string[][];
  embedsType0SubsetFont: boolean;
  usesRasterTextImages: boolean;
  expectedErrorWhenStrict?: IPdfBrowserFidelityStrictErrorExpectation;
}

export interface IPdfBrowserFidelityExpectationEntry {
  id: 'S1' | 'S2' | 'S3' | 'S4' | 'S5' | 'S6' | 'S7';
  sampleKey: PdfBrowserFidelitySampleKey;
  title: string;
  inputSnapshot: IPdfUnitData;
  renderScenario: IPdfBrowserFidelityRenderScenario;
  expected: IPdfBrowserFidelityExpectedOutcome;
}

export interface IPdfBrowserFidelityExpectationSuite {
  schema: 'univer-pdf-fidelity-expectations';
  version: 1;
  samples: IPdfBrowserFidelityExpectationEntry[];
}

function stripUndefinedDeep<T>(val: T): T {
  return JSON.parse(JSON.stringify(val)) as T;
}

/**
 * Builds the canonical S1–S7 golden expectations suite matching `fixtures/pdf-s1-s7-fidelity-v1.json`.
 */
export function createPdfBrowserFidelityExpectations(): IPdfBrowserFidelityExpectationSuite {
  const samples = createPdfBrowserFidelitySamples();
  const entries: IPdfBrowserFidelityExpectationEntry[] = [
    {
      id: 'S1',
      sampleKey: 's1ShortCjk',
      title: samples.s1ShortCjk.name,
      inputSnapshot: stripUndefinedDeep(samples.s1ShortCjk),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        description: 'subset-ttf vector CJK short text, fullwidth punctuation, and mixed CJK/Latin',
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [],
        extractableTextSnippetsByPage: [
          [
            'Monthly Report · 月度经营简报（2026）',
            'Vector Subset Font & ToUnicode Verification Sample',
            'Report Period:',
            '一月（2026Q1）',
            '华东·上海浦东张江高科技园区',
            '已核验：专票通过！【批次 A-108】',
            '核心模块 Controller-V2 完成度 98.5％；次日达正常，“零差错”交付',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
      },
    },
    {
      id: 'S2',
      sampleKey: 's2LongTextBox',
      title: samples.s2LongTextBox.name,
      inputSnapshot: stripUndefinedDeep(samples.s2LongTextBox),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        description: 'subset-ttf multi-paragraph wrapping, 3x3 alignment, box clipping, and autoFitFontSize shrink',
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [],
        extractableTextSnippetsByPage: [
          [
            'S2 多段混排长文本框',
            'English words wrap cleanly while',
            '居中·垂直居中示例（Center / Middle）',
            '99.2％',
            '右对齐·底部示例（Right / Bottom）',
            '2026-01-31',
            '缩小字号自适应示例（autoFitFontSize）',
            'Batch-2026-Q1',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
      },
    },
    {
      id: 'S3',
      sampleKey: 's3SinglePageTable',
      title: samples.s3SinglePageTable.name,
      inputSnapshot: stripUndefinedDeep(samples.s3SinglePageTable),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        description: 'subset-ttf single-page 5-column (1:2:1:1:1) formatted table with zebra stripes',
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [6],
        extractableTextSnippetsByPage: [
          [
            'S3 采购出库核验单页明细表',
            '商品规格说明',
            'A-01',
            '工业传感器模块（华东标准版）',
            '1,200',
            '¥358.50',
            '98.5%',
            'A-06',
            '¥2,150.40',
            '95.0%',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
      },
    },
    {
      id: 'S4',
      sampleKey: 's4CellOverflow',
      title: samples.s4CellOverflow.name,
      inputSnapshot: stripUndefinedDeep(samples.s4CellOverflow),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        description: 'subset-ttf narrow-column cell overflow clipping and table autoFitFontSize',
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [2],
        extractableTextSnippetsByPage: [
          [
            'S4-A 默认固定行高（24pt）窄列溢出严格裁切',
            '窄列长中文',
            '窄列超长西文',
            '正常邻格 A1',
            '正常邻格 A2',
            'S4-B 开启表格单元格缩小字号',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
      },
    },
    {
      id: 'S5',
      sampleKey: 's5MultiPageTable',
      title: samples.s5MultiPageTable.name,
      inputSnapshot: stripUndefinedDeep(samples.s5MultiPageTable),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        description: 'subset-ttf 35-row multi-page table (14 + 14 + 7) with repeated headers and trailing footer flow',
      },
      expected: {
        pageCount: 3,
        tableRowsPerPage: [14, 14, 7],
        extractableTextSnippetsByPage: [
          [
            'S5 多页出入库核验明细表',
            '单据状态：已核验',
            '订单编号',
            'R-01',
            '华东上海园区·工业传感器模块',
            '¥125.50',
            'R-14',
            '¥1,757.00',
          ],
          [
            '订单编号',
            'R-15',
            '¥1,882.50',
            'R-28',
            '¥3,514.00',
          ],
          [
            '订单编号',
            'R-29',
            '¥3,639.50',
            'R-35',
            '¥4,392.50',
            '表后签收栏：审批人 张工 ｜ 财务专用章 ｜ 仓库签章',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
      },
    },
    {
      id: 'S6',
      sampleKey: 's6MissingGlyphs',
      title: samples.s6MissingGlyphs.name,
      inputSnapshot: stripUndefinedDeep(samples.s6MissingGlyphs),
      renderScenario: {
        cjkTextMode: 'subset-ttf',
        suppliesSubsetFont: true,
        omitsRenderOptions: false,
        missingGlyph: 'warn',
        description: "subset-ttf missing-glyph diagnostics ('error' throws MISSING_GLYPH; 'warn' emits warning and renders)",
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [],
        extractableTextSnippetsByPage: [
          [
            'Monthly Report · 月度经营简报（2026）',
            '一月（2026Q1）',
            '缺字诊断备注：生僻字',
            '与图标',
            '核验',
          ],
        ],
        embedsType0SubsetFont: true,
        usesRasterTextImages: false,
        expectedErrorWhenStrict: {
          code: 'MISSING_GLYPH',
          pageId: 'page-1',
          elementId: 's6-missing-note',
          missingCodePoints: ['U+9F98', 'U+1F680'],
        },
      },
    },
    {
      id: 'S7',
      sampleKey: 's7DefaultNoFont',
      title: samples.s7DefaultNoFont.name,
      inputSnapshot: stripUndefinedDeep(samples.s7DefaultNoFont),
      renderScenario: {
        cjkTextMode: 'raster-hd',
        suppliesSubsetFont: false,
        omitsRenderOptions: true,
        description: 'default omitted render options preserving raster-hd compatibility without fonts',
      },
      expected: {
        pageCount: 1,
        tableRowsPerPage: [],
        extractableTextSnippetsByPage: [],
        embedsType0SubsetFont: false,
        usesRasterTextImages: true,
      },
    },
  ];

  return {
    schema: 'univer-pdf-fidelity-expectations',
    version: 1,
    samples: entries,
  };
}

export const PDF_S1_S7_FIDELITY_EXPECTATIONS: Readonly<IPdfBrowserFidelityExpectationSuite> =
  Object.freeze(createPdfBrowserFidelityExpectations());
