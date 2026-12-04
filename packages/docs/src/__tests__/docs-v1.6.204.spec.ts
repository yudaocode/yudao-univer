import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import { ICommandService, LocaleType, RedoCommand, UndoCommand, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  exportDocToPdfBytes,
  exportDocxBytes,
  listDocBookmarks,
  listDocCallouts,
  listDocQuotes,
  listDocSdtControls,
  listDocTables,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  parseDocxBytesWithReport,
  renderDocChartSvg,
  renderDocShapeSvg,
  renderLatexToSvg,
  renderLatexToSvgDataUri,
  renderStructuredDocHtml,
  UNIVER_DOC_CHART_PALETTE,
  UniverDocsExtPlugin,
} from '../index';

function extractStoreZipEntriesMap(zipBytes: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder();
  let eocd = -1;
  for (let i = zipBytes.length - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  const count = view.getUint16(eocd + 10, true);
  let cd = view.getUint32(eocd + 16, true);
  const map = new Map<string, Uint8Array>();
  for (let idx = 0; idx < count; idx++) {
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lhOffset = view.getUint32(cd + 42, true);
    const name = decoder.decode(zipBytes.subarray(cd + 46, cd + 46 + nameLen));
    const localNameLen = view.getUint16(lhOffset + 26, true);
    const localExtraLen = view.getUint16(lhOffset + 28, true);
    const dataStart = lhOffset + 30 + localNameLen + localExtraLen;
    const slice = zipBytes.subarray(dataStart, dataStart + compSize);
    map.set(name, method === 8 ? new Uint8Array(nodeInflateRawSync(slice)) : slice);
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return map;
}

function createDocTestHost() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const commandService = univer.__getInjector().get(ICommandService);
  return { univer, univerAPI, commandService };
}

describe('@yudaocode/univer-docs v1.6.204 deep Word document enhancements', () => {
  it('1) supports Callout Blocks & Quote Blocks with Undo/Redo and full .docx / HTML / Vector PDF round-trip', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-callout-quote',
        title: '采购合规提示与法条引用合同',
        paragraphs: [{ segments: ['合同正文前言。'] }],
      })
    );

    // 1.1 Insert Callout & verify Univer defaultTheme colors + emoji-free badge
    const c1 = doc.insertCallout({
      id: 'callout_info_1',
      preset: 'info',
      text: '付款前请核验开户行联行号与纳税人识别号。',
    });
    expect(c1).not.toBeNull();
    expect(c1?.id).toBe('callout_info_1');
    expect(c1?.title).toBe('[提示]');
    expect(c1?.backgroundColor).toBe('#F3F5FF');
    expect(c1?.borderColor).toBe('#2C53F1');
    expect(c1?.textColor).toBe('#1B1C1F');
    expect(/\p{Extended_Pictographic}/u.test(c1?.title || '')).toBe(false);
    expect(doc.getCallouts().length).toBe(1);

    // Undo / Redo on Callout insert
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getCallouts().length).toBe(0);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getCallouts().length).toBe(1);

    // Update Callout + Undo / Redo
    expect(
      doc.updateCallout('callout_info_1', {
        preset: 'warning',
        title: '[注意]',
        text: '逾期付款将按日万分之三计收违约金。',
      })
    ).toBe(true);
    expect(doc.getCallouts()[0].preset).toBe('warning');
    expect(doc.getCallouts()[0].title).toBe('[注意]');
    expect(doc.save().body?.dataStream).toContain('[注意] 逾期付款将按日万分之三计收违约金。');

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getCallouts()[0].preset).toBe('info');
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getCallouts()[0].preset).toBe('warning');

    // 1.2 Insert Quote + update + remove + Undo/Redo
    const q1 = doc.insertQuote({
      id: 'quote_law_1',
      text: '依法成立的合同，对当事人具有法律约束力。',
      citation: '《中华人民共和国民法典》第四百六十五条',
    });
    expect(q1).not.toBeNull();
    expect(q1?.lineColor).toBe('#2C53F1');
    expect(doc.getQuotes().length).toBe(1);

    expect(
      doc.updateQuote('quote_law_1', {
        citation: '《民法典》第465条',
      })
    ).toBe(true);
    expect(doc.getQuotes()[0].citation).toBe('《民法典》第465条');

    expect(doc.removeQuote('quote_law_1')).toBe(true);
    expect(doc.getQuotes().length).toBe(0);
    // Undo removeQuote restores the quote cleanly!
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getQuotes().length).toBe(1);
    expect(doc.getQuotes()[0].citation).toBe('《民法典》第465条');

    // 1.3 Export to .docx, HTML (`renderStructuredDocHtml`), and Vector PDF + full .docx round-trip
    const html = renderStructuredDocHtml(doc.save());
    expect(html).toContain('class="yudao-doc-callout"');
    expect(html).toContain('data-callout-preset="warning"');
    expect(html).toContain('class="yudao-doc-quote"');
    expect(html).toContain('《民法典》第465条');

    const pdfBytes = exportDocToPdfBytes(doc.save());
    const pdfStr = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfStr.startsWith('%PDF-1.4')).toBe(true);
    expect(pdfStr).toContain('re f');

    const docxBytes = exportDocxBytes(doc.save());
    const zipEntries = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipEntries.get('word/document.xml')!);
    expect(docXml).toContain('<w:pBdr>');
    expect(docXml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="F9FAFB"/>');
    expect(docXml).toContain('<w:pBdr><w:left w:val="single" w:sz="24"');
    expect(docXml).toContain('<w:ind w:left="480"/>');

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Callout & Quote');
    const reCallouts = listDocCallouts(reimported.documentData);
    const reQuotes = listDocQuotes(reimported.documentData);
    expect(reCallouts.length).toBe(1);
    expect(reCallouts[0]).toMatchObject({
      id: 'callout_info_1',
      preset: 'warning',
      title: '[注意]',
      text: '逾期付款将按日万分之三计收违约金。',
    });
    expect(reQuotes.length).toBe(1);
    expect(reQuotes[0]).toMatchObject({
      id: 'quote_law_1',
      text: '依法成立的合同，对当事人具有法律约束力。',
      citation: '《民法典》第465条',
    });

    // Also verify removeCallout + Undo
    expect(doc.removeCallout('callout_info_1')).toBe(true);
    expect(doc.getCallouts().length).toBe(0);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getCallouts().length).toBe(1);

    univer.dispose();
  });

  it('2) renders general-purpose LaTeX math (frac, sqrt[n], scripts, bigop limits, Greek, symbols, matrix/pmatrix) to crisp SVG and round-trips in .docx', async () => {
    // 2.1 Comprehensive LaTeX SVG parser & renderer checks
    const quadSvg = renderLatexToSvg('\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a}', {
      displayMode: true,
    });
    expect(quadSvg).toContain('data-block-kind="latex-formula"');
    expect(quadSvg).toContain('±');
    expect(quadSvg).toContain('<line');
    expect(quadSvg).toContain('<path');

    const nthRootSvg = renderLatexToSvg('\\sqrt[3]{x^3 + y_i}');
    expect(nthRootSvg).toContain('>3<');
    expect(nthRootSvg).toContain('>x<');
    expect(nthRootSvg).toContain('>i<');

    const bigOpsSvg = renderLatexToSvg(
      '\\sum_{i=1}^{n} \\alpha_i + \\int_{0}^{\\infty} \\lambda e^{-\\tau x} + \\prod_{k=1}^{m} \\theta_k = \\lim_{x \\to 0} \\frac{\\Delta \\Omega}{\\partial x}',
      { displayMode: true }
    );
    expect(bigOpsSvg).toContain('∑');
    expect(bigOpsSvg).toContain('∫');
    expect(bigOpsSvg).toContain('∏');
    expect(bigOpsSvg).toContain('lim');
    expect(bigOpsSvg).toContain('α');
    expect(bigOpsSvg).toContain('λ');
    expect(bigOpsSvg).toContain('τ');
    expect(bigOpsSvg).toContain('θ');
    expect(bigOpsSvg).toContain('∞');
    expect(bigOpsSvg).toContain('→');
    expect(bigOpsSvg).toContain('Δ');
    expect(bigOpsSvg).toContain('Ω');
    expect(bigOpsSvg).toContain('∂');

    const symbolsSvg = renderLatexToSvg(
      '\\beta \\gamma \\delta \\epsilon \\mu \\pi \\sigma \\phi \\omega \\Sigma \\mp \\times \\div \\cdot \\leq \\geq \\neq \\approx \\Rightarrow \\nabla \\in \\forall \\exists'
    );
    for (const glyph of ['β', 'γ', 'δ', 'ε', 'μ', 'π', 'σ', 'φ', 'ω', 'Σ', '∓', '×', '÷', '·', '≤', '≥', '≠', '≈', '⇒', '∇', '∈', '∀', '∃']) {
      expect(symbolsSvg).toContain(glyph);
    }

    const matrixSvg = renderLatexToSvg(
      'A = \\begin{pmatrix} 1 & \\alpha \\\\ 0 & \\beta \\end{pmatrix} \\cdot \\begin{matrix} x \\\\ y \\end{matrix}'
    );
    expect(matrixSvg).toContain('>1<');
    expect(matrixSvg).toContain('α');
    expect(matrixSvg).toContain('β');
    expect(renderLatexToSvgDataUri('\\frac{1}{2}')).toMatch(/^data:image\/svg\+xml;base64,/);

    // 2.2 Live document embedding, update, search, remove, Undo/Redo, and .docx round-trip
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-latex',
        title: '量化定价与精算模型附件',
        paragraphs: [{ segments: ['定价核心公式：'] }],
      })
    );

    const f1 = doc.insertLatexFormula({
      id: 'latex_bs_1',
      latex: 'C = S_0 N(d_1) - K e^{-rT} N(d_2)',
      displayMode: true,
    });
    expect(f1?.id).toBe('latex_bs_1');
    expect(doc.getLatexFormulas().length).toBe(1);
    expect((doc.save().drawings as Record<string, any>)?.latex_bs_1?.source).toMatch(
      /^data:image\/svg\+xml;base64,/
    );

    expect(doc.findLatexFormulaByText('K e^{-rT}')?.id).toBe('latex_bs_1');

    const beforeSrc = (doc.save().drawings as Record<string, any>)?.latex_bs_1?.source;
    expect(doc.updateLatexFormula('latex_bs_1', '\\sum_{t=1}^{T} \\frac{CF_t}{(1+r)^t}')).toBe(true);
    expect(doc.getLatexFormulas()[0].latex).toBe('\\sum_{t=1}^{T} \\frac{CF_t}{(1+r)^t}');
    const afterSrc = (doc.save().drawings as Record<string, any>)?.latex_bs_1?.source;
    expect(afterSrc).not.toBe(beforeSrc);

    // Undo update restores previous formula & SVG drawing
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getLatexFormulas()[0].latex).toContain('S_0 N(d_1)');
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getLatexFormulas()[0].latex).toContain('\\sum_{t=1}^{T}');

    // Export .docx & verify media/image1.svg + metadata round-trip
    const docxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const zipEntries = extractStoreZipEntriesMap(docxBytes);
    expect(zipEntries.has('word/media/image1.svg')).toBe(true);
    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported LaTeX');
    const reFormulas = listLiveLatexFormulas(reimported.documentData);
    expect(reFormulas.length).toBe(1);
    expect(reFormulas[0].id).toBe('latex_bs_1');
    expect(reFormulas[0].latex).toBe('\\sum_{t=1}^{T} \\frac{CF_t}{(1+r)^t}');

    // Remove + Undo
    expect(doc.removeLatexFormula('latex_bs_1')).toBe(true);
    expect(doc.getLatexFormulas().length).toBe(0);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getLatexFormulas().length).toBe(1);

    univer.dispose();
  });

  it('3) evaluates Inline Document Data Formulas (SUM/AVG/MIN/MAX/ROUND/IF/CNMONEY + SDT reactive cascade) and embeds Univer-styled Charts & Shapes with .docx/HTML/PDF round-trip', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-inline-chart',
        title: '年度采购结算报告',
        paragraphs: [
          {
            segments: [
              '单价：',
              { sdt: { id: 'sdt_price', kind: 'number', alias: '含税单价', tag: 'price', bindingPath: 'order.price' }, value: '1000' },
              ' 数量：',
              { sdt: { id: 'sdt_qty', kind: 'number', alias: '采购数量', tag: 'qty', bindingPath: 'order.qty' }, value: '10' },
              ' 折后含税总额：',
            ],
          },
        ],
      })
    );

    // 3.1 Inline Formulas (currency, cnmoney, percent, IF, SUM/AVG/MIN/MAX/ROUND)
    const fTotal = doc.insertInlineFormula({
      id: 'ifml_total',
      formula: '=ROUND(IF(price * qty >= 10000, price * qty * 0.9, price * qty) * 1.13, 2)',
      format: 'currency',
      decimals: 2,
    });
    expect(fTotal?.value).toBe('¥10170.00');

    const fUpper = doc.insertInlineFormula({
      id: 'ifml_upper',
      formula: '=IF(price * qty >= 10000, price * qty * 0.9, price * qty) * 1.13',
      format: 'cnmoney',
    });
    expect(fUpper?.value).toBe('壹万零壹佰柒拾元整');

    const fStats = doc.insertInlineFormula(
      {
        id: 'ifml_stats',
        formula: '=AVG(10, 20, 30) + MAX(1, 5) - MIN(2, 8) + SUM(3, 4)',
        format: 'number',
        decimals: 0,
      }
    );
    expect(fStats?.value).toBe('30');

    // Live SDT edit automatically recalculates inline formulas!
    expect(doc.updateSdtValue('sdt_qty', '5')).toBe(true);
    // 1000 * 5 = 5000 (< 10000, no discount) * 1.13 = 5650
    expect(doc.getInlineFormulas().find((f) => f.id === 'ifml_total')?.value).toBe('¥5650.00');
    expect(doc.getInlineFormulas().find((f) => f.id === 'ifml_upper')?.value).toBe('伍仟陆佰伍拾元整');

    // `fillDataset` also recalculates inline formulas automatically!
    expect(doc.fillDataset({ order: { price: 2000, qty: 10 } })).toBe(true);
    // 20000 >= 10000 -> 18000 * 1.13 = 20340
    expect(doc.getInlineFormulas().find((f) => f.id === 'ifml_total')?.value).toBe('¥20340.00');

    // `recalculateInlineFormulas(extraVars)` override
    const fBonus = doc.insertInlineFormula(
      { id: 'ifml_rate', formula: '=discountRate', format: 'percent', decimals: 1 },
      undefined,
      { discountRate: 0.125 }
    );
    expect(fBonus?.value).toBe('12.5%');
    expect(doc.recalculateInlineFormulas({ discountRate: 0.15 })).toBe(true);
    expect(doc.getInlineFormulas().find((f) => f.id === 'ifml_rate')?.value).toBe('15.0%');

    // 3.2 Embedded Document Charts (all 6 chart types + Univer palette)
    expect(UNIVER_DOC_CHART_PALETTE.slice(0, 4)).toEqual([
      '#2C53F1',
      '#466AF7',
      '#7690FA',
      '#64748B',
    ]);
    for (const chartType of ['bar', 'horizontalBar', 'line', 'area', 'pie', 'doughnut'] as const) {
      const svg = renderDocChartSvg({
        title: `${chartType} 统计图`,
        chartType,
        categories: ['Q1', 'Q2', 'Q3'],
        series: [{ name: '营收', values: [120, 180, 260] }],
      });
      expect(svg).toContain(`data-chart-type="${chartType}"`);
      expect(svg).toContain('#2C53F1');
    }

    const chart = doc.insertDocChart({
      id: 'chart_q_1',
      title: '季度合同签约额',
      chartType: 'bar',
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [{ name: '签约额', values: [150, 230, 310, 420] }],
    });
    expect(chart?.id).toBe('chart_q_1');
    expect(doc.getDocCharts().length).toBe(1);
    expect(doc.updateDocChart('chart_q_1', { chartType: 'line', title: '年度趋势图' })).toBe(true);
    expect(doc.getDocCharts()[0].chartType).toBe('line');

    // 3.3 Embedded Document Shapes (all 5 shape types)
    for (const shapeType of ['rect', 'roundRect', 'ellipse', 'diamond', 'arrow'] as const) {
      expect(renderDocShapeSvg({ shapeType, text: '节点' })).toContain(
        `data-shape-type="${shapeType}"`
      );
    }
    const shape = doc.insertDocShape({
      id: 'shape_flow_1',
      shapeType: 'diamond',
      text: '法务风控审批',
      fillColor: '#F3F5FF',
      strokeColor: '#2C53F1',
    });
    expect(shape?.id).toBe('shape_flow_1');
    expect(doc.getDocShapes().length).toBe(1);
    expect(doc.updateDocShape('shape_flow_1', { text: '合规终审通过' })).toBe(true);
    expect(doc.getDocShapes()[0].text).toBe('合规终审通过');

    // Export HTML, PDF, and DOCX + verify Chart & Shape round-trip
    const html = await doc.exportHtml();
    expect(html).toContain('class="yudao-doc-inline-formula"');
    expect(html).toContain('data-block-id="chart_q_1"');
    expect(html).toContain('data-block-id="shape_flow_1"');

    const pdfBytes = await doc.exportPdf();
    expect(new TextDecoder('latin1').decode(pdfBytes).startsWith('%PDF-1.4')).toBe(true);

    const docxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Chart & Shape');
    expect(listLiveDocCharts(reimported.documentData)[0]).toMatchObject({
      id: 'chart_q_1',
      chartType: 'line',
      title: '年度趋势图',
    });
    expect(listLiveDocShapes(reimported.documentData)[0]).toMatchObject({
      id: 'shape_flow_1',
      shapeType: 'diamond',
      text: '合规终审通过',
    });

    // Remove Chart + Undo
    expect(doc.removeDocChart('chart_q_1')).toBe(true);
    expect(doc.getDocCharts().length).toBe(0);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getDocCharts().length).toBe(1);

    univer.dispose();
  });

  it('4) enhances Document Tables with multi-type Column Sort (numeric/date/zh-CN + Undo/Redo), Repeat Header (<w:tblHeader/> + <thead>), and Text/Table conversion', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-table-enhancements',
        title: '供应商交付台账',
        blocks: [
          {
            kind: 'table',
            tableId: 'tbl_ ledger',
            rows: [
              ['供应商名称', '交付日期', '结算金额'],
              ['中科智造', '2026-05-12', '¥12,500.00'],
              ['阿帕奇云', '2026年01月08日', '¥800.00'],
              ['华宇信安', '2026/03/20', '¥3,200.00'],
            ],
          },
        ],
      })
    );

    // 4.1 Numeric sort ascending & descending (column 2), keeping header row 0 intact + Undo/Redo
    expect(doc.sortTableByColumn(0, 2, 'asc', 1)).toBe(true);
    expect(doc.getTables()[0].rows.map((r) => r.cellTexts[2])).toEqual([
      '结算金额',
      '¥800.00',
      '¥3,200.00',
      '¥12,500.00',
    ]);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getTables()[0].rows.map((r) => r.cellTexts[2])).toEqual([
      '结算金额',
      '¥12,500.00',
      '¥800.00',
      '¥3,200.00',
    ]);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getTables()[0].rows[1].cellTexts[2]).toBe('¥800.00');

    // Date sort descending (column 1: ISO + Chinese date + slash date)
    expect(doc.sortTableByColumn(0, 1, 'desc', 1)).toBe(true);
    expect(doc.getTables()[0].rows.map((r) => r.cellTexts[0])).toEqual([
      '供应商名称',
      '中科智造',
      '华宇信安',
      '阿帕奇云',
    ]);

    // Chinese localeCompare string sort ascending (column 0: 阿 < 华 < 中 in zh-CN pinyin)
    expect(doc.sortTableByColumn(0, 0, 'asc', 1)).toBe(true);
    expect(doc.getTables()[0].rows[0].cellTexts[0]).toBe('供应商名称');
    expect(doc.getTables()[0].rows[1].cellTexts[0]).toBe('阿帕奇云');

    // 4.2 Repeat Header (`setTableRepeatHeader`) across multiple rows + .docx `<w:tblHeader/>` & HTML `<thead>` round-trip
    expect(doc.setTableRepeatHeader(0, 2)).toBe(true);
    expect(doc.getTables()[0].repeatHeaderRow).toBe(true);
    expect(doc.getTables()[0].headerRowCount).toBe(2);

    const html = await doc.exportHtml();
    expect(html).toContain('<thead><tr><th');
    expect((html.match(/<th\b/g) ?? []).length).toBe(6); // 2 header rows * 3 cols

    const docxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const zipEntries = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipEntries.get('word/document.xml')!);
    expect((docXml.match(/<w:tblHeader\/>/g) ?? []).length).toBe(2);

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Repeat Header');
    const reTables = listDocTables(reimported.documentData);
    expect(reTables[0].repeatHeaderRow).toBe(true);
    expect(reTables[0].headerRowCount).toBe(2);

    // 4.3 `convertTableToText` & `convertTextToTable`
    const csvText = doc.convertTableToText(0, '|');
    expect(csvText.split('\n')[0]).toBe('供应商名称|交付日期|结算金额');

    expect(doc.convertTextToTable('阶段,里程碑,比例\n一期,初验,40%\n二期,终验,60%', ',')).toBe(true);
    expect(doc.getTables().length).toBe(2);
    expect(doc.getTables()[1].rows.map((r) => r.cellTexts)).toEqual([
      ['阶段', '里程碑', '比例'],
      ['一期', '初验', '40%'],
      ['二期', '终验', '60%'],
    ]);

    univer.dispose();
  });

  it('5) supports Repeating Section SDT (<w15:repeatingSection>), Bookmarks (<w:bookmarkStart>/<w:bookmarkEnd>), and dynamic Table of Contents (insertTableOfContents / refreshTableOfContents)', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-rep-bm-toc',
        title: '银团授信与连带担保主协议',
        paragraphs: [
          { segments: [{ text: '第一章 授信额度与期限', style: { fs: 15, bl: 1 } }] },
          { segments: ['第一条 授信本金总额为人民币伍仟万元整。'] },
          { segments: [{ text: '第二章 连带责任担保人清单', style: { fs: 15, bl: 1 } }] },
          { segments: ['以下各方承担连带保证责任：'] },
        ],
      })
    );

    // 5.1 Repeating Section SDT (`repeatingSection`) + `fillDataset` array expansion + `<w15:repeatingSection>` .docx round-trip
    const repCtrl = doc.insertRepeatingSection({
      id: 'rep_guarantors',
      alias: '担保人列表',
      bindingPath: 'guarantors',
      templateText: '第#{_index}保证人：${name}（信用代码：#{#guarantors.creditCode}）',
    });
    expect(repCtrl?.kind).toBe('repeatingSection');

    // Export template before fill to verify `<w15:repeatingSection>` round-trip
    const tplDocxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const tplXml = new TextDecoder().decode(
      extractStoreZipEntriesMap(tplDocxBytes).get('word/document.xml')!
    );
    expect(tplXml).toContain('<w15:repeatingSection>');
    const reimportedTpl = await parseDocxBytesWithReport(tplDocxBytes, 'Reimported RepeatingSection');
    const reRepCtrl = listDocSdtControls(reimportedTpl.documentData).find(
      (c) => c.kind === 'repeatingSection'
    );
    expect(reRepCtrl).toBeDefined();
    expect(reRepCtrl?.bindingPath).toBe('guarantors');

    // Fill dataset with 2 guarantors, then re-fill with 3 guarantors!
    expect(
      doc.fillDataset({
        guarantors: [
          { name: '远航控股集团', creditCode: '91310000MA1FL8888A' },
          { name: '星海实业有限公司', creditCode: '91310000MA1FL9999B' },
        ],
      })
    ).toBe(true);
    const streamAfter2 = doc.save().body?.dataStream ?? '';
    expect(streamAfter2).toContain('第1保证人：远航控股集团（信用代码：91310000MA1FL8888A）');
    expect(streamAfter2).toContain('第2保证人：星海实业有限公司（信用代码：91310000MA1FL9999B）');

    expect(
      doc.fillDataset({
        guarantors: [
          { name: '甲担保方', creditCode: 'CODE-A' },
          { name: '乙担保方', creditCode: 'CODE-B' },
          { name: '丙担保方', creditCode: 'CODE-C' },
        ],
      })
    ).toBe(true);
    expect(doc.save().body?.dataStream).toContain('第3保证人：丙担保方（信用代码：CODE-C）');

    // 5.2 Bookmarks (`<w:bookmarkStart>` / `<w:bookmarkEnd>`) + Undo/Redo + .docx round-trip
    const bm1 = doc.insertBookmark({
      id: 'bm_ch1',
      name: 'Bookmark_Credit_Limit',
      startOffset: 0,
      endOffset: 11,
    });
    expect(bm1).toMatchObject({
      id: 'bm_ch1',
      name: 'Bookmark_Credit_Limit',
      startOffset: 0,
      endOffset: 11,
    });
    expect(doc.getBookmarks().length).toBe(1);

    const bmDocxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const bmXml = new TextDecoder().decode(
      extractStoreZipEntriesMap(bmDocxBytes).get('word/document.xml')!
    );
    expect(bmXml).toContain('<w:bookmarkStart w:id="1" w:name="Bookmark_Credit_Limit"/>');
    expect(bmXml).toContain('<w:bookmarkEnd w:id="1"/>');

    const reimportedBm = await parseDocxBytesWithReport(bmDocxBytes, 'Reimported Bookmark');
    const parsedBms = listDocBookmarks(reimportedBm.documentData);
    expect(parsedBms.length).toBe(1);
    expect(parsedBms[0]).toMatchObject({
      name: 'Bookmark_Credit_Limit',
      startOffset: 0,
      endOffset: 11,
    });

    expect(doc.removeBookmark('Bookmark_Credit_Limit')).toBe(true);
    expect(doc.getBookmarks().length).toBe(0);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getBookmarks().length).toBe(1);

    // 5.3 In-Document Table of Contents (`insertTableOfContents` & `refreshTableOfContents`)
    expect(doc.getDocumentOutline().length).toBeGreaterThanOrEqual(3);
    const toc = doc.insertTableOfContents({ title: '协议章节目录', maxLevel: 3 }, 0);
    expect(toc).not.toBeNull();
    expect(doc.save().body?.dataStream).toContain('协议章节目录');
    expect(doc.save().body?.dataStream).toContain('第一章 授信额度与期限');
    expect(doc.save().body?.dataStream).toContain('第一条 授信本金总额为人民币伍仟万元整。');

    // Append a new chapter heading paragraph at the end and refresh TOC in-place!
    expect(doc.insertTrackedText('\r第三章 争议解决与管辖')).toBe(true);
    expect(doc.acceptAllRevisions()).toBe(true);
    expect(doc.refreshTableOfContents()).toBe(true);
    const tocSpanText = doc
      .save()
      .body!.dataStream.slice(
        doc.getTemplateMetadata().tocConfig!.startIndex,
        doc.getTemplateMetadata().tocConfig!.endIndex + 1
      );
    expect(tocSpanText).toContain('第三章 争议解决与管辖');

    // View mode blocks all new v1.6.204 mutations cleanly (`null` / `false`)
    expect(doc.setMode('view')).toBe(true);
    expect(doc.insertCallout({ preset: 'info', text: '只读拦截' })).toBeNull();
    expect(doc.getCallouts().length).toBe(0);

    univer.dispose();
  });

  it('6) enforces strict emoji-free visual hygiene and Univer defaultTheme palette across v1.6.204 modules', () => {
    const checkFiles = [
      resolve(__dirname, '../utils/doc-latex-engine.ts'),
      resolve(__dirname, '../utils/doc-charts-and-shapes.ts'),
      resolve(__dirname, '../utils/doc-v204-enhancements.ts'),
      resolve(__dirname, '../commands/doc-v204.command.ts'),
    ];
    for (const file of checkFiles) {
      const content = readFileSync(file, 'utf8');
      expect(/\p{Extended_Pictographic}/u.test(content)).toBe(false);
    }
  });
});
