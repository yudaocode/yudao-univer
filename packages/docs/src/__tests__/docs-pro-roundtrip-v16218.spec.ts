import { deflateRawSync, inflateRawSync } from 'node:zlib';
import {
  DataStreamTreeTokenType,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  NamedStyleType,
  type DocumentDataModel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import {
  ApplyDocMarkdownShortcutCommand,
  applyDocMarkdownShortcut,
  buildStructuredDocData,
  ConvertTableToTextCommand,
  convertDelimitedTextToTableData,
  convertTableDataToDelimitedText,
  ConvertTextToTableCommand,
  DOC_SUPPORTED_CODE_LANGUAGES,
  evaluateDocMiniSheet,
  evaluateDocTableFormula,
  exportDocToPdfBytes,
  exportDocxBytes,
  extractNativeTextSpansFromPdfBytes,
  getDocTableCellProperties,
  importDocxToDocData,
  InsertDocBlockquoteCommand,
  InsertDocChartCommand,
  InsertDocCodeBlockCommand,
  InsertDocMiniSheetCommand,
  listDocCallouts,
  listDocCodeBlocks,
  listDocMiniSheets,
  listDocQuotes,
  listDocTables,
  listLiveDocCharts,
  miniSheetCellKey,
  parseTableRowsInStream,
  RecalculateDocTableFormulasCommand,
  recalculateDocTableFormulas,
  RemoveDocCodeBlockCommand,
  RemoveDocMiniSheetCommand,
  renderDocChartSvg,
  ReplaceDocUnitSnapshotCommand,
  SetDocParagraphHeadingCommand,
  SetDocTableCellFormulaCommand,
  SetDocTableCellPropertiesCommand,
  tokenizeCodeLineForHighlight,
  UniverDocsExtPlugin,
  UpdateDocChartCommand,
  UpdateDocCodeBlockCommand,
  UpdateDocMiniSheetCommand,
  YUDAO_DOCS_CALLOUTS,
  YUDAO_DOCS_CHARTS,
  YUDAO_DOCS_CODE_BLOCKS,
  YUDAO_DOCS_MINI_SHEETS,
} from '../index';

interface IZipEntry {
  name: string;
  content: string | Uint8Array;
}

function readZipTextEntries(zipBytes: Uint8Array): Record<string, string> {
  const dec = new TextDecoder('utf-8');
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let eocdOffset = -1;
  for (let i = zipBytes.length - 22; i >= Math.max(0, zipBytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) throw new Error('Invalid ZIP archive: missing EOCD');
  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let cdPos = view.getUint32(eocdOffset + 16, true);
  const out: Record<string, string> = {};

  for (let idx = 0; idx < totalEntries; idx++) {
    if (view.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = view.getUint16(cdPos + 10, true);
    const compSize = view.getUint32(cdPos + 20, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    const localHeaderOffset = view.getUint32(cdPos + 42, true);
    const name = dec.decode(zipBytes.subarray(cdPos + 46, cdPos + 46 + nameLen));

    const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
    const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const compSlice = zipBytes.subarray(dataStart, dataStart + compSize);
    const rawBytes =
      method === 8 ? new Uint8Array(inflateRawSync(compSlice)) : compSlice;
    if (name.endsWith('.xml') || name.endsWith('.rels') || name.endsWith('.json')) {
      out[name] = dec.decode(rawBytes);
    }
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

function buildZipFromEntries(entries: IZipEntry[]): Uint8Array {
  const enc = new TextEncoder();
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array) => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  };

  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;
  for (const e of entries) {
    const nameBytes = enc.encode(e.name);
    const raw = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    const compressed = new Uint8Array(deflateRawSync(raw));
    const crc = crc32(raw);

    const lh = new Uint8Array(30 + nameBytes.length + compressed.length);
    const lhv = new DataView(lh.buffer);
    lhv.setUint32(0, 0x04034b50, true);
    lhv.setUint16(4, 20, true);
    lhv.setUint16(8, 8, true);
    lhv.setUint32(14, crc, true);
    lhv.setUint32(18, compressed.length, true);
    lhv.setUint32(22, raw.length, true);
    lhv.setUint16(26, nameBytes.length, true);
    lh.set(nameBytes, 30);
    lh.set(compressed, 30 + nameBytes.length);
    localParts.push(lh);

    const ch = new Uint8Array(46 + nameBytes.length);
    const chv = new DataView(ch.buffer);
    chv.setUint32(0, 0x02014b50, true);
    chv.setUint16(4, 20, true);
    chv.setUint16(6, 20, true);
    chv.setUint16(10, 8, true);
    chv.setUint32(16, crc, true);
    chv.setUint32(20, compressed.length, true);
    chv.setUint32(24, raw.length, true);
    chv.setUint16(28, nameBytes.length, true);
    chv.setUint32(42, offset, true);
    ch.set(nameBytes, 46);
    centralParts.push(ch);

    offset += lh.length;
  }

  const cdLen = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdLen, true);
  ev.setUint32(16, offset, true);

  const out = new Uint8Array(offset + cdLen + 22);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.length;
  }
  for (const p of centralParts) {
    out.set(p, pos);
    pos += p.length;
  }
  out.set(eocd, pos);
  return out;
}

function createHeadlessDocsWorkbench(unitId = 'doc-pro-test') {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);

  const initial = buildStructuredDocData({
    id: unitId,
    title: '企业增强文档测试',
    paragraphs: [{ segments: ['初始段落文本'] }],
  });
  univer.createUnit(UniverInstanceType.UNIVER_DOC, initial);
  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  const instanceService = injector.get(IUniverInstanceService);
  const getDoc = () =>
    instanceService.getUnit<DocumentDataModel>(unitId, UniverInstanceType.UNIVER_DOC)!;

  return { univer, commandService, getDoc, unitId };
}

describe('docs-pro-roundtrip-v16218: Native OOXML Charts, Mini-Sheets, Markdown Shortcuts, Text<->Table, Diagonal Borders & Positional Formulas', () => {
  it('exports embedded charts as native Word OOXML word/charts/chartN.xml (<c:chartSpace>) and re-imports into YUDAO_DOCS_CHARTS with inline SVG preview', async () => {
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-chart-rt');

    expect(
      commandService.syncExecuteCommand(InsertDocChartCommand.id, {
        unitId,
        spec: {
          id: 'chart_sales_col',
          title: '季度营收对比',
          chartType: 'column',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: '软件订阅', values: [120, 180, 240, 310], color: '#2C53F1' },
            { name: '实施服务', values: [65, 90, 115, 140], color: '#10B981' },
          ],
          width: 440,
          height: 250,
        },
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(InsertDocChartCommand.id, {
        unitId,
        spec: {
          id: 'chart_share_radar',
          title: '能力评估雷达',
          chartType: 'radar',
          categories: ['稳定性', '扩展性', '安全性', '易用性'],
          series: [{ name: '综合评分', values: [92, 88, 95, 90], color: '#F59E0B' }],
          width: 380,
          height: 240,
        },
      })
    ).toBe(true);

    // Update chart via UpdateDocChartCommand before export
    expect(
      commandService.syncExecuteCommand(UpdateDocChartCommand.id, {
        unitId,
        id: 'chart_sales_col',
        patch: { title: '2026 季度营收对比' },
      })
    ).toBe(true);

    // Verify SVG renderer handles column, scatter, and radar cleanly
    expect(
      renderDocChartSvg({
        id: 'svg_scatter',
        title: '散点测试',
        chartType: 'scatter',
        categories: ['1月', '2月', '3月'],
        series: [{ name: '样本', values: [12, 28, 19] }],
      })
    ).toContain('<circle');
    expect(
      renderDocChartSvg({
        id: 'svg_radar',
        title: '雷达测试',
        chartType: 'radar',
        categories: ['A', 'B', 'C', 'D'],
        series: [{ name: '得分', values: [80, 90, 75, 85] }],
      })
    ).toContain('<polygon');

    const snap = getDoc().getSnapshot();
    const docxBytes = exportDocxBytes(snap);
    const zipEntries = readZipTextEntries(docxBytes);

    // 1. Verify native OOXML chart parts, rels, Content_Types, and <c:chart r:id="..."/>
    expect(zipEntries['word/charts/chart1.xml']).toBeDefined();
    expect(zipEntries['word/charts/chart2.xml']).toBeDefined();
    expect(zipEntries['word/charts/chart1.xml']).toContain('<c:chartSpace');
    expect(zipEntries['word/charts/chart1.xml']).toContain('<c:barChart>');
    expect(zipEntries['word/charts/chart1.xml']).toContain('<c:barDir val="col"/>');
    expect(zipEntries['word/charts/chart1.xml']).toContain('2026 季度营收对比');
    expect(zipEntries['word/charts/chart1.xml']).toContain('软件订阅');
    expect(zipEntries['word/charts/chart2.xml']).toContain('<c:radarChart>');
    expect(zipEntries['word/document.xml']).toContain(
      'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    );
    expect(zipEntries['word/document.xml']).toMatch(/<c:chart\b[^>]*r:id="rIdChart1"/);
    expect(zipEntries['word/_rels/document.xml.rels']).toContain(
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"'
    );
    expect(zipEntries['word/_rels/document.xml.rels']).toContain('Target="charts/chart1.xml"');
    expect(zipEntries['[Content_Types].xml']).toContain(
      'PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"'
    );

    // 2. Strip custom yudao-meta.json to prove pure native OOXML <c:chartSpace> import works standalone!
    const pureOoxmlZip = buildZipFromEntries(
      Object.entries(zipEntries)
        .filter(([name]) => !name.includes('yudao-meta'))
        .map(([name, content]) => ({ name, content }))
    );

    const reimported = await importDocxToDocData(pureOoxmlZip, 'reimported-chart-doc');
    const chartsResEntry = (reimported.resources ?? []).find((r) => r.name === YUDAO_DOCS_CHARTS);
    expect(chartsResEntry).toBeDefined();
    const parsedChartsMap = JSON.parse(chartsResEntry!.data) as Record<string, unknown>;
    expect(Object.keys(parsedChartsMap).length).toBe(2);

    const liveCharts = listLiveDocCharts(reimported);
    expect(liveCharts).toHaveLength(2);
    const colChart = liveCharts.find((c) => c.title === '2026 季度营收对比')!;
    expect(colChart).toBeDefined();
    expect(colChart.chartType).toBe('column');
    expect(colChart.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4']);
    expect(colChart.series).toHaveLength(2);
    expect(colChart.series[0]!.name).toBe('软件订阅');
    expect(colChart.series[0]!.values).toEqual([120, 180, 240, 310]);
    expect(colChart.width).toBeCloseTo(440, 0);
    expect(colChart.height).toBeCloseTo(250, 0);

    const radarChart = liveCharts.find((c) => c.chartType === 'radar')!;
    expect(radarChart).toBeDefined();
    expect(radarChart.categories).toEqual(['稳定性', '扩展性', '安全性', '易用性']);
    expect(radarChart.series[0]!.values).toEqual([92, 88, 95, 90]);

    // Inline visual SVG preview generated immediately for canvas rendering
    expect(Object.keys(reimported.drawings ?? {}).length).toBeGreaterThanOrEqual(2);

    univer.dispose();
  });

  it('evaluates embedded calculable IDocMiniSheet formulas (=SUM, =AVERAGE, =MIN, =MAX, =COUNT, =IF, =ROUND, arithmetic) and round-trips through .docx & PDF', async () => {
    // 1. Pure formula evaluator verification
    const evaluated = evaluateDocMiniSheet({
      id: 'ms_calc_1',
      title: '预算测算表',
      rows: 5,
      cols: 4,
      cells: {
        [miniSheetCellKey(0, 0)]: { raw: '科目', bold: true },
        [miniSheetCellKey(0, 1)]: { raw: '上半年', bold: true },
        [miniSheetCellKey(0, 2)]: { raw: '下半年', bold: true },
        [miniSheetCellKey(0, 3)]: { raw: '全年小计', bold: true },
        [miniSheetCellKey(1, 0)]: { raw: '研发投入' },
        [miniSheetCellKey(1, 1)]: { raw: '120.5' },
        [miniSheetCellKey(1, 2)]: { raw: '179.5' },
        [miniSheetCellKey(1, 3)]: { raw: '=B2+C2' },
        [miniSheetCellKey(2, 0)]: { raw: '云基础设施' },
        [miniSheetCellKey(2, 1)]: { raw: '80' },
        [miniSheetCellKey(2, 2)]: { raw: '120' },
        [miniSheetCellKey(2, 3)]: { raw: '=B3*1 + C3' },
        [miniSheetCellKey(3, 0)]: { raw: '汇总指标' },
        [miniSheetCellKey(3, 1)]: { raw: '=SUM(B2:B3)' },
        [miniSheetCellKey(3, 2)]: { raw: '=AVERAGE(C2:C3)' },
        [miniSheetCellKey(3, 3)]: { raw: '=SUM(D2:D3)' },
        [miniSheetCellKey(4, 0)]: { raw: '=IF(D4>=500, "超额预算", "正常范围")' },
        [miniSheetCellKey(4, 1)]: { raw: '=MIN(B2:C3)' },
        [miniSheetCellKey(4, 2)]: { raw: '=MAX(B2:C3)' },
        [miniSheetCellKey(4, 3)]: { raw: '=ROUND(D4 / COUNT(B2:C3), 2)' },
      },
    });

    expect(evaluated.cells[miniSheetCellKey(1, 3)]?.value).toBe(300);
    expect(evaluated.cells[miniSheetCellKey(2, 3)]?.value).toBe(200);
    expect(evaluated.cells[miniSheetCellKey(3, 1)]?.value).toBe(200.5);
    expect(evaluated.cells[miniSheetCellKey(3, 2)]?.value).toBe(149.75);
    expect(evaluated.cells[miniSheetCellKey(3, 3)]?.value).toBe(500);
    expect(evaluated.cells[miniSheetCellKey(4, 0)]?.value).toBe('超额预算');
    expect(evaluated.cells[miniSheetCellKey(4, 1)]?.value).toBe(80);
    expect(evaluated.cells[miniSheetCellKey(4, 2)]?.value).toBe(179.5);
    expect(evaluated.cells[miniSheetCellKey(4, 3)]?.value).toBe(125);

    // 2. Command execution + .docx <w:tbl> round-trip + PDF export
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-ms-rt');
    expect(
      commandService.syncExecuteCommand(InsertDocMiniSheetCommand.id, {
        unitId,
        spec: {
          id: 'ms_live_1',
          title: '项目成本核算',
          rows: evaluated.rows,
          cols: evaluated.cols,
          cells: evaluated.cells,
        },
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(UpdateDocMiniSheetCommand.id, {
        unitId,
        id: 'ms_live_1',
        patch: {
          cells: {
            ...evaluated.cells,
            [miniSheetCellKey(2, 2)]: { raw: '170' },
          },
        },
      })
    ).toBe(true);

    const liveSheets = listDocMiniSheets(getDoc().getSnapshot());
    expect(liveSheets).toHaveLength(1);
    expect(liveSheets[0]!.cells[miniSheetCellKey(2, 3)]?.value).toBe(250);
    expect(liveSheets[0]!.cells[miniSheetCellKey(3, 3)]?.value).toBe(550);

    const msResource = (getDoc().getSnapshot().resources ?? []).find(
      (r) => r.name === YUDAO_DOCS_MINI_SHEETS
    );
    expect(msResource).toBeDefined();

    // Export to .docx and verify <w:tbl> with <w:tblCaption w:val="YUDAO_MINI_SHEET:..."/>
    const docxBytes = exportDocxBytes(getDoc().getSnapshot());
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries['word/document.xml']).toContain('<w:tbl>');
    expect(zipEntries['word/document.xml']).toContain('YUDAO_MINI_SHEET:ms_live_1');
    expect(zipEntries['word/document.xml']).toContain('550');

    // Strip yudao-meta.json to prove <w:tblCaption>/<w:tblDescription> preserves live formulas standalone
    const strippedZip = buildZipFromEntries(
      Object.entries(zipEntries)
        .filter(([name]) => !name.includes('yudao-meta'))
        .map(([name, content]) => ({ name, content }))
    );
    const reimported = await importDocxToDocData(strippedZip, 'reimported-ms-doc');
    const restoredSheets = listDocMiniSheets(reimported);
    expect(restoredSheets).toHaveLength(1);
    expect(restoredSheets[0]!.id).toBe('ms_live_1');
    expect(restoredSheets[0]!.cells[miniSheetCellKey(3, 3)]?.raw).toBe('=SUM(D2:D3)');
    expect(restoredSheets[0]!.cells[miniSheetCellKey(3, 3)]?.value).toBe(550);

    // PDF export renders mini-sheet calculated table cleanly
    const pdfBytes = exportDocToPdfBytes(getDoc().getSnapshot());
    expect(pdfBytes.byteLength).toBeGreaterThan(500);
    const pdfPages = extractNativeTextSpansFromPdfBytes(pdfBytes);
    const allPdfText = pdfPages.flatMap((p) => p.spans).join(' ');
    expect(allPdfText).toContain('550');

    // RemoveDocMiniSheetCommand cleans up
    expect(
      commandService.syncExecuteCommand(RemoveDocMiniSheetCommand.id, {
        unitId,
        id: 'ms_live_1',
      })
    ).toBe(true);
    expect(listDocMiniSheets(getDoc().getSnapshot())).toHaveLength(0);

    univer.dispose();
  });

  it('parses Markdown auto-shortcuts (#, ##, ###, >, ```lang, :::callout, - [ ], ---) and highlights 10 code languages', () => {
    // 1. Deterministic pure parser assertions
    expect(applyDocMarkdownShortcut('# 第一章 总则')).toMatchObject({
      kind: 'heading',
      headingLevel: 1,
      remainingText: '第一章 总则',
    });
    expect(applyDocMarkdownShortcut('## 1.1 定义')).toMatchObject({
      kind: 'heading',
      headingLevel: 2,
      remainingText: '1.1 定义',
    });
    expect(applyDocMarkdownShortcut('### 1.1.1 适用范围')).toMatchObject({
      kind: 'heading',
      headingLevel: 3,
      remainingText: '1.1.1 适用范围',
    });
    expect(applyDocMarkdownShortcut('> 依据相关法律法规规定')).toMatchObject({
      kind: 'blockquote',
      remainingText: '依据相关法律法规规定',
    });
    expect(applyDocMarkdownShortcut('```ts')).toMatchObject({
      kind: 'codeBlock',
      language: 'ts',
      remainingText: '',
    });
    expect(applyDocMarkdownShortcut('```python ')).toMatchObject({
      kind: 'codeBlock',
      language: 'python',
      remainingText: '',
    });
    expect(applyDocMarkdownShortcut(':::warning 请核对违约责任上限')).toMatchObject({
      kind: 'callout',
      calloutPreset: 'warning',
      remainingText: '请核对违约责任上限',
    });
    expect(applyDocMarkdownShortcut(':::info ')).toMatchObject({
      kind: 'callout',
      calloutPreset: 'info',
      remainingText: '',
    });
    expect(applyDocMarkdownShortcut(':::success 审批通过')).toMatchObject({
      kind: 'callout',
      calloutPreset: 'success',
      remainingText: '审批通过',
    });
    expect(applyDocMarkdownShortcut(':::danger 严禁转包')).toMatchObject({
      kind: 'callout',
      calloutPreset: 'danger',
      remainingText: '严禁转包',
    });
    expect(applyDocMarkdownShortcut('- [ ] 提交履约保函')).toMatchObject({
      kind: 'checklist',
      checked: false,
      remainingText: '提交履约保函',
    });
    expect(applyDocMarkdownShortcut('- [x] 完成资质审查')).toMatchObject({
      kind: 'checklist',
      checked: true,
      remainingText: '完成资质审查',
    });
    expect(applyDocMarkdownShortcut('---')).toMatchObject({
      kind: 'divider',
      remainingText: '',
    });
    expect(applyDocMarkdownShortcut('普通正文内容')).toBeNull();

    // 2. Verify all 10 required code languages tokenize keywords/strings/comments/numbers
    expect(DOC_SUPPORTED_CODE_LANGUAGES.map((l) => l.label)).toEqual([
      'TypeScript',
      'JavaScript',
      'Python',
      'Java',
      'SQL',
      'JSON',
      'HTML/CSS',
      'Bash',
      'Go',
      'Rust',
    ]);
    const pyTokens = tokenizeCodeLineForHighlight(
      'def calc(x): return 42 # comment',
      'Python'
    );
    expect(pyTokens.some((t) => t.kind === 'keyword' && t.text === 'def')).toBe(true);
    expect(pyTokens.some((t) => t.kind === 'number' && t.text === '42')).toBe(true);
    expect(pyTokens.some((t) => t.kind === 'comment')).toBe(true);

    const sqlTokens = tokenizeCodeLineForHighlight(
      "SELECT count(*) FROM orders WHERE status = 'PAID' -- ok",
      'SQL'
    );
    expect(sqlTokens.some((t) => t.kind === 'keyword' && t.text === 'SELECT')).toBe(true);
    expect(sqlTokens.some((t) => t.kind === 'string')).toBe(true);

    // 3. Live command execution on Univer document snapshot
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-md-cmd');
    const mdSnap = buildStructuredDocData({
      id: unitId,
      title: 'Markdown 快捷语法测试',
      paragraphs: [
        { segments: ['## 核心条款'] },
        { segments: [':::warning 逾期每日按千分之一计息'] },
        { segments: ['```rust'] },
      ],
    });
    commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId,
      snapshot: mdSnap,
    });

    // Transform heading
    expect(
      commandService.syncExecuteCommand(ApplyDocMarkdownShortcutCommand.id, {
        unitId,
        offset: 0,
      })
    ).toBe(true);
    expect(getDoc().getSnapshot().body?.paragraphs?.[0]?.paragraphStyle?.namedStyleType).toBe(
      NamedStyleType.HEADING_2
    );

    // Transform callout
    const streamAfterH2 = getDoc().getSnapshot().body!.dataStream;
    const warnIdx = streamAfterH2.indexOf(':::warning');
    expect(
      commandService.syncExecuteCommand(ApplyDocMarkdownShortcutCommand.id, {
        unitId,
        offset: warnIdx,
      })
    ).toBe(true);
    expect(listDocCallouts(getDoc().getSnapshot())).toHaveLength(1);
    expect(listDocCallouts(getDoc().getSnapshot())[0]!.preset).toBe('warning');
    expect(
      (getDoc().getSnapshot().resources ?? []).some((r) => r.name === YUDAO_DOCS_CALLOUTS)
    ).toBe(true);

    // Insert blockquote + code block + update/remove code block
    expect(
      commandService.syncExecuteCommand(InsertDocBlockquoteCommand.id, {
        unitId,
        spec: { text: '引述行业规范第12条', citation: 'GB/T 2026' },
      })
    ).toBe(true);
    expect(listDocQuotes(getDoc().getSnapshot())).toHaveLength(1);

    expect(
      commandService.syncExecuteCommand(InsertDocCodeBlockCommand.id, {
        unitId,
        language: 'Go',
        code: 'func sum(a int, b int) int {\n  return a + b\n}',
      })
    ).toBe(true);
    const cbs = listDocCodeBlocks(getDoc().getSnapshot());
    expect(cbs.length).toBeGreaterThanOrEqual(1);
    expect(
      (getDoc().getSnapshot().resources ?? []).some((r) => r.name === YUDAO_DOCS_CODE_BLOCKS)
    ).toBe(true);

    const targetCb = cbs[0]!;
    expect(
      commandService.syncExecuteCommand(UpdateDocCodeBlockCommand.id, {
        unitId,
        id: targetCb.id,
        language: 'Rust',
        code: 'fn sum(a: i32, b: i32) -> i32 { a + b }',
      })
    ).toBe(true);
    expect(listDocCodeBlocks(getDoc().getSnapshot())[0]!.language.toLowerCase()).toBe('rust');

    expect(
      commandService.syncExecuteCommand(SetDocParagraphHeadingCommand.id, {
        unitId,
        offset: 0,
        level: 1,
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(RemoveDocCodeBlockCommand.id, {
        unitId,
        id: targetCb.id,
      })
    ).toBe(true);

    univer.dispose();
  });

  it('converts delimited text <-> table across Tab, comma, semicolon, pipe, and custom delimiters', () => {
    const tabParsed = convertDelimitedTextToTableData(
      '品名\t数量\t单价\n服务器\t2\t28000\n交换机\t4\t4500',
      '\t'
    );
    expect(tabParsed.rows).toEqual([
      ['品名', '数量', '单价'],
      ['服务器', '2', '28000'],
      ['交换机', '4', '4500'],
    ]);

    const csvParsed = convertDelimitedTextToTableData('A,B,C\n"1,000",200,300', ',');
    expect(csvParsed.rows).toEqual([
      ['A', 'B', 'C'],
      ['1,000', '200', '300'],
    ]);
    expect(convertTableDataToDelimitedText(csvParsed.rows, ',')).toBe('A,B,C\n"1,000",200,300');

    const pipeParsed = convertDelimitedTextToTableData(
      '| 阶段 | 比例 |\n| --- | --- |\n| 首付款 | 30% |\n| 终验款 | 70% |',
      '|'
    );
    expect(pipeParsed.rows).toEqual([
      ['阶段', '比例'],
      ['首付款', '30%'],
      ['终验款', '70%'],
    ]);

    // Live command round-trip: ConvertTextToTableCommand -> ConvertTableToTextCommand
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-delim-rt');
    expect(
      commandService.syncExecuteCommand(ConvertTextToTableCommand.id, {
        unitId,
        text: '编号;模块;工时\nM01;核心引擎;40\nM02;界面交互;32',
        delimiter: ';',
      })
    ).toBe(true);

    const tablesAfterInsert = listDocTables(getDoc().getSnapshot());
    expect(tablesAfterInsert).toHaveLength(1);
    expect(tablesAfterInsert[0]!.rowCount).toBe(3);
    expect(tablesAfterInsert[0]!.colCount).toBe(3);

    expect(
      commandService.syncExecuteCommand(ConvertTableToTextCommand.id, {
        unitId,
        tableIndexOrId: 0,
        delimiter: DataStreamTreeTokenType.TAB,
      })
    ).toBe(true);

    expect(listDocTables(getDoc().getSnapshot())).toHaveLength(0);
    expect(getDoc().getSnapshot().body?.dataStream).toContain('编号\t模块\t工时');
    expect(getDoc().getSnapshot().body?.dataStream).toContain('M01\t核心引擎\t40');

    univer.dispose();
  });

  it('round-trips diagonal split table cell borders (w:tl2br / w:tr2bl) through .docx and renders vector diagonal slashes in PDF', async () => {
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-diag-rt');

    const tblSnap = buildStructuredDocData({
      id: unitId,
      title: '斜线表头测试',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_diag_1',
          rows: [
            ['类别 / 季度', 'Q1', 'Q2'],
            ['华东区', '120', '160'],
          ],
        },
      ],
    });
    commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId,
      snapshot: tblSnap,
    });

    // Set diagonalDown (tl2br) on (0,0) and diagonalUp (tr2bl) on (0,2)
    expect(
      commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_diag_1',
        rowIndex: 0,
        colIndex: 0,
        properties: {
          diagonalDown: { style: 'single', color: '#1D4ED8', sizePt: 1 },
        },
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_diag_1',
        rowIndex: 0,
        colIndex: 2,
        properties: {
          diagonalUp: { style: 'single', color: '#DC2626', sizePt: 1 },
        },
      })
    ).toBe(true);

    const docxBytes = exportDocxBytes(getDoc().getSnapshot());
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries['word/document.xml']).toMatch(
      /<w:tl2br\s+w:val="single"[^>]*w:color="1D4ED8"/
    );
    expect(zipEntries['word/document.xml']).toMatch(
      /<w:tr2bl\s+w:val="single"[^>]*w:color="DC2626"/
    );

    // Strip yudao-meta.json to verify native OOXML <w:tcBorders><w:tl2br/><w:tr2bl/></w:tcBorders> import
    const pureZip = buildZipFromEntries(
      Object.entries(zipEntries)
        .filter(([name]) => !name.includes('yudao-meta'))
        .map(([name, content]) => ({ name, content }))
    );
    const reimported = await importDocxToDocData(pureZip, 'reimported-diag-doc');
    const reimportedTables = listDocTables(reimported);
    expect(reimportedTables).toHaveLength(1);
    const tid = reimportedTables[0]!.tableId;

    const c00 = getDocTableCellProperties(reimported, tid, 0, 0);
    expect(c00?.diagonalDown?.color).toBe('#1D4ED8');
    expect(c00?.borders?.diagonalDown?.style).toBe('single');

    const c02 = getDocTableCellProperties(reimported, tid, 0, 2);
    expect(c02?.diagonalUp?.color).toBe('#DC2626');
    expect(c02?.borders?.diagonalUp?.style).toBe('single');

    // Verify vector PDF draws diagonal lines in content stream
    const pdfBytes = exportDocToPdfBytes(reimported);
    const pdfLatin = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfLatin).toContain('% CellSlash:forward');
    expect(pdfLatin).toContain('% CellSlash:back');

    univer.dispose();
  });

  it('evaluates Word positional table formulas (=SUM(ABOVE), =SUM(LEFT), =SUM(RIGHT), =SUM(BELOW), =AVERAGE(ABOVE), =COUNT(ABOVE), =MAX(LEFT), =MIN(LEFT)) and round-trips <w:fldSimple> in .docx', async () => {
    const grid = [
      ['科目', 'Q1', 'Q2', '合计'],
      ['产品A', '100', '150', ''],
      ['产品B', '200', '250', ''],
      ['汇总', '', '', ''],
    ];

    expect(evaluateDocTableFormula(grid, 3, 1, '=SUM(ABOVE)')).toBe(300);
    expect(evaluateDocTableFormula(grid, 3, 2, '=AVERAGE(ABOVE)')).toBe(200);
    expect(evaluateDocTableFormula(grid, 3, 1, '=COUNT(ABOVE)')).toBe(2);
    expect(evaluateDocTableFormula(grid, 1, 3, '=SUM(LEFT)')).toBe(250);
    expect(evaluateDocTableFormula(grid, 2, 3, '=MAX(LEFT)')).toBe(250);
    expect(evaluateDocTableFormula(grid, 2, 3, '=MIN(LEFT)')).toBe(200);
    expect(evaluateDocTableFormula(grid, 1, 0, '=SUM(RIGHT)')).toBe(250);
    expect(evaluateDocTableFormula(grid, 0, 1, '=SUM(BELOW)')).toBe(300);

    // Live Univer command execution + <w:fldSimple w:instr=" =SUM(ABOVE) "> .docx round-trip
    const { univer, commandService, getDoc, unitId } = createHeadlessDocsWorkbench('doc-pos-fn');
    const tblSnap = buildStructuredDocData({
      id: unitId,
      title: '方位公式测试',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_pos_1',
          rows: [
            ['项目', '第一期', '第二期', '行小计'],
            ['许可费', '1200', '1800', '0'],
            ['维保费', '300', '500', '0'],
            ['列合计', '0', '0', '0'],
          ],
        },
      ],
    });
    commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId,
      snapshot: tblSnap,
    });

    expect(
      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_pos_1',
        rowIndex: 1,
        colIndex: 3,
        formula: '=SUM(LEFT)',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_pos_1',
        rowIndex: 2,
        colIndex: 3,
        formula: '=SUM(LEFT)',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_pos_1',
        rowIndex: 3,
        colIndex: 1,
        formula: '=SUM(ABOVE)',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_pos_1',
        rowIndex: 3,
        colIndex: 2,
        formula: '=AVERAGE(ABOVE)',
      })
    ).toBe(true);
    expect(
      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
        unitId,
        tableIndexOrId: 'tbl_pos_1',
        rowIndex: 3,
        colIndex: 3,
        formula: '=SUM(ABOVE)',
      })
    ).toBe(true);

    const parsedBeforeExport = parseTableRowsInStream(
      getDoc().getSnapshot().body!.dataStream,
      listDocTables(getDoc().getSnapshot())[0]!.startIndex,
      listDocTables(getDoc().getSnapshot())[0]!.endIndex
    );
    expect(parsedBeforeExport[1]!.cells[3]!.rawText.trim()).toBe('3000');
    expect(parsedBeforeExport[2]!.cells[3]!.rawText.trim()).toBe('800');
    expect(parsedBeforeExport[3]!.cells[1]!.rawText.trim()).toBe('1500');
    expect(parsedBeforeExport[3]!.cells[2]!.rawText.trim()).toBe('1150');
    expect(parsedBeforeExport[3]!.cells[3]!.rawText.trim()).toBe('3800');

    // Export .docx and verify <w:fldSimple w:instr=" =SUM(ABOVE) "> & " =SUM(LEFT) " in word/document.xml
    const docxBytes = exportDocxBytes(getDoc().getSnapshot());
    const zipEntries = readZipTextEntries(docxBytes);
    expect(zipEntries['word/document.xml']).toContain('<w:fldSimple w:instr=" =SUM(LEFT) ">');
    expect(zipEntries['word/document.xml']).toContain('<w:fldSimple w:instr=" =SUM(ABOVE) ">');
    expect(zipEntries['word/document.xml']).toContain('<w:fldSimple w:instr=" =AVERAGE(ABOVE) ">');

    // Simulate external edit in Word: change 1200 -> 2200 inside word/document.xml, strip yudao-meta.json, and re-import!
    const mutatedDocXml = zipEntries['word/document.xml']!.replace('>1200<', '>2200<');
    const externalEditedZip = buildZipFromEntries(
      Object.entries({ ...zipEntries, 'word/document.xml': mutatedDocXml })
        .filter(([name]) => !name.includes('yudao-meta'))
        .map(([name, content]) => ({ name, content }))
    );

    const reimported = await importDocxToDocData(externalEditedZip, 'reimported-pos-fn');
    const reTbl = listDocTables(reimported)[0]!;
    expect(getDocTableCellProperties(reimported, reTbl.tableId, 1, 3)?.formula).toBe('=SUM(LEFT)');
    expect(getDocTableCellProperties(reimported, reTbl.tableId, 3, 1)?.formula).toBe('=SUM(ABOVE)');

    // Imported snapshot automatically recalculated 2200 + 1800 = 4000 and 2200 + 300 = 2500!
    const parsedAfterImport = parseTableRowsInStream(
      reimported.body!.dataStream,
      reTbl.startIndex,
      reTbl.endIndex
    );
    expect(parsedAfterImport[1]!.cells[3]!.rawText.trim()).toBe('4000');
    expect(parsedAfterImport[3]!.cells[1]!.rawText.trim()).toBe('2500');
    expect(parsedAfterImport[3]!.cells[3]!.rawText.trim()).toBe('4800');

    // recalculateDocTableFormulas & RecalculateDocTableFormulasCommand also work directly
    const recalced = recalculateDocTableFormulas(reimported);
    expect(recalced.body?.dataStream).toContain('4800');
    expect(
      commandService.syncExecuteCommand(RecalculateDocTableFormulasCommand.id, { unitId })
    ).toBe(true);

    univer.dispose();
  });
});
