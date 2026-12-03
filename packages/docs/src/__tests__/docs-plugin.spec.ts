import { deflateRawSync } from 'node:zlib';
import {
  BooleanNumber,
  DataStreamTreeTokenType,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  Univer,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { RichTextEditingMutation, UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  DocIoTargetError,
  DocxImportError,
  exportDocHtmlString,
  exportDocxBytes,
  IDocIoService,
  IDocSdtService,
  inspectDocxExportCapabilities,
  listDocTables,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  UniverDocsExtPlugin,
  YUDAO_DOCS_TEMPLATE_RESOURCE,
} from '../index';

function makeTestZip(
  entries: Array<{ name: string; content: string | Uint8Array; deflate?: boolean }>
): Uint8Array {
  const enc = new TextEncoder();
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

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

  for (const e of entries) {
    const nameBytes = enc.encode(e.name);
    const raw = typeof e.content === 'string' ? enc.encode(e.content) : e.content;
    const compressed = e.deflate ? new Uint8Array(deflateRawSync(raw)) : raw;
    const method = e.deflate ? 8 : 0;
    const crc = crc32(raw);

    const lh = new Uint8Array(30 + nameBytes.length + compressed.length);
    const lhv = new DataView(lh.buffer);
    lhv.setUint32(0, 0x04034b50, true);
    lhv.setUint16(4, 20, true);
    lhv.setUint16(8, method, true);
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
    chv.setUint16(10, method, true);
    chv.setUint32(16, crc, true);
    chv.setUint32(20, compressed.length, true);
    chv.setUint32(24, raw.length, true);
    chv.setUint16(28, nameBytes.length, true);
    chv.setUint32(42, offset, true);
    ch.set(nameBytes, 46);
    centralParts.push(ch);

    offset += lh.length;
  }

  const cdLen = centralParts.reduce((a, b) => a + b.length, 0);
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

describe('@yudaocode/univer-docs SDT controls, table row loops, view mode, multi-instance & DOCX IO', () => {
  it('creates structured SDT controls, enforces validation/form extraction, supports undo/redo, and fills datasets', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);

    const univerAPI = FUniver.newAPI(univer);
    const initialDoc = buildStructuredDocData({
      title: 'Sales Contract',
      paragraphs: [
        {
          segments: [
            '甲方：',
            {
              sdt: {
                id: 'sdt-party-a',
                kind: 'text',
                alias: '甲方名称',
                tag: 'partyA',
                bindingPath: 'partyA.name',
                required: true,
                lock: 'sdtLocked',
              },
              value: '',
            },
            '  乙方：',
            {
              sdt: {
                id: 'sdt-party-b',
                kind: 'text',
                alias: '乙方名称',
                tag: 'partyB',
                lock: 'contentLocked',
              },
              value: '芋道科技',
            },
          ],
        },
      ],
    });

    const doc = univerAPI.createEnterpriseDoc(initialDoc);
    expect(doc.getSdtControls().length).toBe(2);

    const check1 = doc.validateForm();
    expect(check1.valid).toBe(false);
    expect(check1.issues.length).toBe(1);
    expect(check1.issues[0].tag).toBe('partyA');

    expect(doc.updateSdtValue('sdt-party-b', '篡改名称')).toBe(false);
    expect(doc.getFormValues().partyB).toBe('芋道科技');

    expect(
      doc.insertSdtControl(
        {
          id: 'sdt-tax',
          kind: 'checkbox',
          alias: '含税',
          tag: 'taxIncluded',
          bindingPath: 'options.tax',
          lock: 'sdtLocked',
        },
        false
      )
    ).toBe(true);
    expect(doc.getSdtControls().length).toBe(3);
    expect(doc.getFormValues().taxIncluded).toBe(false);

    await univerAPI.undo();
    expect(doc.getSdtControls().length).toBe(2);

    await univerAPI.redo();
    expect(doc.getSdtControls().length).toBe(3);

    expect(
      doc.fillDataset({
        partyA: { name: '深圳智慧医疗集团' },
        options: { tax: true },
      })
    ).toBe(true);

    const check2 = doc.validateForm();
    expect(check2.valid).toBe(true);
    expect(check2.values.partyA).toBe('深圳智慧医疗集团');
    expect(check2.values.taxIncluded).toBe(true);

    univer.dispose();
  });

  it('expands Word detail table rows (0 / 1 / 200 rows) with Chinese hash #{set.field} keys and persists YUDAO_DOCS_TEMPLATE_RESOURCE', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const makeContractTableDoc = () =>
      buildStructuredDocData({
        title: 'Detail Table Loop',
        blocks: [
          { segments: ['合同号：#{合同.编号}'] },
          {
            kind: 'table',
            tableId: 'tbl-items',
            repeatHeaderRow: true,
            rows: [
              ['序号', '品名', '含税金额'],
              ['${#销售明细._index}', '#{销售明细.品名}', '#{销售明细.金额-含税}'],
              ['合计备注', { text: '共 #{汇总.笔数} 笔', colSpan: 2 }],
            ],
          },
          { segments: ['签署方：#{合同.甲方}'] },
        ],
      });

    // 1. Configure row loop via facade command & verify persistence in IDocumentData.resources
    const doc = univerAPI.createEnterpriseDoc(makeContractTableDoc());
    expect(
      doc.setTableRowLoop('tbl-items', 1, {
        listKey: '销售明细',
        repeatHeaderRow: true,
        emptyStrategy: 'placeholder',
        emptyPlaceholderText: '暂无采购明细',
      })
    ).toBe(true);

    const savedMeta = readDocTemplateMetadataFromSnapshot(doc.save());
    expect(savedMeta.tableRowLoops?.['tbl-items:1']?.listKey).toBe('销售明细');
    expect(
      doc.save().resources?.some((r) => r.name === YUDAO_DOCS_TEMPLATE_RESOURCE)
    ).toBe(true);

    // 2. Test 0 rows -> placeholder strategy keeps header + 1 placeholder row + footer row = 3 rows
    expect(
      doc.fillDataset({
        合同: { 编号: 'HT-000', 甲方: '华东集团' },
        销售明细: [],
        汇总: { 笔数: 0 },
      })
    ).toBe(true);
    let tables = doc.getTables();
    expect(tables.length).toBe(1);
    expect(tables[0].rowCount).toBe(3);
    expect(tables[0].rows[1].cellTexts[0]).toBe('暂无采购明细');
    expect(tables[0].rows[2].cellTexts[1]).toBe('共 0 笔');

    // Undo restores template!
    await univerAPI.undo();
    expect(doc.getTables()[0].rows[1].cellTexts[1]).toBe('#{销售明细.品名}');

    // 3. Test 0 rows with 'remove' strategy -> header + footer = 2 rows
    doc.setTableRowLoop('tbl-items', 1, {
      listKey: '销售明细',
      repeatHeaderRow: true,
      emptyStrategy: 'remove',
    });
    doc.fillDataset({
      合同: { 编号: 'HT-REMOVE', 甲方: '华南集团' },
      销售明细: [],
      汇总: { 笔数: 0 },
    });
    expect(doc.getTables()[0].rowCount).toBe(2);
    expect(doc.getTables()[0].rows[1].cellTexts[0]).toBe('合计备注');

    await univerAPI.undo();

    // 4. Test 1 row expansion
    doc.setTableRowLoop('tbl-items', 1, {
      listKey: '销售明细',
      repeatHeaderRow: true,
      emptyStrategy: 'keep-blank',
    });
    doc.fillDataset({
      合同: { 编号: 'HT-001', 甲方: '单行客户' },
      销售明细: [{ 品名: 'AI推理一体机', '金额-含税': '¥128,000' }],
      汇总: { 笔数: 1 },
    });
    tables = doc.getTables();
    expect(tables[0].rowCount).toBe(3);
    expect(tables[0].rows[1].cellTexts).toEqual(['1', 'AI推理一体机', '¥128,000']);

    await univerAPI.undo();

    // 5. Test 200 rows expansion + tblHeader repeatHeaderRow preserved
    const rows200 = Array.from({ length: 200 }, (_, i) => ({
      品名: `设备节点-${i + 1}`,
      '金额-含税': `${(i + 1) * 100}`,
    }));
    doc.fillDataset({
      合同: { 编号: 'HT-200', 甲方: '超算中心' },
      销售明细: rows200,
      汇总: { 笔数: 200 },
    });

    const snap200 = doc.save();
    tables = listDocTables(snap200);
    expect(tables[0].rowCount).toBe(202); // 1 header + 200 detail + 1 summary
    expect(tables[0].repeatHeaderRow).toBe(true);
    expect(snap200.tableSource?.['tbl-items']?.tableRows[0]?.repeatHeaderRow).toBe(BooleanNumber.TRUE);
    expect(tables[0].rows[1].cellTexts).toEqual(['1', '设备节点-1', '100']);
    expect(tables[0].rows[200].cellTexts).toEqual(['200', '设备节点-200', '20000']);
    expect(tables[0].rows[201].cellTexts[1]).toBe('共 200 笔');
    expect(snap200.body?.dataStream).toContain('签署方：超算中心');

    univer.dispose();
  });

  it('enforces strict read-only mode (mode: "view") and isolates multiple Univer instances without focus stealing', async () => {
    const univerA = new Univer({ locale: LocaleType.ZH_CN });
    univerA.registerPlugin(UniverRenderEnginePlugin);
    univerA.registerPlugin(UniverDocsPlugin);
    univerA.registerPlugin(UniverDocsExtPlugin, { mode: 'view', autoFocus: false });
    const apiA = FUniver.newAPI(univerA);

    // Create two units in the same Univer instance: creating doc2 should NOT steal focus from doc1 when autoFocus is false
    const doc1 = apiA.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-1',
        title: 'Doc 1',
        paragraphs: [
          {
            segments: [
              '甲方：',
              {
                sdt: { id: 'sdt-1', kind: 'text', alias: '甲方', tag: 'partyA', lock: 'unlocked' },
                value: '初始甲方',
              },
            ],
          },
        ],
      })
    );
    const instSrv = univerA.__getInjector().get(IUniverInstanceService);
    instSrv.focusUnit('doc-1');
    expect(instSrv.getFocusedUnit()?.getUnitId()).toBe('doc-1');

    const doc2 = apiA.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-2',
        title: 'Doc 2',
        paragraphs: [{ segments: ['第二份文档'] }],
      })
    );
    // Focus remains on doc-1!
    expect(instSrv.getFocusedUnit()?.getUnitId()).toBe('doc-1');

    // In 'view' mode, snapshot.disabled is true and all mutating commands are blocked
    expect(doc1.getMode()).toBe('view');
    expect(doc1.save().disabled).toBe(true);

    const cmdSrv = univerA.__getInjector().get(ICommandService);
    expect(doc1.updateSdtValue('sdt-1', '试图修改')).toBe(false);
    expect(doc1.insertSdtControl({ alias: '新增' }, 'x')).toBe(false);
    expect(doc1.fillDataset({ partyA: '试图填充' })).toBe(false);
    expect(doc1.getFormValues().partyA).toBe('初始甲方');

    // Direct RichTextEditingMutation is also safely ignored when snapshot.disabled === true
    cmdSrv.syncExecuteCommand(RichTextEditingMutation.id, {
      unitId: 'doc-1',
      actions: [{ actionName: 'i', index: 0, body: { dataStream: 'HACK' }, len: 4 }],
      textRanges: [],
    });
    expect(doc1.save().body?.dataStream.startsWith('HACK')).toBe(false);

    // Switch doc2 to 'design' mode while doc1 stays 'view' -> isolated per-unit mode!
    expect(doc2.setMode('design')).toBe(true);
    expect(doc2.getMode()).toBe('design');
    expect(doc1.getMode()).toBe('view');
    expect(doc2.insertSdtControl({ id: 'sdt-d2', alias: '备注', tag: 'memo' }, '可编辑')).toBe(true);
    expect(doc2.getFormValues().memo).toBe('可编辑');

    // Separate second Univer instance has its own DI IDocSdtService state
    const univerB = new Univer({ locale: LocaleType.ZH_CN });
    univerB.registerPlugin(UniverRenderEnginePlugin);
    univerB.registerPlugin(UniverDocsPlugin);
    univerB.registerPlugin(UniverDocsExtPlugin, { mode: 'design' });
    expect(univerB.__getInjector().get(IDocSdtService)).not.toBe(
      univerA.__getInjector().get(IDocSdtService)
    );

    univerA.dispose();
    univerB.dispose();
  });

  it('round-trips multi-part DOCX (tables, page breaks, headers/footers, images, styles, SDT) and throws explicit DocxImportError on invalid/unsupported archives', async () => {
    const png1x1Base64 =
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

    const richDoc = buildStructuredDocData({
      id: 'doc-rich',
      title: 'Multi-part Contract',
      blocks: [
        {
          segments: [
            { text: '采购总合同', style: { ff: 'SimSun', fs: 18, bl: 1, cl: { rgb: '#b91c1c' } } },
            '  编号：',
            {
              sdt: {
                id: 'sdt-no',
                kind: 'text',
                alias: '合同编号',
                tag: 'contractNo',
                lock: 'sdtLocked',
              },
              value: 'HT-2026-888',
            },
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl-main',
          repeatHeaderRow: true,
          rows: [
            ['阶段', '说明', '金额'],
            ['首付款', { text: '合同签订 5 日内支付', colSpan: 1 }, '¥50,000'],
          ],
        },
        {
          segments: [{ pageBreak: true }, `附件图示：\b`],
        },
      ],
    });

    // Attach header, footer, and inline image drawing
    const imgBlockIndex = richDoc.body!.dataStream.indexOf('\b');
    richDoc.body!.customBlocks = [{ startIndex: imgBlockIndex, blockId: 'drawing-logo' }];
    (richDoc as any).drawings = {
      'drawing-logo': {
        drawingId: 'drawing-logo',
        imageSourceType: 'BASE64',
        source: png1x1Base64,
        docTransform: { size: { width: 80, height: 40 } },
      },
    };
    richDoc.headers = {
      'hdr-1': {
        headerId: 'hdr-1',
        body: {
          dataStream: '芋道企业标准合同页眉\r\n',
          paragraphs: [{ startIndex: 10, paragraphId: 'p-hdr-1' }],
          sectionBreaks: [{ startIndex: 11, sectionId: 's-hdr-1' }],
        },
      },
    };
    richDoc.footers = {
      'ftr-1': {
        footerId: 'ftr-1',
        body: {
          dataStream: '机密文件 · 请勿外传\r\n',
          paragraphs: [{ startIndex: 11, paragraphId: 'p-ftr-1' }],
          sectionBreaks: [{ startIndex: 12, sectionId: 's-ftr-1' }],
        },
      },
    };

    const cap = inspectDocxExportCapabilities(richDoc);
    expect(cap.tableCount).toBe(1);
    expect(cap.imageCount).toBe(1);
    expect(cap.headerCount).toBe(1);
    expect(cap.footerCount).toBe(1);
    expect(cap.sdtCount).toBe(1);
    expect(cap.pageBreakCount).toBe(1);

    const docxBytes = await exportDocxBytes(richDoc);
    expect(docxBytes[0]).toBe(0x50);
    expect(docxBytes[1]).toBe(0x4b);

    const report = await parseDocxBytesWithReport(docxBytes, 'Reimported Rich');
    const imported = report.documentData;
    expect(imported.body?.tables?.length).toBe(1);
    const importedTableId = imported.body!.tables![0].tableId;
    expect(imported.tableSource?.[importedTableId]?.tableRows.length).toBe(2);
    expect(imported.tableSource?.[importedTableId]?.tableRows[0]?.repeatHeaderRow).toBe(
      BooleanNumber.TRUE
    );
    expect(imported.body?.customRanges?.length).toBe(1);
    expect(imported.body?.dataStream).toContain('HT-2026-888');
    expect(imported.body?.dataStream).toContain(DataStreamTreeTokenType.PAGE_BREAK);
    expect(Object.keys(imported.headers ?? {}).length).toBe(1);
    expect(Object.keys(imported.footers ?? {}).length).toBe(1);
    expect(Object.keys((imported as any).drawings ?? {}).length).toBe(1);
    expect(imported.body?.textRuns?.some((r) => r.ts?.ff === 'SimSun' && r.ts?.bl === 1)).toBe(
      true
    );

    // Explicit error checks — NEVER return a silent placeholder document!
    await expect(parseDocxBytesToDocData(new Uint8Array([1, 2, 3, 4]))).rejects.toThrow(
      DocxImportError
    );
    const zipWithoutDocXml = makeTestZip([{ name: '[Content_Types].xml', content: '<Types/>' }]);
    await expect(parseDocxBytesToDocData(zipWithoutDocXml)).rejects.toMatchObject({
      code: 'MISSING_DOCUMENT_XML',
    });

    const deflatedDocx = makeTestZip([
      {
        name: 'word/document.xml',
        content:
          '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Deflated Hello</w:t></w:r><w:sectPr/></w:p><w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p><w:sectPr/></w:body></w:document>',
        deflate: true,
      },
    ]);

    // Real DEFLATE decompression + structured fidelity warnings for <w:pict>, <v:textbox>, multi-sectPr
    const deflatedReport = await parseDocxBytesWithReport(deflatedDocx);
    expect(deflatedReport.documentData.body?.dataStream).toContain('Deflated Hello');
    const warningCodes = deflatedReport.warnings.map((w) => w.code);
    expect(warningCodes).toContain('UNSUPPORTED_SHAPE');
    expect(warningCodes).toContain('UNSUPPORTED_TEXTBOX');
    expect(warningCodes).toContain('MULTI_SECTION_FLATTENED');

    // Simulated environment without DecompressionStream -> falls back cleanly to pure-TS inflateRawSync
    const origDS = globalThis.DecompressionStream;
    (globalThis as any).DecompressionStream = undefined;
    try {
      const fallbackParsed = await parseDocxBytesToDocData(deflatedDocx);
      expect(fallbackParsed.body?.dataStream).toContain('Deflated Hello');
    } finally {
      globalThis.DecompressionStream = origDS;
    }

    // Unsupported non-DEFLATE ZIP method (e.g. method=99 AES/BZIP2) -> explicit DECOMPRESSION_UNSUPPORTED error
    const unsupportedMethodZip = new Uint8Array(deflatedDocx);
    const uzView = new DataView(unsupportedMethodZip.buffer);
    uzView.setUint16(8, 99, true);
    for (let p = 0; p + 12 < unsupportedMethodZip.length; p++) {
      if (uzView.getUint32(p, true) === 0x02014b50) {
        uzView.setUint16(p + 10, 99, true);
      }
    }
    await expect(parseDocxBytesToDocData(unsupportedMethodZip)).rejects.toMatchObject({
      code: 'DECOMPRESSION_UNSUPPORTED',
    });

    // Print HTML includes rendered table + page break + red header + watermark
    const html = exportDocHtmlString(
      richDoc,
      {},
      { redHeaderTitle: '芋道集团红头文件', watermarkText: '严禁外传' }
    );
    expect(html).toContain('<table');
    expect(html).toContain('首付款');
    expect(html).toContain('page-break-after:always');
    expect(html).toContain('芋道集团红头文件');
    expect(html).toContain('严禁外传');

    // Backend IO SPI override still works cleanly
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const hookedDoc = univerAPI.createEnterpriseDoc(richDoc);
    const backendExport = vi.fn(async () => new TextEncoder().encode('PK-BACKEND-DOCX'));
    univer.__getInjector().get(IDocIoService).setAdapter({
      name: 'yudao-docx-backend',
      exportDoc: backendExport,
    });
    const hookedBytes = await hookedDoc.exportDocx();
    expect(backendExport).toHaveBeenCalledTimes(1);
    expect(new TextDecoder().decode(hookedBytes)).toBe('PK-BACKEND-DOCX');
    univer.dispose();
  });

  it('supports v0.3.0 structured contract capabilities: radio/multiSelect/number SDT controls, risk keyword auto-highlight alerts, visibleIf clause pruning, TOC catalog, in-table formulas (=SUM/CNMONEY), straddle seal & line numbers, and version history', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const contractDoc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-v030',
        title: '软件定制开发主合同',
        blocks: [
          {
            segments: [
              { text: '一、结算与争议条款', style: { fs: 15, bl: 1 } },
            ],
          },
          {
            segments: [
              '第一条 争议解决：',
              {
                sdt: {
                  id: 'sdt-dispute',
                  kind: 'radio',
                  alias: '争议管辖',
                  tag: 'disputeMode',
                  lock: 'sdtLocked',
                  listItems: [
                    { displayText: '甲方所在地法院诉讼', value: 'court' },
                    { displayText: '上海国际仲裁院仲裁', value: 'arb' },
                  ],
                },
                value: 'arb',
              },
              '；交付物：',
              {
                sdt: {
                  id: 'sdt-deliverables',
                  kind: 'multiSelect',
                  alias: '交付物清单',
                  tag: 'deliverables',
                  lock: 'sdtLocked',
                  listItems: [
                    { displayText: '源码包', value: 'src' },
                    { displayText: '镜像包', value: 'img' },
                    { displayText: '等保报告', value: 'sec' },
                  ],
                },
                value: 'src,sec',
              },
              '；质保期（月）：',
              {
                sdt: {
                  id: 'sdt-warranty',
                  kind: 'number',
                  alias: '质保月数',
                  tag: 'warrantyMonths',
                  lock: 'sdtLocked',
                  min: 6,
                  max: 60,
                  required: true,
                },
                value: '3',
              },
            ],
          },
          {
            segments: [
              '第二条 违约责任：',
              {
                sdt: {
                  id: 'sdt-liability',
                  kind: 'text',
                  alias: '赔偿责任条款',
                  tag: 'liabilityClause',
                  lock: 'sdtLocked',
                  highlightRules: [
                    { keyword: '无限连带', level: 'danger', message: '高危条款：触发无限连带赔偿预警' },
                  ],
                },
                value: '乙方承担无限连带赔偿责任',
              },
              {
                sdt: {
                  id: 'sdt-stage-note',
                  kind: 'text',
                  alias: '分期补充说明',
                  tag: 'stageNote',
                  lock: 'sdtLocked',
                  visibleIf: 'payMode==stage',
                },
                value: '按三期里程碑验收付款',
              },
            ],
          },
          {
            kind: 'table',
            tableId: 'tbl-quote',
            rows: [
              ['模块', '单价', '数量', '小计'],
              ['报表引擎', '12000', '2', '=B2*C2'],
              ['协同模块', '8000', '3', '=B3*C3'],
              ['含税合计', '', '=CNMONEY(D5)', '=SUM(ABOVE)'],
            ],
          },
        ],
      })
    );

    // 1. TOC outline extraction (`一、...`, `第一条 ...`, `第二条 ...`)
    const catalog = contractDoc.getCatalog();
    expect(catalog.length).toBe(3);
    expect(catalog[0]).toMatchObject({ level: 1, title: '一、结算与争议条款' });
    expect(catalog[1].level).toBe(2);

    // 2. Radio / MultiSelect / Number values + Risk Alert + Min-Range Validation
    const v1 = contractDoc.validateForm();
    expect(v1.values.disputeMode).toBe('arb');
    expect(v1.values.deliverables).toBe('src,sec');
    expect(v1.valid).toBe(false);
    expect(v1.issues.some((it) => it.tag === 'warrantyMonths' && it.message.includes('不能小于 6'))).toBe(true);
    expect(v1.riskAlerts.length).toBe(1);
    expect(v1.riskAlerts[0]).toMatchObject({
      tag: 'liabilityClause',
      keyword: '无限连带',
      level: 'danger',
    });

    // Save milestone version before fixing & evaluating formulas
    const verInit = contractDoc.saveVersion('法务审核前初稿');
    expect(verInit?.id).toBeTruthy();

    // Fix number within [6, 60] -> form becomes valid!
    expect(contractDoc.updateSdtValue('sdt-warranty', '24')).toBe(true);
    expect(contractDoc.validateForm().valid).toBe(true);

    // 3. Evaluate Word In-Table Formulas (`=B2*C2`, `=B3*C3`, `=SUM(ABOVE)`, `=CNMONEY(...)`)
    // Note: in row 4 (`含税合计`), put `=SUM(ABOVE)` in col D (D4) and let's check computed values!
    expect(contractDoc.evaluateTableFormulas()).toBe(true);
    const evaluatedTables = contractDoc.getTables();
    expect(evaluatedTables[0].rows[1].cellTexts[3]).toBe('24000');
    expect(evaluatedTables[0].rows[2].cellTexts[3]).toBe('24000');
    expect(evaluatedTables[0].rows[3].cellTexts[3]).toBe('48000');

    // 4. Dataset `visibleIf` pruning (`payMode: 'full'` != `'stage'` -> `sdt-stage-note` pruned!)
    contractDoc.fillDataset({ payMode: 'full' });
    expect(contractDoc.getSdtControls().some((c) => c.id === 'sdt-stage-note')).toBe(false);

    // 5. Print HTML with Straddle Seal (`骑缝章`), Legal Line Numbers, Handwritten Signature, and Risk Badge
    const printHtml = await contractDoc.exportHtml(undefined, {
      straddleSealText: '芋道科技合同章',
      showLineNumbers: true,
      signatureImageDataUrl: 'data:image/png;base64,iVBORw0KGgo=',
    });
    expect(printHtml).toContain('yudao-straddle-seal');
    expect(printHtml).toContain('合同骑缝专用章');
    expect(printHtml).toContain('yudao-doc-lineno');
    expect(printHtml).toContain('yudao-doc-signature');
    expect(printHtml).toContain('data-sdt-risk="无限连带"');

    // 6. Version History rollback restores `sdt-stage-note` and initial `warrantyMonths = 3`
    expect(contractDoc.restoreVersion(verInit!.id)).toBe(true);
    expect(contractDoc.getSdtControls().some((c) => c.id === 'sdt-stage-note')).toBe(true);
    expect(contractDoc.getFormValues().warrantyMonths).toBe('3');

    // 7. Dual-target per-operation IO (`browser` vs `server`) + Zero Silent Fallback (D10)
    expect(inspectDocxExportCapabilities(contractDoc.save()).snapshotByteSize).toBeGreaterThan(100);
    await expect(contractDoc.exportDocx(undefined, { target: 'server' })).rejects.toThrow(
      DocIoTargetError
    );

    const srvDocImport = vi.fn(async () => buildStructuredDocData({ title: 'Server Imported' }));
    const srvDocExport = vi.fn(async () => new TextEncoder().encode('PK-POI-DOCX'));
    univer.__getInjector().get(IDocIoService).setAdapter({
      name: 'custom-word-poi',
      importDoc: srvDocImport,
      exportDoc: srvDocExport,
    });
    expect(contractDoc.getIoCapabilities().recommendedDefaultTarget).toBe('server');
    expect(new TextDecoder().decode(await contractDoc.exportDocx(undefined, { target: 'server' }))).toBe(
      'PK-POI-DOCX'
    );
    const localDocx = await contractDoc.exportDocx(undefined, { target: 'browser' });
    expect(localDocx[0]).toBe(0x50);
    expect(srvDocExport).toHaveBeenCalledTimes(1);

    const badDocx = new File([new Uint8Array([4, 5, 6])], 'corrupt.docx');
    await expect(contractDoc.importDocFile(badDocx, { target: 'browser' })).rejects.toMatchObject({
      name: 'DocxImportError',
      suggestedFallback: 'server',
    });
    expect(srvDocImport).not.toHaveBeenCalled();

    univer.dispose();
  });
});
