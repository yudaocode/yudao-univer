import { ICommandService, LocaleType, RedoCommand, Tools, UndoCommand, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { RichTextEditingMutation, UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import { FEnterpriseDocument } from '../facade';
import '../facade';
import {
  buildStructuredDocData,
  exportDocHtmlString,
  exportDocToOdtBytes,
  exportDocToPdfBytes,
  exportDocxBytes,
  getDocListsFromSnapshot,
  getDocPageBorderAndGutterFromSnapshot,
  getDocSignatureFromSnapshot,
  getParagraphTabStops,
  IDocIoService,
  importOdtBytes,
  inflateRawSync,
  insertDocListInSnapshot,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  setDocPageBorderAndGutterInSnapshot,
  setParagraphTabStopsInSnapshot,
  signDocSnapshotWithDigest,
  spliceDocumentBodySpan,
  UniverDocsExtPlugin,
  verifyDocSnapshotSignature,
  writeDocTemplateMetadataToSnapshot,
} from '../index';

function unpackZipArchive(zipBytes: Uint8Array): Map<string, Uint8Array> {
  const dec = new TextDecoder('utf-8');
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let eocdOffset = -1;
  for (let i = zipBytes.length - 22; i >= Math.max(0, zipBytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new Error('Invalid ZIP archive: missing EOCD record');
  }
  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let cdPos = view.getUint32(eocdOffset + 16, true);
  const out = new Map<string, Uint8Array>();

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
      method === 8 ? new Uint8Array(inflateRawSync(compSlice)) : new Uint8Array(compSlice);
    out.set(name, rawBytes);
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

const CRC32_TBL = (() => {
  const tbl = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    tbl[i] = c >>> 0;
  }
  return tbl;
})();

function crc32Pure(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC32_TBL[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function packStoreZipPure(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = enc.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? enc.encode(f.content) : f.content;
    return { nameBytes, dataBytes, crc: crc32Pure(dataBytes), offset: 0 };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.dataBytes.length;
  }
  let centralTotal = 0;
  for (const e of entries) {
    centralTotal += 46 + e.nameBytes.length;
  }

  const out = new Uint8Array(localTotal + centralTotal + 22);
  const view = new DataView(out.buffer);
  let pos = 0;
  for (const e of entries) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, 0, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.dataBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.dataBytes, pos);
    pos += e.dataBytes.length;
  }
  const cdStart = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.dataBytes.length, true);
    view.setUint32(pos + 24, e.dataBytes.length, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint32(pos + 42, e.offset, true);
    pos += 46;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
  }
  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 8, entries.length, true);
  view.setUint16(pos + 10, entries.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, cdStart, true);
  return out;
}

function createFacadeEnv() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('Wave 4B: OpenDocument .odt Import, Page Borders & Binding Gutter, Decimal/Bar Tab-Stops & Digital Document Seal', () => {
  it('1. completes bidirectional OpenDocument .odt round-trip (exportDocToOdtBytes -> importOdtBytes) for headings (1-6), styled spans, merged tables & lists, and wires DocIoService', async () => {
    const baseSnap = buildStructuredDocData({
      id: 'odt_src_doc',
      title: '开放文档格式双向互通协议',
      blocks: [
        {
          kind: 'paragraph',
          paragraphStyle: { namedStyleType: 1, horizontalAlign: 2 },
          segments: [{ text: '第一章 总则与适用范围', style: { bl: 1, fs: 18 } }],
        },
        {
          kind: 'paragraph',
          paragraphStyle: { namedStyleType: 2 },
          segments: [{ text: '1.1 关键条款摘要', style: { bl: 1, fs: 15 } }],
        },
        {
          kind: 'paragraph',
          paragraphStyle: { namedStyleType: 6 },
          segments: [{ text: '六级细则说明', style: { bl: 1, fs: 13 } }],
        },
        {
          kind: 'paragraph',
          segments: [
            '本条款包含',
            { text: '加粗重点', style: { bl: 1 } },
            '、',
            { text: '斜体批注', style: { it: 1 } },
            '、',
            { text: '下划线承诺', style: { ul: { s: 1 } } },
            '以及',
            { text: '红色违约警示', style: { bl: 1, cl: { rgb: '#D93025' }, fs: 14 } },
            '。',
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl_deliverables',
          rows: [
            [
              { text: '交付阶段汇总', colSpan: 2, style: { bl: 1 } },
              { text: '', colSpan: 0, rowSpan: 1 },
              { text: '验收金额', style: { bl: 1, cl: { rgb: '#1E40AF' } } },
            ],
            ['首期部署', '完成核心引擎上线', '¥180,000'],
            ['终验归档', '全量自动化回归通过', '¥120,000'],
          ],
        },
      ],
    });

    // Append ordered & bulleted list items so `<text:list>` round-trips as well
    const withOrdered1 = insertDocListInSnapshot(baseSnap, {
      listId: 'lst_order_1',
      glyphType: 'decimal',
      nestingLevel: 0,
      text: '签署保密协议并完成资质核验',
    });
    const withOrdered2 = insertDocListInSnapshot(withOrdered1.snapshot, {
      listId: 'lst_order_1',
      glyphType: 'decimal',
      nestingLevel: 1,
      text: '核验营业执照与授权委托书原件',
    });
    const sourceWithLists = insertDocListInSnapshot(withOrdered2.snapshot, {
      listId: 'lst_bullet_1',
      glyphType: 'bullet',
      nestingLevel: 0,
      text: '提供双活容灾备份方案',
    }).snapshot;

    const odtBytes = exportDocToOdtBytes(sourceWithLists);
    const zipEntries = unpackZipArchive(odtBytes);
    const contentXml = new TextDecoder().decode(zipEntries.get('content.xml')!);
    const stylesXml = new TextDecoder().decode(zipEntries.get('styles.xml')!);
    expect(contentXml).toContain('<text:h text:outline-level="1"');
    expect(contentXml).toContain('<text:h text:outline-level="2"');
    expect(contentXml).toContain('<text:h text:outline-level="6"');
    expect(contentXml).toContain('<table:table ');
    expect(contentXml).toContain('<table:covered-table-cell/>');
    expect(contentXml).toContain('<text:list text:style-name="L_decimal">');
    expect(contentXml).toContain('<text:list text:style-name="L_bullet">');
    expect(stylesXml).toContain('<text:list-style style:name="L_decimal">');

    // Re-import via `importOdtBytes`
    const reimported = importOdtBytes(odtBytes, 'odt_reimported_id');
    expect(reimported.id).toBe('odt_reimported_id');
    expect(reimported.title).toBe('开放文档格式双向互通协议');

    const stream = reimported.body?.dataStream ?? '';
    expect(stream).toContain('第一章 总则与适用范围');
    expect(stream).toContain('1.1 关键条款摘要');
    expect(stream).toContain('六级细则说明');
    expect(stream).toContain('加粗重点');
    expect(stream).toContain('斜体批注');
    expect(stream).toContain('下划线承诺');
    expect(stream).toContain('红色违约警示');
    expect(stream).toContain('交付阶段汇总');
    expect(stream).toContain('¥180,000');
    expect(stream).toContain('签署保密协议并完成资质核验');
    expect(stream).toContain('核验营业执照与授权委托书原件');
    expect(stream).toContain('提供双活容灾备份方案');

    // Check heading levels 1, 2, 6
    const sortedParas = [...(reimported.body?.paragraphs ?? [])].sort(
      (a, b) => a.startIndex - b.startIndex
    );
    expect((sortedParas[0]?.paragraphStyle as any)?.namedStyleType).toBe(1);
    expect((sortedParas[0]?.paragraphStyle as any)?.horizontalAlign).toBe(2);
    expect((sortedParas[1]?.paragraphStyle as any)?.namedStyleType).toBe(2);
    expect((sortedParas[2]?.paragraphStyle as any)?.namedStyleType).toBe(6);

    // Check bold / italic / underline / hex color textRuns
    const runs = reimported.body?.textRuns ?? [];
    const redIdx = stream.indexOf('红色违约警示');
    const redRun = runs.find((r) => r.st <= redIdx && r.ed >= redIdx + 6);
    expect(redRun?.ts?.bl).toBe(1);
    expect(redRun?.ts?.cl?.rgb).toBe('#D93025');
    expect(redRun?.ts?.fs).toBe(14);

    const italicIdx = stream.indexOf('斜体批注');
    const italicRun = runs.find((r) => r.st <= italicIdx && r.ed >= italicIdx + 4);
    expect(italicRun?.ts?.it).toBe(1);

    const ulIdx = stream.indexOf('下划线承诺');
    const ulRun = runs.find((r) => r.st <= ulIdx && r.ed >= ulIdx + 5);
    expect(ulRun?.ts?.ul?.s).toBe(1);

    // Check table structure & merged cell span
    expect(reimported.body?.tables?.length).toBe(1);
    const tblId = reimported.body!.tables![0]!.tableId;
    const tblDef = reimported.tableSource?.[tblId];
    expect(tblDef?.tableRows?.length).toBe(3);
    expect(tblDef?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(2);

    // Check imported list paragraphs & definitions
    const importedLists = getDocListsFromSnapshot(reimported);
    expect(importedLists.length).toBe(3);
    expect(importedLists[0]?.glyphType).toBe('decimal');
    expect(importedLists[0]?.nestingLevel).toBe(0);
    expect(importedLists[1]?.glyphType).toBe('decimal');
    expect(importedLists[1]?.nestingLevel).toBe(1);
    expect(importedLists[2]?.glyphType).toBe('bullet');

    // Also test external ODF archive with `styles.xml` parent inheritance & nested `<text:span>`
    const customExternalOdt = packStoreZipPure([
      { name: 'mimetype', content: 'application/vnd.oasis.opendocument.text' },
      {
        name: 'styles.xml',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
  <office:styles>
    <style:style style:name="BaseEmph" style:family="text">
      <style:text-properties fo:font-weight="bold" fo:color="#15803D"/>
    </style:style>
  </office:styles>
</office:document-styles>`,
      },
      {
        name: 'content.xml',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
  <office:automatic-styles>
    <style:style style:name="ChildSpan" style:family="text" style:parent-style-name="BaseEmph">
      <style:text-properties fo:font-style="italic" style:text-underline-style="solid"/>
    </style:style>
  </office:automatic-styles>
  <office:body>
    <office:text>
      <text:p>外层：<text:span text:style-name="BaseEmph">绿色加粗<text:span text:style-name="ChildSpan">继承并斜体下划线</text:span></text:span></text:p>
    </office:text>
  </office:body>
</office:document-content>`,
      },
    ]);
    const parsedExternal = importOdtBytes(customExternalOdt, 'ext_odt_1');
    const extStream = parsedExternal.body?.dataStream ?? '';
    expect(extStream).toContain('绿色加粗继承并斜体下划线');
    const childIdx = extStream.indexOf('继承并斜体下划线');
    const childRun = (parsedExternal.body?.textRuns ?? []).find(
      (r) => r.st <= childIdx && r.ed >= childIdx + 8
    );
    expect(childRun?.ts?.bl).toBe(1);
    expect(childRun?.ts?.it).toBe(1);
    expect(childRun?.ts?.ul?.s).toBe(1);
    expect(childRun?.ts?.cl?.rgb).toBe('#15803D');

    // Verify `DocIoService.importDoc` & `FEnterpriseDoc.importOdtBytes`
    const { univer, univerAPI } = createFacadeEnv();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({ id: 'io_odt_host', title: 'Host', paragraphs: [{ segments: ['init'] }] })
    );
    expect(doc).toBeInstanceOf(FEnterpriseDocument);

    const ioService = univer.__getInjector().get(IDocIoService);
    expect(ioService.getIoCapabilities().formats.import.odt.browser).toBe(true);
    const odtFile = new File([odtBytes.buffer as ArrayBuffer], 'archive-spec.odt', {
      type: 'application/vnd.oasis.opendocument.text',
    });
    const viaIo = await ioService.importDoc(odtFile, 'io_odt_unit', { target: 'browser' });
    expect(viaIo.id).toBe('io_odt_unit');
    expect(viaIo.body?.dataStream).toContain('第一章 总则与适用范围');
    expect(viaIo.body?.tables?.length).toBe(1);

    doc.importOdtBytes(odtBytes);
    expect(doc.save().body?.dataStream).toContain('交付阶段汇总');

    univer.dispose();
  });

  it('2. round-trips Page Borders (<w:pgBorders>), Binding Gutter (<w:pgMar w:gutter>), and Decimal/Bar Tab-Stops (<w:tabs>) across .docx, Facade & Undo/Redo', async () => {
    const { univer, univerAPI } = createFacadeEnv();
    const cmdService = univer.__getInjector().get(ICommandService);

    const initSnap = buildStructuredDocData({
      id: 'doc_pgborder_tabs',
      title: '财务审计报价表',
      blocks: [
        {
          kind: 'paragraph',
          segments: ['项目一\t12,345.67\t备注A'],
        },
        {
          kind: 'paragraph',
          segments: ['项目二\t890.50\t备注B'],
        },
      ],
    });

    const doc = univerAPI.createEnterpriseDoc(initSnap);

    // Default state before configuring page border & gutter
    expect(doc.getPageBorderAndGutter()).toEqual({
      borderStyle: 'none',
      borderColor: '#2C53F1',
      borderWidthPt: 1,
      scope: 'allPages',
      gutterPt: 0,
      gutterPosition: 'left',
    });

    // Configure dashed first-page border + 24pt top binding gutter via FEnterpriseDoc
    expect(
      doc.setPageBorderAndGutter({
        borderStyle: 'dashed',
        borderColor: '#1E40AF',
        borderWidthPt: 1.5,
        scope: 'firstPageOnly',
        gutterPt: 24,
        gutterPosition: 'top',
      })
    ).toBe(true);

    expect(doc.getPageBorderAndGutter()).toMatchObject({
      borderStyle: 'dashed',
      borderColor: '#1E40AF',
      borderWidthPt: 1.5,
      scope: 'firstPageOnly',
      gutterPt: 24,
      gutterPosition: 'top',
    });

    // Configure decimal + bar + right tab stops on paragraph 0
    expect(
      doc.setParagraphTabStops(0, [
        { positionPt: 220, alignment: 'decimal', leader: 'dot' },
        { positionPt: 340, alignment: 'bar', leader: 'none' },
        { positionPt: 440, alignment: 'right', leader: 'hyphen' },
      ])
    ).toBe(true);

    expect(doc.getParagraphTabStops(0)).toEqual([
      { positionPt: 220, alignment: 'decimal', leader: 'dot' },
      { positionPt: 340, alignment: 'bar', leader: 'none' },
      { positionPt: 440, alignment: 'right', leader: 'hyphen' },
    ]);

    // Verify Undo / Redo on both Tab-Stops & PageBorderAndGutter
    await cmdService.executeCommand(UndoCommand.id);
    expect(doc.getParagraphTabStops(0)).toEqual([]);
    await cmdService.executeCommand(UndoCommand.id);
    expect(doc.getPageBorderAndGutter().borderStyle).toBe('none');
    expect(doc.getPageBorderAndGutter().gutterPt).toBe(0);

    await cmdService.executeCommand(RedoCommand.id);
    await cmdService.executeCommand(RedoCommand.id);
    expect(doc.getPageBorderAndGutter().borderStyle).toBe('dashed');
    expect(doc.getParagraphTabStops(0).map((t) => t.alignment)).toEqual([
      'decimal',
      'bar',
      'right',
    ]);

    // Export to .docx and inspect raw OOXML in word/document.xml & word/settings.xml
    const savedSnap = doc.save();
    const docxBytes = exportDocxBytes(savedSnap);
    const docxEntries = unpackZipArchive(docxBytes);
    const documentXml = new TextDecoder().decode(docxEntries.get('word/document.xml')!);
    const settingsXml = new TextDecoder().decode(docxEntries.get('word/settings.xml')!);

    expect(documentXml).toContain(
      '<w:pgBorders w:offsetFrom="page" w:display="firstPage"><w:top w:val="dashed" w:sz="12" w:space="24" w:color="1E40AF"/>'
    );
    expect(documentXml).toContain('w:gutter="480"');
    expect(settingsXml).toContain('<w:gutterAtTop/>');
    expect(documentXml).toContain('<w:tab w:val="decimal" w:leader="dot" w:pos="4400"/>');
    expect(documentXml).toContain('<w:tab w:val="bar" w:pos="6800"/>');
    expect(documentXml).toContain('<w:tab w:val="right" w:leader="hyphen" w:pos="8800"/>');

    // Re-import full .docx
    const reimportedFull = await parseDocxBytesWithReport(docxBytes, { title: 'Reimported' });
    expect(getDocPageBorderAndGutterFromSnapshot(reimportedFull.documentData)).toMatchObject({
      borderStyle: 'dashed',
      borderColor: '#1E40AF',
      borderWidthPt: 1.5,
      scope: 'firstPageOnly',
      gutterPt: 24,
      gutterPosition: 'top',
    });
    expect(getParagraphTabStops(reimportedFull.documentData, 0)).toEqual([
      { positionPt: 220, alignment: 'decimal', leader: 'dot' },
      { positionPt: 340, alignment: 'bar', leader: 'none' },
      { positionPt: 440, alignment: 'right', leader: 'hyphen' },
    ]);

    // Strip `docProps/yudao-meta.json` to prove pure Word OOXML round-trip without custom sidecar
    const pureOoxmlFiles: Array<{ name: string; content: Uint8Array }> = [];
    for (const [entryName, entryBytes] of docxEntries.entries()) {
      if (entryName !== 'docProps/yudao-meta.json') {
        pureOoxmlFiles.push({ name: entryName, content: entryBytes });
      }
    }
    const pureOoxmlDocx = packStoreZipPure(pureOoxmlFiles);
    const reimportedPure = await parseDocxBytesWithReport(pureOoxmlDocx, { title: 'Pure OOXML' });
    expect(getDocPageBorderAndGutterFromSnapshot(reimportedPure.documentData)).toMatchObject({
      borderStyle: 'dashed',
      borderColor: '#1E40AF',
      borderWidthPt: 1.5,
      scope: 'firstPageOnly',
      gutterPt: 24,
      gutterPosition: 'top',
    });
    expect(getParagraphTabStops(reimportedPure.documentData, 0)).toEqual([
      { positionPt: 220, alignment: 'decimal', leader: 'dot' },
      { positionPt: 340, alignment: 'bar', leader: 'none' },
      { positionPt: 440, alignment: 'right', leader: 'hyphen' },
    ]);

    // Also verify HTML & PDF exporters render dashed page border & binding gutter cleanly
    const htmlOut = exportDocHtmlString(savedSnap);
    expect(htmlOut).toContain('border:1.5pt dashed #1E40AF');
    const pdfBytes = exportDocToPdfBytes(savedSnap);
    const pdfAscii = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfAscii).toContain('% PageBorder:dashed');
    expect(pdfAscii).toContain('% BindingGutter:top:24');

    // Turning borderStyle to 'none' removes pageBorder while keeping gutterPt
    const clearedBorderSnap = setDocPageBorderAndGutterInSnapshot(savedSnap, {
      borderStyle: 'none',
    });
    expect(getDocPageBorderAndGutterFromSnapshot(clearedBorderSnap)).toMatchObject({
      borderStyle: 'none',
      gutterPt: 24,
      gutterPosition: 'top',
    });
    const standaloneTabsSnap = setParagraphTabStopsInSnapshot(clearedBorderSnap, 1, [
      { positionPt: 180, alignment: 'decimal', leader: 'underscore' },
    ])!;
    expect(getParagraphTabStops(standaloneTabsSnap, 1)).toEqual([
      { positionPt: 180, alignment: 'decimal', leader: 'underscore' },
    ]);

    univer.dispose();
  });

  it('3. signs document snapshots with pure-TS SHA-512 canonical digest and detects body.dataStream or metadata tampering', async () => {
    const contractSnap = buildStructuredDocData({
      id: 'doc_crypto_seal',
      title: '融资租赁主合同',
      blocks: [
        { kind: 'paragraph', segments: ['甲方同意向乙方提供人民币 5,000,000.00 元整授信额度。'] },
        { kind: 'paragraph', segments: ['争议解决方式：提交上海国际经济贸易仲裁委员会仲裁。'] },
      ],
    });

    // Unsigned check
    const beforeSign = verifyDocSnapshotSignature(contractSnap);
    expect(beforeSign.valid).toBe(false);
    expect(beforeSign.signed).toBe(false);
    expect(beforeSign.failureReason).toBe('UNSIGNED_DOCUMENT');

    // Sign with deterministic timestamp
    const signedSnap = signDocSnapshotWithDigest(contractSnap, {
      signerName: '张法务总监',
      reason: '法务合规终审通过',
      location: '上海陆家嘴',
      signedAt: '2026-12-06T08:30:00.000Z',
    });

    const sealMeta = getDocSignatureFromSnapshot(signedSnap);
    expect(sealMeta).toBeDefined();
    expect(sealMeta?.algorithm).toBe('SHA-512');
    expect(sealMeta?.signerName).toBe('张法务总监');
    expect(sealMeta?.reason).toBe('法务合规终审通过');
    expect(sealMeta?.location).toBe('上海陆家嘴');
    expect(sealMeta?.signedAt).toBe('2026-12-06T08:30:00.000Z');
    expect(sealMeta?.digestHex).toMatch(/^[0-9a-f]{128}$/);

    // Verify valid intact signature
    const verifiedOk = verifyDocSnapshotSignature(signedSnap);
    expect(verifiedOk.valid).toBe(true);
    expect(verifiedOk.signed).toBe(true);
    expect(verifiedOk.signerName).toBe('张法务总监');
    expect(verifiedOk.digestHex).toBe(sealMeta?.digestHex);
    expect(verifiedOk.computedDigestHex).toBe(sealMeta?.digestHex);

    // Deterministic reproducibility
    const signedAgain = signDocSnapshotWithDigest(contractSnap, {
      signerName: '张法务总监',
      reason: '法务合规终审通过',
      location: '上海陆家嘴',
      signedAt: '2026-12-06T08:30:00.000Z',
    });
    expect(getDocSignatureFromSnapshot(signedAgain)?.digestHex).toBe(sealMeta?.digestHex);

    // Tamper 1: Modify `body.dataStream` amount (`5,000,000.00` -> `9,000,000.00`)
    const tamperedBodySnap = Tools.deepClone(signedSnap);
    tamperedBodySnap.body!.dataStream = tamperedBodySnap.body!.dataStream.replace(
      '5,000,000.00',
      '9,000,000.00'
    );
    const verifiedTamperedBody = verifyDocSnapshotSignature(tamperedBodySnap);
    expect(verifiedTamperedBody.valid).toBe(false);
    expect(verifiedTamperedBody.signed).toBe(true);
    expect(verifiedTamperedBody.computedDigestHex).not.toBe(verifiedTamperedBody.digestHex);
    expect(verifiedTamperedBody.failureReason).toBe('CONTENT_OR_METADATA_TAMPERED');

    // Tamper 2: Forge signerName in template metadata without recomputing digest
    const tamperedSignerSnap = Tools.deepClone(signedSnap);
    const meta = readDocTemplateMetadataFromSnapshot(tamperedSignerSnap);
    writeDocTemplateMetadataToSnapshot(tamperedSignerSnap, {
      ...meta,
      signatureSeal: {
        ...meta.signatureSeal!,
        signerName: '冒充签署人',
      },
    });
    const verifiedTamperedSigner = verifyDocSnapshotSignature(tamperedSignerSnap);
    expect(verifiedTamperedSigner.valid).toBe(false);
    expect(verifiedTamperedSigner.signed).toBe(true);

    // Facade (`FEnterpriseDoc`) sign, live edit tamper invalidation, undo restoration & clearSignature
    const { univer, univerAPI } = createFacadeEnv();
    const cmdService = univer.__getInjector().get(ICommandService);
    const doc = univerAPI.createEnterpriseDoc(contractSnap);

    const facadeSeal = doc.signWithDigest({
      signerName: '李合规官',
      reason: '终版锁定归档',
      location: '北京',
    });
    expect(facadeSeal?.signerName).toBe('李合规官');
    expect(doc.verifySignature().valid).toBe(true);

    // Mutate document body via RichTextEditingMutation -> invalidates signature!
    const liveSnap = doc.save();
    const prevBody = Tools.deepClone(liveSnap.body!);
    const nextBody = spliceDocumentBodySpan(prevBody, 0, -1, '附加篡改文字');
    expect(doc.verifySignature().valid).toBe(true);
    const { JSONX } = await import('@univerjs/core');
    cmdService.syncExecuteCommand(RichTextEditingMutation.id, {
      unitId: doc.getId(),
      actions: JSONX.getInstance().replaceOp(['body'], prevBody, nextBody),
      textRanges: [],
    });
    expect(doc.verifySignature().valid).toBe(false);

    // Clear signature via Facade & verify Undo restores it
    expect(doc.clearSignature()).toBe(true);
    expect(doc.verifySignature().signed).toBe(false);
    await cmdService.executeCommand(UndoCommand.id);
    expect(doc.verifySignature().signed).toBe(true);

    univer.dispose();
  });
});
