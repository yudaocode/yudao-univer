import { deflateRawSync, inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ICommandService, LocaleType, RedoCommand, UndoCommand, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  exportDocToOdtBytes,
  exportDocToPdfBytes,
  exportDocToRtf,
  exportDocxBytes,
  IDocIoService,
  importLegacyDocBytes,
  insertInlineDrawingIntoSnapshot,
  parseDocxBytesWithReport,
  renderSmartArtSvg,
  renderStructuredDocHtml,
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

function buildSingleDeflateZipForTest(entryName: string, contentBytes: Uint8Array): Uint8Array {
  const nameBytes = new TextEncoder().encode(entryName);
  const compressed = new Uint8Array(deflateRawSync(contentBytes));
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  let crc = 0xffffffff;
  for (let i = 0; i < contentBytes.length; i++) {
    crc = crcTable[(crc ^ contentBytes[i]) & 0xff] ^ (crc >>> 8);
  }
  crc = (crc ^ 0xffffffff) >>> 0;

  const localLen = 30 + nameBytes.length;
  const centralLen = 46 + nameBytes.length;
  const total = localLen + compressed.length + centralLen + 22;
  const out = new Uint8Array(total);
  const dv = new DataView(out.buffer);

  dv.setUint32(0, 0x04034b50, true);
  dv.setUint16(4, 20, true);
  dv.setUint16(8, 8, true); // method 8 = Deflate
  dv.setUint32(14, crc, true);
  dv.setUint32(18, compressed.length, true);
  dv.setUint32(22, contentBytes.length, true);
  dv.setUint16(26, nameBytes.length, true);
  out.set(nameBytes, 30);
  out.set(compressed, localLen);

  const cdOff = localLen + compressed.length;
  dv.setUint32(cdOff, 0x02014b50, true);
  dv.setUint16(cdOff + 4, 20, true);
  dv.setUint16(cdOff + 6, 20, true);
  dv.setUint16(cdOff + 10, 8, true);
  dv.setUint32(cdOff + 16, crc, true);
  dv.setUint32(cdOff + 20, compressed.length, true);
  dv.setUint32(cdOff + 24, contentBytes.length, true);
  dv.setUint16(cdOff + 28, nameBytes.length, true);
  dv.setUint32(cdOff + 42, 0, true);
  out.set(nameBytes, cdOff + 46);

  const eocdOff = cdOff + centralLen;
  dv.setUint32(eocdOff, 0x06054b50, true);
  dv.setUint16(eocdOff + 8, 1, true);
  dv.setUint16(eocdOff + 10, 1, true);
  dv.setUint32(eocdOff + 12, centralLen, true);
  dv.setUint32(eocdOff + 16, cdOff, true);
  return out;
}

function buildMinimalOle2DocBytesForTest(utf16BodyText: string): Uint8Array {
  // Construct a synthetic 4-sector (4 * 512 = 2048B) OLE2 Compound Binary container (`0xD0 0xCF 0x11 0xE0`)
  // Header (512B) + Sector 0: FAT (512B) + Sector 1: Directory (512B) + Sector 2: WordDocument stream (512B)
  const buf = new Uint8Array(2048);
  const dv = new DataView(buf.buffer);
  const magic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  magic.forEach((b, i) => {
    buf[i] = b;
  });
  dv.setUint16(0x18, 0x003e, true);
  dv.setUint16(0x1a, 0x0003, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true); // 512-byte sectors
  dv.setUint16(0x20, 6, true); // 64-byte mini sectors
  dv.setUint32(0x2c, 1, true); // 1 FAT sector
  dv.setUint32(0x30, 1, true); // Root directory starts at sector 1
  dv.setUint32(0x38, 0x1000, true);
  dv.setInt32(0x3c, -2, true); // ENDOFCHAIN for miniFAT
  dv.setInt32(0x44, -2, true); // ENDOFCHAIN for DIFAT
  dv.setInt32(0x4c, 0, true); // DIFAT[0] = sector 0 (FAT)
  for (let i = 1; i < 109; i++) {
    dv.setInt32(0x4c + i * 4, -1, true);
  }

  // Sector 0 (offset 512): FAT
  const fatOff = 512;
  dv.setInt32(fatOff + 0, -3, true); // FATSECT
  dv.setInt32(fatOff + 4, -2, true); // Directory sector 1 -> ENDOFCHAIN
  dv.setInt32(fatOff + 8, -2, true); // WordDocument sector 2 -> ENDOFCHAIN
  for (let i = 3; i < 128; i++) {
    dv.setInt32(fatOff + i * 4, -1, true);
  }

  // Sector 1 (offset 1024): Directory Entries (Entry 0 = Root Entry, Entry 1 = WordDocument)
  const dirOff = 1024;
  const writeDirName = (entryOff: number, name: string) => {
    for (let i = 0; i < name.length; i++) {
      dv.setUint16(entryOff + i * 2, name.charCodeAt(i), true);
    }
    dv.setUint16(entryOff + 0x40, (name.length + 1) * 2, true);
  };
  writeDirName(dirOff, 'Root Entry');
  buf[dirOff + 0x42] = 5; // root storage
  dv.setInt32(dirOff + 0x44, -1, true);
  dv.setInt32(dirOff + 0x48, -1, true);
  dv.setInt32(dirOff + 0x4c, 1, true); // child = Entry 1
  dv.setInt32(dirOff + 0x74, -2, true);

  const entry1Off = dirOff + 128;
  writeDirName(entry1Off, 'WordDocument');
  buf[entry1Off + 0x42] = 2; // stream
  dv.setInt32(entry1Off + 0x44, -1, true);
  dv.setInt32(entry1Off + 0x48, -1, true);
  dv.setInt32(entry1Off + 0x4c, -1, true);
  dv.setInt32(entry1Off + 0x74, 2, true); // starts at sector 2
  const textByteLen = utf16BodyText.length * 2;
  dv.setUint32(entry1Off + 0x78, 64 + textByteLen, true);

  // Sector 2 (offset 1536): WordDocument stream with UTF-16LE body text starting at +64
  const streamOff = 1536;
  dv.setUint16(streamOff, 0xa5ec, true); // wIdent Word FIB signature
  for (let i = 0; i < utf16BodyText.length; i++) {
    dv.setUint16(streamOff + 64 + i * 2, utf16BodyText.charCodeAt(i), true);
  }

  return buf;
}

function extractPdfPageStreamTexts(pdfBytes: Uint8Array): string[] {
  const raw = new TextDecoder('latin1').decode(pdfBytes);
  const pages: string[] = [];
  const re = /stream\n([\s\S]*?)\nendstream/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(raw)) !== null) {
    pages.push(m[1]);
  }
  return pages;
}

function createDocTestHost() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  const ioService = injector.get(IDocIoService);
  return { univer, univerAPI, commandService, ioService };
}

describe('@yudaocode/univer-docs v1.6.204 Wave 2 deep Word document capabilities', () => {
  it('1) supports Paragraph Borders/Shading/Divider, Tab Stops & TOC Dot Leaders, Collapsible Headings, Find/Replace & Readability/Term Diagnostics', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-wave2-typography',
        title: '建设工程施工总承包合同',
        paragraphs: [
          { segments: ['第一章 合同总则'], paragraphStyle: { namedStyleType: 1 } },
          {
            segments: [
              '甲方委托乙方承担本工程施工，乙方收款帐号应保持准确，并由',
              {
                sdt: {
                  id: 'sdt_contractor',
                  alias: '乙方名称',
                  tag: 'partyB',
                  kind: 'text',
                },
                value: '上海宏远建设集团',
              },
              '负责recieve工程定金与订金结算。',
            ],
          },
          { segments: ['第一条 工程范围\t12'], paragraphStyle: { namedStyleType: 2 } },
          { segments: ['本条约定主体结构与机电安装工程范围。'] },
          { segments: ['第二章 结算与违约责任'], paragraphStyle: { namedStyleType: 1 } },
          { segments: ['逾期付款按日万分之三计收违约金。'] },
        ],
      })
    );

    // 1.1 Paragraph Borders & Shading + Undo / Redo
    expect(
      doc.setParagraphBorderAndShading(1, {
        topBorder: '1pt single #2C53F1',
        bottomBorder: '1.5pt double #1B1C1F',
        leftBorder: '2pt dashed #4E5565',
        shadingFill: '#F3F5FF',
        paddingPt: 6,
      })
    ).toBe(true);
    expect(doc.getParagraphBorderAndShading(1)).toMatchObject({
      shadingFill: '#F3F5FF',
      paddingPt: 6,
    });
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getParagraphBorderAndShading(1)).toBeUndefined();
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getParagraphBorderAndShading(1)?.shadingFill).toBe('#F3F5FF');

    // 1.2 Tab Stops with Leaders (`420pt * 20 = 8400` twips) + Horizontal Divider
    expect(
      doc.setParagraphTabStops(2, [
        { positionPt: 420, alignment: 'right', leader: 'dot' },
      ])
    ).toBe(true);
    expect(doc.getParagraphTabStops(2)).toEqual([
      { positionPt: 420, alignment: 'right', leader: 'dot' },
    ]);
    expect(doc.insertHorizontalDivider('double')).toBe(true);

    // 1.3 Automatic dot leaders on `insertTableOfContents`
    const toc = doc.insertTableOfContents({ title: '合同目录', maxLevel: 3 }, 0);
    expect(toc).not.toBeNull();
    expect(doc.save().body?.dataStream).toContain('\t');
    // Paragraph 1 is the first TOC entry line (right after title paragraph 0)
    expect(doc.getParagraphTabStops(1)).toEqual([
      { positionPt: 440, alignment: 'right', leader: 'dot' },
    ]);

    // 1.4 .docx round-trip for `<w:pBdr>`, `<w:shd>`, `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8400"/></w:tabs>`
    const docxBytes = await doc.exportDocx();
    const zipEntries = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipEntries.get('word/document.xml')!);
    expect(docXml).toContain('<w:pBdr>');
    expect(docXml).toContain('w:fill="F3F5FF"');
    expect(docXml).toContain('<w:tabs>');
    expect(docXml).toContain('w:leader="dot"');
    expect(docXml).toContain('w:pos="8400"');

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Wave2 Typography');
    const doc2 = univerAPI.createEnterpriseDoc(reimported.documentData as any);
    const hasRestored8400Tab = Array.from(
      { length: doc2.save().body?.paragraphs?.length ?? 0 },
      (_, idx) => doc2.getParagraphTabStops(idx)
    ).some((stops) => stops.some((s) => s.positionPt === 420 && s.leader === 'dot'));
    expect(hasRestored8400Tab).toBe(true);

    // 1.5 PDF vector rendering of ParagraphShading, ParagraphBorder, HorizontalDivider & TabLeader:dot
    const pdfBytes = await doc.exportPdf();
    const pdfRaw = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfRaw).toContain('% ParagraphShading');
    expect(pdfRaw).toContain('% ParagraphBorder');
    expect(pdfRaw).toContain('% HorizontalDivider:double');
    expect(pdfRaw).toContain('% TabLeader:dot');
    expect(pdfRaw).toContain('[1.2 3.2] 0 d');

    // 1.6 Collapsible Headings (`toggleHeadingCollapse` & `getCollapsedHeadings`) with lossless expand + Undo/Redo
    const paragraphsBeforeCollapse = doc.save().body!.paragraphs!;
    const ch1ParaIdx = paragraphsBeforeCollapse.findIndex((p, idx) => {
      const st = idx === 0 ? 0 : paragraphsBeforeCollapse[idx - 1].startIndex + 1;
      return doc.save().body!.dataStream.slice(st, p.startIndex) === '第一章 合同总则';
    });
    expect(ch1ParaIdx).toBeGreaterThanOrEqual(0);
    expect(doc.save().body?.dataStream).toContain('本条约定主体结构与机电安装工程范围。');

    expect(doc.toggleHeadingCollapse(ch1ParaIdx)).toBe(true);
    expect(doc.getCollapsedHeadings().length).toBe(1);
    expect(doc.save().body?.dataStream).not.toContain('本条约定主体结构与机电安装工程范围。');
    // Chapter 2 (same-level H1) remains visible!
    expect(doc.save().body?.dataStream).toContain('第二章 结算与违约责任');

    // Expand back losslessly (including nested SDT control!)
    expect(doc.toggleHeadingCollapse(ch1ParaIdx)).toBe(true);
    expect(doc.getCollapsedHeadings().length).toBe(0);
    expect(doc.save().body?.dataStream).toContain('本条约定主体结构与机电安装工程范围。');
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_contractor')?.value).toBe('上海宏远建设集团');

    // 1.7 Readability Statistics & Spelling / Contract Terminology Check
    const stats = doc.getDocumentStatistics();
    expect(stats.cjkCharCount).toBeGreaterThan(40);
    expect(stats.wordCount).toBeGreaterThan(stats.cjkCharCount);
    expect(stats.charCountNoSpaces).toBeLessThanOrEqual(stats.charCount);
    expect(stats.paragraphCount).toBeGreaterThanOrEqual(7);
    expect(stats.estimatedReadingMinutes).toBeGreaterThan(0);

    const diags = doc.checkDocumentSpellingAndTerms({ 机电安装: '机电设备安装' });
    expect(diags.some((d) => d.type === 'spelling' && d.term === 'recieve' && d.suggestion === 'receive')).toBe(true);
    expect(diags.some((d) => d.type === 'terminology' && d.term === '帐号' && d.suggestion === '账号')).toBe(true);
    expect(diags.some((d) => d.type === 'inconsistency' && d.term === '订金')).toBe(true);
    expect(diags.some((d) => d.term === '机电安装' && d.suggestion === '机电设备安装')).toBe(true);

    // 1.8 Find & Replace shifting SDT customRanges accurately + Undo/Redo
    const replacedCount = doc.findAndReplaceDocText('乙方', '总承包方', { matchCase: true });
    expect(replacedCount).toBe(2);
    expect(doc.save().body?.dataStream).toContain('甲方委托总承包方承担本工程施工');
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_contractor')?.value).toBe('上海宏远建设集团');

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.save().body?.dataStream).toContain('甲方委托乙方承担本工程施工');
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.save().body?.dataStream).toContain('甲方委托总承包方承担本工程施工');

    univer.dispose();
  });

  it('2) supports Proportional Multi-Column Groups (2..5), Breaks, Non-Orphan keepNext PDF Pagination, Page Borders, Gutter, Auto-Hyphenation & Pageless Mode', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();

    // Build a document where 31 filler paragraphs leave ~24pt on Page 1 (enough for 1 heading line, NOT enough for heading + body!)
    const fillerParas = Array.from({ length: 31 }, (_, i) => ({
      segments: [`FILLER_LINE_${i + 1} Standard obligation clause text.`],
    }));

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-wave2-pagination',
        title: 'Multi-Column & Pagination Spec',
        paragraphs: [
          ...fillerParas,
          { segments: ['KEEP_NEXT_HEADING_ANCHOR'], paragraphStyle: { namedStyleType: 2 } },
          {
            segments: [
              'FOLLOWING_BODY_ANCHOR internationalization indemnification telecommunications supercalifragilisticexpialidocious counterintelligence responsibilities.',
            ],
          },
        ],
      })
    );

    const headingIdx = 31;
    // Baseline without keepNext: heading fits at bottom of Page 1 while body spills to Page 2
    const baselinePages = extractPdfPageStreamTexts(await doc.exportPdf());
    expect(baselinePages.length).toBeGreaterThanOrEqual(2);
    const baseHeadingPage = baselinePages.findIndex((s) => s.includes('KEEP_NEXT_HEADING_ANCHOR'));
    const baseBodyPage = baselinePages.findIndex((s) => s.includes('FOLLOWING_BODY_ANCHOR'));
    expect(baseHeadingPage).toBe(0);
    expect(baseBodyPage).toBe(1);

    // Enable `keepNext: true` on heading -> heading MUST move to Page 2 together with its body paragraph!
    expect(
      doc.setParagraphPagination(headingIdx, {
        keepNext: true,
        keepLines: true,
        widowControl: true,
        pageBreakBefore: false,
      })
    ).toBe(true);
    expect(doc.getParagraphPagination(headingIdx)).toMatchObject({
      keepNext: true,
      keepLines: true,
      widowControl: true,
    });

    expect(
      doc.setPrintConfig({
        pageBorder: { color: '#2C53F1', widthPt: 1.5, marginPt: 20, style: 'double' },
        gutterPt: 18,
        gutterPosition: 'left',
        autoHyphenation: true,
      })
    ).toBe(true);

    const keptPages = extractPdfPageStreamTexts(await doc.exportPdf());
    const keptHeadingPage = keptPages.findIndex((s) => s.includes('KEEP_NEXT_HEADING_ANCHOR'));
    const keptBodyPage = keptPages.findIndex((s) => s.includes('FOLLOWING_BODY_ANCHOR'));
    expect(keptHeadingPage).toBe(1);
    expect(keptBodyPage).toBe(1);
    expect(keptPages[0]).toContain('% PageBorder:double');
    expect(keptPages[0]).toContain('% BindingGutter:left:18');
    // Auto-hyphenation splits long English words with trailing `-`
    expect(keptPages.join('\n')).toMatch(/[a-z]{3,}-\)/i);

    // Configure unequal 3-column group (`[0.25, 0.5, 0.25]`) with separator line -> flows across columns on PDF
    expect(
      doc.insertColumnGroup(3, {
        gapPt: 18,
        widthRatios: [0.25, 0.5, 0.25],
        equalWidth: false,
        separatorLine: true,
      })
    ).toBe(true);
    expect(doc.getColumnGroupConfig()).toMatchObject({
      columnCount: 3,
      gapPt: 18,
      equalWidth: false,
      separatorLine: true,
    });
    const multiColPages = extractPdfPageStreamTexts(await doc.exportPdf());
    expect(multiColPages[0]).toContain('% ColumnSeparator');

    // Verify .docx OOXML round-trip for unequal `<w:cols w:equalWidth="0" w:sep="1">`, `<w:keepNext/>`, `<w:pgBorders>`, `w:gutter="360"`, `<w:autoHyphenation/>`
    const docxBytes = await doc.exportDocx();
    const entries = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(entries.get('word/document.xml')!);
    const settingsXml = new TextDecoder().decode(entries.get('word/settings.xml') || new Uint8Array());
    expect(docXml).toContain('w:equalWidth="0"');
    expect(docXml).toContain('w:sep="1"');
    expect(docXml).toContain('<w:col w:w=');
    expect(docXml).toContain('<w:keepNext/>');
    expect(docXml).toContain('<w:keepLines/>');
    expect(docXml).toContain('<w:widowControl/>');
    expect(docXml).toContain('<w:pgBorders');
    expect(docXml).toContain('w:gutter="360"');
    expect(settingsXml).toContain('<w:autoHyphenation/>');

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Cols & Pagination');
    const docRe = univerAPI.createEnterpriseDoc(reimported.documentData as any);
    expect(docRe.getColumnGroupConfig()?.columnCount).toBe(3);
    expect(docRe.getColumnGroupConfig()?.equalWidth).toBe(false);
    expect(docRe.getParagraphPagination(headingIdx).keepNext).toBe(true);
    expect(docRe.getPrintConfig().gutterPt).toBe(18);
    expect(docRe.getPrintConfig().autoHyphenation).toBe(true);
    expect(docRe.getPrintConfig().pageBorder?.style).toBe('double');

    // Breaks + Pageless continuous mode (`pagelessMode: true` -> 1 single tall page)
    expect(doc.insertPageBreak(0)).toBe(true);
    expect(doc.insertSectionBreak('evenPage')).toBe(true);
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);

    expect(doc.setPrintConfig({ pagelessMode: true })).toBe(true);
    const pagelessPdf = await doc.exportPdf();
    const pagelessPages = extractPdfPageStreamTexts(pagelessPdf);
    expect(pagelessPages.length).toBe(1);
    expect(pagelessPages[0]).toContain('% PagelessMode:true');

    univer.dispose();
  });

  it('3) supports Image Watermark, Image Crop/Rotation/Wrap, 5-Layout SmartArt Diagrams, and Programmatic Table Row/Col/Merge/Split', async () => {
    const { univer, univerAPI, commandService } = createDocTestHost();
    const baseSnap = buildStructuredDocData({
      id: 'doc-wave2-smartart-tables',
      title: 'SmartArt 与表格编程操控协议',
      blocks: [
        { segments: ['协议附图与结算矩阵如下：'] },
        {
          kind: 'table',
          rows: [
            ['阶段', '里程碑'],
            ['一期', '初验交付'],
          ],
        },
      ],
    });
    const withImg = insertInlineDrawingIntoSnapshot(baseSnap, {
      blockId: 'drw_seal_1',
      dataUri:
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      widthPt: 90,
      heightPt: 60,
      title: 'Company Seal',
    }).snapshot;

    const doc = univerAPI.createEnterpriseDoc(withImg);

    // 3.1 Image Watermark + Image Crop / Rotation / Wrap
    const wmSvgUri =
      'data:image/svg+xml;base64,' +
      Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><text y="30">CONFIDENTIAL</text></svg>').toString('base64');
    expect(
      doc.setPrintConfig({
        imageWatermarkDataUrl: wmSvgUri,
        imageWatermarkOpacity: 0.25,
      })
    ).toBe(true);

    expect(
      doc.updateDocImageTransform('drw_seal_1', {
        crop: { left: 10, top: 5, right: 15, bottom: 5 },
        rotationDeg: 30,
        wrapType: 'square',
      })
    ).toBe(true);
    expect(doc.getDocImageTransform('drw_seal_1')).toEqual({
      crop: { left: 10, top: 5, right: 15, bottom: 5 },
      rotationDeg: 30,
      wrapType: 'square',
    });

    // 3.2 Pure-TS SmartArt across all 5 layouts ('process' | 'hierarchy' | 'cycle' | 'pyramid' | 'matrix')
    const sampleNodes = [
      { id: 'n1', label: '立项审批', subLabel: '业务部门' },
      { id: 'n2', label: '法务会签', subLabel: '合规风控', parentId: 'n1' },
      { id: 'n3', label: '双章归档', subLabel: '档案中心', parentId: 'n1' },
      { id: 'n4', label: '履约跟踪', subLabel: '财务结算', parentId: 'n2' },
    ];
    for (const layout of ['process', 'hierarchy', 'cycle', 'pyramid', 'matrix'] as const) {
      const svg = renderSmartArtSvg({ title: `${layout} 图示`, layout, nodes: sampleNodes });
      expect(svg).toContain('<svg');
      expect(svg).toContain('立项审批');
      expect(/\p{Extended_Pictographic}/u.test(svg)).toBe(false);
    }

    const sa = doc.insertSmartArt({
      id: 'sa_flow_1',
      title: '合同全生命周期闭环',
      layout: 'cycle',
      nodes: sampleNodes,
    });
    expect(sa).not.toBeNull();
    expect(doc.getSmartArts().length).toBe(1);
    expect(doc.updateSmartArt('sa_flow_1', { layout: 'hierarchy', title: '组织审批层级' })).toBe(true);
    expect(doc.getSmartArts()[0].layout).toBe('hierarchy');

    // Undo / Redo on SmartArt update
    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.getSmartArts()[0].layout).toBe('cycle');
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.getSmartArts()[0].layout).toBe('hierarchy');

    // 3.3 Programmatic Table Row / Column / Merge / Split with Undo/Redo & .docx `<w:gridSpan>` / `<w:vMerge>`
    expect(doc.getTables()[0].rowCount).toBe(2);
    expect(doc.getTables()[0].colCount).toBe(2);

    expect(doc.insertTableRow(0, 1, 'below')).toBe(true);
    expect(doc.getTables()[0].rowCount).toBe(3);

    expect(doc.insertTableColumn(0, 1, 'right')).toBe(true);
    expect(doc.getTables()[0].colCount).toBe(3);

    // Merge 2x2 block `(0,0)..(1,1)`
    expect(doc.mergeTableCells(0, 0, 0, 1, 1)).toBe(true);
    const tblId = doc.getTables()[0].tableId;
    const mergedSource = doc.save().tableSource?.[tblId];
    expect(mergedSource?.tableRows?.[0]?.tableCells?.[0]?.rowSpan).toBe(2);
    expect(mergedSource?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(2);
    expect(mergedSource?.tableRows?.[0]?.tableCells?.[1]?.columnSpan).toBe(0);
    expect(mergedSource?.tableRows?.[1]?.tableCells?.[0]?.rowSpan).toBe(0);

    // Verify .docx export of image watermark, `<a:srcRect>`, `rot="1800000"`, `<wp:wrapSquare>`, `<w:gridSpan w:val="2"/>`, `<w:vMerge`
    const docxBytes = await doc.exportDocx();
    const zipMap = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipMap.get('word/document.xml')!);
    expect(docXml).toContain('<a:srcRect l="10000" t="5000" r="15000" b="5000"/>');
    expect(docXml).toContain('rot="1800000"');
    expect(docXml).toContain('<wp:wrapSquare');
    expect(docXml).toContain('<w:gridSpan w:val="2"/>');
    expect(docXml).toContain('<w:vMerge w:val="restart"/>');
    const hasWatermarkHeader = Array.from(zipMap.keys()).some(
      (k) => k.startsWith('word/header') && new TextDecoder().decode(zipMap.get(k)!).includes('YudaoImageWatermark')
    );
    expect(hasWatermarkHeader).toBe(true);

    // Verify HTML & PDF watermark + SmartArt output
    const html = await doc.exportHtml();
    expect(html).toContain('yudao-doc-image-watermark');
    expect(html).toContain('组织审批层级');

    const pdfRaw = new TextDecoder('latin1').decode(await doc.exportPdf());
    expect(pdfRaw).toContain('/GSWm');
    expect(pdfRaw).toContain('/ca 0.25');
    expect(pdfRaw).toContain('% ImageWatermark');

    // Re-import .docx and verify merged cell spans, image transform & SmartArt round-trip
    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported SmartArt & Merged Table');
    const docRe = univerAPI.createEnterpriseDoc(reimported.documentData as any);
    expect(docRe.getSmartArts().length).toBe(1);
    expect(docRe.getDocImageTransform('drw_seal_1')?.rotationDeg).toBe(30);
    const reTblId = docRe.getTables()[0].tableId;
    expect(docRe.save().tableSource?.[reTblId]?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(2);
    expect(docRe.save().tableSource?.[reTblId]?.tableRows?.[0]?.tableCells?.[0]?.rowSpan).toBe(2);

    // Split merged cell back to 1x1 + Undo/Redo + delete row/col
    expect(doc.splitTableCell(0, 0, 0)).toBe(true);
    expect(doc.save().tableSource?.[tblId]?.tableRows?.[0]?.tableCells?.[0]?.rowSpan).toBe(1);
    expect(doc.save().tableSource?.[tblId]?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(1);

    expect(commandService.syncExecuteCommand(UndoCommand.id)).toBe(true);
    expect(doc.save().tableSource?.[tblId]?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(2);
    expect(commandService.syncExecuteCommand(RedoCommand.id)).toBe(true);
    expect(doc.save().tableSource?.[tblId]?.tableRows?.[0]?.tableCells?.[0]?.columnSpan).toBe(1);

    expect(doc.deleteTableColumn(0, 2)).toBe(true);
    expect(doc.getTables()[0].colCount).toBe(2);
    expect(doc.deleteTableRow(0, 2)).toBe(true);
    expect(doc.getTables()[0].rowCount).toBe(2);

    univer.dispose();
  });

  it('4) supports Word Dynamic Fields, Auto-SEQ Captions, Cross-References, Citations/Bibliography, Building Blocks, Mail Merge Batch & Legacy .doc/RTF/WordML/ODT IO', async () => {
    const { univer, univerAPI, ioService } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-wave2-fields-mailmerge',
        title: '采购框架协议模板',
        paragraphs: [
          {
            segments: [
              '客户名称：',
              {
                sdt: {
                  id: 'sdt_cust',
                  alias: '客户名称',
                  tag: 'customer',
                  bindingPath: 'customer',
                  kind: 'text',
                },
              },
              '，单价：',
              {
                sdt: {
                  id: 'sdt_price',
                  alias: '单价',
                  tag: 'price',
                  bindingPath: 'price',
                  kind: 'number',
                },
              },
              '，数量：',
              {
                sdt: {
                  id: 'sdt_qty',
                  alias: '数量',
                  tag: 'qty',
                  bindingPath: 'qty',
                  kind: 'number',
                },
              },
              '，总价：',
              {
                sdt: {
                  id: 'sdt_total',
                  alias: '总价',
                  tag: 'total',
                  kind: 'number',
                  computedExpr: '=price * qty',
                },
              },
            ],
          },
        ],
      })
    );

    // 4.1 Word Dynamic Fields + Auto-SEQ Captions + Cross-References + Citations & Bibliography
    const fPage = doc.insertDocField('PAGE');
    const fNumPages = doc.insertDocField('NUMPAGES');
    const fAuthor = doc.insertDocField('AUTHOR');
    expect(fPage).not.toBeNull();
    expect(fNumPages).not.toBeNull();
    expect(fAuthor).not.toBeNull();

    const cap1 = doc.insertCaption('图', '云原生架构拓扑图');
    const cap2 = doc.insertCaption('图', '异地容灾双活链路');
    const capTbl = doc.insertCaption('表', '年度采购阶梯报价');
    expect(cap1?.fullText).toContain('图 1');
    expect(cap2?.fullText).toContain('图 2');
    expect(capTbl?.fullText).toContain('表 1');

    const xref = doc.insertCrossReference(cap2!.id);
    expect(xref).not.toBeNull();
    expect(xref?.value).toContain('图 2');

    expect(
      doc.updateAllDocFields({
        page: 5,
        numPages: 18,
        author: '集团法务中心',
        fileName: '采购框架协议.docx',
      })
    ).toBe(true);
    expect(doc.getDocFields().find((f) => f.id === fPage!.id)?.value).toBe('5');
    expect(doc.getDocFields().find((f) => f.id === fNumPages!.id)?.value).toBe('18');
    expect(doc.getDocFields().find((f) => f.id === fAuthor!.id)?.value).toBe('集团法务中心');

    expect(
      doc.insertCitation({
        id: 'cit_civil_code',
        author: '全国人大常委会',
        title: '中华人民共和国民法典',
        year: '2020',
        publisher: '法律出版社',
      })
    ).toBe(true);
    expect(doc.getCitations().length).toBe(1);
    expect(doc.insertBibliography(undefined, '参考法规文献')).toBe(true);
    expect(doc.save().body?.dataStream).toContain('[1] 全国人大常委会. 中华人民共和国民法典. 法律出版社, 2020.');

    // Verify `<w:fldSimple w:instr="..."/>` round-trip in .docx
    const fldDocx = await doc.exportDocx();
    const fldXml = new TextDecoder().decode(
      extractStoreZipEntriesMap(fldDocx).get('word/document.xml')!
    );
    expect(fldXml).toContain('<w:fldSimple w:instr=" PAGE ">');
    expect(fldXml).toContain('<w:fldSimple w:instr=" NUMPAGES ">');
    expect(fldXml).toContain('</w:fldSimple>');
    const fldReimported = await parseDocxBytesWithReport(fldDocx, 'Reimported Fields');
    const docFldRe = univerAPI.createEnterpriseDoc(fldReimported.documentData as any);
    expect(docFldRe.getDocFields().some((f) => f.fieldType === 'PAGE')).toBe(true);

    // 4.2 Reusable Building Blocks Library (`saveBuildingBlock`, `insertBuildingBlock`, `getBuildingBlocks`, `removeBuildingBlock`)
    const savedBlock = doc.saveBuildingBlock({
      id: 'bb_confidential',
      name: '标准保密条款',
      category: '通用法务',
      content: '双方应对履约过程中获知的商业秘密承担保密义务，保密期限为：',
      sdtSpecs: [{ alias: '保密年限', tag: 'secretYears', kind: 'text', placeholder: '5年' }],
    });
    expect(savedBlock.id).toBe('bb_confidential');
    expect(doc.getBuildingBlocks().length).toBe(1);
    expect(doc.insertBuildingBlock('bb_confidential')).toBe(true);
    expect(doc.save().body?.dataStream).toContain('双方应对履约过程中获知的商业秘密承担保密义务');
    expect(doc.getSdtControls().some((c) => c.tag === 'secretYears')).toBe(true);
    expect(doc.removeBuildingBlock('bb_confidential')).toBe(true);
    expect(doc.getBuildingBlocks().length).toBe(0);

    // 4.3 Mail Merge Batch Output (`docx`, `pdf`, `html`)
    const mergeRecords = [
      { customer: '华东电力有限公司', price: 1200, qty: 3 },
      { customer: '华南水务集团', price: 850, qty: 10 },
    ];
    const htmlBatch = await doc.runMailMergeBatch(mergeRecords, 'html');
    expect(htmlBatch.length).toBe(2);
    expect(String(htmlBatch[0].output)).toContain('华东电力有限公司');
    expect(String(htmlBatch[0].output)).toContain('3600');
    expect(String(htmlBatch[1].output)).toContain('华南水务集团');
    expect(String(htmlBatch[1].output)).toContain('8500');

    const pdfBatch = await doc.runMailMergeBatch(mergeRecords, 'pdf');
    expect(pdfBatch.length).toBe(2);
    expect(pdfBatch[0].output).toBeInstanceOf(Uint8Array);
    expect(new TextDecoder('latin1').decode(pdfBatch[0].output as Uint8Array).startsWith('%PDF-1.4')).toBe(true);

    const docxBatch = await doc.runMailMergeBatch(mergeRecords, 'docx');
    expect(docxBatch.length).toBe(2);
    const rec1Parsed = await parseDocxBytesWithReport(docxBatch[0].output as Uint8Array, 'Batch 1');
    expect(rec1Parsed.documentData.body?.dataStream).toContain('华东电力有限公司');
    expect(rec1Parsed.documentData.body?.dataStream).toContain('3600');

    // 4.4 Legacy `.doc` / RTF / WordML / ODT Import & Export (`doc-legacy-compat.ts` + `DocIoService` + `FEnterpriseDoc`)
    const richLegacySource = buildStructuredDocData({
      id: 'legacy-rt-src',
      title: '多格式兼容测试合同',
      blocks: [
        { segments: ['第一条 标的物与交付'], paragraphStyle: { namedStyleType: 1 } },
        {
          segments: [
            { text: '重点加粗条款', style: { bl: 1 } },
            '与普通说明文本。',
          ],
        },
        {
          kind: 'table',
          rows: [
            ['品名', '数量'],
            ['服务器节点', '16台'],
          ],
        },
      ],
    });

    // (a) RTF export + import (including signed 16-bit `\uN?`, `\'xx` hex escapes & `\trowd...\cell...\row` tables)
    const rtfText = exportDocToRtf(richLegacySource);
    expect(rtfText.startsWith('{\\rtf1')).toBe(true);
    expect(rtfText).toContain('\\trowd');
    const fromRtf = importLegacyDocBytes(new TextEncoder().encode(rtfText), 'From RTF');
    expect(fromRtf.body?.dataStream).toContain('第一条 标的物与交付');
    expect(fromRtf.body?.dataStream).toContain('重点加粗条款');
    expect((fromRtf.body?.tables?.length ?? 0)).toBe(1);

    // Signed negative `\u-N?` (U+8FDD '违' = 36829 -> 36829 - 65536 = -28707) + `\'xx` hex escape RTF
    const customRtf =
      "{\\rtf1\\ansi{\\b Contract \\'41}\\par Party: \\u30002?\\u-28707?\\par}";
    const parsedCustomRtf = importLegacyDocBytes(new TextEncoder().encode(customRtf), 'Signed RTF');
    expect(parsedCustomRtf.body?.dataStream).toContain('Contract A');
    expect(parsedCustomRtf.body?.dataStream).toContain('甲违');

    // (b) OpenDocument Text `.odt` export + import (both Store & Deflate-compressed ZIP!)
    const odtBytes = exportDocToOdtBytes(richLegacySource);
    const odtZip = extractStoreZipEntriesMap(odtBytes);
    expect(new TextDecoder().decode(odtZip.get('mimetype')!)).toBe(
      'application/vnd.oasis.opendocument.text'
    );
    const fromOdt = importLegacyDocBytes(odtBytes, 'From ODT');
    expect(fromOdt.body?.dataStream).toContain('第一条 标的物与交付');
    expect(fromOdt.body?.dataStream).toContain('服务器节点');
    expect((fromOdt.body?.tables?.length ?? 0)).toBe(1);

    // Deflate-compressed `.odt` via pure-TS `inflateRawSync`
    const deflatedOdt = buildSingleDeflateZipForTest('content.xml', odtZip.get('content.xml')!);
    const fromDeflatedOdt = importLegacyDocBytes(deflatedOdt, 'Deflated ODT');
    expect(fromDeflatedOdt.body?.dataStream).toContain('服务器节点');

    // (c) Word 2003 WordprocessingML XML (`<?mso-application progid="Word.Document"?>`)
    const word2003Xml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Word.Document"?>
<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml">
  <w:body>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Word 2003 专项审批单</w:t></w:r></w:p>
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>审批人</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>张总监</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body>
</w:wordDocument>`;
    const fromWordMl = importLegacyDocBytes(new TextEncoder().encode(word2003Xml), 'WordML');
    expect(fromWordMl.body?.dataStream).toContain('Word 2003 专项审批单');
    expect(fromWordMl.body?.dataStream).toContain('张总监');
    expect((fromWordMl.body?.tables?.length ?? 0)).toBe(1);

    // (d) HTML-wrapped `.doc` (`xmlns:w="urn:schemas-microsoft-com:office:word"`)
    const htmlDoc = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word">
<body><h1>政务函件通知</h1><p>请于本周五前完成归档。</p><table><tr><td>部门</td><td>法务部</td></tr></table></body></html>`;
    const fromHtmlDoc = importLegacyDocBytes(new TextEncoder().encode(htmlDoc), 'HTML Doc');
    expect(fromHtmlDoc.body?.dataStream).toContain('政务函件通知');
    expect(fromHtmlDoc.body?.dataStream).toContain('法务部');
    expect((fromHtmlDoc.body?.tables?.length ?? 0)).toBe(1);

    // (e) Binary OLE2 `.doc` (`0xD0 0xCF 0x11 0xE0` compound binary WordDocument stream)
    const oleBytes = buildMinimalOle2DocBytesForTest('历史二进制合同归档正文\r第二段补充协议条款');
    const fromOleDoc = importLegacyDocBytes(oleBytes, 'OLE2 Binary Doc');
    expect(fromOleDoc.body?.dataStream).toContain('历史二进制合同归档正文');
    expect(fromOleDoc.body?.dataStream).toContain('第二段补充协议条款');

    // (f) Wire check on `DocIoService` & `FEnterpriseDoc` (`exportRtf`, `exportOdt`, `importLegacyDocBytes`, `importDoc`)
    const rtfViaFacade = await doc.exportRtf({ customer: '北方能源集团', price: 500, qty: 4 });
    expect(rtfViaFacade.startsWith('{\\rtf1')).toBe(true);
    const odtViaFacade = await doc.exportOdt({ customer: '北方能源集团', price: 500, qty: 4 });
    expect(odtViaFacade[0]).toBe(0x50);
    expect(odtViaFacade[1]).toBe(0x4b);

    const rtfFile = new File([rtfText], 'legacy-contract.rtf', { type: 'application/rtf' });
    const importedViaIo = await ioService.importDoc(rtfFile, doc.getId(), { target: 'browser' });
    expect(importedViaIo.body?.dataStream).toContain('第一条 标的物与交付');

    doc.importLegacyDocBytes(odtBytes, 'Replaced From ODT');
    expect(doc.save().body?.dataStream).toContain('服务器节点');

    univer.dispose();
  });

  it('5) keeps all Wave 2 source modules free of decorative emojis and Node-only runtime imports', () => {
    const filesToCheck = [
      resolve(__dirname, '../utils/doc-layout-and-typography.ts'),
      resolve(__dirname, '../utils/doc-smartart-and-fields.ts'),
      resolve(__dirname, '../exporter/doc-legacy-compat.ts'),
      resolve(__dirname, '../exporter/docx-exporter.ts'),
      resolve(__dirname, '../exporter/doc-pdf-exporter.ts'),
      resolve(__dirname, '../commands/doc-wave2.command.ts'),
      resolve(__dirname, '../facade/f-doc-ext.ts'),
    ];

    for (const filePath of filesToCheck) {
      // Allow Word OOXML `<w14:checkbox>` ballot box U+2611 in docx-exporter.ts while banning all decorative emojis
      const src = readFileSync(filePath, 'utf8').replace(/\u2611/g, '');
      expect(/\p{Extended_Pictographic}/u.test(src)).toBe(false);
      expect(src).not.toContain("from 'node:");
      expect(src).not.toContain("require('fs')");
      expect(src).not.toContain("require('zlib')");
    }
  });
});
