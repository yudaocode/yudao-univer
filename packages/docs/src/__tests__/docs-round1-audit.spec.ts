import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateRawSync, inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import { TextDecoration, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  applyCopyPolicyToSelectedText,
  buildStructuredDocData,
  buildVisualComparisonSnapshot,
  computeSignatureBoundingBox,
  decodeImageDataUrlForPdf,
  exportDocHtmlString,
  exportDocToMarkdown,
  exportDocToPdfBytes,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  formatSdtDisplayText,
  IDocIoService,
  importLegacyDocBytes,
  importMarkdownToDocData,
  insertInlineDrawingIntoSnapshot,
  isOffsetInLockedTableCell,
  isOffsetLockedByGroupSdt,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  renderSignatureStrokesToSvgDataUri,
  UniverDocsExtPlugin,
} from '../index';

function createRound1TestHost() {
  const univer = new Univer();
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

function makeCustomZip(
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

function readZipEntriesMap(bytes: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  const cdOffset = view.getUint32(eocd + 16, true);
  const count = view.getUint16(eocd + 10, true);
  const dec = new TextDecoder();
  const out = new Map<string, Uint8Array>();
  let ptr = cdOffset;
  for (let idx = 0; idx < count; idx++) {
    const method = view.getUint16(ptr + 10, true);
    const compSize = view.getUint32(ptr + 20, true);
    const nameLen = view.getUint16(ptr + 28, true);
    const extraLen = view.getUint16(ptr + 30, true);
    const commentLen = view.getUint16(ptr + 32, true);
    const localOff = view.getUint32(ptr + 42, true);
    const name = dec.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
    const lNameLen = view.getUint16(localOff + 26, true);
    const lExtraLen = view.getUint16(localOff + 28, true);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const rawSlice = bytes.subarray(dataStart, dataStart + compSize);
    out.set(name, method === 8 ? new Uint8Array(nodeInflateRawSync(rawSlice)) : rawSlice);
    ptr += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

/** Builds a valid 2x2 RGBA PNG data URI with CRC32 + zlib IDAT so PDF PNG decoder exercises real scanlines */
function buildRealTestPngDataUrl(): string {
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
  const adler32 = (buf: Uint8Array) => {
    let a = 1;
    let b = 0;
    for (let i = 0; i < buf.length; i++) {
      a = (a + buf[i]) % 65521;
      b = (b + a) % 65521;
    }
    return ((b << 16) | a) >>> 0;
  };
  const makeChunk = (type: string, data: Uint8Array): Uint8Array => {
    const out = new Uint8Array(12 + data.length);
    const dv = new DataView(out.buffer);
    dv.setUint32(0, data.length, false);
    for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
    out.set(data, 8);
    dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
    return out;
  };

  // 2x2 RGBA8: filter 0 on row 0, filter 1 (Sub) on row 1
  const ihdr = new Uint8Array(13);
  const idv = new DataView(ihdr.buffer);
  idv.setUint32(0, 2, false);
  idv.setUint32(4, 2, false);
  ihdr[8] = 8; // bitDepth 8
  ihdr[9] = 6; // colorType 6 (RGBA)

  const rawScanlines = new Uint8Array([
    0, 44, 83, 241, 200, 220, 38, 38, 180,
    1, 44, 83, 241, 255, 10, 20, 10, 0,
  ]);
  const rawDeflate = new Uint8Array(deflateRawSync(rawScanlines));
  const zlibStream = new Uint8Array(2 + rawDeflate.length + 4);
  zlibStream[0] = 0x78;
  zlibStream[1] = 0x9c;
  zlibStream.set(rawDeflate, 2);
  new DataView(zlibStream.buffer).setUint32(
    2 + rawDeflate.length,
    adler32(rawScanlines),
    false
  );

  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const cIhdr = makeChunk('IHDR', ihdr);
  const cIdat = makeChunk('IDAT', zlibStream);
  const cIend = makeChunk('IEND', new Uint8Array(0));
  const png = new Uint8Array(sig.length + cIhdr.length + cIdat.length + cIend.length);
  let p = 0;
  for (const part of [sig, cIhdr, cIdat, cIend]) {
    png.set(part, p);
    p += part.length;
  }
  return `data:image/png;base64,${Buffer.from(png).toString('base64')}`;
}

describe('@yudaocode/univer-docs Round 1 Deep Audit (12 Capabilities & Chrome 158 Bugfixes)', () => {
  it('Items 1, 2, 3 & 4: large DEFLATE DecompressionStream pipeThrough + inflateRawSync fallback, Word2003XML <w:t> boundary, <wp:anchor> floating drawings & zero emoji placeholders', async () => {
    // Item 1: > 160 KB DEFLATE stream that deadlocks sequential writer.write + writer.close before Response(ds.readable)
    const repeatedParagraphs = Array.from(
      { length: 2500 },
      (_, i) => `<w:p><w:r><w:t>LargeStreamClause_${i}_계약조항_高保真流式解压验证</w:t></w:r></w:p>`
    ).join('');
    const bigXml = `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${repeatedParagraphs}</w:body></w:document>`;
    expect(bigXml.length).toBeGreaterThan(140_000);

    const bigDeflatedDocx = makeCustomZip([
      { name: 'word/document.xml', content: bigXml, deflate: true },
    ]);
    const parsedViaStream = await parseDocxBytesToDocData(bigDeflatedDocx, 'LargeDoc');
    expect(parsedViaStream.body?.dataStream).toContain('LargeStreamClause_0_');
    expect(parsedViaStream.body?.dataStream).toContain('LargeStreamClause_2499_');

    // Fallback to inflateRawSync when DecompressionStream is unavailable
    const origDS = globalThis.DecompressionStream;
    (globalThis as any).DecompressionStream = undefined;
    try {
      const parsedFallback = await parseDocxBytesToDocData(bigDeflatedDocx, 'FallbackDoc');
      expect(parsedFallback.body?.dataStream).toContain('LargeStreamClause_2499_');
    } finally {
      globalThis.DecompressionStream = origDS;
    }

    // Item 2: Word 2003 XML `<w:t>` boundary fix (never swallows `<w:tcPr>`, `<w:tcW/>`, `<w:tab/>`, `<w:br/>`)
    const word2003Xml = `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Word.Document"?>
      <w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml">
        <w:body>
          <w:p><w:r><w:t>段落首行</w:t><w:br/><w:t>段落次行</w:t></w:r></w:p>
          <w:tbl>
            <w:tr>
              <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>甲方</w:t><w:tab/><w:t>签章</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>第一行</w:t><w:br/><w:t>第二行</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
        </w:body>
      </w:wordDocument>`;
    const parsed2003 = importLegacyDocBytes(new TextEncoder().encode(word2003Xml), 'Word2003');
    const stream2003 = parsed2003.body?.dataStream ?? '';
    expect(stream2003).toContain('段落首行\r段落次行');
    expect(stream2003).toContain('甲方\t签章');
    expect(stream2003).toContain('第一行\r第二行');
    expect(stream2003).not.toContain('tcPr');
    expect(stream2003).not.toContain('tcW');

    // Item 3: Full `IDocDrawing` metadata, `blockType: 0`, and `<wp:anchor>` floating image round-trip
    const baseDoc = buildStructuredDocData({
      id: 'doc-floating-img',
      title: 'Floating Drawing Spec',
      paragraphs: [{ segments: ['Anchor host paragraph'] }],
    });
    const pngDataUrl = buildRealTestPngDataUrl();
    const withInline = insertInlineDrawingIntoSnapshot(baseDoc, {
      offset: 0,
      blockId: 'drw_inline_1',
      dataUri: pngDataUrl,
      widthPt: 120,
      heightPt: 80,
      title: 'Seal Image',
    });
    expect(withInline.snapshot.body?.customBlocks?.[0]?.blockType).toBe(0);
    const inlineDrw = (withInline.snapshot.drawings as Record<string, any>)?.drw_inline_1;
    expect(inlineDrw).toMatchObject({
      unitId: 'doc-floating-img',
      subUnitId: 'doc-floating-img',
      imageSourceType: 'BASE64',
      layoutType: 0,
      docTransform: {
        size: { width: 120, height: 80 },
      },
    });

    const { univer, univerAPI } = createRound1TestHost();
    const fDoc = univerAPI.createEnterpriseDoc(withInline.snapshot);
    expect(
      fDoc.updateDocImageTransform('drw_inline_1', {
        wrapType: 'topAndBottom',
        rotationDeg: 15,
        crop: { left: 0.1, top: 0.05, right: 0.1, bottom: 0 },
        posOffsetH: 36,
        posOffsetV: 48,
        distT: 4,
        distB: 6,
      })
    ).toBe(true);

    const anchorDocx = await fDoc.exportDocx();
    const anchorZip = readZipEntriesMap(anchorDocx);
    const anchorXml = new TextDecoder().decode(anchorZip.get('word/document.xml')!);
    expect(anchorXml).toContain('<wp:anchor');
    expect(anchorXml).toContain('<wp:wrapTopAndBottom/>');
    expect(anchorXml).toContain('<a:srcRect');
    expect(anchorXml).toContain('rot="900000"');

    const reimportedAnchor = await parseDocxBytesWithReport(anchorDocx, 'ReimportedAnchor');
    expect(reimportedAnchor.documentData.body?.customBlocks?.[0]?.blockType).toBe(0);
    const reDrwList = Object.values((reimportedAnchor.documentData.drawings ?? {}) as Record<string, any>);
    expect(reDrwList.length).toBeGreaterThanOrEqual(1);
    expect(reDrwList[0]).toMatchObject({
      unitId: reimportedAnchor.documentData.id,
      subUnitId: reimportedAnchor.documentData.id,
      imageSourceType: 'BASE64',
      docTransform: expect.objectContaining({
        angle: 15,
      }),
    });

    // Item 4: Zero decorative emoji placeholders across SDT formatting & source tree
    expect(formatSdtDisplayText({ kind: 'date', alias: '签署日期' }, '').text).toBe('请选择签署日期');
    expect(formatSdtDisplayText({ kind: 'dateRange', alias: '履约期限' }, '').text).toBe('请选择履约期限区间');
    expect(formatSdtDisplayText({ kind: 'number', alias: '合同金额' }, '').text).toBe('请输入合同金额');

    const srcRoot = resolve(__dirname, '..');
    const walkSrc = (dir: string): string[] =>
      readdirSync(dir, { withFileTypes: true }).flatMap((ent) =>
        ent.isDirectory() ? walkSrc(join(dir, ent.name)) : [join(dir, ent.name)]
      );
    for (const file of walkSrc(srcRoot)) {
      if (!file.endsWith('.ts') || file.includes('__tests__')) continue;
      const content = readFileSync(file, 'utf8');
      expect(/\p{Extended_Pictographic}/u.test(content)).toBe(false);
    }

    univer.dispose();
  });

  it('Items 5 & 7: preserves rich-text typography across SDT wrap/bind/update/fill, supports all 5 underline styles + independent color, multi-paragraph/nested-SDT <w:tc>, and header/footer segmentId SDT round-trip', async () => {
    const { univer, univerAPI } = createRound1TestHost();
    const initialDoc = buildStructuredDocData({
      id: 'doc-typo-sdt',
      title: 'Rich Typography SDT',
      blocks: [
        {
          segments: [
            {
              text: '重点金额壹佰万元',
              style: {
                ff: 'SimSun',
                fs: 16,
                bl: 1,
                it: 1,
                cl: { rgb: '#1E3A8A' },
                ul: {
                  s: 1,
                  t: TextDecoration.WAVE,
                  c: 1,
                  cl: { rgb: '#DC2626' },
                },
              },
            },
          ],
        },
        {
          segments: [
            { text: 'SingleUL', style: { ul: { s: 1, t: TextDecoration.SINGLE, c: 1, cl: { rgb: '#2C53F1' } } } },
            { text: 'DoubleUL', style: { ul: { s: 1, t: TextDecoration.DOUBLE, c: 1, cl: { rgb: '#059669' } } } },
            { text: 'DashedUL', style: { ul: { s: 1, t: TextDecoration.DASH } } },
            { text: 'DottedUL', style: { ul: { s: 1, t: TextDecoration.DOTTED } } },
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl_rich_tc',
          columnWidthsPt: [220, 220],
          rows: [
            [
              {
                text: '',
                paragraphs: [
                  { segments: [{ text: '首段加粗', style: { bl: 1, fs: 13 } }] },
                  {
                    segments: [
                      { text: '次段含控件：' },
                      {
                        value: '待填税率',
                        sdt: {
                          id: 'sdt_in_cell',
                          kind: 'text',
                          alias: '税率',
                          tag: 'tax_rate',
                          bindingPath: 'taxRate',
                        },
                      },
                    ],
                  },
                ],
              },
              '常规单元格',
            ],
          ],
        },
      ],
    });
    // Attach default header & footer stories for `segmentId` SDT operations
    initialDoc.headers = {
      hdr_main: {
        headerId: 'hdr_main',
        body: {
          dataStream: '合同编号：\r\n',
          paragraphs: [{ startIndex: 5, paragraphId: 'p_hdr_0' }],
          textRuns: [{ st: 0, ed: 5, ts: { fs: 10, ff: 'SimHei' } }],
        },
      },
    };
    initialDoc.footers = {
      ftr_main: {
        footerId: 'ftr_main',
        body: {
          dataStream: '签署地：\r\n',
          paragraphs: [{ startIndex: 4, paragraphId: 'p_ftr_0' }],
          textRuns: [{ st: 0, ed: 4, ts: { fs: 9 } }],
        },
      },
    };
    (initialDoc.documentStyle as any).defaultHeaderId = 'hdr_main';
    (initialDoc.documentStyle as any).defaultFooterId = 'ftr_main';

    const doc = univerAPI.createEnterpriseDoc(initialDoc);

    // Insert SDT at offset 0 inheriting SimSun 16pt bold+italic+wave-underline+#1E3A8A
    expect(
      doc.insertSdtControl(
        { id: 'sdt_amount', kind: 'text', alias: '大写金额', tag: 'upper_amt' },
        '壹佰万元整',
        0
      )
    ).toBe(true);
    expect(doc.updateSdtProperties('sdt_amount', { bindingPath: 'contract.upperAmount' })).toBe(true);
    expect(doc.updateSdtValue('sdt_amount', '贰佰万元整')).toBe(true);
    expect(
      doc.fillDataset({
        contract: { upperAmount: '叁佰万元整' },
        taxRate: '13%',
        headerNo: 'HT-2026-9988',
      })
    ).toBe(true);

    const amtCtrl = doc.getSdtControls().find((c) => c.id === 'sdt_amount')!;
    const amtRun = doc.save().body?.textRuns?.find(
      (tr) => tr.st <= amtCtrl.startIndex && tr.ed > amtCtrl.startIndex
    );
    expect(amtRun?.ts).toMatchObject({
      ff: 'SimSun',
      fs: 16,
      bl: 1,
      it: 1,
      cl: { rgb: '#1E3A8A' },
      ul: expect.objectContaining({
        s: 1,
        t: TextDecoration.WAVE,
        cl: { rgb: '#DC2626' },
      }),
    });

    // Header/Footer `segmentId` SDT insert, update, dataset fill, list & delete
    expect(
      doc.insertSdtControl(
        {
          id: 'sdt_hdr_no',
          kind: 'text',
          alias: '页眉合同号',
          tag: 'header_no',
          bindingPath: 'headerNo',
        },
        undefined,
        5,
        'hdr_main'
      )
    ).toBe(true);
    expect(
      doc.insertSdtControl(
        { id: 'sdt_ftr_city', kind: 'text', alias: '签署城市', tag: 'sign_city' },
        '深圳市',
        4,
        'ftr_main'
      )
    ).toBe(true);
    expect(doc.getSdtControls({ segmentId: 'hdr_main' })).toHaveLength(1);
    expect(doc.updateSdtValue('sdt_hdr_no', 'HT-2026-0001', true, 'hdr_main')).toBe(true);
    const filledWithHdr = fillDatasetIntoDocSnapshot(doc.save(), {
      contract: { upperAmount: '伍佰万元整' },
      taxRate: '6%',
      headerNo: 'HT-2026-8888',
    });
    expect(filledWithHdr.headers?.hdr_main?.body?.dataStream).toContain('HT-2026-8888');

    // Verify 5 underline styles in HTML + PDF + .docx round-trip + multi-paragraph/nested-SDT <w:tc> + header1.xml SDT
    const html = exportDocHtmlString(filledWithHdr);
    expect(html).toContain('text-decoration-style:wavy');
    expect(html).toContain('text-decoration-color:#DC2626');
    expect(html).toContain('text-decoration-style:double');
    expect(html).toContain('text-decoration-style:dashed');
    expect(html).toContain('text-decoration-style:dotted');

    const pdfRaw = new TextDecoder('latin1').decode(exportDocToPdfBytes(filledWithHdr));
    expect(pdfRaw).toContain('% Underline:wave');
    expect(pdfRaw).toContain('% Underline:double');
    expect(pdfRaw).toContain('% Underline:dashed');
    expect(pdfRaw).toContain('% Underline:dotted');

    const docxBytes = exportDocxBytes(filledWithHdr);
    const zipEntries = readZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipEntries.get('word/document.xml')!);
    const hdrXml = new TextDecoder().decode(zipEntries.get('word/header1.xml')!);
    expect(docXml).toContain('w:val="wave"');
    expect(docXml).toContain('w:color="DC2626"');
    expect(docXml).toContain('w:val="double"');
    expect(docXml).toContain('w:val="dash"');
    expect(docXml).toContain('w:val="dotted"');
    expect(hdrXml).toContain('<w:sdt>');
    expect(hdrXml).toContain('HT-2026-8888');

    const roundTripped = await parseDocxBytesToDocData(docxBytes, 'RoundTrippedRich');
    const rtCtrls = roundTripped.body?.customRanges ?? [];
    expect(rtCtrls.some((r) => (r.properties as any)?.tag === 'tax_rate')).toBe(true);
    expect(roundTripped.body?.dataStream).toContain('首段加粗');
    expect(roundTripped.body?.dataStream).toContain('次段含控件：6%');
    const hdrCtrls = roundTripped.headers
      ? Object.values(roundTripped.headers).flatMap((h) => h.body?.customRanges ?? [])
      : [];
    expect(hdrCtrls.some((r) => (r.properties as any)?.tag === 'header_no')).toBe(true);

    expect(doc.deleteSdtControl('sdt_ftr_city', true, true, 'ftr_main')).toBe(true);
    expect(doc.getSdtControls({ segmentId: 'ftr_main' })).toHaveLength(0);

    univer.dispose();
  });

  it('Items 8 & 9: footnotes/endnotes renumbering + .docx/HTML/PDF round-trip, multi-level & checkbox lists numbering.xml, real-page TOC, column groups & custom docProps/DOCPROPERTY', async () => {
    const { univer, univerAPI } = createRound1TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-notes-lists-toc',
        title: '技术服务总协议',
        paragraphs: [
          { segments: ['第一章 总则'], paragraphStyle: { namedStyleType: 1 } },
          { segments: ['第二章 服务范围'], paragraphStyle: { namedStyleType: 1 } },
          { segments: ['\f'] },
          { segments: ['第三章 违约责任'], paragraphStyle: { namedStyleType: 1 } },
          { segments: ['正文主体条款内容。'] },
        ],
      })
    );

    // Item 8: Footnotes & Endnotes with automatic renumbering
    const fn1 = doc.insertFootnote('第一条脚注说明', 5);
    const fn2 = doc.insertFootnote('第二条脚注说明', 14);
    const en1 = doc.insertEndnote('文末尾注参考文献', 24);
    expect(fn1?.number).toBe(1);
    expect(fn2?.number).toBe(2);
    expect(en1?.number).toBe(1);
    expect(doc.updateNote(fn2!.id, '修订后的第二条脚注说明')).toBe(true);
    expect(doc.setNoteSettings('footnote', { numberFormat: 'decimal', startAt: 1, restartRule: 'continuous' })).toBe(true);

    // Delete fn1 -> remaining footnote automatically renumbers to 1!
    expect(doc.deleteNote(fn1!.id)).toBe(true);
    const liveFootnotes = doc.getNotes('footnote');
    expect(liveFootnotes).toHaveLength(1);
    expect(liveFootnotes[0].number).toBe(1);
    expect(liveFootnotes[0].text).toBe('修订后的第二条脚注说明');

    // Item 9a: Multi-level numbered list + task checkbox list
    const listRes = doc.insertDocList({
      glyphType: 'decimal',
      items: [
        { text: '一级阶段交付物', level: 0 },
        { text: '二级子模块清单', level: 1 },
      ],
    });
    expect(listRes?.affectedParagraphIds.length).toBe(2);
    expect(doc.setDocListGlyphType(listRes!.listId, 'upperRoman', 0)).toBe(true);
    expect(doc.setDocListLevel(listRes!.affectedParagraphIds[1], 2)).toBe(true);

    const taskRes = doc.insertDocList({
      glyphType: 'checkbox',
      items: [{ text: '法务终审归档', checked: false }],
    });
    expect(doc.toggleDocListCheckbox(taskRes!.affectedParagraphIds[0], true)).toBe(true);
    const allLists = doc.getDocLists();
    expect(allLists.some((l) => l.glyphType === 'checkbox' && l.checked === true)).toBe(true);

    // Item 9b: Real-Page TOC (Chapter 1 & 2 on Page 1, Chapter 3 after `\f` on Page 2 -> pages 1, 1, 2, NEVER 1, 2, 3!)
    const tocEntry = doc.insertTableOfContents(
      { title: '目录', maxLevel: 3, showPageNumbers: true, rightAlignPageNumbers: true },
      0
    );
    expect(tocEntry).not.toBeNull();
    const streamWithToc = doc.save().body?.dataStream ?? '';
    expect(streamWithToc).toMatch(/第一章 总则\t1/);
    expect(streamWithToc).toMatch(/第二章 服务范围\t1/);
    expect(streamWithToc).toMatch(/第三章 违约责任\t2/);

    // Item 9c: Column group update & delete
    expect(doc.insertColumnGroup(2, { gapPt: 20, separatorLine: true })).toBe(true);
    expect(doc.updateColumnGroup({ columnCount: 3, gapPt: 16, separatorLine: true })).toBe(true);
    expect(doc.getColumnGroupConfig()?.columnCount).toBe(3);

    // Item 9d: Company & custom properties + DOCPROPERTY / COMPANY / TITLE dynamic fields
    expect(
      doc.setCustomProperties(
        { SecurityLevel: '机密A级', VersionCode: 204, IsSigned: true },
        '芋道开源科技有限公司',
        '技术服务总协议'
      )
    ).toBe(true);
    const fldProp = doc.insertDocField('DOCPROPERTY', 'SecurityLevel');
    const fldComp = doc.insertDocField('COMPANY');
    const fldTitle = doc.insertDocField('TITLE');
    expect(fldProp?.value).toBe('机密A级');
    expect(fldComp?.value).toBe('芋道开源科技有限公司');
    expect(fldTitle?.value).toBe('技术服务总协议');

    // Verify HTML, PDF & .docx bidirectional round-trip
    const html = await doc.exportHtml();
    expect(html).toContain('href="#fn-1"');
    expect(html).toContain('href="#fnref-1"');
    expect(html).toContain('href="#en-1"');
    expect(html).toContain('column-count:3');
    expect(html).toContain('type="checkbox"');

    const pdfRaw = new TextDecoder('latin1').decode(await doc.exportPdf());
    expect(pdfRaw).toContain('% FootnoteSeparator');
    expect(pdfRaw).toContain('% EndnotesSection');
    expect(pdfRaw).toContain('% ColumnSeparator');

    const docxBytes = await doc.exportDocx();
    const entries = readZipEntriesMap(docxBytes);
    const fnXml = new TextDecoder().decode(entries.get('word/footnotes.xml')!);
    const enXml = new TextDecoder().decode(entries.get('word/endnotes.xml')!);
    const numXml = new TextDecoder().decode(entries.get('word/numbering.xml')!);
    const customXml = new TextDecoder().decode(entries.get('docProps/custom.xml')!);
    const appXml = new TextDecoder().decode(entries.get('docProps/app.xml')!);
    const mainXml = new TextDecoder().decode(entries.get('word/document.xml')!);
    expect(fnXml).toContain('修订后的第二条脚注说明');
    expect(enXml).toContain('文末尾注参考文献');
    expect(numXml).toContain('<w:abstractNum');
    expect(mainXml).toContain('<w:numPr>');
    expect(mainXml).toContain('TOC \\o');
    expect(customXml).toContain('SecurityLevel');
    expect(customXml).toContain('机密A级');
    expect(appXml).toContain('<Company>芋道开源科技有限公司</Company>');

    const reimported = await parseDocxBytesToDocData(docxBytes, 'ReimportedNotesLists');
    const docRe = univerAPI.createEnterpriseDoc(reimported);
    expect(docRe.getNotes('footnote')[0]?.text).toContain('修订后的第二条脚注说明');
    expect(docRe.getNotes('endnote')[0]?.text).toContain('文末尾注参考文献');
    expect(docRe.getDocLists().length).toBeGreaterThanOrEqual(2);
    expect(docRe.getCustomProperties()).toMatchObject({
      company: '芋道开源科技有限公司',
      customProperties: expect.objectContaining({
        SecurityLevel: '机密A级',
      }),
    });

    expect(doc.removeTableOfContents()).toBe(true);
    expect(doc.getTemplateMetadata().tocConfig).toBeUndefined();
    expect(doc.deleteColumnGroup()).toBe(true);
    expect(doc.getColumnGroupConfig()).toBeUndefined();

    univer.dispose();
  });

  it('Item 10: supports bidirectional Markdown (.md) import & export (H1..H6, formatting, code blocks, quotes, GFM callouts, task lists, GFM tables, links, images, dividers & LaTeX) + DocIoService format "md"', async () => {
    const sampleMd = [
      '# 医疗信息化采购合同',
      '',
      '## 1. 核心条款与样式',
      '',
      '本协议包含 **加粗重点**、*斜体说明*、~~作废条款~~ 及行内 `HT-2026-01` 编号，详见 [技术规范](https://example.com/spec)。',
      '',
      '> [!WARNING] 履约风险提示',
      '> 逾期交付每日按合同总额万分之五计收违约金。',
      '',
      '> 当事人应当按照约定全面履行自己的义务。',
      '',
      '- [x] 完成需求调研',
      '- [ ] 完成等保三级测评',
      '1. 首期预付款 30%',
      '2. 终验尾款 70%',
      '',
      '| 阶段 | 比例 | 金额(万元) |',
      '| :--- | :---: | ---: |',
      '| 首期款 | 30% | 150 |',
      '| 验收款 | 70% | 350 |',
      '',
      '```ts',
      'const calcTax = (amt: number) => amt * 0.13;',
      '```',
      '',
      '行内公式 $E = mc^2$，独立公式：',
      '',
      '$$',
      '\\frac{a + b}{2}',
      '$$',
      '',
      '---',
    ].join('\n');

    const imported = importMarkdownToDocData(sampleMd, 'MarkdownContract');
    expect(imported.body?.dataStream).toContain('医疗信息化采购合同');
    expect(imported.body?.tables?.length).toBe(1);

    const { univer, univerAPI } = createRound1TestHost();
    const doc = univerAPI.createEnterpriseDoc();
    doc.importMarkdown(sampleMd, 'MarkdownContract');
    expect(doc.getCallouts().length).toBeGreaterThanOrEqual(1);
    expect(doc.getQuotes().length).toBeGreaterThanOrEqual(1);
    expect(doc.getLatexFormulas().length).toBeGreaterThanOrEqual(2);
    expect(doc.getDocLists().some((l) => l.glyphType === 'checkbox')).toBe(true);

    const exportedMd = await doc.exportMarkdown();
    expect(exportedMd).toContain('# 医疗信息化采购合同');
    expect(exportedMd).toContain('**加粗重点**');
    expect(exportedMd).toContain('*斜体说明*');
    expect(exportedMd).toContain('~~作废条款~~');
    expect(exportedMd).toContain('`HT-2026-01`');
    expect(exportedMd).toContain('[!WARNING]');
    expect(exportedMd).toContain('- [x] 完成需求调研');
    expect(exportedMd).toContain('| 阶段 | 比例 | 金额(万元) |');
    expect(exportedMd).toContain('```ts');
    expect(exportedMd).toContain('$$');

    // Verify DocIoService `.md` file import & `format: 'md'` export
    const ioService = univer.__getInjector().get(IDocIoService);
    const mdBytes = await ioService.exportDoc({
      unitId: doc.getId(),
      snapshot: doc.save(),
      format: 'md',
    });
    expect(new TextDecoder().decode(mdBytes)).toContain('# 医疗信息化采购合同');

    const mdFile = new File([sampleMd], 'spec-import.md', { type: 'text/markdown' });
    const ioImported = await ioService.importDoc(mdFile);
    expect(ioImported.body?.dataStream).toContain('医疗信息化采购合同');

    const directMd = exportDocToMarkdown(imported);
    expect(directMd).toContain('calcTax');

    univer.dispose();
  });

  it('Item 11: supports advanced SDT controls (picture, group outer-lock with nested unlocked SDTs, richText, multi-checkbox, preText/postText, minWidthPt, datetime HH:mm:ss/YYYY-MM, bounds validation, highlightInvalid, jumpToControl, elseEffects & rich expressions)', async () => {
    const { univer, univerAPI } = createRound1TestHost();
    const svgBadgeUri = `data:image/svg+xml;base64,${Buffer.from(
      '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40"><rect width="80" height="40" fill="#2C53F1"/></svg>'
    ).toString('base64')}`;

    const initial = buildStructuredDocData({
      id: 'doc-adv-sdt',
      title: 'Advanced SDTs & Expressions',
      paragraphs: [
        {
          segments: [
            {
              value: '',
              sdt: {
                id: 'sdt_pic',
                kind: 'picture',
                alias: '营业执照扫描件',
                tag: 'license_img',
                bindingPath: 'company.licenseImg',
                widthPt: 80,
                heightPt: 40,
              },
            },
          ],
        },
        {
          segments: [
            {
              sdt: {
                id: 'sdt_outer_group',
                kind: 'group',
                alias: '授权声明锁定组',
                tag: 'auth_group',
                lock: 'sdtLocked',
              },
              innerSegments: [
                { text: '固定授权声明：兹授权 ' },
                {
                  value: '张三',
                  sdt: {
                    id: 'sdt_nested_agent',
                    kind: 'text',
                    alias: '被授权人',
                    tag: 'agent_name',
                    lock: 'sdtLocked',
                  },
                },
                { text: ' 代表本公司签署本合同。' },
              ],
            },
          ],
        },
        {
          segments: [
            {
              value: '',
              sdt: {
                id: 'sdt_affix_blank',
                kind: 'text',
                alias: '补充备注',
                tag: 'extra_note',
                preText: '（备注：',
                postText: '）',
                underlineBlank: true,
                minWidthPt: 96,
              },
            },
          ],
        },
        {
          segments: [
            {
              value: '',
              sdt: {
                id: 'sdt_multi_chk',
                kind: 'checkbox',
                alias: '验收材料',
                tag: 'accept_docs',
                checkboxMarkType: 'cross',
                layoutDirection: 'row',
                minChecked: 2,
                maxChecked: 3,
                options: [
                  { label: '源代码', value: 'src' },
                  { label: '测试报告', value: 'qa' },
                  { label: '运维手册', value: 'ops' },
                ],
              },
            },
          ],
        },
        {
          segments: [
            {
              value: '',
              sdt: {
                id: 'sdt_dt_full',
                kind: 'date',
                alias: '签署精确时间',
                tag: 'sign_time',
                dateFormat: 'YYYY-MM-DD HH:mm:ss',
                minDate: '2026-01-01',
                maxDate: '2026-12-31',
              },
            },
            {
              value: '',
              sdt: {
                id: 'sdt_dt_ym',
                kind: 'date',
                alias: '结算年月',
                tag: 'settle_ym',
                dateFormat: 'YYYY-MM',
              },
            },
            {
              value: '',
              sdt: {
                id: 'sdt_num_strict',
                kind: 'number',
                alias: '采购套数',
                tag: 'qty',
                integer: true,
                min: 1,
                max: 100,
                calculatorEnabled: true,
                pasteDisabled: true,
                hint: '请填写正整数套数',
              },
            },
          ],
        },
        {
          segments: [
            { value: '2026-01-01', sdt: { id: 'sdt_start', kind: 'date', alias: '开始日', tag: 'startDate' } },
            { value: '2026-01-31', sdt: { id: 'sdt_end', kind: 'date', alias: '结束日', tag: 'endDate' } },
            {
              value: '0',
              sdt: {
                id: 'sdt_days',
                kind: 'number',
                alias: '履约天数',
                tag: 'spanDays',
                computedExpr: '=datediff(startDate, endDate, "d") + power(2, 3) + sqrt(16) + floor(1.9) + ceil(1.1)',
              },
            },
            {
              value: '常规审批',
              sdt: {
                id: 'sdt_tier',
                kind: 'text',
                alias: '审批级别',
                tag: 'approvalTier',
                conceptId: 'tierConcept',
              },
            },
          ],
        },
      ],
    });

    const body = initial.body!;
    const nestedCtrl = body.customRanges!.find((r) => r.rangeId === 'sdt_nested_agent')!;
    const groupStart = body.dataStream.indexOf('固定授权声明');

    const doc = univerAPI.createEnterpriseDoc(initial);

    // `'group'` locks outer text while allowing nested child SDT edits!
    expect(isOffsetLockedByGroupSdt(doc.save(), groupStart + 2)).toBe(true);
    expect(isOffsetLockedByGroupSdt(doc.save(), nestedCtrl.startIndex)).toBe(false);
    expect(doc.updateSdtValue('sdt_outer_group', '试图篡改外层固定文本')).toBe(false);
    expect(doc.updateSdtValue('sdt_nested_agent', '李四')).toBe(true);
    expect(doc.save().body?.dataStream).toContain('固定授权声明：兹授权 李四 代表本公司签署本合同。');

    // `preText` / `postText` + `minWidthPt` + `underlineBlank`: empty -> padded blank without preText/postText; non-empty -> renders preText & postText!
    const blankAffix = doc.getSdtControls().find((c) => c.id === 'sdt_affix_blank')!;
    expect(blankAffix.displayText).not.toContain('（备注：');
    expect(blankAffix.displayText.length).toBeGreaterThanOrEqual(8);
    expect(doc.updateSdtValue('sdt_affix_blank', '含税包邮')).toBe(true);
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_affix_blank')?.displayText).toBe(
      '（备注：含税包邮）'
    );

    // Multi-option `checkbox` (`checkboxMarkType: 'cross'`) + bounds validation + `highlightInvalidControls`
    expect(doc.updateSdtValue('sdt_multi_chk', 'src')).toBe(true);
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_multi_chk')?.displayText).toContain('☒');
    expect(doc.updateSdtValue('sdt_num_strict', '3.5')).toBe(true); // violates `integer: true`
    const invalidRes = doc.validateForm();
    expect(invalidRes.valid).toBe(false);
    expect(invalidRes.issues.some((i) => i.controlId === 'sdt_multi_chk')).toBe(true);
    expect(invalidRes.issues.some((i) => i.controlId === 'sdt_num_strict')).toBe(true);
    expect(doc.highlightInvalidControls(false)).toBe(true);

    // Fix values & verify datetime `YYYY-MM-DD HH:mm:ss` / `YYYY-MM`
    expect(doc.updateSdtValue('sdt_multi_chk', 'src,qa')).toBe(true);
    expect(doc.updateSdtValue('sdt_num_strict', '12')).toBe(true);
    expect(doc.updateSdtValue('sdt_dt_full', '2026-06-18 14:30:05')).toBe(true);
    expect(doc.updateSdtValue('sdt_dt_ym', '2026-06-18')).toBe(true);
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_dt_full')?.displayText).toBe(
      '2026-06-18 14:30:05'
    );
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_dt_ym')?.displayText).toBe('2026-06');
    expect(doc.validateForm().valid).toBe(true);

    // Tab jump (`jumpToControl`)
    expect(doc.jumpToControl({ controlId: 'sdt_nested_agent' })).toBe(true);
    expect(doc.jumpToControl('next')).toBe(true);
    expect(doc.jumpToControl('prev')).toBe(true);

    // `'picture'` dataset fill + `<w:picture/>` & `<w:group/>` .docx round-trip
    expect(doc.fillDataset({ company: { licenseImg: svgBadgeUri } })).toBe(true);
    expect(Object.keys(doc.save().drawings ?? {}).length).toBeGreaterThanOrEqual(1);

    // Rich computed expressions (`datediff` = 30 + `power(2,3)` = 8 + `sqrt(16)` = 4 + `floor(1.9)` = 1 + `ceil(1.1)` = 2 = 45)
    expect(doc.updateSdtValue('sdt_end', '2026-01-31')).toBe(true);
    expect(String(doc.getSdtControls().find((c) => c.id === 'sdt_days')?.value)).toBe('45');

    // Cascade rule with `in [...]`, `datediff`, `len`, `notEmpty` and `elseEffects` / `elseActions`
    expect(
      doc.addDocCascadeRule({
        id: 'rule_else_demo',
        conditionExpr: 'qty in [10, 12, 20] && datediff(startDate, endDate, "d") >= 25 && notEmpty(agent_name)',
        targets: [
          {
            conceptId: 'tierConcept',
            effects: { required: true, setValue: '集团联审' },
            elseEffects: { required: false, setValue: '常规审批' },
          },
        ],
      })
    ).toBe(true);
    doc.evaluateDocCascadeRules();
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_tier')?.value).toBe('集团联审');

    // Flip condition to false -> `elseEffects` automatically restores `'常规审批'`!
    expect(doc.updateSdtValue('sdt_num_strict', '5')).toBe(true);
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_tier')?.value).toBe('常规审批');

    const docxBytes = await doc.exportDocx();
    const docXml = new TextDecoder().decode(readZipEntriesMap(docxBytes).get('word/document.xml')!);
    expect(docXml).toContain('<w:picture/>');
    expect(docXml).toContain('<w:group/>');

    univer.dispose();
  });

  it('Item 12: supports Bidi/RTL, Copy/Paste policy, Table border presets & diagonal cell slash, real PNG XObject watermark & Chinese page numbers, signature auto-crop & 3-format export, landscape section PDF MediaBox, CleanUpDocFormatting, ActionMacroService & visual diff', async () => {
    const { univer, univerAPI } = createRound1TestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-item12-all',
        title: 'Bidi, Slash, Watermark & Diff Spec',
        blocks: [
          { segments: ['   　段首含多余空格，且含英文标点(测试),需要规范化!'] },
          { segments: [''] },
          { segments: [''] },
          { segments: ['مرحبا بالعالم عقد رسمي'] },
          {
            kind: 'table',
            tableId: 'tbl_slash',
            columnWidthsPt: [150, 150],
            rows: [
              ['类别 / 月份', '一月'],
              ['锁定金额格', '100,000'],
            ],
          },
        ],
      })
    );

    // 1. WordTool (`CleanUpDocFormattingCommand`): removes blank paragraphs, trims leading spaces, 2em indent & CJK punctuation
    const cleanStats = doc.cleanUpFormatting({
      removeConsecutiveBlankParagraphs: true,
      trimLeadingWhitespace: true,
      firstLineIndentTwoChars: true,
      normalizePunctuation: true,
    });
    expect(cleanStats.removedBlankParagraphs).toBeGreaterThanOrEqual(1);
    expect(cleanStats.trimmedParagraphs).toBeGreaterThanOrEqual(1);
    expect(cleanStats.normalizedPunctuationCount).toBeGreaterThanOrEqual(2);
    expect(doc.save().body?.dataStream).toContain('（测试），需要规范化！');

    // 2. Bidi / RTL on Arabic paragraph & table
    const rtlPara = doc.save().body!.paragraphs![1];
    expect(doc.setTextDirection('rtl', { paragraphIds: [rtlPara.paragraphId!] })).toBe(true);
    expect(doc.setTextDirection('rtl', { tableIndex: 0 })).toBe(true);

    // 3. Copy/Paste Policy
    expect(
      doc.setCopyPastePolicy({
        copyDisabled: false,
        copyCopyrightSuffix: ' —— 摘自内部受控合同',
        pastePlainTextOnly: true,
      })
    ).toBe(true);
    expect(
      applyCopyPolicyToSelectedText('保密条款原文', doc.getCopyPastePolicy()).text
    ).toBe('保密条款原文 —— 摘自内部受控合同');
    expect(
      applyCopyPolicyToSelectedText('机密', { copyDisabled: true }).allowed
    ).toBe(false);

    // 4. Table Border Presets, Diagonal Cell Slash, Locked Cell & AutoFit
    expect(doc.setTableBorderPreset(0, 'external', '#1B1C1F', 1.2)).toBe(true);
    expect(
      doc.setTableCellProperties(0, 0, 0, {
        slashType: 'back',
        verticalAlign: 'center',
        hint: '斜线表头格',
      })
    ).toBe(true);
    expect(
      doc.setTableCellProperties(0, 1, 0, {
        locked: true,
      })
    ).toBe(true);
    const tblRef = doc.save().body!.tables![0];
    expect(isOffsetInLockedTableCell(doc.save(), tblRef.startIndex + 22)).toBe(true);
    expect(doc.autoFitTable(0, 'content')).toBe(true);
    expect(doc.autoFitTable(0, 'window')).toBe(true);

    // 5. Landscape Section Break -> Page 1 Portrait + Page 2 Landscape!
    expect(doc.insertSectionBreak('nextPage', undefined, 'landscape')).toBe(true);
    doc.insertTrackedText('横向宽表附页内容');

    // 6. Signature Stroke Bounding-Box Auto-Crop & 3-Format Export (.docx, HTML, .pdf)
    const strokes = [
      {
        color: '#2C53F1',
        lineWidth: 2.4,
        points: [
          { x: 40, y: 20 },
          { x: 95, y: 38 },
          { x: 120, y: 18 },
        ],
      },
    ];
    const bbox = computeSignatureBoundingBox(strokes, 6);
    expect(bbox).not.toBeNull();
    expect(bbox!.width).toBeLessThan(120);
    const sigSvg = renderSignatureStrokesToSvgDataUri(strokes)!;
    expect(sigSvg.dataUri.startsWith('data:image/svg+xml;base64,')).toBe(true);

    // 7. Real PNG Image Watermark XObject + `{pageNo}`/`{pageCount}` Watermark + Chinese Page Numbers + Line Numbers
    const realPngUrl = buildRealTestPngDataUrl();
    const decodedPng = decodeImageDataUrlForPdf(realPngUrl, 'ImTest1');
    expect(decodedPng).not.toBeNull();
    expect(decodedPng!.widthPx).toBe(2);
    expect(decodedPng!.heightPx).toBe(2);
    expect(decodedPng!.smaskBytes).toBeDefined();

    const pdfBytes = await doc.exportPdf({
      imageWatermarkDataUrl: realPngUrl,
      imageWatermarkOpacity: 0.22,
      imageWatermarkRotationDeg: -30,
      imageWatermarkRepeat: true,
      imageWatermarkGapPt: 180,
      watermarkText: '受控副本 {pageNo}/{pageCount}',
      signatureImageDataUrl: sigSvg.dataUri,
      showLineNumbers: true,
      lineNumberStart: 1,
      lineNumberCountBy: 1,
      showPageFooter: true,
      pageNumberFormat: '第 {pageNo} 页 / 共 {pageCount} 页',
      pageNumberType: 'chinese',
      pageNumberAlign: 'right',
      fromPageNo: 1,
      startPageNo: 1,
    });
    const pdfRaw = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfRaw).toContain('/Subtype /Image');
    expect(pdfRaw).toContain('/SMask');
    expect(pdfRaw).toContain('% ImageWatermark');
    expect(pdfRaw).not.toContain('(WATERMARK) Tj');
    expect(pdfRaw).toContain('% CellSlash:back');
    expect(pdfRaw).toContain('% HandwrittenSignature');
    // Portrait Page 1 + Landscape Page 2 MediaBox!
    expect(pdfRaw).toContain('/MediaBox [0 0 595.28 841.89]');
    expect(pdfRaw).toContain('/MediaBox [0 0 841.89 595.28]');

    const htmlOut = await doc.exportHtml(undefined, {
      signatureImageDataUrl: sigSvg.dataUri,
      watermarkText: '受控 {pageNo}/{pageCount}',
      pageNumberFormat: '第 {pageNo} 页 / 共 {pageCount} 页',
      pageNumberType: 'chinese',
    });
    expect(htmlOut).toContain('dir="rtl"');
    expect(htmlOut).toContain('yudao-cell-slash');
    expect(htmlOut).toContain(sigSvg.dataUri);
    expect(htmlOut).toContain('第 一 页');

    expect(
      doc.setPrintConfig({
        showLineNumbers: true,
        lineNumberStart: 1,
        lineNumberCountBy: 1,
        pageBorder: { color: '#1B1C1F', widthPt: 1 },
      })
    ).toBe(true);

    const docxOut = await doc.exportDocx(undefined, { signatureImageDataUrl: sigSvg.dataUri });
    const docxZip = readZipEntriesMap(docxOut);
    const docxXml = new TextDecoder().decode(docxZip.get('word/document.xml')!);
    expect(docxXml).toContain('<w:bidi/>');
    expect(docxXml).toContain('<w:bidiVisual/>');
    expect(docxXml).toContain('<w:tl2br');
    expect(docxXml).toContain('<w:lnNumType');
    expect(docxXml).toContain('w:orient="landscape"');
    expect(Array.from(docxZip.keys()).some((k) => k.startsWith('word/media/'))).toBe(true);

    // 8. Command-Level ActionMacroService (`startMacroRecording`, `stopMacroRecording`, `playActionMacro`, `exportActionMacros`, `importActionMacros`)
    doc.startMacroRecording('标准签章宏');
    doc.insertSdtControl({ kind: 'text', alias: '宏自动插入项', tag: 'macro_field' }, '初始值');
    const recorded = doc.stopMacroRecording();
    expect(recorded.steps.length).toBeGreaterThanOrEqual(1);
    const exportedJson = doc.exportActionMacros();
    expect(doc.importActionMacros(exportedJson)).toBeGreaterThanOrEqual(1);
    const replayedSteps = await doc.playActionMacro('标准签章宏');
    expect(replayedSteps).toBeGreaterThanOrEqual(1);
    expect(doc.getSdtControls().filter((c) => c.alias === '宏自动插入项').length).toBeGreaterThanOrEqual(2);

    // 9. Visual Document Diff (`buildVisualComparisonSnapshot` & `compareWithSnapshot`)
    const snapBase = buildStructuredDocData({
      id: 'diff-base',
      title: 'Diff Base',
      paragraphs: [
        { segments: ['第一条 甲方应于验收后三十日内付款。'] },
        { segments: ['第二条 违约金上限为百分之十。'] },
      ],
    });
    const snapRevised = buildStructuredDocData({
      id: 'diff-rev',
      title: 'Diff Revised',
      paragraphs: [
        { segments: ['第一条 甲方应于验收后十五日内付款。'] },
        { segments: ['第二条 违约金上限为百分之二十。'] },
      ],
    });
    const diffDirect = buildVisualComparisonSnapshot(snapBase, snapRevised, {
      baseAuthor: '原稿',
      revisedAuthor: '法务修订',
    });
    expect(diffDirect.insertCount).toBeGreaterThanOrEqual(1);
    expect(diffDirect.deleteCount).toBeGreaterThanOrEqual(1);
    expect(diffDirect.revisions.some((r) => r.type === 'delete')).toBe(true);
    expect(diffDirect.revisions.some((r) => r.type === 'insert')).toBe(true);

    const compareDoc = univerAPI.createEnterpriseDoc(snapRevised);
    const facadeDiff = compareDoc.compareWithSnapshot(snapBase);
    expect(facadeDiff?.revisions.length).toBeGreaterThanOrEqual(2);
    expect(compareDoc.getRevisions().length).toBeGreaterThanOrEqual(2);

    univer.dispose();
  });
});
