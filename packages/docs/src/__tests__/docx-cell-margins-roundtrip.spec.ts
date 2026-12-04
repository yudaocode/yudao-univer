import { deflateRawSync, inflateRawSync } from 'node:zlib';
import {
  BooleanNumber,
  DashStyleType,
  NumberUnitType,
  TableLayoutType,
  TableRowHeightRule,
  TableSizeType,
  VerticalAlignmentType,
} from '@univerjs/core';
import { describe, expect, it } from 'vitest';
import {
  buildStructuredDocData,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  parseDocxBytesWithReport,
  writeDocTemplateMetadataToSnapshot,
} from '../index';

interface ITestZipEntry {
  name: string;
  content: string | Uint8Array;
}

function buildTestDocxZip(entries: ITestZipEntry[]): Uint8Array {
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

function inspectZipArchive(bytes: Uint8Array): {
  entries: Map<string, { method: number; compSize: number; uncompSize: number; text: string }>;
} {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const dec = new TextDecoder();
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  const count = view.getUint16(eocd + 10, true);
  let cd = view.getUint32(eocd + 16, true);
  const entries = new Map<
    string,
    { method: number; compSize: number; uncompSize: number; text: string }
  >();
  for (let i = 0; i < count; i++) {
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const uncompSize = view.getUint32(cd + 24, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lhOff = view.getUint32(cd + 42, true);
    const name = dec.decode(bytes.subarray(cd + 46, cd + 46 + nameLen));
    const lNameLen = view.getUint16(lhOff + 26, true);
    const lExtraLen = view.getUint16(lhOff + 28, true);
    const dataStart = lhOff + 30 + lNameLen + lExtraLen;
    const slice = bytes.subarray(dataStart, dataStart + compSize);
    const raw = method === 8 ? new Uint8Array(inflateRawSync(slice)) : slice;
    entries.set(name, {
      method,
      compSize,
      uncompSize,
      text:
        name.endsWith('.xml') || name.endsWith('.rels') || name.endsWith('.json')
          ? dec.decode(raw)
          : '',
    });
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return { entries };
}

describe('DOCX table cell margins (w:tcMar / w:tblCellMar), borderDefaults, SDT shading & DEFLATE ZIP', () => {
  it('1) Cell-level w:tcMar (Sample A pattern): CT_TcPr schema order, round-trip preservation & #EFF6FF SDT shading', async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:sdt>
        <w:sdtPr><w:alias w:val="合同编号"/><w:tag w:val="contractNo"/></w:sdtPr>
        <w:sdtContent>
          <w:r>
            <w:rPr><w:color w:val="0F172A"/><w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"/></w:rPr>
            <w:t>HT-2026-0092</w:t>
          </w:r>
        </w:sdtContent>
      </w:sdt>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9200" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        </w:tblBorders>
        <w:tblLayout w:type="fixed"/>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="4600"/><w:gridCol w:w="4600"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:trHeight w:val="480" w:hRule="atLeast"/><w:tblHeader/></w:trPr>
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="4600" w:type="dxa"/>
            <w:tcBorders>
              <w:top w:val="single" w:sz="8" w:space="0" w:color="CBD5E1"/>
              <w:left w:val="single" w:sz="8" w:space="0" w:color="CBD5E1"/>
              <w:bottom w:val="single" w:sz="8" w:space="0" w:color="CBD5E1"/>
              <w:right w:val="single" w:sz="8" w:space="0" w:color="CBD5E1"/>
            </w:tcBorders>
            <w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>
            <w:tcMar>
              <w:top w:w="80" w:type="dxa"/>
              <w:left w:w="160" w:type="dxa"/>
              <w:bottom w:w="80" w:type="dxa"/>
              <w:right w:w="160" w:type="dxa"/>
            </w:tcMar>
            <w:vAlign w:val="center"/>
          </w:tcPr>
          <w:p><w:r><w:t>物料编码</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="4600" w:type="dxa"/>
            <w:tcMar>
              <w:top w:w="80" w:type="dxa"/>
              <w:left w:w="160" w:type="dxa"/>
              <w:bottom w:w="80" w:type="dxa"/>
              <w:right w:w="160" w:type="dxa"/>
            </w:tcMar>
            <w:vAlign w:val="center"/>
          </w:tcPr>
          <w:p><w:r><w:t>规格描述</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

    const zipIn = buildTestDocxZip([{ name: 'word/document.xml', content: docXml }]);
    const { documentData: snap1 } = await parseDocxBytesWithReport(zipIn);
    const tbl1 = Object.values(snap1.tableSource ?? {})[0]!;
    expect(tbl1.cellMargin).toBeUndefined();
    const cell00 = tbl1.tableRows[0]!.tableCells[0]!;
    expect(cell00.margin).toEqual({
      top: { v: 4, u: NumberUnitType.POINT },
      bottom: { v: 4, u: NumberUnitType.POINT },
      start: { v: 8, u: NumberUnitType.POINT },
      end: { v: 8, u: NumberUnitType.POINT },
    });
    expect(cell00.vAlign).toBe(VerticalAlignmentType.CENTER);

    const exportedBytes = exportDocxBytes(snap1);
    const { entries } = inspectZipArchive(exportedBytes);
    const docEntry = entries.get('word/document.xml')!;
    // DEFLATE compression active on document.xml
    expect(docEntry.method).toBe(8);
    expect(docEntry.compSize).toBeLessThan(docEntry.uncompSize);

    const outXml = docEntry.text;
    expect(outXml).not.toContain('<w:tblCellMar>');
    // Both cells carry w:tcMar 80/160/80/160
    const tcMarMatches = outXml.match(
      /<w:tcMar><w:top w:w="80" w:type="dxa"\/><w:left w:w="160" w:type="dxa"\/><w:bottom w:w="80" w:type="dxa"\/><w:right w:w="160" w:type="dxa"\/><\/w:tcMar>/g
    );
    expect(tcMarMatches?.length).toBe(2);

    // Strict CT_TcPr schema order: tcW -> tcBorders -> shd -> tcMar -> vAlign
    const firstTcPr = outXml.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/)![0];
    const idxTcW = firstTcPr.indexOf('<w:tcW');
    const idxBorders = firstTcPr.indexOf('<w:tcBorders');
    const idxShd = firstTcPr.indexOf('<w:shd');
    const idxTcMar = firstTcPr.indexOf('<w:tcMar');
    const idxVAlign = firstTcPr.indexOf('<w:vAlign');
    expect(idxTcW).toBeGreaterThanOrEqual(0);
    expect(idxBorders).toBeGreaterThan(idxTcW);
    expect(idxShd).toBeGreaterThan(idxBorders);
    expect(idxTcMar).toBeGreaterThan(idxShd);
    expect(idxVAlign).toBeGreaterThan(idxTcMar);

    // Author #EFF6FF shading on SDT run is preserved in exported XML
    expect(outXml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"/>');

    // Re-decode round-trip preserves identical margins
    const { documentData: snap2 } = await parseDocxBytesWithReport(exportedBytes);
    const tbl2 = Object.values(snap2.tableSource ?? {})[0]!;
    expect(tbl2.tableRows[0]!.tableCells[0]!.margin).toEqual(cell00.margin);
  });

  it('2) Table-level w:tblCellMar (Sample B pattern 1) & server-expanded 0-margin snapshot (Sample B pattern 2)', async () => {
    // Pattern 1: w:tblCellMar left=80, right=80 only (top/bottom inherit OOXML default 0) + #7F8FA6 tblBorders
    const tplXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9000" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
          <w:left w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="7F8FA6"/>
        </w:tblBorders>
        <w:tblLayout w:type="fixed"/>
        <w:tblCellMar>
          <w:left w:w="80" w:type="dxa"/>
          <w:right w:w="80" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>序号</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>名称</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{items.code}}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{items.name}}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

    const { documentData: decodedTpl } = await parseDocxBytesWithReport(
      buildTestDocxZip([{ name: 'word/document.xml', content: tplXml }])
    );
    const tblId = Object.keys(decodedTpl.tableSource ?? {})[0]!;
    const tbl = decodedTpl.tableSource![tblId]!;

    // Must resolve to { start: 4, end: 4, top: 0, bottom: 0 } — NOT { 8, 8, 4, 4 }!
    expect(tbl.cellMargin).toEqual({
      start: { v: 4, u: NumberUnitType.POINT },
      end: { v: 4, u: NumberUnitType.POINT },
      top: { v: 0, u: NumberUnitType.POINT },
      bottom: { v: 0, u: NumberUnitType.POINT },
    });
    expect(tbl.tableRows[0]!.tableCells[0]!.margin).toEqual(tbl.cellMargin);
    expect(tbl.tableRows[1]!.tableCells[1]!.margin).toEqual(tbl.cellMargin);
    expect(tbl.borderDefaults?.top?.color?.rgb).toBe('#7F8FA6');

    // Expand tableRowLoops and verify cloned rows preserve { 4, 4, 0, 0 }
    writeDocTemplateMetadataToSnapshot(decodedTpl, {
      tableRowLoops: {
        [`${tblId}:1`]: { tableId: tblId, rowIndex: 1, listKey: 'items' },
      },
    });
    const filled = fillDatasetIntoDocSnapshot(decodedTpl, {
      items: [
        { code: 'M-01', name: '轴承' },
        { code: 'M-02', name: '齿轮' },
        { code: 'M-03', name: '法兰' },
      ],
    });
    const filledTbl = filled.tableSource![tblId]!;
    expect(filledTbl.tableRows.length).toBe(4);
    for (const row of filledTbl.tableRows) {
      for (const cell of row.tableCells) {
        expect(cell.margin).toEqual({
          start: { v: 4, u: NumberUnitType.POINT },
          end: { v: 4, u: NumberUnitType.POINT },
          top: { v: 0, u: NumberUnitType.POINT },
          bottom: { v: 0, u: NumberUnitType.POINT },
        });
      }
    }

    // Export filled snapshot: writes w:tblCellMar (0/80/0/80), #7F8FA6 tblBorders, and NO redundant CBD5E1 tcBorders or tcMar
    const filledOutBytes = exportDocxBytes(filled);
    const filledOutXml = inspectZipArchive(filledOutBytes).entries.get('word/document.xml')!.text;
    expect(filledOutXml).toContain(
      '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar>'
    );
    expect(filledOutXml).not.toContain('<w:tcMar>');
    expect(filledOutXml).toContain('w:color="7F8FA6"');
    expect(filledOutXml).not.toContain('CBD5E1');

    // Re-decode round-trip preserves { 4, 4, 0, 0 }
    const { documentData: redecoded } = await parseDocxBytesWithReport(filledOutBytes);
    const reTbl = Object.values(redecoded.tableSource ?? {})[0]!;
    expect(reTbl.tableRows[2]!.tableCells[1]!.margin).toEqual({
      start: { v: 4, u: NumberUnitType.POINT },
      end: { v: 4, u: NumberUnitType.POINT },
      top: { v: 0, u: NumberUnitType.POINT },
      bottom: { v: 0, u: NumberUnitType.POINT },
    });

    // Pattern 2: Server-expanded snapshot where table.cellMargin is undefined and every cell has margin { 4, 4, 0, 0 }
    const serverExpandedSnap = buildStructuredDocData({
      title: 'Server Expanded Zero Top Bottom Margin',
      blocks: [
        {
          kind: 'table',
          tableId: 'tbl_srv',
          fromDocxImport: true,
          columnWidthsPt: [100, 200],
          tableSize: {
            type: TableSizeType.SPECIFIED,
            width: { v: 300, u: NumberUnitType.POINT },
          },
          tableLayout: TableLayoutType.FIXED,
          tableBorderDefaults: {
            top: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
            left: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
            bottom: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
            right: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
            insideHorizontal: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
            insideVertical: { color: { rgb: '#7F8FA6' }, width: { v: 0.5, u: NumberUnitType.POINT }, dashStyle: DashStyleType.SOLID },
          },
          rows: [
            [
              { text: 'A1', marginPt: { top: 0, bottom: 0, start: 4, end: 4 } },
              { text: 'B1', marginPt: { top: 0, bottom: 0, start: 4, end: 4 } },
            ],
          ],
          rowMeta: [
            {
              cantSplit: BooleanNumber.TRUE,
              trHeight: { val: { v: 0, u: NumberUnitType.POINT }, hRule: TableRowHeightRule.AUTO },
            },
          ],
        },
      ],
    });
    expect(serverExpandedSnap.tableSource!['tbl_srv']!.cellMargin).toBeUndefined();
    const srvOutXml = inspectZipArchive(exportDocxBytes(serverExpandedSnap)).entries.get(
      'word/document.xml'
    )!.text;
    // Zero values MUST be emitted explicitly as w:w="0" w:type="dxa"
    const zeroTcMarMatches = srvOutXml.match(
      /<w:tcMar><w:top w:w="0" w:type="dxa"\/><w:left w:w="80" w:type="dxa"\/><w:bottom w:w="0" w:type="dxa"\/><w:right w:w="80" w:type="dxa"\/><\/w:tcMar>/g
    );
    expect(zeroTcMarMatches?.length).toBe(2);
    expect(srvOutXml).not.toContain('CBD5E1');
  });

  it('3) 4-level per-side cascade (w:tcMar -> w:tblPrEx -> w:tblPr -> styles.xml basedOn -> OOXML 108 dxa default), w:start/w:end, nil & pct warning', async () => {
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="table" w:default="1" w:styleId="BaseTblStyle">
    <w:name w:val="Base Table"/>
    <w:tblPr>
      <w:tblCellMar>
        <w:top w:w="40" w:type="dxa"/>
        <w:start w:w="120" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
  </w:style>
  <w:style w:type="table" w:styleId="ChildTblStyle">
    <w:name w:val="Child Table"/>
    <w:basedOn w:val="BaseTblStyle"/>
    <w:tblPr>
      <w:tblCellMar>
        <w:bottom w:w="60" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
  </w:style>
</w:styles>`;

    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblPr>
        <w:tblStyle w:val="ChildTblStyle"/>
        <w:tblCellMar>
          <w:end w:w="140" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>继承样式与表级</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:tcPr>
            <w:tcMar>
              <w:start w:w="0" w:type="nil"/>
              <w:end w:w="200" w:type="pct"/>
            </w:tcMar>
          </w:tcPr>
          <w:p><w:r><w:t>单元格覆盖与百分比告警</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tblPrEx>
          <w:tblCellMar><w:top w:w="100" w:type="dxa"/></w:tblCellMar>
        </w:tblPrEx>
        <w:tc><w:p><w:r><w:t>行级异常覆盖</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>行级第二列</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:tbl>
      <w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>无样式回退</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

    // First test with styles.xml present
    const { documentData: snapStyled, warnings } = await parseDocxBytesWithReport(
      buildTestDocxZip([
        { name: 'word/document.xml', content: docXml },
        { name: 'word/styles.xml', content: stylesXml },
      ])
    );
    expect(warnings.some((w) => w.code === 'PCT_CELL_MARGIN_APPROXIMATED')).toBe(true);

    const tables = Object.values(snapStyled.tableSource ?? {});
    const t0 = tables[0]!;
    // Row 0 Col 0: top=40 (2pt, BaseTblStyle), bottom=60 (3pt, ChildTblStyle), start=120 (6pt, BaseTblStyle), end=140 (7pt, tblPr)
    expect(t0.tableRows[0]!.tableCells[0]!.margin).toEqual({
      top: { v: 2, u: NumberUnitType.POINT },
      bottom: { v: 3, u: NumberUnitType.POINT },
      start: { v: 6, u: NumberUnitType.POINT },
      end: { v: 7, u: NumberUnitType.POINT },
    });
    // Row 0 Col 1: start overridden to 0 via w:type="nil", end approximated from pct (200/20 = 10pt)
    expect(t0.tableRows[0]!.tableCells[1]!.margin).toEqual({
      top: { v: 2, u: NumberUnitType.POINT },
      bottom: { v: 3, u: NumberUnitType.POINT },
      start: { v: 0, u: NumberUnitType.POINT },
      end: { v: 10, u: NumberUnitType.POINT },
    });
    // Row 1 Col 0: top overridden by w:tblPrEx (100 dxa = 5pt), other sides inherited
    expect(t0.tableRows[1]!.tableCells[0]!.margin).toEqual({
      top: { v: 5, u: NumberUnitType.POINT },
      bottom: { v: 3, u: NumberUnitType.POINT },
      start: { v: 6, u: NumberUnitType.POINT },
      end: { v: 7, u: NumberUnitType.POINT },
    });

    // Second test without styles.xml -> pure OOXML default { top: 0, bottom: 0, start: 5.4, end: 5.4 } (108 dxa)
    const plainDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>OOXML 默认边距</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body>
</w:document>`;
    const { documentData: snapPlain } = await parseDocxBytesWithReport(
      buildTestDocxZip([{ name: 'word/document.xml', content: plainDocXml }])
    );
    const plainCell = Object.values(snapPlain.tableSource ?? {})[0]!.tableRows[0]!.tableCells[0]!;
    expect(plainCell.margin).toEqual({
      top: { v: 0, u: NumberUnitType.POINT },
      bottom: { v: 0, u: NumberUnitType.POINT },
      start: { v: 5.4, u: NumberUnitType.POINT },
      end: { v: 5.4, u: NumberUnitType.POINT },
    });
  });
});
