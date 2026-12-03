import { deflateRawSync, inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import {
  AlignTypeH,
  BooleanNumber,
  GridType,
  ICommandService,
  IResourceManagerService,
  IUniverInstanceService,
  NumberUnitType,
  ObjectRelativeFromH,
  ObjectRelativeFromV,
  PositionedObjectLayoutType,
  SpacingRule,
  TableLayoutType,
  TableRowHeightRule,
  TableSizeType,
  Univer,
  UniverInstanceType,
  WrapTextType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  DOC_DRAWING_PLUGIN_RESOURCE,
  exportDocxBytes,
  fillDatasetIntoDocSnapshot,
  listDocFields,
  normalizeDocDrawingsAndPluginResource,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  ReplaceDocUnitSnapshotCommand,
  syncDocDrawingsToUniverServices,
  UniverDocsExtPlugin,
  updateAllDocFieldsInSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../index';

const MINI_PNG_BYTES = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4////fwAJ+wP9KobjigAAAABJRU5ErkJggg==',
    'base64'
  )
);

function buildZipArchive(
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

function readZipXmlMap(bytes: Uint8Array): Map<string, string> {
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
  const map = new Map<string, string>();
  for (let i = 0; i < count; i++) {
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lhOff = view.getUint32(cd + 42, true);
    const name = dec.decode(bytes.subarray(cd + 46, cd + 46 + nameLen));
    const lNameLen = view.getUint16(lhOff + 26, true);
    const lExtraLen = view.getUint16(lhOff + 28, true);
    const dataStart = lhOff + 30 + lNameLen + lExtraLen;
    const slice = bytes.subarray(dataStart, dataStart + compSize);
    const raw = method === 8 ? new Uint8Array(nodeInflateRawSync(slice)) : slice;
    if (name.endsWith('.xml') || name.endsWith('.rels') || name.endsWith('.json')) {
      map.set(name, dec.decode(raw));
    }
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return map;
}

function makeInlineDrawingXml(rId: string, id: number, name: string, wPt = 96, hPt = 32): string {
  const cx = Math.round(wPt * 12700);
  const cy = Math.round(hPt * 12700);
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

function makeAnchorDrawingXml(opts: {
  rId: string;
  id: number;
  name: string;
  wPt?: number;
  hPt?: number;
  behindDoc?: '0' | '1';
  relH: string;
  posHInner: string;
  relV: string;
  posVInner: string;
  wrapXml: string;
}): string {
  const cx = Math.round((opts.wPt ?? 120) * 12700);
  const cy = Math.round((opts.hPt ?? 80) * 12700);
  return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="${opts.behindDoc ?? '0'}" locked="0" layoutInCell="1" allowOverlap="1" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${opts.relH}">${opts.posHInner}</wp:positionH><wp:positionV relativeFrom="${opts.relV}">${opts.posVInner}</wp:positionV><wp:extent cx="${cx}" cy="${cy}"/>${opts.wrapXml}<wp:docPr id="${opts.id}" name="${opts.name}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${opts.id}" name="${opts.name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${opts.rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

describe('DOCX Header & Body Drawings + Pagination, Typography & Dynamic Field Fidelity', () => {
  it('1) round-trips header logos (inline & borderless <w:tbl>/<w:sdt>), body inline & floating <wp:anchor> images, <w:titlePg>, and syncs DOC_DRAWING_PLUGIN', async () => {
    const headerDefaultXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="9026" w:type="dxa"/>
      <w:tblBorders>
        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6026"/></w:tblGrid>
    <w:tr>
      <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${makeInlineDrawingXml('rIdHdrLogoTbl', 10, 'HeaderTableLogo', 96, 28)}</w:p></w:tc>
      <w:tc><w:tcPr><w:tcW w:w="6026" w:type="dxa"/></w:tcPr><w:sdt><w:sdtPr><w:alias w:val="单据编号"/><w:tag w:val="hdrDocCode"/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>HT-2026-0088</w:t></w:r></w:p></w:sdtContent></w:sdt></w:tc>
    </w:tr>
  </w:tbl>
  <w:p>${makeInlineDrawingXml('rIdHdrLogoInline', 11, 'HeaderInlineBanner', 120, 24)}</w:p>
</w:hdr>`;

    const headerFirstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:t>未启用首页专用页眉</w:t></w:r></w:p>
</w:hdr>`;

    const documentXmlWithDisabledTitlePg = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>正文行内图：</w:t></w:r>${makeInlineDrawingXml('rIdBodyInline', 21, 'BodyInlineDiagram', 150, 90)}</w:p>
    <w:p><w:r><w:t>衬于文字下方印章：</w:t></w:r>${makeAnchorDrawingXml({
      rId: 'rIdSealBehind',
      id: 22,
      name: 'BehindSealAnchor',
      wPt: 110,
      hPt: 110,
      behindDoc: '1',
      relH: 'rightMargin',
      posHInner: '<wp:align>right</wp:align>',
      relV: 'topMargin',
      posVInner: '<wp:posOffset>254000</wp:posOffset>',
      wrapXml: '<wp:wrapNone/>',
    })}</w:p>
    <w:p>${makeAnchorDrawingXml({
      rId: 'rIdWrapSquare',
      id: 23,
      name: 'SquareWrapAnchor',
      relH: 'page',
      posHInner: '<wp:posOffset>381000</wp:posOffset>',
      relV: 'paragraph',
      posVInner: '<wp:posOffset>127000</wp:posOffset>',
      wrapXml: '<wp:wrapSquare wrapText="largest"/>',
    })}${makeAnchorDrawingXml({
      rId: 'rIdWrapTight',
      id: 24,
      name: 'TightWrapAnchor',
      relH: 'column',
      posHInner: '<wp:posOffset>63500</wp:posOffset>',
      relV: 'line',
      posVInner: '<wp:posOffset>0</wp:posOffset>',
      wrapXml: '<wp:wrapTight wrapText="left"/>',
    })}${makeAnchorDrawingXml({
      rId: 'rIdWrapThrough',
      id: 25,
      name: 'ThroughWrapAnchor',
      relH: 'margin',
      posHInner: '<wp:posOffset>0</wp:posOffset>',
      relV: 'bottomMargin',
      posVInner: '<wp:align>bottom</wp:align>',
      wrapXml: '<wp:wrapThrough wrapText="right"/>',
    })}${makeAnchorDrawingXml({
      rId: 'rIdWrapTopBot',
      id: 26,
      name: 'TopBottomAnchor',
      relH: 'leftMargin',
      posHInner: '<wp:posOffset>0</wp:posOffset>',
      relV: 'page',
      posVInner: '<wp:posOffset>127000</wp:posOffset>',
      wrapXml: '<wp:wrapTopAndBottom/>',
    })}</w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdrDefault"/>
      <w:headerReference w:type="first" r:id="rIdHdrFirst"/>
      <w:titlePg w:val="0"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992"/>
    </w:sectPr>
  </w:body>
</w:document>`;

    const docxBytes = buildZipArchive([
      {
        name: '[Content_Types].xml',
        content:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/></Types>',
      },
      {
        name: 'word/document.xml',
        content: documentXmlWithDisabledTitlePg,
        deflate: true,
      },
      {
        name: 'word/_rels/document.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdrDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdHdrFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
  <Relationship Id="rIdBodyInline" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdSealBehind" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdWrapSquare" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdWrapTight" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdWrapThrough" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdWrapTopBot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
</Relationships>`,
      },
      { name: 'word/header1.xml', content: headerDefaultXml, deflate: true },
      {
        name: 'word/_rels/header1.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdrLogoTbl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdHdrLogoInline" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
</Relationships>`,
      },
      { name: 'word/header2.xml', content: headerFirstXml, deflate: true },
      { name: 'word/media/logo.png', content: MINI_PNG_BYTES },
    ]);

    const { documentData: imported } = await parseDocxBytesWithReport(
      docxBytes,
      'Corporate Header & Floating Drawings'
    );

    // 1. Header <w:tbl> + <w:sdt> + both header drawings preserved
    const defaultHdr = imported.headers?.defaultHeader;
    expect(defaultHdr).toBeDefined();
    expect(defaultHdr?.body.tables?.length).toBe(1);
    expect(defaultHdr?.body.dataStream).toContain('HT-2026-0088');
    expect(defaultHdr?.body.customBlocks?.map((b) => b.blockId)).toEqual([
      'HeaderTableLogo',
      'HeaderInlineBanner',
    ]);
    const hdrTblId = defaultHdr!.body.tables![0]!.tableId;
    expect(imported.tableSource?.[hdrTblId]).toBeDefined();
    expect((defaultHdr as any).tableSource?.[hdrTblId]).toBeDefined();

    // 2. <w:titlePg w:val="0"/> must NOT activate firstPageHeader
    expect(imported.documentStyle.useFirstPageHeaderFooter).toBe(BooleanNumber.FALSE);
    expect(imported.body?.sectionBreaks?.[0]?.useFirstPageHeaderFooter).toBe(BooleanNumber.FALSE);
    expect(imported.body?.sectionBreaks?.[0]?.defaultHeaderId).toBe('defaultHeader');

    // 3. Header drawings marked isMultiTransform=1 with transforms & normalized unitId/subUnitId
    const drawings = imported.drawings as Record<string, any>;
    expect(Object.keys(drawings).length).toBe(8);
    for (const [drwId, drw] of Object.entries(drawings)) {
      expect(drw.drawingId).toBe(drwId);
      expect(drw.unitId).toBe(imported.id);
      expect(drw.subUnitId).toBe(imported.id);
    }
    expect(drawings.HeaderTableLogo.isMultiTransform).toBe(BooleanNumber.TRUE);
    expect(Array.isArray(drawings.HeaderTableLogo.transforms)).toBe(true);
    expect(drawings.HeaderTableLogo.transforms.length).toBe(1);
    expect(drawings.HeaderInlineBanner.isMultiTransform).toBe(BooleanNumber.TRUE);

    // 4. Exact PositionedObjectLayoutType, ObjectRelativeFromH/V, AlignTypeH/V & WrapTextType
    expect(drawings.BodyInlineDiagram.layoutType).toBe(PositionedObjectLayoutType.INLINE);

    expect(drawings.BehindSealAnchor.layoutType).toBe(PositionedObjectLayoutType.WRAP_NONE);
    expect(drawings.BehindSealAnchor.behindDoc).toBe(BooleanNumber.TRUE);
    expect(drawings.BehindSealAnchor.docTransform.positionH).toEqual({
      relativeFrom: ObjectRelativeFromH.RIGHT_MARGIN,
      align: AlignTypeH.RIGHT,
    });
    expect(drawings.BehindSealAnchor.docTransform.positionV).toEqual({
      relativeFrom: ObjectRelativeFromV.TOP_MARGIN,
      posOffset: 20,
    });

    expect(drawings.SquareWrapAnchor.layoutType).toBe(PositionedObjectLayoutType.WRAP_SQUARE);
    expect(drawings.SquareWrapAnchor.docTransform.positionH.relativeFrom).toBe(
      ObjectRelativeFromH.PAGE
    );
    expect(drawings.SquareWrapAnchor.docTransform.positionV.relativeFrom).toBe(
      ObjectRelativeFromV.PARAGRAPH
    );
    expect(drawings.SquareWrapAnchor.docTransform.wrapText).toBe(WrapTextType.LARGEST);

    expect(drawings.TightWrapAnchor.layoutType).toBe(PositionedObjectLayoutType.WRAP_TIGHT);
    expect(drawings.TightWrapAnchor.docTransform.positionH.relativeFrom).toBe(
      ObjectRelativeFromH.COLUMN
    );
    expect(drawings.TightWrapAnchor.docTransform.positionV.relativeFrom).toBe(
      ObjectRelativeFromV.LINE
    );
    expect(drawings.TightWrapAnchor.docTransform.wrapText).toBe(WrapTextType.LEFT);

    expect(drawings.ThroughWrapAnchor.layoutType).toBe(PositionedObjectLayoutType.WRAP_THROUGH);
    expect(drawings.ThroughWrapAnchor.docTransform.positionH.relativeFrom).toBe(
      ObjectRelativeFromH.MARGIN
    );
    expect(drawings.ThroughWrapAnchor.docTransform.positionV.relativeFrom).toBe(
      ObjectRelativeFromV.BOTTOM_MARGIN
    );
    expect(drawings.ThroughWrapAnchor.docTransform.wrapText).toBe(WrapTextType.RIGHT);

    expect(drawings.TopBottomAnchor.layoutType).toBe(
      PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM
    );
    expect(drawings.TopBottomAnchor.docTransform.positionH.relativeFrom).toBe(
      ObjectRelativeFromH.LEFT_MARGIN
    );

    // 5. DOC_DRAWING_PLUGIN resource populated & reconciled
    const drwRes = imported.resources?.find((r) => r.name === DOC_DRAWING_PLUGIN_RESOURCE);
    expect(drwRes).toBeDefined();
    const parsedPluginPayload = JSON.parse(drwRes!.data);
    expect(Object.keys(parsedPluginPayload.data)).toEqual(imported.drawingsOrder);
    expect(parsedPluginPayload.data.HeaderTableLogo.isMultiTransform).toBe(BooleanNumber.TRUE);

    // Stale empty DOC_DRAWING_PLUGIN must NOT wipe snapshot.drawings
    const staleTestSnap: any = {
      ...imported,
      resources: [
        {
          id: DOC_DRAWING_PLUGIN_RESOURCE,
          name: DOC_DRAWING_PLUGIN_RESOURCE,
          data: JSON.stringify({ data: {}, order: [] }),
        },
      ],
    };
    normalizeDocDrawingsAndPluginResource(staleTestSnap);
    expect(
      Object.keys(
        JSON.parse(
          staleTestSnap.resources.find((r: any) => r.name === DOC_DRAWING_PLUGIN_RESOURCE).data
        ).data
      ).length
    ).toBe(8);

    // Missing snapshot.drawings hydrates from DOC_DRAWING_PLUGIN
    const hydrateSnap: any = {
      id: 'hydrated-unit',
      headers: imported.headers,
      resources: staleTestSnap.resources,
    };
    normalizeDocDrawingsAndPluginResource(hydrateSnap);
    expect(Object.keys(hydrateSnap.drawings).length).toBe(8);
    expect(hydrateSnap.drawings.HeaderTableLogo.unitId).toBe('hydrated-unit');
    expect(hydrateSnap.drawings.HeaderTableLogo.subUnitId).toBe('hydrated-unit');

    // Re-export and verify header <w:tbl> + anchor attributes survive round-trip
    const reExported = exportDocxBytes(imported);
    const zipXmlMap = readZipXmlMap(reExported);
    expect(zipXmlMap.get('word/document.xml')).not.toContain('<w:titlePg/>');
    expect(zipXmlMap.get('word/document.xml')).toContain('behindDoc="1"');
    expect(zipXmlMap.get('word/document.xml')).toContain('relativeFrom="rightMargin"');
    expect(zipXmlMap.get('word/document.xml')).toContain('<wp:align>right</wp:align>');
    expect(zipXmlMap.get('word/document.xml')).toContain('relativeFrom="topMargin"');
    expect(zipXmlMap.get('word/document.xml')).toContain('<wp:wrapTight wrapText="left">');
    expect(zipXmlMap.get('word/document.xml')).toContain('<wp:wrapThrough wrapText="right">');
    expect(zipXmlMap.get('word/document.xml')).toContain('<wp:wrapTopAndBottom/>');
    expect(zipXmlMap.get('word/header1.xml')).toContain('<w:tbl>');
    expect(zipXmlMap.get('word/header1.xml')).toContain('HeaderTableLogo');

    // Verify ReplaceDocUnitSnapshotCommand & syncDocDrawingsToUniverServices refresh headerModelMap + DOC_DRAWING_PLUGIN onLoad even when body is unchanged!
    const univer = new Univer();
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const baseDoc = buildStructuredDocData({
      id: 'live-doc-unit',
      title: 'Live Sync Host',
      blocks: imported.body ? [{ segments: ['初始正文'] }] : undefined,
    });
    // Match exact body so prevBody === nextBody path is exercised
    const initialSnap = {
      ...baseDoc,
      id: 'live-doc-unit',
      body: JSON.parse(JSON.stringify(imported.body)),
    };
    univer.createUnit(UniverInstanceType.UNIVER_DOC, initialSnap);

    const injector = (univer as any).__getInjector();
    const resourceManager = injector.get(IResourceManagerService);
    const loadedPayloads: Array<{ unitId: string; data: Record<string, any>; order: string[] }> = [];
    resourceManager.registerPluginResource({
      pluginName: DOC_DRAWING_PLUGIN_RESOURCE,
      businesses: [UniverInstanceType.UNIVER_DOC],
      toJson: (unitId: string) => JSON.stringify({ unitId }),
      parseJson: (json: string) => JSON.parse(json),
      onLoad: (unitId: string, resource: { data: Record<string, any>; order: string[] }) => {
        loadedPayloads.push({ unitId, data: resource.data, order: resource.order });
      },
      onUnLoad: () => {},
    });

    const commandService = injector.get(ICommandService);
    const replacedOk = commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: 'live-doc-unit',
      snapshot: {
        ...imported,
        id: 'live-doc-unit',
      },
    });
    expect(replacedOk).toBe(true);
    expect(loadedPayloads.length).toBeGreaterThanOrEqual(1);
    const latestLoad = loadedPayloads[loadedPayloads.length - 1]!;
    expect(latestLoad.unitId).toBe('live-doc-unit');
    expect(Object.keys(latestLoad.data).length).toBe(8);
    expect(latestLoad.data.HeaderTableLogo.unitId).toBe('live-doc-unit');
    expect(latestLoad.data.HeaderTableLogo.isMultiTransform).toBe(BooleanNumber.TRUE);

    const liveDocModel = injector
      .get(IUniverInstanceService)
      .getUnit('live-doc-unit', UniverInstanceType.UNIVER_DOC);
    expect(liveDocModel.headerModelMap.get('defaultHeader')).toBeDefined();
    const prevLoadCount = loadedPayloads.length;
    syncDocDrawingsToUniverServices(injector, 'live-doc-unit', liveDocModel.getSnapshot());
    expect(loadedPayloads.length).toBe(prevLoadCount + 1);

    // Also verify active <w:titlePg/> enables useFirstPageHeaderFooter on both documentStyle and sectionBreaks[0]
    const activeTitlePgZip = buildZipArchive([
      {
        name: '[Content_Types].xml',
        content:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
      },
      {
        name: 'word/document.xml',
        content: documentXmlWithDisabledTitlePg.replace('<w:titlePg w:val="0"/>', '<w:titlePg/>'),
        deflate: true,
      },
      {
        name: 'word/_rels/document.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdrDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdHdrFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
</Relationships>`,
      },
      { name: 'word/header1.xml', content: headerDefaultXml, deflate: true },
      { name: 'word/header2.xml', content: headerFirstXml, deflate: true },
    ]);
    const { documentData: activeTitleDoc } = await parseDocxBytesWithReport(activeTitlePgZip);
    expect(activeTitleDoc.documentStyle.useFirstPageHeaderFooter).toBe(BooleanNumber.TRUE);
    expect(activeTitleDoc.body?.sectionBreaks?.[0]?.useFirstPageHeaderFooter).toBe(
      BooleanNumber.TRUE
    );

    univer.dispose();
  });

  it('2) preserves all 7 pagination, table, font, spacing, pgMar, and dynamic field fidelities on a 92-row & 120-row expanded A4 Chinese purchase contract', async () => {
    const theme1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:fontScheme name="Office">
      <a:majorFont>
        <a:latin typeface="Calibri Light"/>
        <a:ea typeface=""/>
        <a:font script="Hans" typeface="黑体"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface=""/>
        <a:font script="Hans" typeface="宋体"/>
      </a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cs="Times New Roman"/>
        <w:sz w:val="21"/>
        <w:szCs w:val="21"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:line="300" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体" w:cs="Times New Roman"/>
      <w:sz w:val="21"/>
      <w:szCs w:val="21"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="ContractClause">
    <w:name w:val="Contract Clause"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:spacing w:before="120" w:after="120" w:line="300" w:lineRule="auto"/>
      <w:ind w:firstLineChars="200"/>
      <w:contextualSpacing/>
    </w:pPr>
    <w:rPr>
      <w:b/>
    </w:rPr>
  </w:style>
</w:styles>`;

    // Build 92-row fixed-layout contract table:
    // Row 0: header row (exact height 480 twips = 24pt, cantSplit, tblHeader)
    // Row 1: template loop row (auto height -> no <w:trHeight>, cantSplit, SDT bindings)
    // Rows 2..89: 88 standard auto-height detail rows (no <w:trHeight>, cantSplit)
    // Row 90: remarks row (omitted w:hRule on <w:trHeight w:val="320"/> -> defaults to atLeast 16pt)
    // Row 91: total row (<w:trHeight w:val="360" w:hRule="atLeast"/> -> 18pt atLeast)
    const gridWidths = [560, 2666, 1600, 1200, 1400, 1600]; // sum = 9026 twips (narrow col 0 = 560 twips = 28pt; also test 360 twips in summary)
    const mkRowCellsXml = (vals: string[], isLoopTemplate = false) =>
      vals
        .map((v, idx) => {
          const w = gridWidths[idx]!;
          if (isLoopTemplate && idx === 1) {
            return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:sdt><w:sdtPr><w:alias w:val="物料名称"/><w:tag w:val="itemName"/><w:dataBinding w:xpath="name"/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr><w:t>${v}</w:t></w:r></w:sdtContent></w:sdt></w:p></w:tc>`;
          }
          return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr><w:t>${v}</w:t></w:r></w:p></w:tc>`;
        })
        .join('');

    const contractRowsXml: string[] = [];
    contractRowsXml.push(
      `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="480" w:hRule="exact"/><w:tblHeader/></w:trPr>${mkRowCellsXml(['序号', '物资名称及规格', '型号编码', '数量', '含税单价', '价税合计'])}</w:tr>`
    );
    contractRowsXml.push(
      `<w:tr><w:trPr><w:cantSplit/></w:trPr>${mkRowCellsXml(['1', '工业控制器模块', 'PLC-S7-1500', '10', '3200.00', '32000.00'], true)}</w:tr>`
    );
    for (let r = 2; r <= 89; r++) {
      contractRowsXml.push(
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${mkRowCellsXml([String(r), `标准组件第${r}项`, `MOD-${1000 + r}`, '2', '500.00', '1000.00'])}</w:tr>`
      );
    }
    contractRowsXml.push(
      `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="320"/></w:trPr>${mkRowCellsXml(['90', '包装及随附技术资料', 'DOC-PACK', '1', '0.00', '0.00'])}</w:tr>`
    );
    contractRowsXml.push(
      `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>${mkRowCellsXml(['合计', '玖拾贰行合同物资总计', '-', '188', '-', '120000.00'])}</w:tr>`
    );
    expect(contractRowsXml.length).toBe(92);

    const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve">第 </w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t>1</w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve"> 页 / 共 </w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t>4</w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve"> 页</w:t></w:r>
  </w:p>
</w:ftr>`;

    const contractDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr>
        <w:pStyle w:val="ContractClause"/>
        <w:snapToGrid w:val="0"/>
        <w:contextualSpacing/>
        <w:spacing w:before="120" w:after="120" w:line="300" w:lineRule="auto"/>
        <w:ind w:firstLineChars="200"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体" w:cs="Times New Roman"/><w:sz w:val="21"/></w:rPr>
        <w:t>第一条 采购标的明细表（共 92 行，英文编号 Contract-2026-A4）</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr>
      <w:r><w:t>固定行距 20pt 条款说明。</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:line="360" w:lineRule="atLeast"/></w:pPr>
      <w:r><w:t>最小行距 18pt 条款说明。</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9026" w:type="dxa"/>
        <w:tblLayout w:type="fixed"/>
      </w:tblPr>
      <w:tblGrid>${gridWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>
      ${contractRowsXml.join('\n      ')}
    </w:tbl>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="0" w:type="auto"/>
        <w:tblLayout w:type="autofit"/>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="360"/><w:gridCol w:w="2400"/></w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="360" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>注</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>自动列宽签章栏一</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="360" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>自动列宽签章栏二</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:footerReference w:type="default" r:id="rIdFooter1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:footer="992" w:left="1440" w:header="851" w:top="1440" w:right="1440" w:bottom="1440"/>
      <w:docGrid w:type="lines" w:linePitch="312"/>
    </w:sectPr>
  </w:body>
</w:document>`;

    const contractZip = buildZipArchive([
      {
        name: '[Content_Types].xml',
        content:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
      },
      { name: 'word/document.xml', content: contractDocXml, deflate: true },
      { name: 'word/styles.xml', content: stylesXml, deflate: true },
      { name: 'word/theme/theme1.xml', content: theme1Xml, deflate: true },
      { name: 'word/footer1.xml', content: footerXml, deflate: true },
      {
        name: 'word/_rels/document.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`,
      },
    ]);

    const report = await parseDocxBytesWithReport(contractZip, '采购合同_A4_92行');
    const doc = report.documentData;

    // Fidelity #7: Explicit UNSUPPORTED_FIELD warning for PAGE + NUMPAGES in footer
    const fieldWarn = report.warnings.find((w) => w.code === 'UNSUPPORTED_FIELD');
    expect(fieldWarn).toBeDefined();
    expect(fieldWarn?.count).toBe(2);
    expect(fieldWarn?.message).toContain('PAGE / NUMPAGES');

    // Footer dynamic fields preserve original run style (no #2C53F1 / #F3F5FF highlight)
    const fields = listDocFields(doc);
    expect(fields.length).toBe(2);
    expect(fields.map((f) => f.fieldType)).toEqual(['PAGE', 'NUMPAGES']);
    expect(fields.every((f) => f.sourceKind === 'complex' && f.segmentId === 'defaultFooter')).toBe(
      true
    );
    const ftrRuns = doc.footers?.defaultFooter?.body.textRuns ?? [];
    expect(ftrRuns.length).toBeGreaterThan(0);
    for (const tr of ftrRuns) {
      expect(tr.ts?.cl?.rgb).not.toBe('#2C53F1');
      expect(tr.ts?.bg?.rgb).toBeUndefined();
      expect(tr.ts?.ff).toBe('Calibri');
      expect(tr.ts?.eastAsiaFontFamily).toBe('宋体');
      expect(tr.ts?.fs).toBe(9);
    }
    expect(updateAllDocFieldsInSnapshot(doc, { author: '采购部' })).toBe(true);
    for (const tr of doc.footers?.defaultFooter?.body.textRuns ?? []) {
      expect(tr.ts?.cl?.rgb).toBe('#475569');
      expect(tr.ts?.bg?.rgb).toBeUndefined();
    }

    // Fidelity #3: Latin vs East Asian font separation on runs, theme1.xml, and styles.xml
    expect(doc.documentStyle.textStyle?.ff).toBe('Calibri');
    expect(doc.documentStyle.textStyle?.eastAsiaFontFamily).toBe('宋体');
    expect(doc.documentStyle.textStyle?.fs).toBe(10.5);
    expect(doc.documentStyle.latinFontScheme?.minor).toBe('Calibri');
    expect(doc.documentStyle.eastAsiaFontScheme?.minor.fontFamily).toBe('宋体');
    expect(doc.styles?.ContractClause?.basedOn).toBe('Normal');
    expect(doc.styles?.ContractClause?.textStyle?.eastAsiaFontFamily).toBe('宋体');
    expect(doc.styles?.ContractClause?.textStyle?.bl).toBe(1);
    const firstBodyRun = doc.body?.textRuns?.[0];
    expect(firstBodyRun?.ts?.ff).toBe('Calibri');
    expect(firstBodyRun?.ts?.eastAsiaFontFamily).toBe('宋体');
    expect(firstBodyRun?.ts?.fs).toBe(10.5);

    // Fidelity #5: 1.25x auto line spacing, exact, atLeast, before/after, contextualSpacing, snapToGrid, firstLineChars, docGrid
    const p0 = doc.body?.paragraphs?.[0];
    expect(p0?.styleId).toBe('ContractClause');
    expect(p0?.paragraphStyle?.lineSpacing).toBe(1.25);
    expect(p0?.paragraphStyle?.spacingRule).toBe(SpacingRule.AUTO);
    expect(p0?.paragraphStyle?.spaceAbove?.v).toBe(6);
    expect(p0?.paragraphStyle?.spaceBelow?.v).toBe(6);
    expect(p0?.paragraphStyle?.contextualSpacing).toBe(BooleanNumber.TRUE);
    expect(p0?.paragraphStyle?.snapToGrid).toBe(BooleanNumber.FALSE);
    expect(p0?.paragraphStyle?.indentFirstLine).toEqual({
      v: 2,
      u: NumberUnitType.CHARACTER,
    });
    const p1 = doc.body?.paragraphs?.[1];
    expect(p1?.paragraphStyle?.lineSpacing).toBe(20);
    expect(p1?.paragraphStyle?.spacingRule).toBe(SpacingRule.EXACT);
    const p2 = doc.body?.paragraphs?.[2];
    expect(p2?.paragraphStyle?.lineSpacing).toBe(18);
    expect(p2?.paragraphStyle?.spacingRule).toBe(SpacingRule.AT_LEAST);
    expect(doc.body?.sectionBreaks?.[0]?.gridType).toBe(GridType.LINES);
    expect(doc.body?.sectionBreaks?.[0]?.linePitch).toBe(15.6);

    // Fidelity #6: Order-independent <w:pgMar w:header="851" w:footer="992"/>
    expect(doc.documentStyle.marginHeader).toBe(42.55);
    expect(doc.documentStyle.marginFooter).toBe(49.6);
    expect(doc.body?.sectionBreaks?.[0]?.marginHeader).toBe(42.55);
    expect(doc.body?.sectionBreaks?.[0]?.marginFooter).toBe(49.6);

    // Fidelity #1, #2, #4: Fixed vs Auto table width, gridCol, tcW, trHeight (exact/atLeast/auto), cantSplit
    const mainTblId = doc.body!.tables![0]!.tableId;
    const autoTblId = doc.body!.tables![1]!.tableId;
    const mainTbl = doc.tableSource![mainTblId]!;
    const autoTbl = doc.tableSource![autoTblId]!;

    expect(mainTbl.layout).toBe(TableLayoutType.FIXED);
    expect(mainTbl.size.type).toBe(TableSizeType.SPECIFIED);
    expect(mainTbl.size.width?.v).toBe(451.3);
    expect(mainTbl.tableColumns.map((c) => c.size.width.v)).toEqual([
      28, 133.3, 80, 60, 70, 80,
    ]);
    expect(mainTbl.tableRows.length).toBe(92);
    expect(mainTbl.tableRows[0]?.trHeight?.hRule).toBe(TableRowHeightRule.EXACT);
    expect(mainTbl.tableRows[0]?.trHeight?.val.v).toBe(24);
    expect(mainTbl.tableRows[0]?.cantSplit).toBe(BooleanNumber.TRUE);
    // Rows 1..89 have NO <w:trHeight> -> hRule=AUTO and val.v=0 (never inflated to 24pt!)
    expect(mainTbl.tableRows[1]?.trHeight?.hRule).toBe(TableRowHeightRule.AUTO);
    expect(mainTbl.tableRows[1]?.trHeight?.val.v).toBe(0);
    expect(mainTbl.tableRows[50]?.trHeight?.hRule).toBe(TableRowHeightRule.AUTO);
    expect(mainTbl.tableRows[50]?.trHeight?.val.v).toBe(0);
    // Row 90 omitted w:hRule -> AT_LEAST (16pt), Row 91 explicit atLeast (18pt)
    expect(mainTbl.tableRows[90]?.trHeight?.hRule).toBe(TableRowHeightRule.AT_LEAST);
    expect(mainTbl.tableRows[90]?.trHeight?.val.v).toBe(16);
    expect(mainTbl.tableRows[91]?.trHeight?.hRule).toBe(TableRowHeightRule.AT_LEAST);
    expect(mainTbl.tableRows[91]?.trHeight?.val.v).toBe(18);

    expect(autoTbl.layout).toBe(TableLayoutType.AUTO_FIT);
    expect(autoTbl.size.type).toBe(TableSizeType.UNSPECIFIED);
    // Narrow 360-twip (18pt) column preserved without clamping to 24pt/400dxa
    expect(autoTbl.tableColumns[0]?.size.width.v).toBe(18);
    expect(autoTbl.tableRows[0]?.tableCells[1]?.tcWidthType).toBe('auto');

    // Expand row 1 via tableRowLoops into 120 items and verify cantSplit, auto trHeight, and tableCellProperties clone cleanly!
    const compactTemplateDoc = JSON.parse(JSON.stringify(doc));
    // Keep header row 0, loop template row 1, and summary row 91 -> expand loop row into 120 items (total 122 rows)
    const twoRowTemplateZip = buildZipArchive([
      {
        name: '[Content_Types].xml',
        content:
          '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
      },
      {
        name: 'word/document.xml',
        content: contractDocXml.replace(
          contractRowsXml.join('\n      '),
          [contractRowsXml[0], contractRowsXml[1], contractRowsXml[91]].join('\n      ')
        ),
        deflate: true,
      },
      { name: 'word/styles.xml', content: stylesXml, deflate: true },
      { name: 'word/theme/theme1.xml', content: theme1Xml, deflate: true },
      { name: 'word/footer1.xml', content: footerXml, deflate: true },
      {
        name: 'word/_rels/document.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`,
      },
    ]);
    void compactTemplateDoc;
    const { documentData: loopTemplate } = await parseDocxBytesWithReport(
      twoRowTemplateZip,
      '120行动态明细模板'
    );
    const loopTblId = loopTemplate.body!.tables![0]!.tableId;
    const loopMeta = readDocTemplateMetadataFromSnapshot(loopTemplate);
    writeDocTemplateMetadataToSnapshot(loopTemplate, {
      ...loopMeta,
      tableRowLoops: {
        [`${loopTblId}:1`]: {
          tableId: loopTblId,
          rowIndex: 1,
          listKey: 'items',
        },
      },
    });
    const dataset120 = {
      items: Array.from({ length: 120 }, (_, i) => ({
        name: `第${i + 1}项精密阀门组件`,
      })),
    };
    const expanded120 = fillDatasetIntoDocSnapshot(loopTemplate, dataset120);
    const expandedRows = expanded120.tableSource![loopTblId]!.tableRows;
    expect(expandedRows.length).toBe(122);
    for (let r = 1; r <= 120; r++) {
      expect(expandedRows[r]?.cantSplit).toBe(BooleanNumber.TRUE);
      expect(expandedRows[r]?.trHeight?.hRule).toBe(TableRowHeightRule.AUTO);
      expect(expandedRows[r]?.trHeight?.val.v).toBe(0);
    }
    const expandedMeta = readDocTemplateMetadataFromSnapshot(expanded120);
    expect(expandedMeta.tableCellProperties?.[`${loopTblId}:120:1`]?.verticalAlign).toBe('center');
    expect(expandedMeta.tableCellProperties?.[`${loopTblId}:121:0`]?.verticalAlign).toBe('center');

    // Export the 120-row expanded contract back to DOCX and verify lossless XML serialization
    const exportedBytes = exportDocxBytes(expanded120);
    const outXmlMap = readZipXmlMap(exportedBytes);
    const outDocXml = outXmlMap.get('word/document.xml')!;
    const outStylesXml = outXmlMap.get('word/styles.xml')!;
    const outFooterXml = outXmlMap.get('word/footer1.xml')!;
    const outSettingsXml = outXmlMap.get('word/settings.xml')!;

    expect(outDocXml).toContain('<w:tblW w:w="9026" w:type="dxa"/>');
    expect(outDocXml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(outDocXml).toContain('<w:tblW w:w="0" w:type="auto"/>');
    expect(outDocXml).toContain('<w:tblLayout w:type="autofit"/>');
    expect(outDocXml).toContain('<w:gridCol w:w="360"/>');
    expect(outDocXml).toContain(
      '<w:tcPr><w:tcW w:w="360" w:type="dxa"/><w:vMerge/><w:tcBorders>'
    );
    expect(outDocXml).toContain(
      '<w:trPr><w:cantSplit/><w:trHeight w:val="480" w:hRule="exact"/><w:tblHeader/></w:trPr>'
    );
    expect(outDocXml).toContain(
      '<w:trPr><w:cantSplit/><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>'
    );
    expect(outDocXml).toContain('<w:trPr><w:cantSplit/></w:trPr>');
    expect(outDocXml).toContain(
      '<w:spacing w:before="120" w:after="120" w:line="300" w:lineRule="auto"/>'
    );
    expect(outDocXml).toContain('<w:spacing w:line="400" w:lineRule="exact"/>');
    expect(outDocXml).toContain('<w:spacing w:line="360" w:lineRule="atLeast"/>');
    expect(outDocXml).toContain('<w:contextualSpacing/>');
    expect(outDocXml).toContain('<w:snapToGrid w:val="0"/>');
    expect(outDocXml).toContain('<w:ind w:firstLineChars="200"/>');
    expect(outDocXml).toContain('w:header="851" w:footer="992"');
    expect(outDocXml).toContain('<w:docGrid w:type="lines" w:linePitch="312"/>');
    expect(outDocXml).toContain('w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"');

    expect(outStylesXml).toContain('w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"');
    expect(outStylesXml).toContain('<w:sz w:val="21"/>');
    expect(outStylesXml).toContain('w:styleId="ContractClause"');
    expect(outStylesXml).toContain('<w:basedOn w:val="Normal"/>');

    expect(outFooterXml).toContain('<w:fldChar w:fldCharType="begin"/>');
    expect(outFooterXml).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>');
    expect(outFooterXml).toContain('<w:instrText xml:space="preserve"> NUMPAGES </w:instrText>');
    expect(outFooterXml).toContain('<w:fldChar w:fldCharType="end"/>');
    expect(outSettingsXml).toContain('<w:updateFields w:val="true"/>');
  });
});
