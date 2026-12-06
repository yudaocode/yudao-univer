import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { createRequire } from 'node:module';
import { expect, test } from '@playwright/test';

const requireFromDocs = createRequire(path.resolve(__dirname, '../packages/docs/package.json'));
const { DocumentDataModel, LocaleService } = requireFromDocs('@univerjs/core');
const { DocumentSkeleton, DocumentViewModel } = requireFromDocs('@univerjs/engine-render');

const BROWSER_DIR = path.resolve(__dirname, '../packages/runtime-bundle/browser');

function crc32(buf: Buffer): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Buffer): Buffer {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function createBadgePng(width: number, height: number, r: number, g: number, b: number): Buffer {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const stride = width * 4 + 1;
  const raw = Buffer.alloc(stride * height);
  for (let y = 0; y < height; y++) {
    const rowOff = y * stride;
    raw[rowOff] = 0;
    for (let x = 0; x < width; x++) {
      const px = rowOff + 1 + x * 4;
      const isStripe = x >= 12 && x <= 22 && y >= 6 && y <= height - 7;
      raw[px] = isStripe ? 255 : r;
      raw[px + 1] = isStripe ? 255 : g;
      raw[px + 2] = isStripe ? 255 : b;
      raw[px + 3] = 255;
    }
  }
  return Buffer.concat([
    sig,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', zlib.deflateSync(raw)),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function buildZipBytes(entries: Record<string, string | Buffer>): Uint8Array {
  const localParts: Buffer[] = [];
  const centralParts: Buffer[] = [];
  let offset = 0;
  const names = Object.keys(entries);
  for (const name of names) {
    const nameBuf = Buffer.from(name, 'utf8');
    const val = entries[name];
    const raw = typeof val === 'string' ? Buffer.from(val, 'utf8') : val;
    const comp = zlib.deflateRawSync(raw);
    const crc = crc32(raw);

    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18);
    lh.writeUInt32LE(raw.length, 22);
    lh.writeUInt16LE(nameBuf.length, 26);
    localParts.push(lh, nameBuf, comp);

    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0);
    ch.writeUInt16LE(20, 4);
    ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0x0800, 8);
    ch.writeUInt16LE(8, 10);
    ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(raw.length, 24);
    ch.writeUInt16LE(nameBuf.length, 28);
    ch.writeUInt32LE(offset, 42);
    centralParts.push(ch, nameBuf);

    offset += lh.length + nameBuf.length + comp.length;
  }
  const cdBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(names.length, 8);
  eocd.writeUInt16LE(names.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...localParts, cdBuf, eocd]));
}

function readZipEntries(bytes: Uint8Array | Buffer): Map<string, Buffer> {
  const buf = Buffer.from(bytes);
  const out = new Map<string, Buffer>();
  let eocdPos = buf.length - 22;
  while (eocdPos >= 0 && buf.readUInt32LE(eocdPos) !== 0x06054b50) eocdPos--;
  const total = buf.readUInt16LE(eocdPos + 10);
  let cdPos = buf.readUInt32LE(eocdPos + 16);
  for (let i = 0; i < total; i++) {
    const method = buf.readUInt16LE(cdPos + 10);
    const compSize = buf.readUInt32LE(cdPos + 20);
    const nameLen = buf.readUInt16LE(cdPos + 28);
    const extraLen = buf.readUInt16LE(cdPos + 30);
    const commentLen = buf.readUInt16LE(cdPos + 32);
    const localOff = buf.readUInt32LE(cdPos + 42);
    const name = buf.subarray(cdPos + 46, cdPos + 46 + nameLen).toString('utf8');
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const compData = buf.subarray(dataStart, dataStart + compSize);
    if (!name.endsWith('/')) {
      out.set(name, method === 8 ? zlib.inflateRawSync(compData) : Buffer.from(compData));
    }
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

function buildImageDocxBytes(): Uint8Array {
  const headerPng = createBadgePng(150, 38, 220, 38, 38);
  const bodyPng = createBadgePng(260, 92, 5, 150, 105);
  const hdrCx = 135 * 12700;
  const hdrCy = 32 * 12700;
  const bodyCx = 240 * 12700;
  const bodyCy = 84 * 12700;

  return buildZipBytes({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdBodyImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/body-diagram.png"/>
</Relationships>`,
    'word/_rels/header1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdrLogo1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/header-logo.png"/>
</Relationships>`,
    'word/media/header-logo.png': headerPng,
    'word/media/body-diagram.png': bodyPng,
    'word/header1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="9026" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="5426"/></w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>
        <w:p><w:r><w:drawing><wp:inline><wp:extent cx="${hdrCx}" cy="${hdrCy}"/><wp:docPr id="1" name="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdHdrLogo1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${hdrCx}" cy="${hdrCy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="5426" w:type="dxa"/></w:tcPr>
        <w:p><w:r><w:t>通用文档页眉图片校验</w:t></w:r></w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
</w:hdr>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p><w:r><w:t>正文内联图片测试：</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="${bodyCx}" cy="${bodyCy}"/><wp:docPr id="2" name="BodyImg"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="body.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdBodyImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${bodyCx}" cy="${bodyCy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  });
}

function buildMultiPageContractDocxBytes(detailRows: number): Uint8Array {
  const colWidths = [900, 2926, 2200, 1300, 1700];
  const makeCell = (w: number, text: string, bold = false) =>
    `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:pPr><w:spacing w:line="300" w:lineRule="auto" w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体"/>${bold ? '<w:b/>' : ''}<w:sz w:val="21"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;

  const rows: string[] = [
    `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/><w:trHeight w:val="460" w:hRule="exact"/></w:trPr>${makeCell(colWidths[0], '序号', true)}${makeCell(colWidths[1], '物资名称', true)}${makeCell(colWidths[2], '编码', true)}${makeCell(colWidths[3], '数量', true)}${makeCell(colWidths[4], '金额', true)}</w:tr>`,
  ];
  for (let i = 1; i <= detailRows; i++) {
    const seq = String(i).padStart(3, '0');
    rows.push(
      `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="420" w:hRule="atLeast"/></w:trPr>${makeCell(colWidths[0], seq)}${makeCell(colWidths[1], `采购组件第${seq}项`)}${makeCell(colWidths[2], `SKU-${2026000 + i}`)}${makeCell(colWidths[3], `${(i % 9) + 1}台`)}${makeCell(colWidths[4], `RMB ${(i * 1280).toFixed(2)}`)}</w:tr>`
    );
  }

  return buildZipBytes({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`,
    'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>第 </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> 页 / 共 </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> 页</w:t></w:r></w:p>
</w:ftr>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:line="300" w:lineRule="auto" w:before="120" w:after="120"/></w:pPr><w:r><w:rPr><w:b/><w:rFonts w:ascii="Calibri" w:eastAsia="宋体"/><w:sz w:val="32"/></w:rPr><w:t>年度设备采购合同</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
      <w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>
      ${rows.join('')}
    </w:tbl>
    <w:sectPr>
      <w:footerReference w:type="default" r:id="rIdFtr1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992"/>
      <w:docGrid w:type="lines" w:linePitch="312"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  });
}

function computePagination(snapshot: any) {
  const model = new DocumentDataModel(JSON.parse(JSON.stringify(snapshot)));
  const viewModel = new DocumentViewModel(model);
  const skeleton = DocumentSkeleton.create(viewModel, new LocaleService());
  skeleton.calculate();
  const pages = skeleton.getSkeletonData()?.pages ?? [];
  const page2Rows: string[] = [];
  for (const [, tbl] of pages[1]?.skeTables ?? []) {
    for (const row of tbl?.rows ?? []) {
      const cells: string[] = [];
      for (const cell of row?.cells ?? []) {
        const txt: string[] = [];
        for (const sec of cell?.sections ?? []) {
          for (const col of sec?.columns ?? []) {
            for (const line of col?.lines ?? []) {
              for (const dv of line?.divides ?? []) {
                for (const g of dv?.glyphGroup ?? []) {
                  if (g?.content) txt.push(g.content);
                }
              }
            }
          }
        }
        cells.push(txt.join('').trim());
      }
      page2Rows.push(cells.join('|'));
    }
  }
  return {
    pageCount: pages.length,
    page2FirstRow: page2Rows[0] || '',
    page2FirstDetailRow: page2Rows[1] || '',
  };
}

function startBrowserBundleServer(): Promise<{ server: http.Server; baseUrl: string }> {
  const mime: Record<string, string> = {
    '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.json': 'application/json; charset=utf-8',
  };
  const server = http.createServer((req, res) => {
    const urlPath = decodeURIComponent((req.url || '/').split('?')[0]);
    if (urlPath === '/host.html') {
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(
        '<!doctype html><html><body style="margin:0"><div id="app" style="width:100vw;height:100vh"></div></body></html>'
      );
      return;
    }
    const filePath = path.join(BROWSER_DIR, urlPath.replace(/^\/+/, ''));
    if (!filePath.startsWith(BROWSER_DIR) || !fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
      res.writeHead(404);
      res.end('Not found');
      return;
    }
    res.writeHead(200, { 'Content-Type': mime[path.extname(filePath)] || 'application/octet-stream' });
    fs.createReadStream(filePath).pipe(res);
  });
  return new Promise((resolve) => {
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address() as { port: number };
      resolve({ server, baseUrl: `http://127.0.0.1:${addr.port}` });
    });
  });
}

test.describe('External Browser Runtime: Word Drawings, Multi-Page Pagination & Smooth Charts', () => {
  test('paints header & body images in designer/read-only modes, preserves 92-row Chinese contract pagination on download/reopen, and round-trips smooth-line Excel charts', async ({
    page,
  }) => {
    const { server, baseUrl } = await startBrowserBundleServer();
    try {
      const pageErrors: string[] = [];
      page.on('pageerror', (e) => pageErrors.push(e.message));
      await page.goto(`${baseUrl}/host.html`);

      const imgDocx = buildImageDocxBytes();
      const contract92 = buildMultiPageContractDocxBytes(91);

      const res = await page.evaluate(
        async ({ baseUrl, imgArr, contractArr }) => {
          const loaderMod = await import(`${baseUrl}/index.js`);
          const docsMod = await import(`${baseUrl}/docs.js`);
          const sheetsMod = await import(`${baseUrl}/sheets.js`);
          const sheetsWbMod = await import(`${baseUrl}/sheets-workbench.js`);
          const loader = loaderMod.createBrowserLoader(baseUrl);
          await loader.loadEntry('docs');
          await loader.loadEntry('sheets-workbench');

          const app = document.getElementById('app')!;
          const { snapshot: imgSnap } = await docsMod.io.decodeDocx(new Uint8Array(imgArr));
          const srvImgSnap = JSON.parse(JSON.stringify(imgSnap));
          delete srvImgSnap.resources;

          const countColors = (el: HTMLElement) => {
            let crimson = 0;
            let emerald = 0;
            for (const c of Array.from(el.querySelectorAll('canvas'))) {
              if (c.width < 200 || c.height < 200) continue;
              const ctx = c.getContext('2d');
              if (!ctx) continue;
              const d = ctx.getImageData(0, 0, c.width, c.height).data;
              for (let i = 0; i < d.length; i += 4) {
                if (d[i + 3] < 200) continue;
                if (d[i] > 190 && d[i] - d[i + 1] > 60 && d[i] - d[i + 2] > 60) crimson++;
                if (d[i] < 45 && d[i + 1] > 125 && d[i + 2] > 75 && d[i + 2] < 145) emerald++;
              }
            }
            return { crimson, emerald };
          };

          const mountAndMeasure = async (snap: any, mode: 'edit' | 'view') => {
            app.innerHTML = '';
            const div = document.createElement('div');
            div.style.cssText = 'width:100%;height:100%';
            app.appendChild(div);
            const h = await docsMod.mountDocument(div, snap, { mode });
            await new Promise((r) => setTimeout(r, 650));
            const px = countColors(div);
            const exported = mode === 'edit' ? Array.from(await docsMod.io.encodeDocx(h.getSnapshot())) : null;
            h.dispose();
            return { px, exported };
          };

          const editBrowser = await mountAndMeasure(imgSnap, 'edit');
          const viewServer = await mountAndMeasure(srvImgSnap, 'view');

          // 92-row contract decode -> mount -> encode -> decode -> mount
          const { snapshot: snap92Before, warnings: contractWarnings } = await docsMod.io.decodeDocx(
            new Uint8Array(contractArr)
          );
          const reencoded92 = await docsMod.io.encodeDocx(snap92Before);
          const { snapshot: snap92After } = await docsMod.io.decodeDocx(reencoded92);

          // Smooth-line Excel chart round-trip
          const wbSeed = {
            id: 'wb-e2e-smooth',
            name: '平滑折线',
            sheetOrder: ['s1'],
            styles: {},
            sheets: {
              s1: {
                id: 's1',
                name: '趋势',
                rowCount: 15,
                columnCount: 6,
                cellData: {
                  0: { 0: { v: '月' }, 1: { v: 'A组' }, 2: { v: '占位' }, 3: { v: 'B组' } },
                  1: { 0: { v: '1月' }, 1: { v: 10 }, 2: { v: 0 }, 3: { v: 15 } },
                  2: { 0: { v: '2月' }, 1: { v: 25 }, 2: { v: 0 }, 3: { v: 18 } },
                  3: { 0: { v: '3月' }, 1: { v: 20 }, 2: { v: 0 }, 3: { v: 32 } },
                },
              },
            },
            resources: [],
            __templateMetadata: {
              charts: [
                {
                  id: 'c1',
                  subUnitId: 's1',
                  chartType: 'lineSmooth',
                  smooth: true,
                  title: '趋势图',
                  dataRange: 'A1:D4',
                  showLegend: true,
                  legendPosition: 'top',
                  series: [
                    {
                      nameRef: "'趋势'!$B$1",
                      categoryRange: "'趋势'!$A$2:$A$4",
                      valueRange: "'趋势'!$B$2:$B$4",
                      color: '#2563eb',
                      smooth: true,
                    },
                    {
                      nameRef: "'趋势'!$D$1",
                      categoryRange: "'趋势'!$A$2:$A$4",
                      valueRange: "'趋势'!$D$2:$D$4",
                      color: '#16a34a',
                      smooth: true,
                    },
                  ],
                  left: 300,
                  top: 30,
                  width: 380,
                  height: 240,
                },
              ],
            },
          };
          const xlsx1 = await sheetsMod.io.encodeXlsx(wbSeed);
          const { snapshot: wbDec1 } = await sheetsMod.io.decodeXlsx(xlsx1);
          app.innerHTML = '';
          const sDiv = document.createElement('div');
          sDiv.style.cssText = 'width:100%;height:100%';
          app.appendChild(sDiv);
          const wbHandle = await sheetsWbMod.mountWorkbench(sDiv, { snapshot: wbDec1 });
          await new Promise((r) => setTimeout(r, 500));
          const hasBezier = Array.from(sDiv.querySelectorAll('svg path')).some((p) =>
            /\bC\s*[\d.-]+/.test(p.getAttribute('d') || '')
          );
          const xlsx2 = await sheetsMod.io.encodeXlsx(wbHandle.getSnapshot());
          const { snapshot: wbDec2 } = await sheetsMod.io.decodeXlsx(xlsx2);
          wbHandle.dispose();

          return {
            editBrowser,
            viewServer,
            contractWarnings,
            snap92Before,
            snap92After,
            reencoded92Arr: Array.from(reencoded92),
            chartAfter: wbDec2.__templateMetadata?.charts?.[0],
            hasBezier,
          };
        },
        {
          baseUrl,
          imgArr: Array.from(imgDocx),
          contractArr: Array.from(contract92),
        }
      );

      expect(pageErrors).toEqual([]);
      expect(res.editBrowser.px.crimson).toBeGreaterThan(500);
      expect(res.editBrowser.px.emerald).toBeGreaterThan(2000);
      expect(res.viewServer.px.crimson).toBeGreaterThan(500);
      expect(res.viewServer.px.emerald).toBeGreaterThan(2000);

      const exportedImgEntries = readZipEntries(new Uint8Array(res.editBrowser.exported! as number[]));
      const mediaNames = Array.from(exportedImgEntries.keys()).filter((k) => k.startsWith('word/media/'));
      expect(mediaNames.length).toBe(2);

      expect(res.contractWarnings.some((w: any) => w.code === 'UNSUPPORTED_FIELD')).toBe(true);
      const pagBefore = computePagination(res.snap92Before);
      const pagAfter = computePagination(res.snap92After);
      expect(pagBefore.pageCount).toBeGreaterThanOrEqual(5);
      expect(pagAfter.pageCount).toBe(pagBefore.pageCount);
      expect(pagAfter.page2FirstDetailRow).toBe(pagBefore.page2FirstDetailRow);

      const contractZip = readZipEntries(new Uint8Array(res.reencoded92Arr as number[]));
      const docXml = contractZip.get('word/document.xml')!.toString('utf8');
      expect(docXml).toMatch(/<w:tblLayout[^>]*w:type="fixed"/);
      expect(docXml).toMatch(/<w:cantSplit\s*\/>/);
      expect(docXml).toMatch(/w:eastAsia="宋体"/);
      expect(docXml).toMatch(/w:line="300"/);
      expect(docXml).toContain(
        '<w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tcMar>'
      );

      expect(res.hasBezier).toBe(true);
      expect(res.chartAfter?.smooth).toBe(true);
      expect(res.chartAfter?.legendPosition).toBe('top');
      expect(res.chartAfter?.series?.length).toBe(2);
    } finally {
      (server as any).closeAllConnections?.();
      server.close();
    }
  });
});
