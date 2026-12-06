import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import { expect, test } from '@playwright/test';
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFStream } from 'pdf-lib';

const requireFromPdfs = createRequire(path.resolve(__dirname, '../packages/pdfs/package.json'));
const requireFromRuntime = createRequire(path.resolve(__dirname, '../packages/runtime-bundle/package.json'));
const { buildMinimalTestTrueTypeFont } = requireFromPdfs('./lib/cjs/index.js');

const BROWSER_DIR = path.resolve(__dirname, '../packages/runtime-bundle/browser');

function mimeTypeFor(filePath: string): string {
  if (filePath.endsWith('.js') || filePath.endsWith('.mjs')) return 'application/javascript; charset=utf-8';
  if (filePath.endsWith('.css')) return 'text/css; charset=utf-8';
  if (filePath.endsWith('.json')) return 'application/json; charset=utf-8';
  if (filePath.endsWith('.ttf')) return 'font/ttf';
  if (filePath.endsWith('.bcmap')) return 'application/octet-stream';
  return 'application/octet-stream';
}

function sha256Hex(bytes: Uint8Array | Buffer): string {
  return crypto.createHash('sha256').update(bytes).digest('hex');
}

function countPageFontsAndImages(doc: PDFDocument, pageIdx = 0) {
  const page = doc.getPage(pageIdx);
  const res = page.node.Resources();
  let type0Count = 0;
  let hasFontFile2 = false;
  let hasToUnicode = false;
  let imageCount = 0;
  if (res) {
    const fontDict = res.lookupMaybe(PDFName.of('Font'), PDFDict);
    if (fontDict) {
      for (const [, v] of fontDict.entries()) {
        const fd = doc.context.lookupMaybe(v, PDFDict);
        if (fd?.get(PDFName.of('Subtype'))?.toString() === '/Type0') {
          type0Count++;
          if (fd.get(PDFName.of('ToUnicode'))) hasToUnicode = true;
          const desc = fd.lookupMaybe(PDFName.of('DescendantFonts'), PDFArray);
          const cid = desc?.lookupMaybe(0, PDFDict);
          const fdesc = cid?.lookupMaybe(PDFName.of('FontDescriptor'), PDFDict);
          if (fdesc?.get(PDFName.of('FontFile2'))) hasFontFile2 = true;
        }
      }
    }
    const xObj = res.lookupMaybe(PDFName.of('XObject'), PDFDict);
    if (xObj) {
      for (const [, v] of xObj.entries()) {
        const xo = doc.context.lookupMaybe(v, PDFStream);
        if (xo?.dict.get(PDFName.of('Subtype'))?.toString() === '/Image') {
          imageCount++;
        }
      }
    }
  }
  return { type0Count, hasFontFile2, hasToUnicode, imageCount };
}

test.describe('Browser PDF S1–S7 unified view & export fidelity', () => {
  test('renders S1–S7 from filled snapshots via browser/pdf.js with byte-identical exportFile, selectable CJK ToUnicode text, pagination, and font diagnostics', async ({
    page,
  }) => {
    const fontBytes: Uint8Array = buildMinimalTestTrueTypeFont();
    const boldFontBytes: Uint8Array = buildMinimalTestTrueTypeFont([0x2460]);
    const fontBuf = Buffer.from(fontBytes);
    const boldFontBuf = Buffer.from(boldFontBytes);
    const fontSri = `sha384-${crypto.createHash('sha384').update(fontBuf).digest('base64')}`;
    const boldFontSri = `sha384-${crypto.createHash('sha384').update(boldFontBuf).digest('base64')}`;
    const fontRequestLog: string[] = [];

    const server = http.createServer((req, res) => {
      const reqUrl = (req.url || '/').split('?')[0];
      if (reqUrl.startsWith('/pkg-fonts/') || reqUrl.startsWith('/fonts/')) {
        fontRequestLog.push(reqUrl);
      }
      if (reqUrl === '/host.html') {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(`<!doctype html>
<html>
<head><meta charset="utf-8"><style>
  body { margin: 0; font-family: sans-serif; background: #f1f5f9; }
  .pane { width: 820px; height: 760px; overflow: auto; background: #fff; }
</style></head>
<body>
  <div id="view-a" class="pane"></div>
  <div id="view-b" class="pane"></div>
</body>
</html>`);
        return;
      }
      if (reqUrl === '/fonts/test-cjk.ttf' || reqUrl === '/pkg-fonts/NotoSansSC-Regular.ttf') {
        res.writeHead(200, {
          'Content-Type': 'font/ttf',
          'Access-Control-Allow-Origin': '*',
        });
        res.end(fontBuf);
        return;
      }
      if (reqUrl === '/pkg-fonts/NotoSansSC-Bold.ttf') {
        res.writeHead(200, {
          'Content-Type': 'font/ttf',
          'Access-Control-Allow-Origin': '*',
        });
        res.end(boldFontBuf);
        return;
      }
      if (reqUrl === '/fonts/corrupt.ttf') {
        res.writeHead(200, {
          'Content-Type': 'font/ttf',
          'Access-Control-Allow-Origin': '*',
        });
        res.end(Buffer.from([0x00, 0x01, 0x00, 0x00, 0xde, 0xad, 0xbe, 0xef]));
        return;
      }
      if (reqUrl === '/fonts/missing.ttf' || reqUrl.startsWith('/bad-cmaps/')) {
        res.writeHead(404, { 'Content-Type': 'text/plain', 'Access-Control-Allow-Origin': '*' });
        res.end('Not Found');
        return;
      }
      if (reqUrl.startsWith('/browser/')) {
        const rel = reqUrl.slice('/browser/'.length);
        const target = path.resolve(BROWSER_DIR, rel);
        if (target.startsWith(BROWSER_DIR) && fs.existsSync(target) && fs.statSync(target).isFile()) {
          res.writeHead(200, {
            'Content-Type': mimeTypeFor(target),
            'Access-Control-Allow-Origin': '*',
          });
          res.end(fs.readFileSync(target));
          return;
        }
      }
      res.writeHead(404);
      res.end('Not Found');
    });

    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
    const port = (server.address() as { port: number }).port;
    const baseUrl = `http://127.0.0.1:${port}`;

    const consoleErrors: string[] = [];
    page.on('pageerror', (err) => consoleErrors.push(err.message));
    page.on('console', (msg) => {
      if (msg.type() === 'error' && !msg.text().includes('404')) {
        consoleErrors.push(msg.text());
      }
    });

    try {
      await page.goto(`${baseUrl}/host.html`);

      const result = await page.evaluate(
        async ({ fontUrl, sri, boldSri, missingUrl, corruptUrl, pkgFontsBase, badCmapBase, embeddedFontDataUri }) => {
          const browserIndexUrl = '/browser/index.js';
          const loaderMod: any = await import(browserIndexUrl);
          const loader = loaderMod.createBrowserLoader('/browser/');
          const pdfMod: any = await loader.loadEntry('pdf');
          const samples = pdfMod.io.createFidelitySamples();
          const paneA = document.getElementById('view-a')!;
          const paneB = document.getElementById('view-b')!;

          const waitForRenderedCanvases = async (root: HTMLElement, expectedCount: number) => {
            const deadline = Date.now() + 12_000;
            while (Date.now() < deadline) {
              const canvases = Array.from(root.querySelectorAll('canvas'));
              if (
                canvases.length === expectedCount &&
                canvases.every((c) => c.width > 200 && c.height > 200)
              ) {
                return canvases;
              }
              await new Promise((r) => setTimeout(r, 40));
            }
            throw new Error(`Timed out waiting for ${expectedCount} rendered PDF canvases`);
          };

          const extractPdfTextViaPdfjs = async (bytes: Uint8Array): Promise<string[]> => {
            const pdfjs = await pdfMod.createStrictPdfCanvasViewer; // ensure loaded
            void pdfjs;
            // Use pdf.js indirectly by mounting or dynamic import? Even cleaner: pdfjs worker is already configured,
            // and we can inspect canvas pixel diff directly in browser while returning bytes to Node for pdfjs text extraction!
            return [String(bytes.byteLength)];
          };
          void extractPdfTextViaPdfjs;

          const compareFirstCanvasPixels = (ca: HTMLCanvasElement, cb: HTMLCanvasElement) => {
            if (ca.width !== cb.width || ca.height !== cb.height) {
              return 1;
            }
            const da = ca.getContext('2d')!.getImageData(0, 0, ca.width, ca.height).data;
            const db = cb.getContext('2d')!.getImageData(0, 0, cb.width, cb.height).data;
            let changed = 0;
            const total = ca.width * ca.height;
            for (let i = 0; i < da.length; i += 4) {
              const diff =
                Math.abs(da[i] - db[i]) +
                Math.abs(da[i + 1] - db[i + 1]) +
                Math.abs(da[i + 2] - db[i + 2]);
              if (diff > 48) changed++;
            }
            return changed / total;
          };

          const renderOpt = {
            cjkTextMode: 'subset-ttf' as const,
            fonts: [{ family: 'UniverTestSans', url: fontUrl, integrity: sri }],
            creationDate: '2026-01-31T08:00:00.000Z',
          };

          const sampleChecks: Record<string, any> = {};
          for (const [key, snap, expectedPages, useRender] of [
            ['S1', samples.s1ShortCjk, 1, true],
            ['S2', samples.s2LongTextBox, 1, true],
            ['S3', samples.s3SinglePageTable, 1, true],
            ['S4', samples.s4CellOverflow, 1, true],
            ['S5', samples.s5MultiPageTable, 3, true],
            ['S7', samples.s7DefaultNoFont, 1, false],
          ] as const) {
            const snapBefore = JSON.stringify(snap);
            paneA.replaceChildren();
            paneB.replaceChildren();

            const viewHandle = await pdfMod.mountPdf(paneA, {
              mode: 'view',
              snapshot: snap,
              ...(useRender ? { render: renderOpt } : {}),
            });
            // Scroll through paneA so IntersectionObserver renders all pages (for S5 3 pages)
            const viewerElA = paneA.querySelector('.yudao-pdf-strict-viewer') as HTMLElement;
            if (viewerElA && expectedPages > 1) {
              viewerElA.scrollTop = viewerElA.scrollHeight;
              await new Promise((r) => setTimeout(r, 80));
              viewerElA.scrollTop = 0;
            }
            const canvasesA = await waitForRenderedCanvases(paneA, expectedPages);
            const exportedFromView: Uint8Array = await viewHandle.exportFile({ target: 'browser' });
            const encodedDirect: Uint8Array = await pdfMod.io.encodePdf(
              snap,
              useRender ? { render: renderOpt } : undefined
            );

            // Reopen exportedFromView via { mode: 'view', pdf: bytes }
            const reopenHandle = await pdfMod.mountPdf(paneB, {
              mode: 'view',
              pdf: exportedFromView,
            });
            const viewerElB = paneB.querySelector('.yudao-pdf-strict-viewer') as HTMLElement;
            if (viewerElB && expectedPages > 1) {
              viewerElB.scrollTop = viewerElB.scrollHeight;
              await new Promise((r) => setTimeout(r, 80));
              viewerElB.scrollTop = 0;
            }
            const canvasesB = await waitForRenderedCanvases(paneB, expectedPages);
            const pixelDiffRatio = compareFirstCanvasPixels(canvasesA[0], canvasesB[0]);

            sampleChecks[key] = {
              snapshotUnchanged: JSON.stringify(snap) === snapBefore,
              viewPages: viewHandle.getPageCount(),
              reopenPages: reopenHandle.getPageCount(),
              pixelDiffRatio,
              exportedBytes: Array.from(exportedFromView),
              encodedBytes: Array.from(encodedDirect),
            };

            await viewHandle.dispose();
            await reopenHandle.dispose();
          }

          // S5 pagination: 'none' check
          const s5OverflowWarnings: any[] = [];
          const s5NoPageHandle = await pdfMod.mountPdf(paneA, {
            mode: 'view',
            snapshot: samples.s5MultiPageTable,
            render: {
              ...renderOpt,
              tablePagination: 'none',
              onWarning: (w: any) => s5OverflowWarnings.push(w),
            },
          });
          await waitForRenderedCanvases(paneA, 1);
          const s5NoPageCount = s5NoPageHandle.getPageCount();
          await s5NoPageHandle.dispose();

          // S6 error & warning checks
          let missingUrlCode = '';
          try {
            await pdfMod.io.encodePdf(samples.s1ShortCjk, {
              render: { fonts: [{ url: missingUrl }], fallback: 'error' },
            });
          } catch (e: any) {
            missingUrlCode = e?.code || '';
          }

          let badSriCode = '';
          try {
            await pdfMod.io.encodePdf(samples.s1ShortCjk, {
              render: {
                fonts: [{ url: fontUrl, integrity: 'sha384-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA' }],
                fallback: 'error',
              },
            });
          } catch (e: any) {
            badSriCode = e?.code || '';
          }

          const fallbackWarnings: any[] = [];
          const fbBytes: Uint8Array = await pdfMod.io.encodePdf(samples.s1ShortCjk, {
            render: {
              fonts: [{ url: missingUrl }],
              fallback: 'raster-hd',
              onWarning: (w: any) => fallbackWarnings.push(w),
            },
          });

          let missingGlyphErr: any = null;
          try {
            await pdfMod.io.encodePdf(samples.s6MissingGlyphs, {
              render: {
                fonts: [{ url: fontUrl, integrity: sri }],
                missingGlyph: 'error',
              },
            });
          } catch (e: any) {
            missingGlyphErr = { code: e?.code, missingGlyphs: e?.missingGlyphs };
          }

          const missingGlyphWarnings: any[] = [];
          await pdfMod.io.encodePdf(samples.s6MissingGlyphs, {
            render: {
              fonts: [{ url: fontUrl, integrity: sri }],
              missingGlyph: 'warn',
              onWarning: (w: any) => missingGlyphWarnings.push(w),
            },
          });

          // Acceptance #1: Explicit render.fonts failure MUST throw FONT_UNAVAILABLE even when snapshot contains an embedded font
          const snapWithEmbedded = JSON.parse(JSON.stringify(samples.s1ShortCjk));
          snapWithEmbedded.resourceBindings = {
            'snap-font': {
              id: 'snap-font',
              type: 'font',
              name: 'EmbeddedFont',
              dataUri: embeddedFontDataUri,
            },
          };
          let embeddedSnapExplicitFailCode = '';
          let embeddedSnapFailedCount = 0;
          try {
            await pdfMod.io.encodePdf(snapWithEmbedded, {
              render: {
                fonts: [
                  { family: 'Missing404', url: missingUrl },
                  { family: 'BadSri', url: fontUrl, integrity: 'sha384-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA' },
                  { family: 'Corrupt', url: corruptUrl },
                ],
              },
            });
          } catch (e: any) {
            embeddedSnapExplicitFailCode = e?.code || '';
            embeddedSnapFailedCount = Array.isArray(e?.failedFonts) ? e.failedFonts.length : 0;
          }

          // Acceptance #2: Explicit render.fonts with missingGlyph OMITTED throws MISSING_GLYPH with page/element/codePoints
          let defaultMissingGlyphErr: any = null;
          try {
            await pdfMod.io.encodePdf(samples.s6MissingGlyphs, {
              render: {
                fonts: [{ url: fontUrl, integrity: sri }],
              },
            });
          } catch (e: any) {
            defaultMissingGlyphErr = {
              code: e?.code,
              message: e?.message,
              missingGlyphs: e?.missingGlyphs,
            };
          }

          // Acceptance #3 & #5: `createCjkFontSources` helper parity + S5 multi-page preview === exportFile with zero extraneous font requests
          pdfMod.io.clearFontUrlCache();
          const helperFonts = pdfMod.io.createCjkFontSources({
            version: '1.0.0',
            baseUrl: pkgFontsBase,
            weights: 'normal',
            integrity: { normal: sri, bold: boldSri },
          });
          const s5HelperHandle = await pdfMod.mountPdf(paneA, {
            mode: 'view',
            snapshot: samples.s5MultiPageTable,
            render: {
              fonts: helperFonts,
              creationDate: '2026-02-01T00:00:00.000Z',
            },
          });
          const s5HelperExportBytes: Uint8Array = await s5HelperHandle.exportFile({ target: 'browser' });
          const s5HandwrittenBytes: Uint8Array = await pdfMod.io.encodePdf(samples.s5MultiPageTable, {
            render: {
              fonts: [
                {
                  url: `${pkgFontsBase}/NotoSansSC-Regular.ttf`,
                  family: 'Noto Sans SC',
                  weight: 'normal',
                  integrity: sri,
                },
              ],
              creationDate: '2026-02-01T00:00:00.000Z',
            },
          });
          await s5HelperHandle.dispose();

          // Acceptance #4: cid-vector (no fonts) on S1 and S5 + CMap 404 explicit error
          const cidS1ViewHandle = await pdfMod.mountPdf(paneA, {
            mode: 'view',
            snapshot: samples.s1ShortCjk,
            cjkTextMode: 'cid-vector',
          });
          const cidS1Bytes: Uint8Array = await cidS1ViewHandle.exportFile({ target: 'browser' });
          await cidS1ViewHandle.dispose();

          const cidS5Bytes: Uint8Array = await pdfMod.io.encodePdf(samples.s5MultiPageTable, {
            cjkTextMode: 'cid-vector',
          });

          let cmapFailCode = '';
          try {
            await pdfMod.mountPdf(paneB, {
              mode: 'view',
              pdf: cidS1Bytes,
              pdfjsAssets: { cMapUrl: badCmapBase },
            });
          } catch (e: any) {
            cmapFailCode = e?.code || '';
          }

          return {
            runtime: pdfMod.RUNTIME,
            sampleChecks,
            s5NoPageCount,
            s5OverflowWarnings,
            missingUrlCode,
            badSriCode,
            fallbackWarningCode: fallbackWarnings[0]?.code,
            fbByteLen: fbBytes.byteLength,
            missingGlyphErr,
            missingGlyphWarnings,
            embeddedSnapExplicitFailCode,
            embeddedSnapFailedCount,
            defaultMissingGlyphErr,
            s5HelperExportBytes: Array.from(s5HelperExportBytes),
            s5HandwrittenBytes: Array.from(s5HandwrittenBytes),
            cidS1Bytes: Array.from(cidS1Bytes),
            cidS5Bytes: Array.from(cidS5Bytes),
            cmapFailCode,
          };
        },
        {
          fontUrl: `${baseUrl}/fonts/test-cjk.ttf`,
          sri: fontSri,
          boldSri: boldFontSri,
          missingUrl: `${baseUrl}/fonts/missing.ttf`,
          corruptUrl: `${baseUrl}/fonts/corrupt.ttf`,
          pkgFontsBase: `${baseUrl}/pkg-fonts`,
          badCmapBase: `${baseUrl}/bad-cmaps/`,
          embeddedFontDataUri: `data:font/ttf;base64,${fontBuf.toString('base64')}`,
        }
      );

      expect(consoleErrors).toEqual([]);
      expect(result.runtime.entry).toBe('pdf');
      expect(result.runtime.api).toBe(1);

      // Verify S1–S5 & S7 paired checks
      for (const [key, expectedPages] of [
        ['S1', 1],
        ['S2', 1],
        ['S3', 1],
        ['S4', 1],
        ['S5', 3],
        ['S7', 1],
      ] as const) {
        const item = result.sampleChecks[key];
        expect(item.snapshotUnchanged).toBe(true);
        expect(item.viewPages).toBe(expectedPages);
        expect(item.reopenPages).toBe(expectedPages);
        expect(item.pixelDiffRatio).toBe(0);

        const expBuf = new Uint8Array(item.exportedBytes);
        const encBuf = new Uint8Array(item.encodedBytes);
        const doc = await PDFDocument.load(expBuf, { updateMetadata: false });
        expect(doc.getPageCount()).toBe(expectedPages);
        expect(doc.getProducer()).toBe('Univer PDF Engine (@yudaocode/univer-pdfs)');

        const struct = countPageFontsAndImages(doc, 0);
        if (key !== 'S7') {
          // A2: deterministic creationDate makes direct encodePdf & view exportFile byte-for-byte identical
          expect(sha256Hex(expBuf)).toBe(sha256Hex(encBuf));
          expect(struct.type0Count).toBeGreaterThanOrEqual(1);
          expect(struct.hasFontFile2).toBe(true);
          expect(struct.hasToUnicode).toBe(true);
          expect(struct.imageCount).toBe(0);
        } else {
          // S7: default raster-hd uses PNG text images for CJK text boxes and embeds 0 Type0 fonts
          expect(struct.type0Count).toBe(0);
          expect(struct.imageCount).toBeGreaterThan(0);
        }
      }

      // Verify pdfjs-dist text extraction on S1, S3, S5, and cid-vector in Node
      const pdfjsEntryUrl = pathToFileURL(requireFromRuntime.resolve('pdfjs-dist/legacy/build/pdf.mjs')).href;
      const cMapDirPath = `${path.resolve(BROWSER_DIR, 'pdfjs/cmaps')}/`;
      const standardFontDirPath = `${path.resolve(BROWSER_DIR, 'pdfjs/standard_fonts')}/`;
      const pdfjsLib: any = await import(pdfjsEntryUrl);
      const extractAllText = async (bytes: Uint8Array) => {
        const loadingTask = pdfjsLib.getDocument({
          data: bytes.slice(),
          disableFontFace: true,
          cMapUrl: cMapDirPath,
          cMapPacked: true,
          standardFontDataUrl: standardFontDirPath,
        });
        const pdfDoc = await loadingTask.promise;
        const pageTexts: string[] = [];
        for (let i = 1; i <= pdfDoc.numPages; i++) {
          const pg = await pdfDoc.getPage(i);
          const tc = await pg.getTextContent();
          pageTexts.push(tc.items.map((it: any) => it.str || '').join(' '));
        }
        await loadingTask.destroy();
        return pageTexts;
      };

      const s1Texts = await extractAllText(new Uint8Array(result.sampleChecks.S1.exportedBytes));
      expect(s1Texts[0]).toContain('月度经营简报（2026）');
      expect(s1Texts[0]).toContain('一月（2026Q1）');
      expect(s1Texts[0]).toContain('华东·上海浦东张江高科技园区');
      expect(s1Texts[0]).toContain('98.5％');

      const s3Texts = await extractAllText(new Uint8Array(result.sampleChecks.S3.exportedBytes));
      expect(s3Texts[0]).toContain('工业传感器模块（华东标准版）');
      expect(s3Texts[0]).toContain('1,200');
      expect(s3Texts[0]).toContain('¥358.50');
      expect(s3Texts[0]).toContain('98.5%');

      const s5Texts = await extractAllText(new Uint8Array(result.sampleChecks.S5.exportedBytes));
      expect(s5Texts).toHaveLength(3);
      expect(s5Texts[0]).toContain('订单编号');
      expect(s5Texts[1]).toContain('订单编号');
      expect(s5Texts[2]).toContain('订单编号');
      expect(s5Texts[0]).not.toContain('表后签收栏');
      expect(s5Texts[2]).toContain('表后签收栏');

      // S5 pagination: 'none'
      expect(result.s5NoPageCount).toBe(1);
      expect(result.s5OverflowWarnings).toHaveLength(1);
      expect(result.s5OverflowWarnings[0]).toMatchObject({
        code: 'TABLE_OVERFLOW',
        pageId: 'page-1',
        elementId: 's5-table',
        details: { capacityRows: 14, actualRows: 35, overflowRows: 21 },
      });

      // S6 diagnostics
      expect(result.missingUrlCode).toBe('FONT_UNAVAILABLE');
      expect(result.badSriCode).toBe('FONT_UNAVAILABLE');
      expect(result.fallbackWarningCode).toBe('FONT_FALLBACK_ACTIVATED');
      expect(result.fbByteLen).toBeGreaterThan(500);
      expect(result.missingGlyphErr.code).toBe('MISSING_GLYPH');
      expect(result.missingGlyphErr.missingGlyphs[0]).toMatchObject({
        pageId: 'page-1',
        elementId: 's6-missing-note',
        chars: ['龘', '🚀'],
      });
      expect(result.missingGlyphWarnings[0]).toMatchObject({
        code: 'MISSING_GLYPH',
        pageId: 'page-1',
        elementId: 's6-missing-note',
      });

      // Acceptance #1–#5 browser E2E checks
      expect(result.embeddedSnapExplicitFailCode).toBe('FONT_UNAVAILABLE');
      expect(result.embeddedSnapFailedCount).toBe(3);

      expect(result.defaultMissingGlyphErr.code).toBe('MISSING_GLYPH');
      expect(result.defaultMissingGlyphErr.message).toContain('page-1/s6-missing-note');
      expect(result.defaultMissingGlyphErr.message).toContain('U+9F98');
      expect(result.defaultMissingGlyphErr.missingGlyphs[0]).toMatchObject({
        pageId: 'page-1',
        elementId: 's6-missing-note',
        codePoints: ['U+9F98', 'U+1F680'],
      });

      expect(sha256Hex(new Uint8Array(result.s5HelperExportBytes))).toBe(
        sha256Hex(new Uint8Array(result.s5HandwrittenBytes))
      );
      // Only NotoSansSC-Regular.ttf was requested under `/pkg-fonts/` (0 Bold requests, 0 duplicate requests on exportFile)
      const pkgFontRequests = fontRequestLog.filter((u) => u.startsWith('/pkg-fonts/'));
      expect(pkgFontRequests).toEqual(['/pkg-fonts/NotoSansSC-Regular.ttf']);

      // Acceptance #4: cid-vector extracted via PDF.js has exact Chinese ('一月', '表后签收栏') and zero U+FFFD / BOM
      const cidS1Texts = await extractAllText(new Uint8Array(result.cidS1Bytes));
      expect(cidS1Texts[0]).toContain('一月（2026Q1）');
      expect(cidS1Texts[0]).not.toContain('\uFFFD');
      expect(cidS1Texts[0]).not.toContain('\uFEFF');

      const cidS5Texts = await extractAllText(new Uint8Array(result.cidS5Bytes));
      expect(cidS5Texts).toHaveLength(3);
      expect(cidS5Texts[0]).toContain('订单编号');
      expect(cidS5Texts[1]).toContain('订单编号');
      expect(cidS5Texts[2]).toContain('订单编号');
      expect(cidS5Texts[0]).not.toContain('表后签收栏');
      expect(cidS5Texts[1]).not.toContain('表后签收栏');
      expect(cidS5Texts[2]).toContain('表后签收栏');
      expect(cidS5Texts.join('\n')).not.toContain('\uFFFD');
      expect(cidS5Texts.join('\n')).not.toContain('\uFEFF');

      expect(result.cmapFailCode).toBe('CMAP_LOAD_FAILED');
    } finally {
      (server as any).closeAllConnections?.();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });
});
