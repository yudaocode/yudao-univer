import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { describe, expect, it } from 'vitest';

const pkgRoot = path.resolve(__dirname, '../..');
const browserDir = path.join(pkgRoot, 'browser');
const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));

describe('@yudaocode/univer-runtime-bundle self-contained browser/ artifact', () => {
  it('emits browser/manifest.json with all 6 surface entries, pdfjs assets, and valid sha384 SRI hashes', () => {
    const manifestPath = path.join(browserDir, 'manifest.json');
    expect(fs.existsSync(manifestPath)).toBe(true);

    const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
    expect(manifest.name).toBe('@yudaocode/univer-runtime-bundle');
    expect(manifest.version).toBe(pkgJson.version);
    expect(manifest.univer).toBe('1.6.3');
    expect(manifest.loader).toBe('index.js');

    const expectedApis: Record<string, number> = {
      sheets: 3,
      'sheets-workbench': 2,
      docs: 1,
      'docs-workbench': 1,
      pdf: 1,
      'pdf-workbench': 1,
    };

    for (const [entryName, api] of Object.entries(expectedApis)) {
      const entry = manifest.entries[entryName];
      expect(entry).toBeDefined();
      expect(entry.api).toBe(api);
      expect(entry.entry).toBe(`${entryName}.js`);
      expect(entry.style).toBe(`${entryName}.css`);
      expect(manifest.files[entry.entry]).toBeDefined();
      expect(manifest.files[entry.style]).toBeDefined();
    }

    expect(manifest.assets.pdfjs.worker).toBe('pdfjs/pdf.worker.min.js');
    expect(manifest.assets.pdfjs.cMapUrl).toBe('pdfjs/cmaps/');
    expect(manifest.assets.pdfjs.standardFontDataUrl).toBe('pdfjs/standard_fonts/');
    expect(fs.existsSync(path.join(browserDir, manifest.assets.pdfjs.worker))).toBe(true);

    // Spot-check sha384 SRI integrity on all JS/CSS files
    for (const [relFile, meta] of Object.entries<any>(manifest.files)) {
      if (!relFile.endsWith('.js') && !relFile.endsWith('.css')) continue;
      const buf = fs.readFileSync(path.join(browserDir, relFile));
      expect(buf.length).toBe(meta.size);
      const digest = `sha384-${crypto.createHash('sha384').update(buf).digest('base64')}`;
      expect(meta.integrity).toBe(digest);
    }
  });

  it('keeps browser/index.js lightweight (<15 KB) with resolveEntryForMount mapping', async () => {
    const indexPath = path.join(browserDir, 'index.js');
    const stat = fs.statSync(indexPath);
    expect(stat.size).toBeLessThan(15 * 1024);

    const mod = await import(pathToFileURL(indexPath).href);
    expect(mod.RUNTIME).toEqual({
      univer: '1.6.3',
      version: pkgJson.version,
      api: 1,
      entry: 'index',
    });
    expect(mod.resolveEntryForMount('excel', 'workbench')).toBe('sheets-workbench');
    expect(mod.resolveEntryForMount('excel', 'edit')).toBe('sheets');
    expect(mod.resolveEntryForMount('excel', 'view')).toBe('sheets');
    expect(mod.resolveEntryForMount('word', 'workbench')).toBe('docs-workbench');
    expect(mod.resolveEntryForMount('word', 'view')).toBe('docs');
    expect(mod.resolveEntryForMount('pdf', 'workbench')).toBe('pdf-workbench');
    expect(mod.resolveEntryForMount('pdf', 'view')).toBe('pdf');
  });

  it('keeps browser/sheets-workbench.js free of AJ-specific drag MIME types or UI copy', () => {
    const wbJs = fs.readFileSync(path.join(browserDir, 'sheets-workbench.js'), 'utf8');
    expect(wbJs).not.toContain('application/x-aj-field');
    expect(wbJs).not.toContain('AJ-Report');
    expect(wbJs).not.toContain('snapshotContract');

    const docsWbJs = fs.readFileSync(path.join(browserDir, 'docs-workbench.js'), 'utf8');
    expect(docsWbJs).not.toContain('application/x-aj-word-sdt-field');
    expect(docsWbJs).not.toContain('AJ-Report');

    const docsWbSrc = fs.readFileSync(path.join(pkgRoot, 'browser-src/docs-workbench.ts'), 'utf8');
    expect(docsWbSrc).toContain('Boolean(explicitSegmentId)');
  });

  it('rejects non-zero MediaBox origin when rejectRotatedOrCroppedPages is enabled in browser/pdf.js io.decodePdf', async () => {
    const pdfEntry: any = await import(pathToFileURL(path.join(browserDir, 'pdf.js')).href);
    expect(pdfEntry.RUNTIME.version).toBe(pkgJson.version);

    // Minimal valid 1-page PDF with both MediaBox and CropBox shifted identically to [12 24 607 866]
    const rawPdf = [
      '%PDF-1.4',
      '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj',
      '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj',
      '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [12 24 607 866] /CropBox [12 24 607 866] >> endobj',
      'xref',
      '0 4',
      '0000000000 65535 f ',
      '0000000009 00000 n ',
      '0000000058 00000 n ',
      '0000000115 00000 n ',
      'trailer << /Size 4 /Root 1 0 R >>',
      'startxref',
      '214',
      '%%EOF',
    ].join('\n');
    const shiftedBytes = new TextEncoder().encode(rawPdf);

    // Permissive by default
    const okRes = await pdfEntry.io.decodePdf(shiftedBytes, 'shifted.pdf');
    expect(okRes.outcome.pageSizes).toHaveLength(1);

    // Rejected when host opts into strict coordinate origin check
    await expect(
      pdfEntry.io.decodePdf(shiftedBytes, 'shifted.pdf', { rejectRotatedOrCroppedPages: true })
    ).rejects.toMatchObject({
      code: 'PDF_PAGE_UNSUPPORTED',
    });
  });

  it('verifies entry JS SRI via modulepreload with failure retry and ref-counts workbench stylesheets per instance', async () => {
    const indexPath = path.join(browserDir, 'index.js');
    const mod: any = await import(pathToFileURL(indexPath).href);

    expect(mod.shouldReleaseEntryStyle('sheets-workbench', 'workbench')).toBe(true);
    expect(mod.shouldReleaseEntryStyle('docs-workbench', 'workbench')).toBe(true);
    expect(mod.shouldReleaseEntryStyle('pdf-workbench', 'workbench')).toBe(true);
    expect(mod.shouldReleaseEntryStyle('sheets', 'workbench')).toBe(false);
    expect(mod.shouldReleaseEntryStyle('sheets', 'all')).toBe(true);
    expect(mod.shouldReleaseEntryStyle('sheets-workbench', 'never')).toBe(false);

    // Stub minimal DOM head/link to exercise ensureModulePreloaded + acquireStylesheet deterministically
    const prevDoc = (globalThis as any).document;
    const headLinks: any[] = [];
    let failNextPreload = true;

    const fakeDocument = {
      head: {
        appendChild(link: any) {
          headLinks.push(link);
          queueMicrotask(() => {
            if (link.rel === 'modulepreload' && failNextPreload) {
              failNextPreload = false;
              link.onerror?.();
            } else {
              link.onload?.();
            }
          });
          return link;
        },
      },
      createElement(tag: string) {
        const node: any = {
          tagName: tag.toUpperCase(),
          rel: '',
          href: '',
          crossOrigin: '',
          integrity: '',
          relList: { supports: (token: string) => token === 'modulepreload' },
          remove() {
            const idx = headLinks.indexOf(node);
            if (idx >= 0) headLinks.splice(idx, 1);
          },
        };
        return node;
      },
      querySelectorAll(selector: string) {
        if (selector === 'link[rel="stylesheet"]') {
          return headLinks.filter((l) => l.rel === 'stylesheet');
        }
        if (selector === 'link[rel="modulepreload"]') {
          return headLinks.filter((l) => l.rel === 'modulepreload');
        }
        return [];
      },
    };

    (globalThis as any).document = fakeDocument;
    try {
      const testScriptUrl = 'https://cdn.example.com/browser/sheets-workbench.js';
      const testSri = 'sha384-testIntegrityDigestValue1234567890';

      // 1st attempt fails SRI / network -> removes <link rel="modulepreload"> and clears cache
      await expect(mod.ensureModulePreloaded(testScriptUrl, testSri)).rejects.toThrow(
        /SRI 完整性校验失败/
      );
      expect(headLinks.filter((l) => l.rel === 'modulepreload')).toHaveLength(0);

      // 2nd attempt retries cleanly and succeeds with integrity + anonymous CORS
      await expect(mod.ensureModulePreloaded(testScriptUrl, testSri)).resolves.toBeUndefined();
      const preloadLink = headLinks.find((l) => l.rel === 'modulepreload');
      expect(preloadLink?.integrity).toBe(testSri);
      expect(preloadLink?.crossOrigin).toBe('anonymous');

      // Per-instance reference-counted workbench stylesheet lifecycle
      const wbCssUrl = 'https://cdn.example.com/browser/sheets-workbench.css';
      const wbCssSri = 'sha384-testCssDigest';

      const releaseA = await mod.acquireStylesheet(wbCssUrl, wbCssSri);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(1);
      expect(headLinks.filter((l) => l.rel === 'stylesheet' && l.href === wbCssUrl)).toHaveLength(1);

      const releaseB = await mod.acquireStylesheet(wbCssUrl, wbCssSri);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(2);
      // Reuses single <link> in head
      expect(headLinks.filter((l) => l.rel === 'stylesheet' && l.href === wbCssUrl)).toHaveLength(1);

      // Disposing first instance (even twice!) keeps stylesheet alive for second instance
      releaseA(true);
      releaseA(true);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(1);
      expect(headLinks.filter((l) => l.rel === 'stylesheet' && l.href === wbCssUrl)).toHaveLength(1);

      // Disposing last instance removes workbench stylesheet from DOM
      releaseB(true);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(0);
      expect(headLinks.filter((l) => l.rel === 'stylesheet' && l.href === wbCssUrl)).toHaveLength(0);

      // Subsequent mount cleanly re-attaches stylesheet
      const releaseC = await mod.acquireStylesheet(wbCssUrl, wbCssSri);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(1);
      expect(headLinks.filter((l) => l.rel === 'stylesheet' && l.href === wbCssUrl)).toHaveLength(1);
      releaseC(true);
      expect(mod.getStylesheetRefCount(wbCssUrl)).toBe(0);
    } finally {
      if (prevDoc === undefined) {
        delete (globalThis as any).document;
      } else {
        (globalThis as any).document = prevDoc;
      }
    }
  });

  it('reuses a caller-supplied manifest with zero manifest.json network requests while enforcing version, API, and SRI checks', async () => {
    const indexPath = path.join(browserDir, 'index.js');
    const mod: any = await import(pathToFileURL(indexPath).href);
    const realManifest = JSON.parse(fs.readFileSync(path.join(browserDir, 'manifest.json'), 'utf8'));
    const localBaseUrl = pathToFileURL(browserDir + path.sep).href;

    const prevFetch = globalThis.fetch;
    const prevDoc = (globalThis as any).document;
    let fetchCalls = 0;
    const headLinks: any[] = [];

    globalThis.fetch = (async (input: any) => {
      fetchCalls += 1;
      throw new Error(`Unexpected network fetch call: ${String(input)}`);
    }) as typeof fetch;

    (globalThis as any).document = {
      head: {
        appendChild(link: any) {
          headLinks.push(link);
          queueMicrotask(() => link.onload?.());
          return link;
        },
      },
      createElement(tag: string) {
        const node: any = {
          tagName: tag.toUpperCase(),
          rel: '',
          href: '',
          crossOrigin: '',
          integrity: '',
          relList: { supports: (token: string) => token === 'modulepreload' },
          remove() {
            const idx = headLinks.indexOf(node);
            if (idx >= 0) headLinks.splice(idx, 1);
          },
        };
        return node;
      },
      querySelectorAll(selector: string) {
        if (selector === 'link[rel="stylesheet"]') {
          return headLinks.filter((l) => l.rel === 'stylesheet');
        }
        if (selector === 'link[rel="modulepreload"]') {
          return headLinks.filter((l) => l.rel === 'modulepreload');
        }
        return [];
      },
    };

    try {
      // 1. Reuses plain manifest object AND Promise<IBrowserManifest> with 0 fetch calls
      const loader = mod.createBrowserLoader(localBaseUrl, {
        manifest: Promise.resolve(realManifest),
        expectedVersion: pkgJson.version,
        expectedApis: {
          sheets: 3,
          'sheets-workbench': 2,
          docs: 1,
          'docs-workbench': 1,
          pdf: 1,
          'pdf-workbench': 1,
        },
      });

      const resolvedManifest = await loader.getManifest();
      expect(resolvedManifest.version).toBe(pkgJson.version);
      expect(fetchCalls).toBe(0);

      // Acquire & release workbench style using integrity from supplied manifest (0 fetch calls)
      const releaseWbStyle = await loader.acquireEntryStyle('sheets-workbench');
      expect(await loader.getStyleRefCount('sheets-workbench')).toBe(1);
      const wbStyleLink = headLinks.find(
        (l) => l.rel === 'stylesheet' && l.href === `${localBaseUrl}sheets-workbench.css`
      );
      expect(wbStyleLink?.integrity).toBe(realManifest.files['sheets-workbench.css'].integrity);
      releaseWbStyle();
      expect(await loader.getStyleRefCount('sheets-workbench')).toBe(0);
      expect(fetchCalls).toBe(0);

      // Load real browser entry ('pdf') via supplied manifest: verifies CSS SRI, JS modulepreload SRI, and RUNTIME metadata
      const pdfMod = await loader.loadEntry('pdf');
      expect(pdfMod.RUNTIME).toEqual({
        univer: '1.6.3',
        version: pkgJson.version,
        api: 1,
        entry: 'pdf',
      });
      expect(pdfMod.manifest.version).toBe(pkgJson.version);
      const pdfCssLink = headLinks.find(
        (l) => l.rel === 'stylesheet' && l.href === `${localBaseUrl}pdf.css`
      );
      const pdfPreloadLink = headLinks.find(
        (l) => l.rel === 'modulepreload' && l.href === `${localBaseUrl}pdf.js`
      );
      expect(pdfCssLink?.integrity).toBe(realManifest.files['pdf.css'].integrity);
      expect(pdfPreloadLink?.integrity).toBe(realManifest.files['pdf.js'].integrity);
      expect(fetchCalls).toBe(0);

      // 2. Rejects malformed manifest structures
      expect(() => mod.validateBrowserManifest(null)).toThrow(/必须是非空对象/);
      expect(() => mod.validateBrowserManifest({ version: pkgJson.version })).toThrow(/结构不完整/);

      // 3. Rejects expectedVersion mismatch and loader RUNTIME.version mismatch
      const mismatchedVersionLoader = mod.createBrowserLoader(localBaseUrl, {
        manifest: realManifest,
        expectedVersion: '1.6.999',
      });
      await expect(mismatchedVersionLoader.getManifest()).rejects.toThrow(/版本不匹配/);

      const staleManifest = { ...realManifest, version: '1.6.100' };
      const staleLoader = mod.createBrowserLoader(localBaseUrl, { manifest: staleManifest });
      await expect(staleLoader.getManifest()).rejects.toThrow(/RUNTIME\.version/);

      // 4. Rejects entry API mismatch before touching network or DOM
      const badApiLoader = mod.createBrowserLoader(localBaseUrl, {
        manifest: realManifest,
        expectedApis: { 'docs-workbench': 99 },
      });
      await expect(badApiLoader.loadEntry('docs-workbench')).rejects.toThrow(/接口版本不匹配/);

      // 5. Fails closed when verifyIntegrity !== false and manifest.files lacks integrity digest
      const strippedFiles = { ...realManifest.files };
      delete strippedFiles['docs.js'];
      const incompleteSriLoader = mod.createBrowserLoader(localBaseUrl, {
        manifest: { ...realManifest, files: strippedFiles },
      });
      await expect(incompleteSriLoader.loadEntry('docs')).rejects.toThrow(/缺少文件 "docs\.js" 的完整性摘要/);
      expect(fetchCalls).toBe(0);
    } finally {
      globalThis.fetch = prevFetch;
      if (prevDoc === undefined) {
        delete (globalThis as any).document;
      } else {
        (globalThis as any).document = prevDoc;
      }
    }
  });
});
