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
    expect(manifest.univer).toBe('1.6.2');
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
      univer: '1.6.2',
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
});
