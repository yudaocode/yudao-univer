import { createRequire } from 'node:module';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';
import * as esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pkgRoot = path.resolve(__dirname, '..');
const repoRoot = path.resolve(pkgRoot, '../..');
const outDir = path.join(pkgRoot, 'browser');
const req = createRequire(path.join(pkgRoot, 'package.json'));

const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
const VERSION = pkgJson.version;

const WORKSPACE_PACKAGES = [
  'docs',
  'docs-ui',
  'sheets',
  'sheets-ui',
  'pdfs',
  'pdfs-ui',
  'bases',
  'bases-ui',
  'slides',
  'slides-ui',
  'boards',
  'boards-ui',
];

const ENTRIES = {
  index: {
    source: path.join(pkgRoot, 'browser-src/index.ts'),
    api: 1,
    hasStyle: false,
    io: {},
  },
  sheets: {
    source: path.join(pkgRoot, 'browser-src/sheets.ts'),
    api: 3,
    hasStyle: true,
    io: { xlsxExport: true, xlsxImport: true, csvExport: true, pdfExport: true },
  },
  'sheets-workbench': {
    source: path.join(pkgRoot, 'browser-src/sheets-workbench.ts'),
    api: 2,
    hasStyle: true,
    io: { xlsxExport: true, xlsxImport: true, csvExport: true, pdfExport: true },
  },
  docs: {
    source: path.join(pkgRoot, 'browser-src/docs.ts'),
    api: 1,
    hasStyle: true,
    io: { docxExport: true, docxImport: true, markdownExport: true, pdfExport: true },
  },
  'docs-workbench': {
    source: path.join(pkgRoot, 'browser-src/docs-workbench.ts'),
    api: 1,
    hasStyle: true,
    io: { docxExport: true, docxImport: true, markdownExport: true, pdfExport: true },
  },
  pdf: {
    source: path.join(pkgRoot, 'browser-src/pdf.ts'),
    api: 1,
    hasStyle: true,
    io: { pdfExport: true, pdfImport: false },
  },
  'pdf-workbench': {
    source: path.join(pkgRoot, 'browser-src/pdf-workbench.ts'),
    api: 1,
    hasStyle: true,
    io: { pdfExport: true, pdfImport: true },
  },
  bases: {
    source: path.join(pkgRoot, 'browser-src/bases.ts'),
    api: 1,
    hasStyle: true,
    io: { xlsxExport: true, xlsxImport: true, csvExport: true, csvImport: true },
  },
  'bases-workbench': {
    source: path.join(pkgRoot, 'browser-src/bases-workbench.ts'),
    api: 1,
    hasStyle: true,
    io: { xlsxExport: true, xlsxImport: true, csvExport: true, csvImport: true },
  },
  slides: {
    source: path.join(pkgRoot, 'browser-src/slides.ts'),
    api: 1,
    hasStyle: true,
    io: { pptxExport: true, pptxImport: true, pdfExport: true },
  },
  'slides-workbench': {
    source: path.join(pkgRoot, 'browser-src/slides-workbench.ts'),
    api: 1,
    hasStyle: true,
    io: { pptxExport: true, pptxImport: true, pdfExport: true },
  },
  boards: {
    source: path.join(pkgRoot, 'browser-src/boards.ts'),
    api: 1,
    hasStyle: true,
    io: { svgExport: true, pdfExport: true, pptxExport: true, csvExport: true, mermaidCodec: true },
  },
  'boards-workbench': {
    source: path.join(pkgRoot, 'browser-src/boards-workbench.ts'),
    api: 1,
    hasStyle: true,
    io: { svgExport: true, pdfExport: true, pptxExport: true, csvExport: true, mermaidCodec: true },
  },
};

function walkFiles(dir) {
  if (!fs.existsSync(dir)) return [];
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((ent) => {
    const full = path.join(dir, ent.name);
    return ent.isDirectory() ? walkFiles(full) : [full];
  });
}

function fingerprintWorkspaceSources() {
  const hash = crypto.createHash('sha256');
  const packages = {};
  let fileCount = 0;
  for (const shortName of WORKSPACE_PACKAGES) {
    const pDir = path.join(repoRoot, 'packages', shortName);
    const info = JSON.parse(fs.readFileSync(path.join(pDir, 'package.json'), 'utf8'));
    packages[info.name] = { version: info.version, license: info.license || 'Apache-2.0' };
    const files = walkFiles(path.join(pDir, 'src'))
      .filter((f) => !f.split(path.sep).includes('__tests__'))
      .sort();
    for (const file of files) {
      const rel = path.relative(repoRoot, file).split(path.sep).join('/');
      hash.update(`${rel}\0`);
      hash.update(fs.readFileSync(file));
      hash.update('\0');
      fileCount++;
    }
  }
  return { packages, files: fileCount, sourceSha256: hash.digest('hex') };
}

const yudaoWorkspaceSourcePlugin = {
  name: 'yudao-workspace-source',
  setup(build) {
    const aliases = {
      '@yudaocode/univer-docs': path.join(repoRoot, 'packages/docs/src/index.ts'),
      '@yudaocode/univer-docs/facade': path.join(repoRoot, 'packages/docs/src/facade/index.ts'),
      '@yudaocode/univer-docs-ui': path.join(repoRoot, 'packages/docs-ui/src/index.ts'),
      '@yudaocode/univer-docs-ui/locale/zh-CN': path.join(repoRoot, 'packages/docs-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-docs-ui/locale/en-US': path.join(repoRoot, 'packages/docs-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-docs-ui/styles.css': path.join(repoRoot, 'packages/docs-ui/src/styles/index.css'),
      '@yudaocode/univer-docs-ui/lib/index.css': path.join(repoRoot, 'packages/docs-ui/src/styles/index.css'),
      '@yudaocode/univer-sheets': path.join(repoRoot, 'packages/sheets/src/index.ts'),
      '@yudaocode/univer-sheets/facade': path.join(repoRoot, 'packages/sheets/src/facade/index.ts'),
      '@yudaocode/univer-sheets-ui': path.join(repoRoot, 'packages/sheets-ui/src/index.ts'),
      '@yudaocode/univer-sheets-ui/locale/zh-CN': path.join(repoRoot, 'packages/sheets-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-sheets-ui/locale/en-US': path.join(repoRoot, 'packages/sheets-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-sheets-ui/styles.css': path.join(repoRoot, 'packages/sheets-ui/src/styles/index.css'),
      '@yudaocode/univer-sheets-ui/lib/index.css': path.join(repoRoot, 'packages/sheets-ui/src/styles/index.css'),
      '@yudaocode/univer-pdfs': path.join(repoRoot, 'packages/pdfs/src/index.ts'),
      '@yudaocode/univer-pdfs/facade': path.join(repoRoot, 'packages/pdfs/src/facade/index.ts'),
      '@yudaocode/univer-pdfs/jsx': path.join(repoRoot, 'packages/pdfs/src/jsx/index.ts'),
      '@yudaocode/univer-pdfs/jsx-runtime': path.join(repoRoot, 'packages/pdfs/src/jsx/jsx-runtime.ts'),
      '@yudaocode/univer-pdfs/jsx-dev-runtime': path.join(repoRoot, 'packages/pdfs/src/jsx/jsx-dev-runtime.ts'),
      '@yudaocode/univer-pdfs-ui': path.join(repoRoot, 'packages/pdfs-ui/src/index.ts'),
      '@yudaocode/univer-pdfs-ui/worker': path.join(repoRoot, 'packages/pdfs-ui/src/worker.ts'),
      '@yudaocode/univer-pdfs-ui/locale/zh-CN': path.join(repoRoot, 'packages/pdfs-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-pdfs-ui/locale/en-US': path.join(repoRoot, 'packages/pdfs-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-pdfs-ui/styles.css': path.join(repoRoot, 'packages/pdfs-ui/src/styles/index.css'),
      '@yudaocode/univer-pdfs-ui/lib/index.css': path.join(repoRoot, 'packages/pdfs-ui/src/styles/index.css'),
      '@yudaocode/univer-bases': path.join(repoRoot, 'packages/bases/src/index.ts'),
      '@yudaocode/univer-bases/facade': path.join(repoRoot, 'packages/bases/src/facade/index.ts'),
      '@yudaocode/univer-bases/locale/zh-CN': path.join(repoRoot, 'packages/bases/src/locale/zh-CN.ts'),
      '@yudaocode/univer-bases/locale/en-US': path.join(repoRoot, 'packages/bases/src/locale/en-US.ts'),
      '@yudaocode/univer-bases-ui': path.join(repoRoot, 'packages/bases-ui/src/index.ts'),
      '@yudaocode/univer-bases-ui/facade': path.join(repoRoot, 'packages/bases-ui/src/facade/index.ts'),
      '@yudaocode/univer-bases-ui/locale/zh-CN': path.join(repoRoot, 'packages/bases-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-bases-ui/locale/en-US': path.join(repoRoot, 'packages/bases-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-bases-ui/styles.css': path.join(repoRoot, 'packages/bases-ui/src/styles/index.css'),
      '@yudaocode/univer-bases-ui/lib/index.css': path.join(repoRoot, 'packages/bases-ui/src/styles/index.css'),
      '@yudaocode/univer-slides': path.join(repoRoot, 'packages/slides/src/index.ts'),
      '@yudaocode/univer-slides/facade': path.join(repoRoot, 'packages/slides/src/facade/index.ts'),
      '@yudaocode/univer-slides/locale/zh-CN': path.join(repoRoot, 'packages/slides/src/locale/zh-CN.ts'),
      '@yudaocode/univer-slides/locale/en-US': path.join(repoRoot, 'packages/slides/src/locale/en-US.ts'),
      '@yudaocode/univer-slides-ui': path.join(repoRoot, 'packages/slides-ui/src/index.ts'),
      '@yudaocode/univer-slides-ui/facade': path.join(repoRoot, 'packages/slides-ui/src/facade/index.ts'),
      '@yudaocode/univer-slides-ui/locale/zh-CN': path.join(repoRoot, 'packages/slides-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-slides-ui/locale/en-US': path.join(repoRoot, 'packages/slides-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-slides-ui/styles.css': path.join(repoRoot, 'packages/slides-ui/src/styles/index.css'),
      '@yudaocode/univer-slides-ui/lib/index.css': path.join(repoRoot, 'packages/slides-ui/src/styles/index.css'),
      '@yudaocode/univer-boards': path.join(repoRoot, 'packages/boards/src/index.ts'),
      '@yudaocode/univer-boards/facade': path.join(repoRoot, 'packages/boards/src/facade/index.ts'),
      '@yudaocode/univer-boards-ui': path.join(repoRoot, 'packages/boards-ui/src/index.ts'),
      '@yudaocode/univer-boards-ui/facade': path.join(repoRoot, 'packages/boards-ui/src/facade/index.ts'),
      '@yudaocode/univer-boards-ui/locale/zh-CN': path.join(repoRoot, 'packages/boards-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-boards-ui/locale/en-US': path.join(repoRoot, 'packages/boards-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-boards-ui/styles.css': path.join(repoRoot, 'packages/boards-ui/src/styles/index.css'),
      '@yudaocode/univer-boards-ui/lib/index.css': path.join(repoRoot, 'packages/boards-ui/src/styles/index.css'),
    };

    build.onResolve({ filter: /^@yudaocode\/univer-/ }, (args) => {
      const target = aliases[args.path];
      if (!target) {
        return { errors: [{ text: `Unmapped @yudaocode/univer-* import in browser bundle: ${args.path}` }] };
      }
      return { path: target };
    });

    // Force all bare module imports from sibling packages/*/src to resolve through runtime-bundle
    // so there is strictly ONE single instance of @univerjs/*, react, react-dom, rxjs, pdfjs-dist, etc.
    const packagesPrefix = path.join(repoRoot, 'packages') + path.sep;
    const ownPrefix = pkgRoot + path.sep;
    build.onResolve({ filter: /^[^./]/ }, async (args) => {
      if (args.pluginData?.resolvedFromBundleRoot) return undefined;
      if (!args.importer.startsWith(packagesPrefix) || args.importer.startsWith(ownPrefix)) {
        return undefined;
      }
      if (/^node:/.test(args.path)) {
        return {
          errors: [
            {
              text: `Browser bundle cannot import Node builtin "${args.path}" (imported from ${args.importer})`,
            },
          ],
        };
      }
      const res = await build.resolve(args.path, {
        kind: args.kind,
        resolveDir: pkgRoot,
        pluginData: { resolvedFromBundleRoot: true },
      });
      return res.errors.length ? { errors: res.errors } : res;
    });
  },
};

fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });

// 1. Build standalone zero-chunk `browser/index.js` so `<link rel="modulepreload" href="index.js" integrity>`
//    makes zero unverified chunk subrequests.
const indexResult = await esbuild.build({
  entryPoints: { index: ENTRIES.index.source },
  bundle: true,
  splitting: false,
  format: 'esm',
  platform: 'browser',
  minify: true,
  target: 'es2020',
  legalComments: 'none',
  define: {
    'process.env.NODE_ENV': '"production"',
    __YUDAO_RUNTIME_VERSION__: JSON.stringify(VERSION),
  },
  metafile: true,
  logLevel: 'warning',
  outfile: path.join(outDir, 'index.js'),
});

// 2. Build the 6 surface entries with shared code-splitting chunks
const surfaceEntryPoints = Object.fromEntries(
  Object.entries(ENTRIES)
    .filter(([name]) => name !== 'index')
    .map(([name, cfg]) => [name, cfg.source])
);

const result = await esbuild.build({
  entryPoints: surfaceEntryPoints,
  bundle: true,
  splitting: true,
  format: 'esm',
  platform: 'browser',
  minify: true,
  target: 'es2020',
  legalComments: 'none',
  define: {
    'process.env.NODE_ENV': '"production"',
    __YUDAO_RUNTIME_VERSION__: JSON.stringify(VERSION),
  },
  tsconfigRaw: {
    compilerOptions: {
      experimentalDecorators: true,
      useDefineForClassFields: false,
      jsx: 'react-jsx',
    },
  },
  plugins: [yudaoWorkspaceSourcePlugin],
  metafile: true,
  logLevel: 'warning',
  outdir: outDir,
  chunkNames: 'chunks/[name]-[hash]',
  assetNames: 'assets/[name]-[hash]',
  loader: {
    '.woff': 'file',
    '.woff2': 'file',
    '.ttf': 'file',
    '.svg': 'file',
    '.png': 'file',
  },
});

const combinedOutputs = {
  ...indexResult.metafile.outputs,
  ...result.metafile.outputs,
};

// Verify zero unbundled external imports in any browser JS output
const externalImports = [];
for (const [outKey, outMeta] of Object.entries(combinedOutputs)) {
  if (!outKey.endsWith('.js')) continue;
  for (const imp of outMeta.imports ?? []) {
    if (imp.external) {
      externalImports.push(`${imp.path} (in ${outKey})`);
    }
  }
}
if (externalImports.length > 0) {
  throw new Error(`Browser bundle has unbundled external imports: ${externalImports.join(', ')}`);
}

// Verify index.js has zero chunk imports
const indexCode = fs.readFileSync(path.join(outDir, 'index.js'), 'utf8');
if (/(?:^|;)\s*import\s*["']/.test(indexCode)) {
  throw new Error('browser/index.js must be self-contained with zero static chunk imports');
}

// Verify single @univerjs/core instance across metafile inputs
const coreRoots = new Set();
for (const input of Object.keys(result.metafile.inputs)) {
  const abs = path.resolve(input);
  const idx = abs.lastIndexOf(`${path.sep}@univerjs${path.sep}core${path.sep}`);
  if (idx >= 0) {
    coreRoots.add(fs.realpathSync(abs.slice(0, idx + `${path.sep}@univerjs${path.sep}core`.length)));
  }
}
if (coreRoots.size !== 1) {
  throw new Error(
    `Expected exactly 1 @univerjs/core instance in browser bundle, found ${coreRoots.size}: ${[...coreRoots].join(', ')}`
  );
}

// Verify all 6 yudao-univer workspace packages were compiled from source
for (const shortName of WORKSPACE_PACKAGES) {
  const hit = Object.keys(result.metafile.inputs).some((inp) =>
    path.resolve(inp).includes(`${path.sep}packages${path.sep}${shortName}${path.sep}src${path.sep}`)
  );
  if (!hit) {
    throw new Error(`Workspace package "${shortName}" was not compiled from source into browser/`);
  }
}

// Copy pdfjs-dist worker (.js extension for universal CDN MIME), CMap, and standard_fonts
const pdfjsPkgPath = req.resolve('pdfjs-dist/package.json');
const pdfjsRoot = path.dirname(pdfjsPkgPath);
const pdfjsVersion = JSON.parse(fs.readFileSync(pdfjsPkgPath, 'utf8')).version;

const PDFJS_SUBDIR = 'pdfjs';
const pdfjsCopies = [
  { from: path.join(pdfjsRoot, 'build/pdf.worker.min.mjs'), to: `${PDFJS_SUBDIR}/pdf.worker.min.js` },
  { from: path.join(pdfjsRoot, 'cmaps'), to: `${PDFJS_SUBDIR}/cmaps` },
  { from: path.join(pdfjsRoot, 'standard_fonts'), to: `${PDFJS_SUBDIR}/standard_fonts` },
  { from: path.join(pdfjsRoot, 'LICENSE'), to: `${PDFJS_SUBDIR}/LICENSE` },
];
for (const item of pdfjsCopies) {
  const dest = path.join(outDir, item.to);
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  fs.cpSync(item.from, dest, { recursive: true, preserveTimestamps: false });
}

const workerCode = fs.readFileSync(path.join(outDir, `${PDFJS_SUBDIR}/pdf.worker.min.js`), 'utf8');
if (!workerCode.includes(`"${pdfjsVersion}"`)) {
  throw new Error(`pdf.worker.min.js version mismatch (expected ${pdfjsVersion})`);
}

// Verify index.js stays ultra-small (< 15 KB)
const indexStat = fs.statSync(path.join(outDir, 'index.js'));
if (indexStat.size > 15 * 1024) {
  throw new Error(`browser/index.js should be lightweight bootstrap (<15 KB), got ${indexStat.size} bytes`);
}

// Emit public `.d.ts` sidecars inside `browser/` for TypeScript / `vue-tsc` resolution (`U1`)
const browserDtsFiles = {
  'browser-types.d.ts': `export * from '../lib/types/browser-types';\n`,
  'index.d.ts': [
    `import type { BrowserLoaderIndexModule } from './browser-types';`,
    `export * from './browser-types';`,
    `export declare const DEFAULT_BROWSER_PACKAGE_NAME: BrowserLoaderIndexModule['DEFAULT_BROWSER_PACKAGE_NAME'];`,
    `export declare const RUNTIME: BrowserLoaderIndexModule['RUNTIME'];`,
    `export declare const isWorkbenchEntry: BrowserLoaderIndexModule['isWorkbenchEntry'];`,
    `export declare const shouldReleaseEntryStyle: BrowserLoaderIndexModule['shouldReleaseEntryStyle'];`,
    `export declare const normalizeBaseUrl: BrowserLoaderIndexModule['normalizeBaseUrl'];`,
    `export declare const verifyManifestIntegrity: BrowserLoaderIndexModule['verifyManifestIntegrity'];`,
    `export declare const validateBrowserManifest: BrowserLoaderIndexModule['validateBrowserManifest'];`,
    `export declare const fetchBrowserManifest: BrowserLoaderIndexModule['fetchBrowserManifest'];`,
    `export declare const resolveBrowserManifest: BrowserLoaderIndexModule['resolveBrowserManifest'];`,
    `export declare const ensureStylesheetLoaded: BrowserLoaderIndexModule['ensureStylesheetLoaded'];`,
    `export declare const acquireStylesheet: BrowserLoaderIndexModule['acquireStylesheet'];`,
    `export declare const getStylesheetRefCount: BrowserLoaderIndexModule['getStylesheetRefCount'];`,
    `export declare const ensureModulePreloaded: BrowserLoaderIndexModule['ensureModulePreloaded'];`,
    `export declare const loadBrowserEntry: BrowserLoaderIndexModule['loadBrowserEntry'];`,
    `export declare const mountBrowserEntry: BrowserLoaderIndexModule['mountBrowserEntry'];`,
    `export declare const resolveEntryForMount: BrowserLoaderIndexModule['resolveEntryForMount'];`,
    `export declare const mountBrowserDesigner: BrowserLoaderIndexModule['mountBrowserDesigner'];`,
    `export declare const createBrowserLoader: BrowserLoaderIndexModule['createBrowserLoader'];`,
    '',
  ].join('\n'),
  'sheets.d.ts': [
    `import type { BrowserSheetsEntryModule } from './browser-types';`,
    `export type { BrowserSheetsHandle, IBrowserSheetsHandle, IBrowserSheetsIo, IBrowserSheetsMountOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserSheetsEntryModule['RUNTIME'];`,
    `export declare const io: BrowserSheetsEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserSheetsEntryModule['createEmptySnapshot'];`,
    `export declare const listCharts: BrowserSheetsEntryModule['listCharts'];`,
    `export declare const mountWorkbook: BrowserSheetsEntryModule['mountWorkbook'];`,
    `export { anchorCellToSheetPx, BrowserSnapshotLoadError, exportXlsxBytesWithReport, paginateAllWorksheets, paginateWorkbookSnapshot, sheetPxToAnchorCell, XLSX_FIDELITY_DECLARATION, XlsxExportError } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'sheets-workbench.d.ts': [
    `import type { BrowserSheetsWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserSheetsWorkbenchHandle, IBrowserSheetsWorkbenchHandle, IBrowserSheetsIo, IBrowserSheetsWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserSheetsWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserSheetsWorkbenchEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserSheetsWorkbenchEntryModule['createEmptySnapshot'];`,
    `export declare const listCharts: BrowserSheetsWorkbenchEntryModule['listCharts'];`,
    `export declare const mountWorkbench: BrowserSheetsWorkbenchEntryModule['mountWorkbench'];`,
    `export declare const mountWorkbook: BrowserSheetsWorkbenchEntryModule['mountWorkbook'];`,
    `export { anchorCellToSheetPx, BrowserSnapshotLoadError, exportXlsxBytesWithReport, paginateAllWorksheets, paginateWorkbookSnapshot, sheetPxToAnchorCell, XLSX_FIDELITY_DECLARATION, XlsxExportError } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'docs.d.ts': [
    `import type { BrowserDocsEntryModule } from './browser-types';`,
    `export type { BrowserDocsHandle, IBrowserDocsHandle, IBrowserDocsIo, IBrowserDocsMountOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserDocsEntryModule['RUNTIME'];`,
    `export declare const io: BrowserDocsEntryModule['io'];`,
    `export declare const createEmptyDocument: BrowserDocsEntryModule['createEmptyDocument'];`,
    `export declare const extractReferencedDatasetCodes: BrowserDocsEntryModule['extractReferencedDatasetCodes'];`,
    `export declare const mountDocument: BrowserDocsEntryModule['mountDocument'];`,
    `export { BrowserSnapshotLoadError, DocTemplateProtocolError, extractDocInlinePlaceholders, INLINE_VALUE_TOKEN_RE, parseDocBindingKey, parseSdtRangeToResolved, readDocTemplateMetadataFromSnapshot, summarizeDocTemplate } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'docs-workbench.d.ts': [
    `import type { BrowserDocsWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserDocsWorkbenchHandle, IBrowserDocsWorkbenchHandle, IBrowserDocsIo, IBrowserDocsWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserDocsWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserDocsWorkbenchEntryModule['io'];`,
    `export declare const createEmptyDocument: BrowserDocsWorkbenchEntryModule['createEmptyDocument'];`,
    `export declare const mountWorkbench: BrowserDocsWorkbenchEntryModule['mountWorkbench'];`,
    `export declare const mountDocument: BrowserDocsWorkbenchEntryModule['mountDocument'];`,
    `export { BrowserSnapshotLoadError, DocTemplateProtocolError, extractDocInlinePlaceholders, INLINE_VALUE_TOKEN_RE, parseDocBindingKey, parseSdtRangeToResolved, readDocTemplateMetadataFromSnapshot, summarizeDocTemplate } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'pdf.d.ts': [
    `import type { BrowserPdfEntryModule } from './browser-types';`,
    `export type { BrowserPdfHandle, BrowserPdfViewHandle, IBrowserPdfViewHandle, IBrowserPdfIo, IBrowserPdfViewOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserPdfEntryModule['RUNTIME'];`,
    `export declare const io: BrowserPdfEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserPdfEntryModule['createEmptySnapshot'];`,
    `export declare const createPdfCjkFontSources: BrowserPdfEntryModule['createPdfCjkFontSources'];`,
    `export declare const mountPdf: BrowserPdfEntryModule['mountPdf'];`,
    `export { calculatePdfTableRowCapacity, clearPdfFontUrlCache, createPdfBrowserFidelityExpectations, createPdfBrowserFidelitySamples, DEFAULT_PDF_CJK_FONT_FAMILY, DEFAULT_PDF_CJK_FONT_FILES, DEFAULT_PDF_CJK_FONT_PACKAGE, DEFAULT_PDF_CJK_FONT_VERSION, PDF_S1_S7_FIDELITY_EXPECTATIONS, PdfRenderError } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'pdf-workbench.d.ts': [
    `import type { BrowserPdfWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserPdfWorkbenchHandle, IBrowserPdfWorkbenchHandle, IBrowserPdfIo, IBrowserPdfWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserPdfWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserPdfWorkbenchEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserPdfWorkbenchEntryModule['createEmptySnapshot'];`,
    `export declare const createPdfCjkFontSources: BrowserPdfWorkbenchEntryModule['createPdfCjkFontSources'];`,
    `export declare const mountPdf: BrowserPdfWorkbenchEntryModule['mountPdf'];`,
    `export declare const mountWorkbench: BrowserPdfWorkbenchEntryModule['mountWorkbench'];`,
    `export { calculatePdfTableRowCapacity, clearPdfFontUrlCache, createPdfBrowserFidelityExpectations, createPdfBrowserFidelitySamples, DEFAULT_PDF_CJK_FONT_FAMILY, DEFAULT_PDF_CJK_FONT_FILES, DEFAULT_PDF_CJK_FONT_PACKAGE, DEFAULT_PDF_CJK_FONT_VERSION, PDF_S1_S7_FIDELITY_EXPECTATIONS, PdfRenderError } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'bases.d.ts': [
    `import type { BrowserBasesEntryModule } from './browser-types';`,
    `export type { BrowserBasesHandle, IBrowserBasesHandle, IBrowserBasesIo, IBrowserBasesMountOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserBasesEntryModule['RUNTIME'];`,
    `export declare const io: BrowserBasesEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserBasesEntryModule['createEmptySnapshot'];`,
    `export declare const mountBase: BrowserBasesEntryModule['mountBase'];`,
    `export { BrowserSnapshotLoadError, UNIVER_BASE_SCHEMA } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'bases-workbench.d.ts': [
    `import type { BrowserBasesWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserBasesWorkbenchHandle, IBrowserBasesWorkbenchHandle, IBrowserBasesIo, IBrowserBasesWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserBasesWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserBasesWorkbenchEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserBasesWorkbenchEntryModule['createEmptySnapshot'];`,
    `export declare const mountWorkbench: BrowserBasesWorkbenchEntryModule['mountWorkbench'];`,
    `export declare const mountBase: BrowserBasesWorkbenchEntryModule['mountBase'];`,
    `export { BrowserSnapshotLoadError, UNIVER_BASE_SCHEMA } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'slides.d.ts': [
    `import type { BrowserSlidesEntryModule } from './browser-types';`,
    `export type { BrowserSlidesHandle, IBrowserSlidesHandle, IBrowserSlidesIo, IBrowserSlidesMountOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserSlidesEntryModule['RUNTIME'];`,
    `export declare const io: BrowserSlidesEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserSlidesEntryModule['createEmptySnapshot'];`,
    `export declare const mountSlides: BrowserSlidesEntryModule['mountSlides'];`,
    `export { BrowserSnapshotLoadError, UNIVER_SLIDE_SCHEMA } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'slides-workbench.d.ts': [
    `import type { BrowserSlidesWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserSlidesWorkbenchHandle, IBrowserSlidesWorkbenchHandle, IBrowserSlidesIo, IBrowserSlidesWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserSlidesWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserSlidesWorkbenchEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserSlidesWorkbenchEntryModule['createEmptySnapshot'];`,
    `export declare const mountWorkbench: BrowserSlidesWorkbenchEntryModule['mountWorkbench'];`,
    `export declare const mountSlides: BrowserSlidesWorkbenchEntryModule['mountSlides'];`,
    `export { BrowserSnapshotLoadError, UNIVER_SLIDE_SCHEMA } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'boards.d.ts': [
    `import type { BrowserBoardsEntryModule } from './browser-types';`,
    `export type { BrowserBoardsHandle, IBrowserBoardsHandle, IBrowserBoardsIo, IBrowserBoardsMountOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserBoardsEntryModule['RUNTIME'];`,
    `export declare const io: BrowserBoardsEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserBoardsEntryModule['createEmptySnapshot'];`,
    `export declare const mountBoard: BrowserBoardsEntryModule['mountBoard'];`,
    `export { BrowserSnapshotLoadError } from '../lib/types/index';`,
    '',
  ].join('\n'),
  'boards-workbench.d.ts': [
    `import type { BrowserBoardsWorkbenchEntryModule } from './browser-types';`,
    `export type { BrowserBoardsWorkbenchHandle, IBrowserBoardsWorkbenchHandle, IBrowserBoardsIo, IBrowserBoardsWorkbenchOptions } from './browser-types';`,
    `export declare const RUNTIME: BrowserBoardsWorkbenchEntryModule['RUNTIME'];`,
    `export declare const io: BrowserBoardsWorkbenchEntryModule['io'];`,
    `export declare const createEmptySnapshot: BrowserBoardsWorkbenchEntryModule['createEmptySnapshot'];`,
    `export declare const mountWorkbench: BrowserBoardsWorkbenchEntryModule['mountWorkbench'];`,
    `export declare const mountBoard: BrowserBoardsWorkbenchEntryModule['mountBoard'];`,
    `export { BrowserSnapshotLoadError } from '../lib/types/index';`,
    '',
  ].join('\n'),
};

for (const [dtsRel, dtsContent] of Object.entries(browserDtsFiles)) {
  fs.writeFileSync(path.join(outDir, dtsRel), dtsContent, 'utf8');
}

function measureFile(filePath) {
  const buf = fs.readFileSync(filePath);
  return {
    size: buf.length,
    gzip: zlib.gzipSync(buf, { level: 9 }).length,
    integrity: `sha384-${crypto.createHash('sha384').update(buf).digest('base64')}`,
  };
}

const allFiles = {};
const fileStats = {};
for (const fullPath of walkFiles(outDir).sort()) {
  const rel = path.relative(outDir, fullPath).split(path.sep).join('/');
  if (rel === 'manifest.json' || rel === 'manifest.integrity.json') continue;
  const m = measureFile(fullPath);
  fileStats[rel] = m;
  allFiles[rel] = { size: m.size, integrity: m.integrity };
}

for (const [name, cfg] of Object.entries(ENTRIES)) {
  if (!allFiles[`${name}.js`]) {
    throw new Error(`Missing browser entry script: browser/${name}.js`);
  }
  if (cfg.hasStyle && !allFiles[`${name}.css`]) {
    throw new Error(`Missing browser entry stylesheet: browser/${name}.css`);
  }
}

// Compute static vs lazy closure per surface entry (`U6`)
const outputs = result.metafile.outputs;
const relOut = (k) => path.relative(outDir, path.resolve(k)).split(path.sep).join('/');
const outKeyOf = (relName) => Object.keys(outputs).find((k) => relOut(k) === relName);

function computeClosure(startKey, kinds) {
  const visited = new Set();
  const stack = [startKey];
  while (stack.length > 0) {
    const cur = stack.pop();
    if (!cur || visited.has(cur)) continue;
    visited.add(cur);
    for (const imp of outputs[cur]?.imports ?? []) {
      if (kinds.includes(imp.kind)) stack.push(imp.path);
    }
  }
  return [...visited].map(relOut);
}

const entryClosure = {};
const syncFilesByEntry = {};
for (const [name, cfg] of Object.entries(ENTRIES)) {
  if (name === 'index') continue;
  const startKey = outKeyOf(`${name}.js`);
  const eager = new Set(computeClosure(startKey, ['import-statement']));
  const syncJsChunks = [...eager]
    .filter((f) => f !== `${name}.js` && f.endsWith('.js'))
    .sort();
  syncFilesByEntry[name] = syncJsChunks;
  if (cfg.hasStyle) eager.add(`${name}.css`);
  const total = new Set(computeClosure(startKey, ['import-statement', 'dynamic-import']));
  if (cfg.hasStyle) total.add(`${name}.css`);
  const lazy = [...total].filter((f) => !eager.has(f)).sort();
  const sumBytes = (list, key) => list.reduce((acc, f) => acc + (fileStats[f]?.[key] ?? 0), 0);
  entryClosure[name] = {
    eagerFiles: eager.size,
    eagerBytes: sumBytes([...eager], 'size'),
    eagerGzipBytes: sumBytes([...eager], 'gzip'),
    syncJsFiles: syncJsChunks,
    lazyFiles: lazy.length,
    lazyBytes: sumBytes(lazy, 'size'),
    lazyGzipBytes: sumBytes(lazy, 'gzip'),
    lazyJsFiles: lazy,
  };
}

// Read XLSX fine-grained fidelity declaration (`U5`)
let xlsxFidelity = undefined;
try {
  const sheetsMod = req(path.join(repoRoot, 'packages/sheets/lib/cjs/index.js'));
  xlsxFidelity = sheetsMod.XLSX_FIDELITY_DECLARATION;
} catch {
  // Optional fallback if sheets CJS build hasn't run yet
}

// Collect bundled package versions & licenses
const bundledDeps = {};
const depNames = new Set([
  ...Object.keys(pkgJson.dependencies ?? {}),
  ...Object.keys(pkgJson.devDependencies ?? {}),
]);
for (const dep of [...depNames].sort()) {
  if (dep.startsWith('@yudaocode/')) continue;
  try {
    const depPkgPath = req.resolve(`${dep}/package.json`);
    const depPkg = JSON.parse(fs.readFileSync(depPkgPath, 'utf8'));
    bundledDeps[dep] = { version: depPkg.version, license: depPkg.license || '' };
  } catch {
    // Ignore packages without exported package.json
  }
}

const sourceInfo = fingerprintWorkspaceSources();

const manifestEntries = {};
for (const [name, cfg] of Object.entries(ENTRIES)) {
  if (name === 'index') continue;
  manifestEntries[name] = {
    api: cfg.api,
    entry: `${name}.js`,
    style: cfg.hasStyle ? `${name}.css` : '',
    io: cfg.io,
    syncFiles: syncFilesByEntry[name] ?? [],
  };
}

const manifest = {
  name: pkgJson.name,
  version: VERSION,
  univer: '1.6.3',
  loader: 'index.js',
  entries: manifestEntries,
  assets: {
    pdfjs: {
      version: pdfjsVersion,
      worker: `${PDFJS_SUBDIR}/pdf.worker.min.js`,
      cMapUrl: `${PDFJS_SUBDIR}/cmaps/`,
      cMapPacked: true,
      standardFontDataUrl: `${PDFJS_SUBDIR}/standard_fonts/`,
    },
  },
  ...(xlsxFidelity ? { xlsxFidelity } : {}),
  entryClosure,
  source: {
    files: sourceInfo.files,
    sourceSha256: sourceInfo.sourceSha256,
  },
  packages: {
    ...bundledDeps,
    ...sourceInfo.packages,
  },
  build: {
    esbuild: esbuild.version,
    node: process.version,
    builtAt: new Date().toISOString(),
  },
  files: allFiles,
};

// Ensure root LICENSE is copied to runtime-bundle root so pnpm pack includes package/LICENSE
const repoLicense = path.join(repoRoot, 'LICENSE');
if (fs.existsSync(repoLicense)) {
  fs.cpSync(repoLicense, path.join(pkgRoot, 'LICENSE'), { preserveTimestamps: false });
}

const manifestPath = path.join(outDir, 'manifest.json');
const manifestRaw = `${JSON.stringify(manifest, null, 2)}\n`;
fs.writeFileSync(manifestPath, manifestRaw, 'utf8');

const manifestBytes = Buffer.from(manifestRaw, 'utf8');
const manifestIntegrity = `sha384-${crypto.createHash('sha384').update(manifestBytes).digest('base64')}`;
const manifestSha256 = crypto.createHash('sha256').update(manifestBytes).digest('hex');

const manifestIntegrityMeta = {
  name: pkgJson.name,
  version: VERSION,
  file: 'manifest.json',
  size: manifestBytes.length,
  integrity: manifestIntegrity,
  sha256: manifestSha256,
};
fs.writeFileSync(
  path.join(outDir, 'manifest.integrity.json'),
  `${JSON.stringify(manifestIntegrityMeta, null, 2)}\n`,
  'utf8'
);

const totalBytes = Object.values(fileStats).reduce((a, b) => a + b.size, 0);
console.log(
  `[build:browser] Built ${Object.keys(allFiles).length} self-contained browser files (${(totalBytes / 1048576).toFixed(2)} MB raw) -> ${outDir} | manifest.json ${manifestIntegrity}`
);
