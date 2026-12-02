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

const WORKSPACE_PACKAGES = ['docs', 'docs-ui', 'sheets', 'sheets-ui', 'pdfs', 'pdfs-ui'];

const ENTRIES = {
  index: {
    source: path.join(pkgRoot, 'browser-src/index.ts'),
    api: 1,
    hasStyle: false,
    io: {},
  },
  sheets: {
    source: path.join(pkgRoot, 'browser-src/sheets.ts'),
    api: 2,
    hasStyle: true,
    io: { xlsxExport: true, xlsxImport: true, csvExport: true, pdfExport: true },
  },
  'sheets-workbench': {
    source: path.join(pkgRoot, 'browser-src/sheets-workbench.ts'),
    api: 1,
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
      '@yudaocode/univer-pdfs-ui/locale/zh-CN': path.join(repoRoot, 'packages/pdfs-ui/src/locale/zh-CN.ts'),
      '@yudaocode/univer-pdfs-ui/locale/en-US': path.join(repoRoot, 'packages/pdfs-ui/src/locale/en-US.ts'),
      '@yudaocode/univer-pdfs-ui/styles.css': path.join(repoRoot, 'packages/pdfs-ui/src/styles/index.css'),
      '@yudaocode/univer-pdfs-ui/lib/index.css': path.join(repoRoot, 'packages/pdfs-ui/src/styles/index.css'),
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

const result = await esbuild.build({
  entryPoints: Object.fromEntries(Object.entries(ENTRIES).map(([name, cfg]) => [name, cfg.source])),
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

// Verify zero unbundled external imports in any browser JS output
const externalImports = [];
for (const [outKey, outMeta] of Object.entries(result.metafile.outputs)) {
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

// Verify index.js has zero static Univer imports (stays ultra-small < 10 KB)
const indexStat = fs.statSync(path.join(outDir, 'index.js'));
if (indexStat.size > 15 * 1024) {
  throw new Error(`browser/index.js should be lightweight bootstrap (<15 KB), got ${indexStat.size} bytes`);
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
  if (rel === 'manifest.json') continue;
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

// Compute static vs lazy closure per surface entry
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
for (const [name, cfg] of Object.entries(ENTRIES)) {
  if (name === 'index') continue;
  const startKey = outKeyOf(`${name}.js`);
  const eager = new Set(computeClosure(startKey, ['import-statement']));
  if (cfg.hasStyle) eager.add(`${name}.css`);
  const total = new Set(computeClosure(startKey, ['import-statement', 'dynamic-import']));
  if (cfg.hasStyle) total.add(`${name}.css`);
  const lazy = [...total].filter((f) => !eager.has(f));
  const sumBytes = (list, key) => list.reduce((acc, f) => acc + (fileStats[f]?.[key] ?? 0), 0);
  entryClosure[name] = {
    eagerFiles: eager.size,
    eagerBytes: sumBytes([...eager], 'size'),
    eagerGzipBytes: sumBytes([...eager], 'gzip'),
    lazyFiles: lazy.length,
    lazyBytes: sumBytes(lazy, 'size'),
    lazyGzipBytes: sumBytes(lazy, 'gzip'),
  };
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
  };
}

const manifest = {
  name: pkgJson.name,
  version: VERSION,
  univer: '1.6.2',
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
// even when browser/pdfjs/LICENSE is also present in the tarball
const repoLicense = path.join(repoRoot, 'LICENSE');
if (fs.existsSync(repoLicense)) {
  fs.cpSync(repoLicense, path.join(pkgRoot, 'LICENSE'), { preserveTimestamps: false });
}

fs.writeFileSync(path.join(outDir, 'manifest.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');

const totalBytes = Object.values(fileStats).reduce((a, b) => a + b.size, 0);
console.log(
  `[build:browser] Built ${Object.keys(allFiles).length} self-contained browser files (${(totalBytes / 1048576).toFixed(2)} MB raw) -> ${outDir}`
);
