import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const pkgOrder = [
  'pdfs',
  'docs',
  'sheets',
  'bases',
  'slides',
  'boards',
  'pdfs-ui',
  'docs-ui',
  'sheets-ui',
  'bases-ui',
  'slides-ui',
  'boards-ui',
  'runtime-bundle',
];

const BUILTINS = new Set([
  'assert',
  'buffer',
  'crypto',
  'events',
  'fs',
  'http',
  'https',
  'os',
  'path',
  'stream',
  'tty',
  'url',
  'util',
  'zlib',
]);

function collectTargetPaths(target, out = []) {
  if (typeof target === 'string') {
    if (!target.includes('*')) out.push(target);
  } else if (target && typeof target === 'object') {
    for (const v of Object.values(target)) {
      collectTargetPaths(v, out);
    }
  }
  return out;
}

function scanExternalImports(dir, declared, undeclared, baseDir) {
  if (!fs.existsSync(dir)) return;
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, ent.name);
    if (ent.isDirectory()) {
      scanExternalImports(full, declared, undeclared, baseDir);
    } else if (/\.(?:js|mjs|cjs)$/.test(ent.name)) {
      const src = fs.readFileSync(full, 'utf8');
      const re = /(?:(?:^|[;\n])\s*(?:import|export)\s+[^"';\n]*?\bfrom\s+|import\s*\(\s*|require\s*\(\s*)["']([^"']+)["']/g;
      let m;
      while ((m = re.exec(src))) {
        const spec = m[1];
        if (spec.startsWith('.') || spec.startsWith('/') || spec.startsWith('node:')) continue;
        const parts = spec.split('/');
        const pkgName = spec.startsWith('@') ? `${parts[0]}/${parts[1]}` : parts[0];
        if (BUILTINS.has(pkgName)) continue;
        if (!declared.has(pkgName)) {
          undeclared.add(`${pkgName} (in ${path.relative(baseDir, full)})`);
        }
      }
    }
  }
}

function verifySelfContainedBrowserDir(pkgDir, rootVersion, errors) {
  const browserDir = path.join(pkgDir, 'browser');
  const manifestPath = path.join(browserDir, 'manifest.json');
  if (!fs.existsSync(manifestPath)) {
    errors.push('@yudaocode/univer-runtime-bundle: missing browser/manifest.json');
    return;
  }
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
  if (manifest.version !== rootVersion) {
    errors.push(`browser/manifest.json version ${manifest.version} !== ${rootVersion}`);
  }
  const requiredEntries = [
    'sheets',
    'sheets-workbench',
    'docs',
    'docs-workbench',
    'pdf',
    'pdf-workbench',
    'bases',
    'bases-workbench',
    'slides',
    'slides-workbench',
    'boards',
    'boards-workbench',
  ];
  for (const entryName of requiredEntries) {
    const entryMeta = manifest.entries?.[entryName];
    if (!entryMeta) {
      errors.push(`browser/manifest.json missing entry "${entryName}"`);
      continue;
    }
    if (!fs.existsSync(path.join(browserDir, entryMeta.entry))) {
      errors.push(`browser/ missing entry script ${entryMeta.entry}`);
    }
    if (entryMeta.style && !fs.existsSync(path.join(browserDir, entryMeta.style))) {
      errors.push(`browser/ missing entry style ${entryMeta.style}`);
    }
  }
  if (!fs.existsSync(path.join(browserDir, 'pdfjs/pdf.worker.min.js'))) {
    errors.push('browser/ missing pdfjs/pdf.worker.min.js');
  }
  if (!fs.existsSync(path.join(browserDir, 'pdfjs/cmaps'))) {
    errors.push('browser/ missing pdfjs/cmaps');
  }
  if (!fs.existsSync(path.join(browserDir, 'pdfjs/standard_fonts'))) {
    errors.push('browser/ missing pdfjs/standard_fonts');
  }

  // Verify SRI sha384 integrity of every listed file and ensure top-level ESM imports are relative
  const bareImportErrors = [];
  for (const [relFile, meta] of Object.entries(manifest.files || {})) {
    const full = path.join(browserDir, relFile);
    if (!fs.existsSync(full)) {
      errors.push(`browser/manifest.json lists missing file: ${relFile}`);
      continue;
    }
    const buf = fs.readFileSync(full);
    if (buf.length !== meta.size) {
      errors.push(`browser/${relFile} size ${buf.length} !== manifest ${meta.size}`);
    }
    const actualIntegrity = `sha384-${crypto.createHash('sha384').update(buf).digest('base64')}`;
    if (actualIntegrity !== meta.integrity) {
      errors.push(`browser/${relFile} SRI mismatch: ${actualIntegrity} !== ${meta.integrity}`);
    }
    if (relFile.endsWith('.js') && !relFile.startsWith('pdfjs/')) {
      const head = buf.toString('utf8', 0, Math.min(buf.length, 4096));
      const importStmtRe = /(?:^|;)\s*import(?:[\s\w{},*$]+from)?\s*["']([^"']+)["']/g;
      let m;
      while ((m = importStmtRe.exec(head))) {
        const spec = m[1];
        if (!spec.startsWith('./') && !spec.startsWith('../')) {
          bareImportErrors.push(`${spec} in browser/${relFile}`);
        }
      }
    }
  }
  if (bareImportErrors.length > 0) {
    errors.push(`browser/ contains unbundled bare imports: ${bareImportErrors.slice(0, 10).join(', ')}`);
  }
}

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'yudao-univer-pack-'));
const errors = [];
const summary = [];

try {
  const rootVersion = JSON.parse(fs.readFileSync(path.join(rootDir, 'package.json'), 'utf8')).version;

  for (const shortName of pkgOrder) {
    const pkgDir = path.join(rootDir, 'packages', shortName);
    const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgDir, 'package.json'), 'utf8'));

    if (pkgJson.version !== rootVersion) {
      errors.push(`${pkgJson.name}: version ${pkgJson.version} !== root ${rootVersion}`);
    }
    if (pkgJson.private) {
      errors.push(`${pkgJson.name}: must not be private`);
    }
    if (pkgJson.publishConfig?.access !== 'public' || !pkgJson.publishConfig?.registry?.includes('registry.npmjs.org')) {
      errors.push(`${pkgJson.name}: publishConfig must set access=public and registry=https://registry.npmjs.org/`);
    }
    if (!fs.existsSync(path.join(pkgDir, 'README.md'))) {
      errors.push(`${pkgJson.name}: missing README.md`);
    }

    const targets = [];
    for (const field of ['main', 'module', 'types']) {
      if (pkgJson[field]) targets.push(pkgJson[field]);
    }
    collectTargetPaths(pkgJson.exports, targets);
    for (const rel of targets) {
      if (!fs.existsSync(path.join(pkgDir, rel))) {
        errors.push(`${pkgJson.name}: missing entrypoint file ${rel}`);
      }
    }

    const declared = new Set([
      pkgJson.name,
      ...Object.keys(pkgJson.dependencies || {}),
      ...Object.keys(pkgJson.peerDependencies || {}),
    ]);
    const undeclared = new Set();
    scanExternalImports(path.join(pkgDir, 'lib'), declared, undeclared, pkgDir);
    scanExternalImports(path.join(pkgDir, 'dist'), declared, undeclared, pkgDir);
    if (undeclared.size > 0) {
      errors.push(`${pkgJson.name}: undeclared runtime imports -> ${[...undeclared].join(', ')}`);
    }

    if (shortName === 'runtime-bundle') {
      verifySelfContainedBrowserDir(pkgDir, rootVersion, errors);
    }

    execFileSync('pnpm', ['--dir', pkgDir, 'pack', '--pack-destination', tmpDir], {
      stdio: 'pipe',
    });

    const slug = pkgJson.name.replace(/^@/, '').replace(/\//g, '-');
    const tgzPath = path.join(tmpDir, `${slug}-${pkgJson.version}.tgz`);
    if (!fs.existsSync(tgzPath)) {
      errors.push(`${pkgJson.name}: expected tarball not created at ${tgzPath}`);
      continue;
    }

    const tarList = execFileSync('tar', ['-tzf', tgzPath], { encoding: 'utf8' })
      .trim()
      .split('\n')
      .filter(Boolean);
    const allowedTopPrefixes = [
      'package/lib/',
      'package/dist/',
      'package/browser/',
      'package/fixtures/',
    ];
    const allowedTopFiles = new Set([
      'package/package.json',
      'package/README.md',
      'package/LICENSE',
      'package/WORD_TEMPLATE_PROTOCOL.md',
      'package/PDF_BROWSER_RENDERING_CONTRACT.md',
    ]);
    const forbidden = tarList.filter(
      (f) =>
        (!allowedTopFiles.has(f) && !allowedTopPrefixes.some((p) => f.startsWith(p))) ||
        f.startsWith('package/src/') ||
        f.startsWith('package/browser-src/') ||
        f.includes('__tests__') ||
        f.includes('node_modules')
    );
    if (forbidden.length > 0) {
      errors.push(`${pkgJson.name}: forbidden files in tarball -> ${forbidden.join(', ')}`);
    }
    if (!tarList.includes('package/README.md') || !tarList.includes('package/LICENSE')) {
      errors.push(`${pkgJson.name}: tarball missing README.md or LICENSE`);
    }
    if (shortName === 'runtime-bundle' && !tarList.includes('package/browser/manifest.json')) {
      errors.push(`${pkgJson.name}: tarball missing package/browser/manifest.json`);
    }

    const packedPkgRaw = execFileSync('tar', ['-xzf', tgzPath, '-O', 'package/package.json'], {
      encoding: 'utf8',
    });
    if (packedPkgRaw.includes('workspace:')) {
      errors.push(`${pkgJson.name}: packed package.json still contains unresolved workspace: protocol`);
    }
    const packedPkg = JSON.parse(packedPkgRaw);
    for (const section of ['dependencies', 'peerDependencies']) {
      for (const [dep, range] of Object.entries(packedPkg[section] || {})) {
        if (dep.startsWith('@yudaocode/univer-') && !range.includes(rootVersion)) {
          errors.push(`${pkgJson.name}: ${section}[${dep}] = ${range} (expected ${rootVersion})`);
        }
      }
    }

    const sizeKb = (fs.statSync(tgzPath).size / 1024).toFixed(1);
    summary.push({
      name: pkgJson.name,
      version: pkgJson.version,
      files: tarList.length,
      sizeKb: `${sizeKb} KB`,
    });
  }
} finally {
  fs.rmSync(tmpDir, { recursive: true, force: true });
}

console.table(summary);

if (errors.length > 0) {
  console.error('\n[release:check] FAILED:');
  for (const err of errors) console.error(`  - ${err}`);
  process.exit(1);
}

console.log('\n[release:check] ALL 13 NPM PACKAGES PASSED VERIFICATION.');
